import { describe, it, expect, vi, beforeEach, afterEach } from 'vitest';
import { Writable } from 'node:stream';
import { UTILITY_TOOLS } from '../src/graph-tools.js';
import { GraphApiError } from '../src/graph-client.js';
import { AttachmentTicketStore, TICKET_PARAM } from '../src/lib/attachment-tickets.js';
import {
  configureAttachmentMinting,
  resetAttachmentMinting,
} from '../src/lib/attachment-minting.js';
import { createAttachmentHandler } from '../src/attachment-route.js';

/**
 * Graph sometimes answers one attachment of a message with the whole parent message. The
 * metadata probe then carries no name, size or type, and the download streams the message MIME
 * under the attachment's URL. Neither may reach the caller as if it were the file.
 */
const tool = UTILITY_TOOLS.find((t) => t.name === 'get-download-url')!;
const TARGET = '/me/messages/AAA/attachments/BBB/$value';
const SIBLING = '/me/messages/AAA/attachments/CCC/$value';
const FILE = {
  '@odata.type': '#microsoft.graph.fileAttachment',
  name: 'report.pdf',
  contentType: 'application/pdf',
  size: 1000,
};
const ITEM = {
  '@odata.type': '#microsoft.graph.itemAttachment',
  name: 'Forwarded question',
  contentType: null,
  size: 5000,
};
const MIME = [
  'Received: from a.example.com (2001:db8::1)',
  ' by b.example.com with HTTPS; Mon, 1 Jan 2029 00:00:00 +0000',
  'From: Someone <someone@example.com>',
  'Subject: Example',
  'MIME-Version: 1.0',
  'Content-Type: multipart/mixed; boundary="x"',
  '',
  '--x',
  '',
].join('\r\n');

/** What the client returns when Graph's 200 is the message MIME instead of JSON. */
const NOT_METADATA = { message: 'OK!', rawResponse: MIME };

const authManager = {
  isOAuthModeEnabled: () => false,
  isMultiAccount: async () => false,
  getToken: async () => 'TOKEN',
  getTokenForAccount: async () => 'TOKEN',
};
let store: AttachmentTicketStore;

beforeEach(() => {
  vi.useFakeTimers({ toFake: ['setTimeout'] });
  store = new AttachmentTicketStore(120);
  configureAttachmentMinting({
    store,
    config: { base: 'http://m365:3000', key: 'k', keyId: '1', ttlSeconds: 120 },
  });
});
afterEach(() => {
  vi.useRealTimers();
  resetAttachmentMinting();
});

/** Mint with the metadata call answering each of `answers` in turn, the last one for good. */
async function mint(answers: unknown[], params: Record<string, unknown> = { target: TARGET }) {
  let call = 0;
  const makeRequest = vi.fn(async (_path: string) => {
    const answer = answers[Math.min(call++, answers.length - 1)];
    if (answer instanceof Error) throw answer;
    return answer;
  });
  const pending = tool.execute(params, {
    graphClient: { makeRequest } as never,
    authManager: authManager as never,
    multiAccount: false,
    accountNames: [],
  } as never);
  await vi.runAllTimersAsync();
  const result = await pending;
  const reply = JSON.parse((result.content[0] as { text: string }).text);
  return { result, reply, makeRequest };
}

describe('minting needs the attachment metadata', () => {
  it.each([
    ['the message MIME instead of metadata', NOT_METADATA],
    ['an empty object', {}],
    ['no name', { ...FILE, name: undefined }],
    ['no size', { ...FILE, size: undefined }],
    ['no content type', { ...FILE, contentType: undefined }],
  ])('refuses after a retry when Graph answers %s', async (_, meta) => {
    const { result, reply, makeRequest } = await mint([meta]);
    expect(result.isError).toBe(true);
    expect(reply.downloadUrl).toBeUndefined();
    expect(reply.error).toMatch(/^No download URL was made: .*name, size and content type/);
    expect(makeRequest).toHaveBeenCalledTimes(2);
    expect(store.size()).toBe(0);
  });

  it('refuses after a retry when the metadata call keeps failing, with the reason', async () => {
    const { result, reply, makeRequest } = await mint([
      new GraphApiError('Microsoft Graph API error: 503 Service Unavailable', 503),
    ]);
    expect(result.isError).toBe(true);
    expect(reply.error).toContain('503 Service Unavailable');
    expect(result._meta).toMatchObject({ http_status: 503 });
    expect(makeRequest).toHaveBeenCalledTimes(2);
    expect(store.size()).toBe(0);
  });

  it.each([
    ['metadata that did not resolve', NOT_METADATA],
    ['a failed call', new GraphApiError('Microsoft Graph API error: 429', 429)],
  ])('mints when the retry succeeds after %s', async (_, first) => {
    const { result, reply, makeRequest } = await mint([first, FILE]);
    expect(result.isError).toBeFalsy();
    expect(reply).toMatchObject({ name: 'report.pdf', size: 1000, contentType: 'application/pdf' });
    expect(makeRequest).toHaveBeenCalledTimes(2);
  });

  it('does not retry when Graph says the attachment cannot be read', async () => {
    const { result, makeRequest } = await mint([
      new GraphApiError('Microsoft Graph API error: 404 Not Found', 404, 'ErrorItemNotFound'),
    ]);
    expect(result.isError).toBe(true);
    expect(makeRequest).toHaveBeenCalledTimes(1);
  });

  it('keeps the good entry of a batch and refuses only its sibling', async () => {
    const { result, reply } = await mint([FILE, NOT_METADATA], { targets: [TARGET, SIBLING] });
    expect(result.isError).toBeFalsy();
    expect(reply.results[0]).toMatchObject({ target: TARGET, name: 'report.pdf' });
    expect(reply.results[0].downloadUrl).toBeDefined();
    expect(reply.results[1].target).toBe(SIBLING);
    expect(reply.results[1].downloadUrl).toBeUndefined();
    expect(reply.results[1].error).toMatch(/^No download URL was made/);
    expect(store.size()).toBe(1);
  });

  it.each([
    ['an attached email', ITEM],
    ['an attached email with no subject', { ...ITEM, name: null }],
    ['a file Graph has no type for', { ...FILE, contentType: null }],
    ['a file with no name', { ...FILE, name: null }],
  ])('mints for %s at the first try', async (_, meta) => {
    const { result, reply, makeRequest } = await mint([meta]);
    expect(result.isError).toBeFalsy();
    expect(reply.downloadUrl).toBeDefined();
    expect(makeRequest).toHaveBeenCalledTimes(1);
  });
});

describe('redemption refuses the parent message', () => {
  /** Mint for `meta`, then redeem with Graph streaming `chunks`. */
  async function redeem(
    meta: unknown,
    chunks: Array<string | Uint8Array>,
    contentType = 'application/octet-stream'
  ) {
    const { reply } = await mint([meta]);
    const id = new URL(reply.downloadUrl).searchParams.get(TICKET_PARAM)!;
    const cancel = vi.fn();
    const queue = chunks.map((c) => (typeof c === 'string' ? new TextEncoder().encode(c) : c));
    const body = new ReadableStream<Uint8Array>({
      pull(controller) {
        const next = queue.shift();
        if (next) controller.enqueue(next);
        else controller.close();
      },
      cancel,
    });
    const written: Buffer[] = [];
    const sent: { status?: number; body?: string; headers: Record<string, string> } = {
      headers: {},
    };
    const res = new Writable({
      write(chunk, _encoding, callback) {
        written.push(Buffer.from(chunk));
        callback();
      },
    }) as Writable & Record<string, unknown>;
    res.status = (code: number) => ((sent.status = code), res);
    res.type = () => res;
    res.send = (text: string) => ((sent.body = text), res);
    res.setHeader = (name: string, value: string) => (sent.headers[name] = value);
    await createAttachmentHandler({
      store,
      getGraphClient: () =>
        ({
          downloadStream: async () => ({
            body,
            contentType,
            contentLength: null,
            contentDisposition: null,
          }),
        }) as never,
      authManager: authManager as never,
    })({ method: 'GET', query: { t: id } } as never, res as never, (() => {}) as never);
    return { sent, written: Buffer.concat(written), cancel };
  }

  const bytes = (n: number) => Array.from({ length: n }, (_, i) => MIME[i]);

  it.each([
    ['in one chunk', [MIME, 'more']],
    ['split a byte at a time', [...bytes(MIME.length), 'more']],
    [
      'without Received lines, as Graph builds a draft',
      ['From: A <a@example.com>\r\nSubject: x\r\nMessage-ID: <1@example.com>\r\n\r\nbody', 'more'],
    ],
    [
      'after a long run of other headers',
      [
        `Authentication-Results: spf=pass\r\n${'X-Trace: 0123456789\r\n'.repeat(300)}${MIME}`,
        'more',
      ],
    ],
  ])('before any header or byte goes out: %s', async (_, chunks) => {
    const { sent, written, cancel } = await redeem(FILE, chunks);
    expect(sent.status).toBe(502);
    expect(sent.body).toContain('whole message');
    expect(sent.headers).toEqual({});
    expect(written.length).toBe(0);
    expect(cancel).toHaveBeenCalled();
  });

  it('for a file with no name', async () => {
    const { sent, written } = await redeem({ ...FILE, name: null }, [MIME, 'more']);
    expect(sent.status).toBe(502);
    expect(written.length).toBe(0);
  });

  it('on the message/rfc822 content type alone', async () => {
    const { sent, written } = await redeem(FILE, ['anything', 'more'], 'message/rfc822');
    expect(sent.status).toBe(502);
    expect(written.length).toBe(0);
  });

  it.each([
    ['an attached email', ITEM, [MIME, 'rest']],
    ['a saved .eml file', { ...FILE, name: 'saved.EML' }, [MIME]],
    [
      'a file typed as a message',
      { ...FILE, name: 'saved', contentType: 'message/rfc822' },
      [MIME],
    ],
    ['a web archive', { ...FILE, name: 'page.mht', contentType: null }, [MIME]],
  ])('but still serves %s', async (_, meta, chunks) => {
    const { sent, written } = await redeem(meta, chunks);
    expect(sent.status).toBe(200);
    expect(written.toString()).toBe(chunks.join(''));
  });

  it.each([
    ['binary content', [new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]), new Uint8Array(40000)]],
    ['an empty file', []],
    ['a short text file', ['a: b']],
    ['a log with colons', ['time: 1\nlevel: info\n', 'plain line\nFrom: me\n']],
    ['a long header-like file', ['key: value\n'.repeat(5000), 'end']],
    ['a memo', ['From: A\nTo: B\nDate: today\nSubject: x\n\nHello']],
  ])('and passes %s through unchanged', async (_, chunks) => {
    const { sent, written } = await redeem(FILE, chunks);
    expect(sent.status).toBe(200);
    expect(written).toEqual(Buffer.concat(chunks.map((c) => Buffer.from(c as never))));
  });
});
