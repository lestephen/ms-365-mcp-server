/**
 * Telling a mail message's own MIME apart from a file, by the first bytes of a stream.
 *
 * Graph sometimes answers one attachment's /$value with the whole parent message, as
 * application/octet-stream. Nothing but the bytes shows it, so the redemption route looks
 * at them before it sends a header.
 */

/** How much of a header block to read before deciding. Long Received and ARC runs fit. */
const MAX_PREFIX_BYTES = 32 * 1024;

const HEADER_NAME = /^([!-9;-~]+):/;
const RECEIVED_LINE = /^received:\s+(?:from|by)\b/i;

/**
 * Whether `text`, the start of a body, opens with a message's headers: a Received line, or
 * From, Date or Subject together with MIME-Version or Message-ID. A memo that only says
 * "From:" and "Subject:" does not count. Undefined means more text could still decide it.
 */
function opensWithMessageHeaders(text: string, complete: boolean): boolean | undefined {
  const lines = text.split('\n');
  const partial = lines.pop() ?? '';
  if (complete) lines.push(partial);

  const names = new Set<string>();
  const verdict = () =>
    (names.has('from') || names.has('date') || names.has('subject')) &&
    (names.has('mime-version') || names.has('message-id'));
  for (const [index, line] of lines.entries()) {
    if (line.trim() === '') return verdict();
    if (index > 0 && /^[ \t]/.test(line)) continue;
    const name = HEADER_NAME.exec(line)?.[1].toLowerCase();
    if (!name) return verdict();
    if (RECEIVED_LINE.test(line)) return true;
    names.add(name);
    if (verdict()) return true;
  }
  if (complete) return verdict();
  // A header name is short, so binary content is settled by its first bytes.
  if (lines.length === 0 && !/^[!-9;-~]{0,76}(?::|$)/.test(partial)) return false;
  return undefined;
}

/**
 * Read just enough of `body` to tell whether it is a mail message, and return a body that
 * still yields every byte. The caller must consume or cancel the returned body.
 */
export async function detectMessageMime(
  body: ReadableStream<Uint8Array>
): Promise<{ isMessage: boolean; body: ReadableStream<Uint8Array> }> {
  const reader = body.getReader();
  const held: Uint8Array[] = [];
  let text = '';
  let isMessage: boolean | undefined;
  while (isMessage === undefined) {
    const { done, value } = await reader.read();
    if (value) {
      held.push(value);
      text += Buffer.from(value.subarray(0, MAX_PREFIX_BYTES - text.length)).toString('latin1');
    }
    isMessage = opensWithMessageHeaders(text, done || text.length >= MAX_PREFIX_BYTES);
  }

  return {
    isMessage,
    body: new ReadableStream<Uint8Array>({
      async pull(controller) {
        const next = held.shift();
        if (next) {
          controller.enqueue(next);
          return;
        }
        const { done, value } = await reader.read();
        if (done) controller.close();
        else controller.enqueue(value);
      },
      cancel: (reason) => reader.cancel(reason),
    }),
  };
}
