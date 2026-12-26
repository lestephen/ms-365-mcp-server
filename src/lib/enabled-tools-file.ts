import { readFileSync } from 'node:fs';
import { getToolsForPreset } from '../tool-categories.js';

function toolFilterLines(content: string): string[] {
  return content
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter((line) => line.length > 0 && !line.startsWith('#'));
}

/**
 * Parse an enabled-tools filter file into the same string `--enabled-tools`
 * would take: whole-line `#` comments and blank lines dropped, then joined
 * with `|`. Rejects files with no active patterns rather than disabling filtering.
 */
export function parseEnabledToolsFileContent(content: string): string {
  const patterns = toolFilterLines(content).join('|');
  if (!patterns) {
    throw new Error('enabled tools file must contain at least one active pattern');
  }
  return patterns;
}

/**
 * Read a filter file and return a regex pattern string for `enabledTools`.
 * Throws if the file is missing, unreadable, or contains no active patterns.
 */
export function readEnabledToolsFromFile(filePath: string): string {
  return parseEnabledToolsFileContent(readToolFilterFromFile(filePath, 'enabled'));
}

export function readExcludeToolsFromFile(
  filePath: string,
  enabledTools?: string
): string | undefined {
  return applyToolExclusions(enabledTools, readToolFilterFromFile(filePath, 'exclude'));
}

/** Validate each exclusion independently, then produce the single effective inclusion filter. */
export function applyToolExclusions(
  enabledTools: string | undefined,
  content: string
): string | undefined {
  const patterns = toolFilterLines(content);
  if (!patterns.length) return enabledTools;

  const names = getToolsForPreset('all');
  const excluded = new Set<string>();
  for (const pattern of patterns) {
    let regex: RegExp;
    try {
      regex = new RegExp(pattern, 'i');
    } catch {
      throw new Error(`invalid --exclude-tools-file regex pattern: ${JSON.stringify(pattern)}`);
    }
    const matches = names.filter((name) => regex.test(name));
    if (!matches.length) {
      throw new Error(`--exclude-tools-file pattern ${JSON.stringify(pattern)} matches no tools`);
    }
    for (const name of matches) excluded.add(name);
  }

  const included = new RegExp(enabledTools || '.*', 'i');
  const allowed = names.filter((name) => included.test(name) && !excluded.has(name));
  // Exact names keep independently evaluated regexes from interfering with backreferences.
  return allowed.length
    ? `^(?:${allowed.map((name) => name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')).join('|')})$`
    : '(?!)';
}

function readToolFilterFromFile(filePath: string, kind: 'enabled' | 'exclude'): string {
  try {
    return readFileSync(filePath, 'utf8');
  } catch (error) {
    throw new Error(
      `could not read ${kind} tools file ${JSON.stringify(filePath)}: ${(error as Error).message}`
    );
  }
}
