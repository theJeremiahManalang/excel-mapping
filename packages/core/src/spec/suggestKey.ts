export const KEY_PATTERN = /^[a-z0-9]+(?:_[a-z0-9]+)*$/;

/**
 * Normalizes arbitrary label text into a valid snake_case mapping key:
 * - lowercases text
 * - converts whitespace runs to underscores
 * - strips non-alphanumeric characters (except underscores)
 * - collapses consecutive underscores and trims leading/trailing underscores
 */
export function suggestKey(text: string): string {
  return text
    .trim()
    .toLowerCase()
    .replace(/\s+/g, "_")
    .replace(/[^a-z0-9_]/g, "")
    .replace(/_+/g, "_")
    .replace(/^_+|_+$/g, "");
}

/**
 * Returns true if the string is a valid non-empty snake_case mapping key.
 */
export function isValidKey(key: string): boolean {
  return KEY_PATTERN.test(key);
}
