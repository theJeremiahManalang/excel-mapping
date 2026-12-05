export const SPEC_VERSION = 1 as const;

export const SUPPORTED_SPEC_VERSIONS = [1] as const;

export type SupportedSpecVersion = (typeof SUPPORTED_SPEC_VERSIONS)[number];

export function isSupportedSpecVersion(version: unknown): version is SupportedSpecVersion {
  return (
    typeof version === "number" &&
    Number.isInteger(version) &&
    (SUPPORTED_SPEC_VERSIONS as readonly number[]).includes(version)
  );
}
