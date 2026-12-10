import { parseSharePointListUrl, type ParsedSharePointListUrl } from "@easyform/shared";

export function assertAllowedSharePointUrl(
  rawUrl: string,
  allowedHosts: string[]
): ParsedSharePointListUrl {
  const parsed = parseSharePointListUrl(rawUrl);
  const normalizedAllowed = allowedHosts.map((h) => h.toLowerCase());
  if (normalizedAllowed.length > 0 && !normalizedAllowed.includes(parsed.host)) {
    throw new Error(
      `Host "${parsed.host}" is not in ALLOWED_SP_HOSTS (${normalizedAllowed.join(", ")})`
    );
  }
  return parsed;
}
