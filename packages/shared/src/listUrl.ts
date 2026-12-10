import type { ParsedSharePointListUrl } from "./types";

export function parseSharePointListUrl(rawUrl: string): ParsedSharePointListUrl {
  const trimmed = rawUrl.trim();
  let url: URL;
  try {
    url = new URL(trimmed);
  } catch {
    throw new Error(`Invalid SharePoint List URL: "${rawUrl}"`);
  }

  if (url.protocol !== "https:" && url.protocol !== "http:") {
    throw new Error(`Unsupported protocol "${url.protocol}" in SharePoint List URL`);
  }

  const segments = url.pathname.split("/").filter(Boolean);
  const listsIndex = segments.findIndex((seg) => seg.toLowerCase() === "lists");
  if (listsIndex === -1 || listsIndex + 1 >= segments.length) {
    throw new Error(
      `SharePoint List URL must contain /Lists/<ListName>: "${rawUrl}"`
    );
  }

  const sitePath = segments.slice(0, listsIndex).join("/");
  const siteUrl = sitePath ? `${url.origin}/${sitePath}` : url.origin;
  const listSlug = decodeURIComponent(segments[listsIndex + 1]);

  return {
    rawUrl: trimmed,
    origin: url.origin,
    host: url.hostname.toLowerCase(),
    siteUrl,
    listSlug,
  };
}
