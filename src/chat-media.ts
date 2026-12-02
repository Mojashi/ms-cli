import { mkdirSync, statSync, writeFileSync } from "fs";
import { dirname, join, sep } from "path";
import { loadConfig } from "./config.js";
import { tryRefresh } from "./auth.js";
import { fetchChatMessage, fetchChatMessages, printAccountHeader, type Message } from "./api.js";
import { registerIds, resolveId, shortId } from "./id-map.js";

const c = {
  reset: "\x1b[0m",
  bold: "\x1b[1m",
  dim: "\x1b[2m",
  green: "\x1b[32m",
  yellow: "\x1b[33m",
  magenta: "\x1b[35m",
  cyan: "\x1b[36m",
};

export const DEFAULT_AMS_VIEW = "imgo";
const AMS_GLOBAL_HOST = "api.asm.skype.com";
const MAX_REDIRECTS = 5;

const ALLOWED_AMS_HOST_SUFFIXES = [
  ".asm.skype.com",
  ".asyncgw.teams.microsoft.com",
  ".asyncgw.teams.microsoft.us",
  ".teams.microsoft.com",
  ".teams.microsoft.us",
];

const ALLOWED_AMS_EXACT_HOSTS = new Set([
  "api.asm.skype.com",
  "teams.microsoft.com",
  "teams.microsoft.us",
]);

const VIEW_PATTERN = /^[A-Za-z0-9_.-]+$/;
const OBJECT_ID_PATTERN = /^[A-Za-z0-9][A-Za-z0-9._-]{4,200}$/;

export interface ChatImageRef {
  objectId?: string;
  url: string;
  width?: number;
  height?: number;
  alt?: string;
  format?: string;
}

export interface ChatDownloadOptions {
  output?: string;
  outDir?: string;
  list?: boolean;
  view?: string;
  limit?: number;
  json?: boolean;
}

export interface DownloadedImage {
  objectId?: string;
  url: string;
  path: string;
  contentType: string;
  size: number;
}

export type ParsedDownloadRequest =
  | { kind: "url"; url: string; objectId?: string }
  | { kind: "object"; objectId: string; url: string }
  | { kind: "message"; conversationId: string; messageId: string; list: boolean }
  | { kind: "conversation-list"; conversationId: string };

export class AmsHttpError extends Error {
  readonly status: number;
  constructor(status: number, bodySnippet: string) {
    super(`AMS download error ${status}${bodySnippet ? `: ${bodySnippet}` : ""}`);
    this.name = "AmsHttpError";
    this.status = status;
  }
}

export function isAllowedAmsHost(hostname: string): boolean {
  const normalized = hostname.toLowerCase().replace(/\.$/, "");
  if (!normalized) return false;
  if (ALLOWED_AMS_EXACT_HOSTS.has(normalized)) return true;
  return ALLOWED_AMS_HOST_SUFFIXES.some((suffix) => normalized.endsWith(suffix));
}

export function isConversationId(value: string): boolean {
  return /^(19|48|8):/.test(value);
}

export function isAmsObjectId(value: string): boolean {
  return OBJECT_ID_PATTERN.test(value) && !value.includes("..");
}

function validateView(view: string): string {
  if (!VIEW_PATTERN.test(view) || view.includes("..")) {
    throw new Error(`Invalid AMS view: ${view}`);
  }
  return view;
}

export function extractObjectIdFromUrl(url: URL): string | undefined {
  const match = url.pathname.match(/\/v1\/objects\/([^/]+)/i);
  if (!match) return undefined;
  try {
    return decodeURIComponent(match[1]);
  } catch {
    return match[1];
  }
}

export function buildAmsObjectUrl(objectId: string, view = DEFAULT_AMS_VIEW): string {
  if (!isAmsObjectId(objectId)) {
    throw new Error(`Invalid AMS object ID: ${objectId}`);
  }
  const safeView = validateView(view);
  return `https://${AMS_GLOBAL_HOST}/v1/objects/${encodeURIComponent(objectId)}/views/${encodeURIComponent(safeView)}`;
}

/**
 * Validate and normalize a Teams AMS URL so we never send skypeToken to an untrusted host.
 * If the URL points to `/v1/objects/<id>` without `/views/...`, appends `/views/<view>`.
 * If `viewOverride` is explicitly given, replaces the existing `/views/<name>` segment.
 */
export function normalizeAmsUrl(
  input: string,
  viewOverride?: string
): { url: string; objectId?: string } {
  let parsed: URL;
  try {
    parsed = new URL(input);
  } catch {
    throw new Error(`Invalid URL: ${input}`);
  }
  if (parsed.protocol !== "https:") {
    throw new Error(`AMS URL must use https: ${input}`);
  }
  if (!isAllowedAmsHost(parsed.hostname)) {
    throw new Error(
      `Unsupported host "${parsed.hostname}". Only Microsoft Teams / AMS hosts are allowed.`
    );
  }

  const safeView = viewOverride ? validateView(viewOverride) : undefined;
  const rootMatch = parsed.pathname.match(/^(\/v1\/objects\/[^/]+)\/?$/i);
  if (rootMatch) {
    parsed.pathname = `${rootMatch[1]}/views/${encodeURIComponent(safeView ?? DEFAULT_AMS_VIEW)}`;
  } else if (safeView) {
    const viewMatch = parsed.pathname.match(/^(\/v1\/objects\/[^/]+\/views\/)([^/]+)(\/?)$/i);
    if (viewMatch) {
      parsed.pathname = `${viewMatch[1]}${encodeURIComponent(safeView)}${viewMatch[3]}`;
    }
  }

  return {
    url: parsed.toString(),
    objectId: extractObjectIdFromUrl(parsed),
  };
}

export function validateDownloadArgs(
  target: string,
  messageId: string | undefined,
  options: ChatDownloadOptions
): ParsedDownloadRequest {
  if (options.output && options.outDir) {
    throw new Error("Cannot use --output and --out-dir together.");
  }
  if (options.view) {
    validateView(options.view);
  }
  if (options.limit !== undefined && (!Number.isInteger(options.limit) || options.limit <= 0)) {
    throw new Error(`--limit must be a positive integer, got: ${options.limit}`);
  }

  if (/^https?:\/\//i.test(target)) {
    if (messageId) {
      throw new Error("Cannot pass a messageId when target is a URL.");
    }
    if (options.list) {
      throw new Error("--list is only supported for a conversation ID (with optional message ID).");
    }
    const normalized = normalizeAmsUrl(target, options.view);
    return { kind: "url", url: normalized.url, objectId: normalized.objectId };
  }

  if (messageId) {
    return {
      kind: "message",
      conversationId: target,
      messageId,
      list: Boolean(options.list),
    };
  }

  if (isConversationId(target)) {
    if (options.list) {
      return { kind: "conversation-list", conversationId: target };
    }
    throw new Error(
      "Message ID is required to download from a conversation. Use: ms-cli chat download <conversationId> <messageId>, or pass --list to list images in the conversation."
    );
  }

  if (options.list) {
    throw new Error("--list is only supported for a conversation ID (with optional message ID).");
  }

  if (!isAmsObjectId(target)) {
    throw new Error(
      `Invalid target "${target}". Pass an AMS image URL, an AMS object ID, or <conversationId> <messageId>.`
    );
  }

  return {
    kind: "object",
    objectId: target,
    url: buildAmsObjectUrl(target, options.view ?? DEFAULT_AMS_VIEW),
  };
}

function decodeHtmlAttr(value: string): string {
  return value
    .replace(/&amp;/g, "&")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">");
}

function parseImgAttributes(tag: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  for (const match of tag.matchAll(/([a-zA-Z_:][a-zA-Z0-9_.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+))/g)) {
    const key = match[1].toLowerCase();
    const raw = match[2] ?? match[3] ?? match[4] ?? "";
    attrs[key] = decodeHtmlAttr(raw);
  }
  return attrs;
}

/**
 * Extract AMS inline images from a Teams chat message (`content` HTML and `amsreferences`).
 * Excludes emoji <img> tags (e.g. schema.skype.com/Emoji or Teams static CDN emoticons).
 */
export function extractChatImages(
  message: Pick<Message, "content" | "amsreferences">,
  options: { view?: string } = {}
): ChatImageRef[] {
  const results: ChatImageRef[] = [];
  const seenObjects = new Set<string>();
  const seenUrls = new Set<string>();

  const content = message.content ?? "";
  for (const [tag] of content.matchAll(/<img\b[^>]*>/gi)) {
    const attrs = parseImgAttributes(tag);
    const itemType = (attrs.itemtype ?? "").toLowerCase();
    if (itemType.includes("/emoji")) continue;

    const src = attrs.src?.trim();
    const itemId = attrs.itemid?.trim();
    const isAmsType = itemType.includes("amsimage");

    let resolvedUrl: string | undefined;
    let objectId: string | undefined = itemId && isAmsObjectId(itemId) ? itemId : undefined;

    if (src) {
      try {
        const normalized = normalizeAmsUrl(src, options.view);
        if (normalized.objectId || isAmsType) {
          resolvedUrl = normalized.url;
          objectId = objectId ?? normalized.objectId;
        }
      } catch {
        // Ignore non-AMS images (e.g. emoticons on CDN or external images)
      }
    }

    if (!resolvedUrl && isAmsType && objectId) {
      resolvedUrl = buildAmsObjectUrl(objectId, options.view ?? DEFAULT_AMS_VIEW);
    }
    if (!resolvedUrl) continue;

    if (objectId && seenObjects.has(objectId)) continue;
    if (!objectId && seenUrls.has(resolvedUrl)) continue;
    if (objectId) seenObjects.add(objectId);
    seenUrls.add(resolvedUrl);

    const width = attrs.width ? Number.parseInt(attrs.width, 10) : undefined;
    const height = attrs.height ? Number.parseInt(attrs.height, 10) : undefined;
    results.push({
      objectId,
      url: resolvedUrl,
      ...(Number.isFinite(width) ? { width } : {}),
      ...(Number.isFinite(height) ? { height } : {}),
      ...(attrs.alt ? { alt: attrs.alt } : {}),
      ...(attrs.itemscope ? { format: attrs.itemscope.toLowerCase() } : {}),
    });
  }

  for (const ref of message.amsreferences ?? []) {
    const trimmed = ref.trim();
    if (!trimmed || seenObjects.has(trimmed) || !isAmsObjectId(trimmed)) continue;
    seenObjects.add(trimmed);
    results.push({
      objectId: trimmed,
      url: buildAmsObjectUrl(trimmed, options.view ?? DEFAULT_AMS_VIEW),
    });
  }

  return results;
}

const MIME_TO_EXT: Record<string, string> = {
  "image/jpeg": ".jpg",
  "image/jpg": ".jpg",
  "image/png": ".png",
  "image/gif": ".gif",
  "image/webp": ".webp",
  "image/bmp": ".bmp",
  "image/svg+xml": ".svg",
  "image/tiff": ".tiff",
  "image/avif": ".avif",
  "image/heic": ".heic",
  "image/heif": ".heif",
  "application/pdf": ".pdf",
};

function sniffExtension(bytes?: Uint8Array): string | undefined {
  if (!bytes || bytes.length < 4) return undefined;
  if (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return ".png";
  if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) return ".jpg";
  if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x38) return ".gif";
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
    bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50
  ) {
    return ".webp";
  }
  if (bytes[0] === 0x42 && bytes[1] === 0x4d) return ".bmp";
  if (bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46) return ".pdf";
  return undefined;
}

export function extensionFromContentType(
  contentType: string | null | undefined,
  bytes?: Uint8Array,
  formatHint?: string
): string {
  const mime = (contentType ?? "").split(";")[0].trim().toLowerCase();
  if (mime && MIME_TO_EXT[mime]) return MIME_TO_EXT[mime];

  const sniffed = sniffExtension(bytes);
  if (sniffed) return sniffed;

  const hint = (formatHint ?? "").trim().toLowerCase().replace(/^\./, "");
  if (/^[a-z0-9]{2,5}$/.test(hint)) {
    return hint === "jpeg" ? ".jpg" : `.${hint}`;
  }
  return ".bin";
}

export function sanitizeFilenamePart(raw: string): string {
  const cleaned = raw
    .replace(/[^A-Za-z0-9._-]/g, "_")
    .replace(/\.{2,}/g, "_")
    .replace(/_+/g, "_")
    .replace(/^[._]+/, "");
  return cleaned || "teams-image";
}

export function defaultImageFilename(
  objectId: string | undefined,
  ext: string,
  index: number
): string {
  const base = objectId ? sanitizeFilenamePart(objectId) : `teams-image-${index + 1}`;
  return `${base}${ext}`;
}

function defaultIsExistingDir(p: string): boolean {
  try {
    return statSync(p).isDirectory();
  } catch {
    return false;
  }
}

function defaultIsExistingFile(p: string): boolean {
  try {
    return statSync(p).isFile();
  } catch {
    return false;
  }
}

function deduplicatePath(candidate: string, usedPaths: Set<string>): string {
  if (!usedPaths.has(candidate)) {
    usedPaths.add(candidate);
    return candidate;
  }
  const dot = candidate.lastIndexOf(".");
  const sepIdx = Math.max(candidate.lastIndexOf("/"), candidate.lastIndexOf("\\"));
  const hasExt = dot > sepIdx;
  const stem = hasExt ? candidate.slice(0, dot) : candidate;
  const ext = hasExt ? candidate.slice(dot) : "";
  let n = 2;
  while (usedPaths.has(`${stem}-${n}${ext}`)) n++;
  const unique = `${stem}-${n}${ext}`;
  usedPaths.add(unique);
  return unique;
}

export function resolveOutputPath(params: {
  output?: string;
  outDir?: string;
  multiple: boolean;
  defaultName: string;
  usedPaths: Set<string>;
  isExistingDir?: (p: string) => boolean;
  isExistingFile?: (p: string) => boolean;
}): string {
  const isDir = params.isExistingDir ?? defaultIsExistingDir;
  const isFile = params.isExistingFile ?? defaultIsExistingFile;

  if (params.outDir) {
    if (isFile(params.outDir)) {
      throw new Error(`Output directory path is an existing file: ${params.outDir}`);
    }
    return deduplicatePath(join(params.outDir, params.defaultName), params.usedPaths);
  }

  if (params.output) {
    const endsWithSep = params.output.endsWith("/") || params.output.endsWith(sep);
    if (params.multiple) {
      if (isFile(params.output)) {
        throw new Error(
          `Output path is an existing file, but multiple images are being downloaded: ${params.output}`
        );
      }
      return deduplicatePath(join(params.output, params.defaultName), params.usedPaths);
    }
    if (endsWithSep || isDir(params.output)) {
      return deduplicatePath(join(params.output, params.defaultName), params.usedPaths);
    }
    return deduplicatePath(params.output, params.usedPaths);
  }

  return deduplicatePath(join(".", params.defaultName), params.usedPaths);
}

/**
 * Fetch an AMS binary object with `Authorization: skype_token <token>`.
 * Follows redirects manually so the skypeToken is never forwarded to a non-AMS host.
 */
export async function fetchAmsBinary(
  url: string,
  skypeToken: string,
  fetchImpl: typeof fetch = fetch
): Promise<{ data: Buffer; contentType: string; finalUrl: string }> {
  let currentUrl = url;
  for (let hop = 0; hop <= MAX_REDIRECTS; hop++) {
    const parsed = new URL(currentUrl);
    if (parsed.protocol !== "https:") {
      throw new Error(`Refusing non-HTTPS URL: ${currentUrl}`);
    }
    const reqHeaders: Record<string, string> = {};
    if (isAllowedAmsHost(parsed.hostname)) {
      reqHeaders.Authorization = `skype_token ${skypeToken}`;
    } else if (hop === 0) {
      throw new Error(`Refusing to request non-AMS host: ${parsed.hostname}`);
    }

    const res = await fetchImpl(currentUrl, {
      headers: reqHeaders,
      redirect: "manual",
    });

    if (res.status >= 300 && res.status < 400) {
      const location = res.headers.get("location");
      if (!location) {
        throw new AmsHttpError(res.status, "Redirect without Location header");
      }
      if (hop === MAX_REDIRECTS) {
        throw new Error(`Too many redirects while downloading ${url}`);
      }
      currentUrl = new URL(location, currentUrl).toString();
      continue;
    }

    if (!res.ok) {
      const snippet = (await res.text()).slice(0, 300);
      throw new AmsHttpError(res.status, snippet);
    }

    const data = Buffer.from(await res.arrayBuffer());
    const contentType = res.headers.get("content-type") ?? "application/octet-stream";
    return { data, contentType, finalUrl: currentUrl };
  }

  throw new Error(`Too many redirects while downloading ${url}`);
}

async function fetchAmsWithRetry(url: string): Promise<{ data: Buffer; contentType: string; finalUrl: string }> {
  const cfg = loadConfig();
  if (!cfg.skypeToken) {
    throw new Error("Not logged in. Run: ms-cli auth login");
  }
  try {
    return await fetchAmsBinary(url, cfg.skypeToken);
  } catch (err) {
    if (err instanceof AmsHttpError && err.status === 401) {
      // Only refresh on 401 (expired/revoked token). 403 means another tenant / no access.
      if (await tryRefresh(true)) {
        const refreshed = loadConfig();
        if (refreshed.skypeToken) {
          return await fetchAmsBinary(url, refreshed.skypeToken);
        }
      }
    }
    throw err;
  }
}

function formatSize(bytes: number): string {
  if (bytes >= 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  if (bytes >= 1024) return `${Math.ceil(bytes / 1024)} KB`;
  return `${bytes} B`;
}

async function downloadImages(
  images: ChatImageRef[],
  options: ChatDownloadOptions
): Promise<DownloadedImage[]> {
  const usedPaths = new Set<string>();
  const multiple = images.length > 1;
  const saved: DownloadedImage[] = [];

  for (let i = 0; i < images.length; i++) {
    const img = images[i];
    const { data, contentType, finalUrl } = await fetchAmsWithRetry(img.url);
    const ext = extensionFromContentType(contentType, data, img.format);
    const defaultName = defaultImageFilename(img.objectId, ext, i);
    const outPath = resolveOutputPath({
      output: options.output,
      outDir: options.outDir,
      multiple,
      defaultName,
      usedPaths,
    });

    mkdirSync(dirname(outPath), { recursive: true });
    writeFileSync(outPath, data);

    const record: DownloadedImage = {
      ...(img.objectId ? { objectId: img.objectId } : {}),
      url: finalUrl,
      path: outPath,
      contentType,
      size: data.length,
    };
    saved.push(record);

    if (!options.json) {
      const mime = contentType.split(";")[0].trim();
      console.log(
        `${c.green}Saved:${c.reset} ${outPath} ${c.dim}(${formatSize(data.length)}, ${mime})${c.reset}`
      );
    }
  }

  if (options.json) {
    console.log(JSON.stringify(saved, null, 2));
  }
  return saved;
}

function formatImageMeta(img: ChatImageRef): string {
  const parts: string[] = [];
  if (img.width && img.height) parts.push(`${img.width}x${img.height}`);
  if (img.format) parts.push(img.format);
  if (img.alt) parts.push(img.alt);
  return parts.length > 0 ? ` ${c.dim}(${parts.join(", ")})${c.reset}` : "";
}

export async function chatDownload(
  target: string,
  messageId: string | undefined,
  options: ChatDownloadOptions = {}
): Promise<void> {
  const req = validateDownloadArgs(target, messageId, options);

  if (req.kind === "url" || req.kind === "object") {
    await downloadImages([{ objectId: req.objectId, url: req.url }], options);
    return;
  }

  if (req.kind === "conversation-list") {
    const messages = await fetchChatMessages(req.conversationId, options.limit ?? 200);
    const ordered = [...messages].reverse();
    const entries: Array<{
      messageId: string;
      shortMessageId: string;
      sender: string;
      time: string;
      images: ChatImageRef[];
    }> = [];

    const idsToRegister: string[] = [];
    for (const msg of ordered) {
      const images = extractChatImages(msg, { view: options.view });
      if (images.length === 0) continue;
      idsToRegister.push(msg.id);
      entries.push({
        messageId: msg.id,
        shortMessageId: shortId(msg.id),
        sender: msg.imdisplayname ?? "unknown",
        time: msg.originalarrivaltime ?? "",
        images,
      });
    }
    if (idsToRegister.length > 0) registerIds(idsToRegister);

    if (options.json) {
      console.log(JSON.stringify(entries, null, 2));
      return;
    }

    printAccountHeader();
    if (entries.length === 0) {
      console.log("No images found in conversation.");
      return;
    }

    let totalImages = 0;
    for (const entry of entries) {
      console.log(
        `${c.yellow}${entry.shortMessageId}${c.reset} ${c.dim}[${entry.time}]${c.reset} ${c.green}${entry.sender}${c.reset}`
      );
      for (const img of entry.images) {
        totalImages++;
        console.log(`  ${c.magenta}${img.objectId ?? "(no id)"}${c.reset}${formatImageMeta(img)}`);
        console.log(`  ${c.dim}${img.url}${c.reset}`);
      }
      console.log();
    }
    console.log(`${c.bold}${totalImages}${c.reset} image(s) across ${entries.length} message(s)`);
    return;
  }

  // req.kind === "message"
  const resolvedMsgId = resolveId(req.messageId);
  const msg = await fetchChatMessage(req.conversationId, resolvedMsgId, options.limit ?? 200);
  if (!msg) {
    throw new Error(`Message not found: ${resolvedMsgId}`);
  }

  const images = extractChatImages(msg, { view: options.view });
  if (req.list) {
    if (options.json) {
      console.log(JSON.stringify(images, null, 2));
      return;
    }
    printAccountHeader();
    if (images.length === 0) {
      console.log("No images found in message.");
      return;
    }
    for (const img of images) {
      console.log(`  ${c.magenta}${img.objectId ?? "(no id)"}${c.reset}${formatImageMeta(img)}`);
      console.log(`  ${c.dim}${img.url}${c.reset}`);
    }
    console.log(`\n${c.bold}${images.length}${c.reset} image(s)`);
    return;
  }

  if (images.length === 0) {
    if (options.json) {
      console.log("[]");
    } else {
      console.log("No images found in message.");
    }
    return;
  }

  await downloadImages(images, options);
}
