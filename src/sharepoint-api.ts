import { writeFileSync, readFileSync, mkdirSync, statSync } from "fs";
import { join, basename } from "path";
import { loadConfig, saveConfig } from "./config.js";

const TEAMS_CLIENT_ID = "1fec8e78-bce4-4aaf-ab1b-5451cc387264";
const GRAPH_BASE = "https://graph.microsoft.com/v1.0";

// --- ANSI colors ---
const c = {
  reset: "\x1b[0m",
  bold: "\x1b[1m",
  dim: "\x1b[2m",
  red: "\x1b[31m",
  green: "\x1b[32m",
  yellow: "\x1b[33m",
  blue: "\x1b[34m",
  magenta: "\x1b[35m",
  cyan: "\x1b[36m",
  white: "\x1b[37m",
};

export async function ensureGraphToken(): Promise<string> {
  const config = loadConfig();

  if (config.graphToken) {
    try {
      const payload = JSON.parse(
        Buffer.from(config.graphToken.split(".")[1] + "==", "base64url").toString()
      );
      if (payload.exp && payload.exp > Date.now() / 1000 + 60) {
        return config.graphToken;
      }
    } catch {}
  }

  if (!config.refreshToken) {
    console.error("No refresh token. Run: ms-cli auth login");
    process.exit(1);
  }

  console.error("Refreshing Graph token...");
  const tenantId = config.tenantId ?? "common";
  const res = await fetch(
    `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`,
    {
      method: "POST",
      headers: {
        "Content-Type": "application/x-www-form-urlencoded",
        Origin: "https://teams.microsoft.com",
      },
      body: new URLSearchParams({
        client_id: config.clientId ?? TEAMS_CLIENT_ID,
        grant_type: "refresh_token",
        refresh_token: config.refreshToken,
        scope: "https://graph.microsoft.com/.default openid profile offline_access",
      }),
    }
  );

  if (!res.ok) {
    const text = await res.text();
    console.error(`Token refresh failed (${res.status}): ${text.slice(0, 200)}`);
    process.exit(1);
  }

  const data = (await res.json()) as {
    access_token: string;
    refresh_token?: string;
  };

  config.graphToken = data.access_token;
  if (data.refresh_token) {
    config.refreshToken = data.refresh_token;
    config.refreshTokenIssuedAt = Math.floor(Date.now() / 1000);
  }
  saveConfig(config);
  console.error("Graph token refreshed.");
  return data.access_token;
}

const MAX_RETRIES = 3;

async function graphFetch(url: string, init: RequestInit): Promise<Response> {
  const fullUrl = url.startsWith("http") ? url : `${GRAPH_BASE}${url}`;
  for (let attempt = 0; attempt <= MAX_RETRIES; attempt++) {
    const res = await fetch(fullUrl, init);
    if (res.status === 429 || res.status === 503) {
      if (attempt >= MAX_RETRIES) {
        const text = await res.text();
        throw new Error(`Graph API throttled after ${MAX_RETRIES} retries: ${text.slice(0, 300)}`);
      }
      const retryAfter = parseInt(res.headers.get("Retry-After") ?? "", 10);
      const waitSec = Number.isFinite(retryAfter) && retryAfter > 0 ? retryAfter : 2 ** attempt + 1;
      console.error(`${c.yellow}Rate limited. Retrying in ${waitSec}s... (${attempt + 1}/${MAX_RETRIES})${c.reset}`);
      await new Promise((r) => setTimeout(r, waitSec * 1000));
      continue;
    }
    return res;
  }
  throw new Error("Unreachable");
}

async function graphGet(path: string): Promise<unknown> {
  const token = await ensureGraphToken();
  const res = await graphFetch(path, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Graph API error ${res.status}: ${text.slice(0, 300)}`);
  }
  return res.json();
}

async function graphPost(path: string, body: unknown): Promise<unknown> {
  const token = await ensureGraphToken();
  const res = await graphFetch(path, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify(body),
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Graph API error ${res.status}: ${text.slice(0, 300)}`);
  }
  return res.json();
}

/** パスをセグメント単位で URL エンコード（スラッシュは保持） */
function encPath(p: string): string {
  return p
    .split("/")
    .map((s) => s.trim())
    .filter(Boolean)
    .map(encodeURIComponent)
    .join("/");
}

async function graphGetRaw(path: string): Promise<Response> {
  const token = await ensureGraphToken();
  const res = await graphFetch(path, {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Graph API error ${res.status}: ${text.slice(0, 300)}`);
  }
  return res;
}

// --- Types ---

interface ODataResponse<T> {
  value: T[];
  "@odata.nextLink"?: string;
}

interface Site {
  id: string;
  displayName: string;
  name: string;
  webUrl: string;
  description?: string;
  lastModifiedDateTime?: string;
}

interface Drive {
  id: string;
  name: string;
  driveType: string;
  webUrl: string;
  quota?: {
    total: number;
    used: number;
    remaining: number;
  };
}

interface DriveItem {
  id: string;
  name: string;
  webUrl: string;
  size?: number;
  lastModifiedDateTime?: string;
  lastModifiedBy?: { user?: { displayName?: string } };
  folder?: { childCount: number };
  file?: { mimeType: string };
  "@microsoft.graph.downloadUrl"?: string;
}

// --- Sites ---

export async function spSites(options: {
  query?: string;
  pageSize?: number;
}): Promise<void> {
  const pageSize = options.pageSize ?? 20;
  let data: ODataResponse<Site>;

  if (options.query) {
    data = (await graphGet(
      `/sites?search=${encodeURIComponent(options.query)}&$top=${pageSize}`
    )) as ODataResponse<Site>;
  } else {
    // List sites the user follows or has access to
    data = (await graphGet(
      `/sites?search=*&$top=${pageSize}`
    )) as ODataResponse<Site>;
  }

  if (data.value.length === 0) {
    console.log("No sites found.");
    return;
  }

  for (const site of data.value) {
    const desc = site.description ? ` ${c.dim}${site.description.slice(0, 60)}${c.reset}` : "";
    console.log(`${c.bold}${c.cyan}${site.displayName || site.name}${c.reset}${desc}`);
    console.log(`  ${c.dim}id: ${site.id}${c.reset}`);
    console.log(`  ${c.dim}url: ${site.webUrl}${c.reset}`);
    console.log();
  }

  console.log(`${c.bold}${data.value.length}${c.reset} sites`);
}

// --- Drives (Document Libraries) ---

export async function spDrives(siteId: string): Promise<void> {
  const data = (await graphGet(
    `/sites/${encodeURIComponent(siteId)}/drives`
  )) as ODataResponse<Drive>;

  if (data.value.length === 0) {
    console.log("No drives found.");
    return;
  }

  for (const drive of data.value) {
    const quota = drive.quota
      ? ` ${c.dim}(${formatSize(drive.quota.used)} / ${formatSize(drive.quota.total)})${c.reset}`
      : "";
    console.log(`${c.bold}${c.blue}${drive.name}${c.reset} ${c.dim}[${drive.driveType}]${c.reset}${quota}`);
    console.log(`  ${c.dim}id: ${drive.id}${c.reset}`);
    console.log(`  ${c.dim}url: ${drive.webUrl}${c.reset}`);
    console.log();
  }

  console.log(`${c.bold}${data.value.length}${c.reset} drives`);
}

// --- List Files ---

export async function spFiles(
  driveId: string,
  options: { path?: string; pageSize?: number; json?: boolean }
): Promise<void> {
  const pageSize = options.pageSize ?? 30;
  const itemPath = options.path ? `:/${encodeURIComponent(options.path)}:` : "/root";

  const data = (await graphGet(
    `/drives/${encodeURIComponent(driveId)}${itemPath}/children?$top=${pageSize}&$orderby=name`
  )) as ODataResponse<DriveItem>;

  if (options.json) {
    console.log(JSON.stringify(data.value, null, 2));
    return;
  }

  if (data.value.length === 0) {
    console.log("Empty folder.");
    return;
  }

  for (const item of data.value) {
    const isFolder = !!item.folder;
    const icon = isFolder ? `${c.blue}📁` : `${c.white}📄`;
    const sizeStr = item.size != null && !isFolder ? ` ${c.dim}${formatSize(item.size)}${c.reset}` : "";
    const childCount = isFolder && item.folder ? ` ${c.dim}(${item.folder.childCount} items)${c.reset}` : "";
    const modified = item.lastModifiedDateTime ? formatTime(item.lastModifiedDateTime) : "";
    const modifiedBy = item.lastModifiedBy?.user?.displayName ?? "";

    console.log(`${icon} ${c.bold}${item.name}${c.reset}${sizeStr}${childCount}`);
    console.log(`  ${c.dim}id: ${item.id}${c.reset}`);
    if (modified || modifiedBy) {
      console.log(`  ${c.dim}${modified}${modifiedBy ? ` by ${modifiedBy}` : ""}${c.reset}`);
    }
    console.log();
  }

  console.log(`${c.bold}${data.value.length}${c.reset} items`);
}

// --- Download ---

export async function spDownload(
  driveId: string,
  itemId: string,
  options: { outDir?: string }
): Promise<void> {
  // Get item metadata first
  const item = (await graphGet(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`
  )) as DriveItem;

  if (item.folder) {
    console.error("Cannot download a folder. Use sp files to browse its contents.");
    process.exit(1);
  }

  const downloadUrl = item["@microsoft.graph.downloadUrl"];
  if (!downloadUrl) {
    console.error("No download URL available for this item.");
    process.exit(1);
  }

  console.log(`Downloading ${c.bold}${item.name}${c.reset} (${formatSize(item.size ?? 0)})...`);

  const res = await fetch(downloadUrl);
  if (!res.ok) {
    console.error(`Download failed: ${res.status}`);
    process.exit(1);
  }

  const outDir = options.outDir ?? ".";
  mkdirSync(outDir, { recursive: true });
  const outPath = join(outDir, item.name);
  writeFileSync(outPath, Buffer.from(await res.arrayBuffer()));

  console.log(`${c.green}Saved:${c.reset} ${outPath}`);
}

// --- Search ---

export async function spSearch(
  query: string,
  options: { pageSize?: number }
): Promise<void> {
  const pageSize = options.pageSize ?? 15;

  // Use Graph search API
  const token = await ensureGraphToken();
  const res = await fetch(`${GRAPH_BASE}/search/query`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      requests: [
        {
          entityTypes: ["driveItem"],
          query: { queryString: query },
          from: 0,
          size: pageSize,
        },
      ],
    }),
  });

  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Search API error ${res.status}: ${text.slice(0, 300)}`);
  }

  const data = (await res.json()) as {
    value: Array<{
      hitsContainers: Array<{
        total: number;
        hits: Array<{
          summary?: string;
          resource: {
            id: string;
            name: string;
            webUrl: string;
            size?: number;
            lastModifiedDateTime?: string;
            lastModifiedBy?: { user?: { displayName?: string } };
            parentReference?: { driveId?: string; siteId?: string };
          };
        }>;
      }>;
    }>;
  };

  const container = data.value?.[0]?.hitsContainers?.[0];
  if (!container || !container.hits || container.hits.length === 0) {
    console.log("No results found.");
    return;
  }

  for (const hit of container.hits) {
    const r = hit.resource;
    const sizeStr = r.size != null ? ` ${c.dim}${formatSize(r.size)}${c.reset}` : "";
    const modified = r.lastModifiedDateTime ? formatTime(r.lastModifiedDateTime) : "";
    const modifiedBy = r.lastModifiedBy?.user?.displayName ?? "";
    const summary = hit.summary
      ? `  ${c.dim}${hit.summary.replace(/<\/?[^>]+>/g, "").slice(0, 80)}${c.reset}`
      : "";

    console.log(`${c.yellow}📄${c.reset} ${c.bold}${r.name}${c.reset}${sizeStr}`);
    console.log(`  ${c.dim}id: ${r.id}${c.reset}`);
    if (r.parentReference?.driveId) {
      console.log(`  ${c.dim}drive: ${r.parentReference.driveId}${c.reset}`);
    }
    console.log(`  ${c.dim}url: ${r.webUrl}${c.reset}`);
    if (modified || modifiedBy) {
      console.log(`  ${c.dim}${modified}${modifiedBy ? ` by ${modifiedBy}` : ""}${c.reset}`);
    }
    if (summary) console.log(summary);
    console.log();
  }

  console.log(`${c.bold}${container.hits.length}${c.reset} / ${container.total} results`);
}

// --- Recent files ---

export async function spRecent(options: { pageSize?: number }): Promise<void> {
  const pageSize = options.pageSize ?? 20;

  const data = (await graphGet(
    `/me/drive/recent?$top=${pageSize}`
  )) as ODataResponse<DriveItem>;

  if (data.value.length === 0) {
    console.log("No recent files.");
    return;
  }

  for (const item of data.value) {
    const isFolder = !!item.folder;
    const icon = isFolder ? `${c.blue}📁` : `${c.yellow}📄`;
    const sizeStr = item.size != null && !isFolder ? ` ${c.dim}${formatSize(item.size)}${c.reset}` : "";
    const modified = item.lastModifiedDateTime ? formatTime(item.lastModifiedDateTime) : "";
    const modifiedBy = item.lastModifiedBy?.user?.displayName ?? "";

    console.log(`${icon} ${c.bold}${item.name}${c.reset}${sizeStr}`);
    console.log(`  ${c.dim}${modified}${modifiedBy ? ` by ${modifiedBy}` : ""}${c.reset}`);
    console.log(`  ${c.dim}url: ${item.webUrl}${c.reset}`);
    console.log();
  }

  console.log(`${c.bold}${data.value.length}${c.reset} recent files`);
}

// --- Open in browser ---

export async function spOpen(
  driveId: string,
  itemId: string
): Promise<void> {
  const item = (await graphGet(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}?$select=name,webUrl`
  )) as DriveItem;

  console.log(`${c.bold}Opening:${c.reset} ${item.name}`);
  const { execSync } = await import("child_process");
  execSync(`open ${JSON.stringify(item.webUrl)}`);
}

// --- Upload ---

const SMALL_FILE_LIMIT = 4 * 1024 * 1024; // 4 MB

/**
 * 1 ファイルを drive に置く。`driveBase` は `/drives/{id}` か `/me/drive`。
 * 4MB 以下は 1 回の PUT、超えたら upload session で 10MB ずつ送る。進み具合は stderr へ。
 */
async function uploadToDrive(driveBase: string, remotePath: string, localPath: string): Promise<DriveItem> {
  const fileName = basename(localPath);
  const fileSize = statSync(localPath).size;
  const fileData = readFileSync(localPath);
  const token = await ensureGraphToken();

  if (fileSize <= SMALL_FILE_LIMIT) {
    console.error(`Uploading ${c.bold}${fileName}${c.reset} (${formatSize(fileSize)})...`);
    const res = await graphFetch(`${driveBase}/root:/${encPath(remotePath)}:/content`, {
      method: "PUT",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/octet-stream" },
      body: fileData,
    });
    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Upload failed (${res.status}): ${text.slice(0, 300)}`);
    }
    return (await res.json()) as DriveItem;
  }

  console.error(`Uploading ${c.bold}${fileName}${c.reset} (${formatSize(fileSize)}) via upload session...`);
  const sessionRes = await graphFetch(`${driveBase}/root:/${encPath(remotePath)}:/createUploadSession`, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({}),
  });
  if (!sessionRes.ok) {
    const text = await sessionRes.text();
    throw new Error(`Create upload session failed (${sessionRes.status}): ${text.slice(0, 300)}`);
  }
  const session = (await sessionRes.json()) as { uploadUrl: string };
  return uploadChunks(session.uploadUrl, localPath);
}

/** upload session の URL へ 10MB ずつ送り、最後の応答の DriveItem を返す */
async function uploadChunks(uploadUrl: string, localPath: string): Promise<DriveItem> {
  const fileSize = statSync(localPath).size;
  const fileData = readFileSync(localPath);
  const chunkSize = 10 * 1024 * 1024; // 10 MB chunks
  let offset = 0;
  let item: DriveItem | undefined;
  while (offset < fileSize) {
    const end = Math.min(offset + chunkSize, fileSize);
    const chunk = fileData.subarray(offset, end);
    const contentRange = `bytes ${offset}-${end - 1}/${fileSize}`;
    const chunkRes = await fetch(uploadUrl, {
      method: "PUT",
      headers: { "Content-Length": chunk.length.toString(), "Content-Range": contentRange },
      body: chunk,
    });
    if (!chunkRes.ok) {
      const text = await chunkRes.text();
      throw new Error(`Chunk upload failed at ${contentRange} (${chunkRes.status}): ${text.slice(0, 300)}`);
    }
    offset = end;
    console.error(`  ${c.dim}${Math.round((offset / fileSize) * 100)}%${c.reset}`);
    if (chunkRes.status === 200 || chunkRes.status === 201) {
      item = (await chunkRes.json()) as DriveItem;
    }
  }
  if (!item) throw new Error("Upload finished without a drive item in the response");
  return item;
}

export async function spUpload(
  driveId: string,
  localPath: string,
  options: { remotePath?: string; share?: boolean; shareScope?: string }
): Promise<void> {
  const remoteName = options.remotePath ?? basename(localPath);
  const item = await uploadToDrive(`/drives/${encodeURIComponent(driveId)}`, remoteName, localPath);
  console.log(`${c.green}Uploaded:${c.reset} ${item.name}`);
  console.log(`  ${c.dim}id: ${item.id}${c.reset}`);
  console.log(`  ${c.dim}url: ${item.webUrl}${c.reset}`);

  // --share: アップロード後に共有リンクを生成して表示
  if (options.share) {
    const link = await createShareLink(driveId, item.id, "view", options.shareScope ?? "organization");
    console.log(`${c.green}Share link:${c.reset} ${link}`);
  }
}

/** Teams のチャットに添付するファイル（自分の OneDrive に置いたもの）。ファイルカードに要る値だけ */
export type ChatFileUpload = {
  fileName: string;
  /** ファイルの実体の URL（デコード済み。Teams の objectUrl） */
  objectUrl: string;
  /** OneDrive のサイトの URL（末尾 /。Teams の baseUrl） */
  siteUrl: string;
  /** SharePoint のリスト項目の一意 ID（GUID。Teams のファイルカードの id） */
  uniqueId: string;
  /** 組織内の人が開ける閲覧リンク */
  shareUrl: string;
};

/** Teams がチャットのファイルを置くのと同じ、自分の OneDrive の「Microsoft Teams Chat Files」 */
const TEAMS_CHAT_FILES_FOLDER = "Microsoft Teams Chat Files";

/**
 * Teams のチャットに添付するファイルを自分の OneDrive に上げ、組織内の閲覧リンクを作る。
 * 同じ名前があれば上書きせず、Graph に別名を付けさせる。
 */
export async function uploadChatFile(localPath: string): Promise<ChatFileUpload> {
  const name = basename(localPath);
  const token = await ensureGraphToken();
  const uploaded = await uploadToDriveRenaming(`${TEAMS_CHAT_FILES_FOLDER}/${name}`, localPath, token);
  const res = await graphFetch(
    `/me/drive/items/${encodeURIComponent(uploaded.id)}?$select=id,name,webUrl,sharepointIds,parentReference`,
    { headers: { Authorization: `Bearer ${token}` } }
  );
  if (!res.ok) throw new Error(`Graph API error ${res.status}: ${(await res.text()).slice(0, 200)}`);
  const item = (await res.json()) as DriveItem & {
    sharepointIds?: { listItemUniqueId?: string; siteUrl?: string };
    parentReference?: { driveId?: string };
  };
  const uniqueId = item.sharepointIds?.listItemUniqueId;
  const siteUrl = item.sharepointIds?.siteUrl;
  const driveId = item.parentReference?.driveId;
  if (!uniqueId || !siteUrl || !driveId) {
    throw new Error("アップロードしたファイルの SharePoint 情報が取れませんでした");
  }
  const shareUrl = await createShareLink(driveId, item.id, "view", "organization");
  return {
    fileName: item.name,
    objectUrl: `${siteUrl}/Documents/${TEAMS_CHAT_FILES_FOLDER}/${item.name}`,
    siteUrl: `${siteUrl}/`,
    uniqueId: uniqueId.toUpperCase(),
    shareUrl,
  };
}

/** 既存のファイルを上書きしない（同名なら Graph が "name 1.ext" 等に改名する） */
async function uploadToDriveRenaming(remotePath: string, localPath: string, token: string): Promise<DriveItem> {
  const fileSize = statSync(localPath).size;
  if (fileSize > SMALL_FILE_LIMIT) {
    // upload session は作るときに conflictBehavior を指定する
    const sessionRes = await graphFetch(`/me/drive/root:/${encPath(remotePath)}:/createUploadSession`, {
      method: "POST",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
      body: JSON.stringify({ item: { "@microsoft.graph.conflictBehavior": "rename" } }),
    });
    if (!sessionRes.ok) {
      const text = await sessionRes.text();
      throw new Error(`Create upload session failed (${sessionRes.status}): ${text.slice(0, 300)}`);
    }
    const session = (await sessionRes.json()) as { uploadUrl: string };
    return uploadChunks(session.uploadUrl, localPath);
  }
  const res = await graphFetch(
    `/me/drive/root:/${encPath(remotePath)}:/content?@microsoft.graph.conflictBehavior=rename`,
    {
      method: "PUT",
      headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/octet-stream" },
      body: readFileSync(localPath),
    }
  );
  if (!res.ok) throw new Error(`Upload failed (${res.status}): ${(await res.text()).slice(0, 300)}`);
  return (await res.json()) as DriveItem;
}

// --- Folder create / Share link ---

/** ルートからの相対パスのフォルダが存在すれば DriveItem を返す（無ければ null） */
async function getItemByPath(driveId: string, relPath: string): Promise<DriveItem | null> {
  const token = await ensureGraphToken();
  const url = relPath
    ? `/drives/${encodeURIComponent(driveId)}/root:/${encPath(relPath)}`
    : `/drives/${encodeURIComponent(driveId)}/root`;
  const res = await graphFetch(url, { headers: { Authorization: `Bearer ${token}` } });
  if (res.status === 404) return null;
  if (!res.ok) throw new Error(`Graph API error ${res.status}: ${(await res.text()).slice(0, 200)}`);
  return (await res.json()) as DriveItem;
}

/** 親フォルダ(relParent)配下に1フォルダを作成（既存は409→GETで吸収） */
async function createChildFolder(driveId: string, relParent: string, name: string): Promise<DriveItem> {
  const token = await ensureGraphToken();
  const childrenUrl = relParent
    ? `/drives/${encodeURIComponent(driveId)}/root:/${encPath(relParent)}:/children`
    : `/drives/${encodeURIComponent(driveId)}/root/children`;
  const res = await graphFetch(childrenUrl, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({ name, folder: {}, "@microsoft.graph.conflictBehavior": "fail" }),
  });
  if (res.ok) return (await res.json()) as DriveItem;
  if (res.status === 409) {
    const full = relParent ? `${relParent}/${name}` : name;
    const item = await getItemByPath(driveId, full);
    if (item) return item;
  }
  throw new Error(`mkdir failed at "${name}" (${res.status}): ${(await res.text()).slice(0, 200)}`);
}

/** ネストしたフォルダを冪等に確保する（フルパスをGET→無ければ親を再帰確保して葉を作成） */
async function ensureFolder(driveId: string, relPath: string): Promise<DriveItem | null> {
  if (!relPath) return null; // root
  const existing = await getItemByPath(driveId, relPath);
  if (existing) return existing;
  const idx = relPath.lastIndexOf("/");
  const parent = idx >= 0 ? relPath.slice(0, idx) : "";
  const leaf = idx >= 0 ? relPath.slice(idx + 1) : relPath;
  await ensureFolder(driveId, parent); // 親を先に確保
  return createChildFolder(driveId, parent, leaf);
}

/** ネストしたフォルダをルート配下に冪等作成する */
export async function spMkdir(driveId: string, folderPath: string): Promise<void> {
  const rel = folderPath.split("/").map((s) => s.trim()).filter(Boolean).join("/");
  if (!rel) throw new Error("フォルダパスが空です");
  const item = await ensureFolder(driveId, rel);
  console.log(`${c.green}Folder:${c.reset} ${folderPath}`);
  if (item) {
    console.log(`  ${c.dim}id: ${item.id}${c.reset}`);
    console.log(`  ${c.dim}url: ${item.webUrl}${c.reset}`);
  }
}

async function createShareLink(
  driveId: string,
  itemId: string,
  type: string,
  scope: string
): Promise<string> {
  const res = (await graphPost(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/createLink`,
    { type, scope }
  )) as { link?: { webUrl?: string } };
  const url = res.link?.webUrl;
  if (!url) throw new Error("共有リンクの生成に失敗しました");
  return url;
}

/** 共有リンクを生成して表示（既定: 組織内・閲覧） */
export async function spShare(
  driveId: string,
  itemId: string,
  options: { type?: string; scope?: string }
): Promise<void> {
  const type = options.type ?? "view";
  const scope = options.scope ?? "organization";
  const url = await createShareLink(driveId, itemId, type, scope);
  console.log(`${c.green}Share link (${type}/${scope}):${c.reset}`);
  console.log(url);
}

// --- Delete ---

export async function spDelete(
  driveId: string,
  itemId: string
): Promise<void> {
  const item = (await graphGet(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}?$select=name,size`
  )) as DriveItem;

  console.log(`Deleting ${c.bold}${item.name}${c.reset}...`);

  const token = await ensureGraphToken();
  const res = await graphFetch(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}`,
    {
      method: "DELETE",
      headers: { Authorization: `Bearer ${token}` },
    }
  );

  if (!res.ok) {
    const text = await res.text();
    throw new Error(`Delete failed (${res.status}): ${text.slice(0, 300)}`);
  }

  console.log(`${c.green}Deleted:${c.reset} ${item.name}`);
}

// --- Convert (download as different format) ---

const SUPPORTED_FORMATS = ["pdf", "html", "jpg", "png", "glb"] as const;
type ConvertFormat = (typeof SUPPORTED_FORMATS)[number];

export async function spConvert(
  driveId: string,
  itemId: string,
  options: { format?: string; outDir?: string }
): Promise<void> {
  const format = (options.format ?? "pdf") as ConvertFormat;
  if (!SUPPORTED_FORMATS.includes(format)) {
    console.error(`Unsupported format: ${format}. Supported: ${SUPPORTED_FORMATS.join(", ")}`);
    process.exit(1);
  }

  // Get item metadata for the filename
  const item = (await graphGet(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}?$select=name,size`
  )) as DriveItem;

  const outName = item.name.replace(/\.[^.]+$/, `.${format}`);
  console.log(`Converting ${c.bold}${item.name}${c.reset} → ${c.bold}${outName}${c.reset}...`);

  const res = await graphGetRaw(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(itemId)}/content?format=${format}`
  );

  const outDir = options.outDir ?? ".";
  mkdirSync(outDir, { recursive: true });
  const outPath = join(outDir, outName);
  writeFileSync(outPath, Buffer.from(await res.arrayBuffer()));

  console.log(`${c.green}Saved:${c.reset} ${outPath}`);
}

// --- Upload + Convert (one-shot) ---

export async function spUploadConvert(
  driveId: string,
  localPath: string,
  options: { format?: string; outDir?: string }
): Promise<void> {
  const format = (options.format ?? "pdf") as ConvertFormat;
  if (!SUPPORTED_FORMATS.includes(format)) {
    console.error(`Unsupported format: ${format}. Supported: ${SUPPORTED_FORMATS.join(", ")}`);
    process.exit(1);
  }

  // 1. Upload (use a temp name to avoid locking conflicts with existing files)
  const fileName = basename(localPath);
  const ext = fileName.includes(".") ? fileName.slice(fileName.lastIndexOf(".")) : "";
  const base = fileName.includes(".") ? fileName.slice(0, fileName.lastIndexOf(".")) : fileName;
  const remoteName = `${base}_convert_${Date.now()}${ext}`;
  const fileSize = statSync(localPath).size;
  const fileData = readFileSync(localPath);
  const token = await ensureGraphToken();

  console.log(`Uploading ${c.bold}${fileName}${c.reset} (${formatSize(fileSize)})...`);

  let item: DriveItem;
  if (fileSize <= SMALL_FILE_LIMIT) {
    const res = await graphFetch(
      `/drives/${encodeURIComponent(driveId)}/root:/${encodeURIComponent(remoteName)}:/content`,
      {
        method: "PUT",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/octet-stream" },
        body: fileData,
      }
    );
    if (!res.ok) {
      const text = await res.text();
      throw new Error(`Upload failed (${res.status}): ${text.slice(0, 300)}`);
    }
    item = (await res.json()) as DriveItem;
  } else {
    const sessionRes = await graphFetch(
      `/drives/${encodeURIComponent(driveId)}/root:/${encPath(remoteName)}:/createUploadSession`,
      {
        method: "POST",
        headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
        body: JSON.stringify({}),
      }
    );
    if (!sessionRes.ok) {
      const text = await sessionRes.text();
      throw new Error(`Create upload session failed (${sessionRes.status}): ${text.slice(0, 300)}`);
    }
    const session = (await sessionRes.json()) as { uploadUrl: string };
    const chunkSize = 10 * 1024 * 1024;
    let offset = 0;
    let uploaded: DriveItem | undefined;
    while (offset < fileSize) {
      const end = Math.min(offset + chunkSize, fileSize);
      const chunk = fileData.subarray(offset, end);
      // Upload session URL is pre-authenticated, no Graph rate limit — use fetch directly
      const chunkRes = await fetch(session.uploadUrl, {
        method: "PUT",
        headers: { "Content-Length": chunk.length.toString(), "Content-Range": `bytes ${offset}-${end - 1}/${fileSize}` },
        body: chunk,
      });
      if (!chunkRes.ok) {
        const text = await chunkRes.text();
        throw new Error(`Chunk upload failed (${chunkRes.status}): ${text.slice(0, 300)}`);
      }
      offset = end;
      console.log(`  ${c.dim}${Math.round((offset / fileSize) * 100)}%${c.reset}`);
      if (chunkRes.status === 200 || chunkRes.status === 201) {
        uploaded = (await chunkRes.json()) as DriveItem;
      }
    }
    if (!uploaded) throw new Error("Upload completed but no item returned");
    item = uploaded;
  }

  console.log(`${c.green}Uploaded.${c.reset} Converting to ${format}...`);

  // 2. Convert + download
  const outName = fileName.replace(/\.[^.]+$/, `.${format}`);
  const res = await graphGetRaw(
    `/drives/${encodeURIComponent(driveId)}/items/${encodeURIComponent(item.id)}/content?format=${format}`
  );
  const outDir = options.outDir ?? ".";
  mkdirSync(outDir, { recursive: true });
  const outPath = join(outDir, outName);
  writeFileSync(outPath, Buffer.from(await res.arrayBuffer()));
  console.log(`${c.green}Saved:${c.reset} ${outPath}`);

  // 3. Cleanup remote
  await spDelete(driveId, item.id);
}

// --- Helpers ---

function formatSize(bytes: number): string {
  if (bytes >= 1024 * 1024 * 1024) return `${(bytes / 1024 / 1024 / 1024).toFixed(1)} GB`;
  if (bytes >= 1024 * 1024) return `${(bytes / 1024 / 1024).toFixed(1)} MB`;
  if (bytes >= 1024) return `${Math.ceil(bytes / 1024)} KB`;
  return `${bytes} B`;
}

function formatTime(iso: string): string {
  if (!iso) return "";
  try {
    const d = new Date(iso);
    const now = new Date();
    const isToday = d.toDateString() === now.toDateString();
    if (isToday) {
      return d.toLocaleTimeString("ja-JP", { hour: "2-digit", minute: "2-digit" });
    }
    return (
      d.toLocaleDateString("ja-JP", { month: "2-digit", day: "2-digit" }) +
      " " +
      d.toLocaleTimeString("ja-JP", { hour: "2-digit", minute: "2-digit" })
    );
  } catch {
    return iso;
  }
}
