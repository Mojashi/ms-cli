import { loadConfig, saveConfig } from "./config.js";
import { printAccountHeader } from "./api.js";

/**
 * Teams message search (chats, group chats, channels, meeting chats) through the
 * Substrate search API — the same backend the Teams search box uses. Graph's
 * /search/query can't be used: the Teams client's Graph token lacks Chat.Read.
 */

const TEAMS_CLIENT_ID = "1fec8e78-bce4-4aaf-ab1b-5451cc387264";
const SUBSTRATE_SEARCH = "https://substrate.office.com/search/api/v2/query";

const c = {
  reset: "\x1b[0m",
  bold: "\x1b[1m",
  dim: "\x1b[2m",
  green: "\x1b[32m",
  yellow: "\x1b[33m",
  cyan: "\x1b[36m",
};

function tokenExp(jwt: string): number {
  try {
    return JSON.parse(Buffer.from(jwt.split(".")[1] + "==", "base64url").toString()).exp ?? 0;
  } catch {
    return 0;
  }
}

async function ensureSubstrateToken(): Promise<string> {
  const config = loadConfig();
  if (config.substrateToken && tokenExp(config.substrateToken) > Date.now() / 1000 + 60) {
    return config.substrateToken;
  }
  if (!config.refreshToken) throw new Error("No refresh token. Run: ms-cli auth login");

  const res = await fetch(`https://login.microsoftonline.com/${config.tenantId ?? "common"}/oauth2/v2.0/token`, {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded", Origin: "https://teams.microsoft.com" },
    body: new URLSearchParams({
      client_id: config.clientId ?? TEAMS_CLIENT_ID,
      grant_type: "refresh_token",
      refresh_token: config.refreshToken,
      scope: "https://substrate.office.com/.default openid profile offline_access",
    }),
  });
  if (!res.ok) {
    throw new Error(`Substrate token refresh failed (${res.status}): ${(await res.text()).slice(0, 200)}`);
  }
  const data = (await res.json()) as { access_token: string; refresh_token?: string };
  config.substrateToken = data.access_token;
  if (data.refresh_token) {
    config.refreshToken = data.refresh_token;
    config.refreshTokenIssuedAt = Math.floor(Date.now() / 1000);
  }
  saveConfig(config);
  return data.access_token;
}

interface TeamsHit {
  HitHighlightedSummary?: string;
  Source: {
    ClientConversationId?: string;
    InternetMessageId?: string;
    DateTimeSent?: string;
    DisplayTo?: string;
    Preview?: string;
    Subject?: string;
    From?: { EmailAddress?: { Name?: string; Address?: string } };
  };
}

interface SearchResponse {
  EntitySets?: Array<{ ResultSets?: Array<{ Total?: number; Results?: TeamsHit[] }> }>;
}

export async function chatSearch(
  query: string,
  options: { pageSize?: number; since?: string; json?: boolean }
): Promise<void> {
  const size = options.pageSize ?? 10;
  if (options.since && !/^\d{4}-\d{2}-\d{2}$/.test(options.since)) {
    throw new Error(`--since: expected YYYY-MM-DD, got ${options.since}`);
  }
  const queryString = options.since ? `${query} sent>=${options.since}` : query;

  const token = await ensureSubstrateToken();
  const res = await fetch(SUBSTRATE_SEARCH, {
    method: "POST",
    headers: { Authorization: `Bearer ${token}`, "Content-Type": "application/json" },
    body: JSON.stringify({
      entityRequests: [
        { entityType: "Message", contentSources: ["Teams"], query: { queryString }, size, from: 0 },
      ],
      cvid: crypto.randomUUID(),
      logicalId: crypto.randomUUID(),
      scenario: { Name: "powerbar" },
    }),
  });
  if (!res.ok) throw new Error(`Teams search error ${res.status}: ${(await res.text()).slice(0, 300)}`);
  const data = (await res.json()) as SearchResponse;
  const set = data.EntitySets?.[0]?.ResultSets?.[0];
  const hits = set?.Results ?? [];

  if (options.json) {
    console.log(JSON.stringify(hits.map((h) => h.Source), null, 2));
    return;
  }

  printAccountHeader();
  if (hits.length === 0) {
    console.log("No results found.");
    return;
  }
  for (const h of hits) {
    const s = h.Source;
    const from = s.From?.EmailAddress?.Name ?? s.From?.EmailAddress?.Address ?? "?";
    const time = s.DateTimeSent ? formatTime(s.DateTimeSent) : "";
    const where = s.Subject?.trim() || s.DisplayTo || "";
    const text = (s.Preview ?? h.HitHighlightedSummary ?? "").replace(/<\/?[^>]+>/g, "").replace(/\s+/g, " ").trim();
    console.log(`${c.green}${from}${c.reset} ${c.dim}(${time})${c.reset} ${c.bold}${truncate(where, 60)}${c.reset}`);
    console.log(`  ${truncate(text, 160)}`);
    // Channel posts come as "<conv>;messageid=<thread root>"; split so both feed `chat read` / `chat thread`.
    const [conv, root] = (s.ClientConversationId ?? "?").split(";messageid=");
    const thread = root ? `  thread: ${root}` : "";
    console.log(`  ${c.dim}conv: ${conv}${thread}  msg: ${s.InternetMessageId ?? "?"}${c.reset}`);
    console.log();
  }
  console.log(`${c.bold}${hits.length}${c.reset} / ${set?.Total ?? "?"} results`);
}

function truncate(s: string, n: number): string {
  return s.length > n ? `${s.slice(0, n - 1)}…` : s;
}

function formatTime(iso: string): string {
  const d = new Date(iso);
  const pad = (n: number) => String(n).padStart(2, "0");
  return `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
