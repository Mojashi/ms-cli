import { execFileSync } from "child_process";

/** 送ろうとしているもの。認証ダイアログに出して、承認する前に中身を確かめられるようにする */
export type Outgoing = {
  /** 何をするか（例: "Teams メッセージ送信"） */
  action: string;
  /** 見出しのアイコンの出し分け */
  kind: "chat" | "mail";
  /** 宛先（チャット名・宛先アドレスなど） */
  to: string;
  subject?: string;
  body: string;
  attachments?: string[];
};

const KIND_ICON: Record<Outgoing["kind"], string> = { chat: "💬", mail: "✉️" };

// ダイアログに収まる量。超えた分は「…」で切る
const BODY_PREVIEW_LINES = 12;
const BODY_PREVIEW_CHARS = 400;

/** 行と字下げ（リストの入れ子）は残し、続く空行は 1 つにまとめて、収まる量で切る */
function preview(text: string): string {
  const lines = text
    .split("\n")
    .map((l) => l.trimEnd())
    .filter((l, i, all) => l !== "" || (i > 0 && all[i - 1] !== ""));
  while (lines.length > 0 && lines[lines.length - 1] === "") lines.pop();
  const shown: string[] = [];
  let chars = 0;
  for (const line of lines) {
    if (shown.length === BODY_PREVIEW_LINES || chars + line.length > BODY_PREVIEW_CHARS) {
      const room = BODY_PREVIEW_CHARS - chars;
      if (shown.length < BODY_PREVIEW_LINES && room > 20) shown.push(line.slice(0, room));
      return [...shown, "…"].join("\n");
    }
    shown.push(line);
    chars += line.length;
  }
  return shown.join("\n");
}

/** 認証ダイアログと端末に出す文面 */
export function describeOutgoing(o: Outgoing): string {
  const lines = [`${KIND_ICON[o.kind]} ${o.action}`, `👤 ${o.to}`];
  if (o.subject !== undefined) lines.push(`📝 ${o.subject}`);
  if (o.attachments?.length) lines.push(`📎 ${o.attachments.join(", ")}`);
  lines.push("────────────", preview(o.body) || "(本文なし)");
  return lines.join("\n");
}

/**
 * 中身を見せたうえで macOS の認証（パスワード・Touch ID・Apple Watch）を求める。端末にも同じ文面を出す。
 * 通らなければ（キャンセル・時間切れを含む）終了する。
 */
export function confirmOutgoing(o: Outgoing): void {
  const text = describeOutgoing(o);
  console.error(text);
  // ダイアログは「osascript is trying to 〜」と続けて出すので、見出しを次の行から始める
  requireAuth(`\n${text}`);
}

function requireAuth(reason: string): void {
  try {
    execFileSync("osascript", ["-l", "JavaScript", "-e", AUTH_JXA, reason], {
      stdio: ["ignore", "pipe", "pipe"],
      timeout: 5 * 60 * 1000,
    });
  } catch {
    console.error("Authentication failed or cancelled. Nothing was sent.");
    process.exit(1);
  }
}

/** argv[0] を理由の文面にして認証を求める。通らなければ例外で終わる */
const AUTH_JXA = String.raw`
ObjC.import("LocalAuthentication");
ObjC.import("Foundation");
function run(argv) {
  var ctx = $.LAContext.alloc.init;
  if (!ctx.canEvaluatePolicyError(2, Ref())) throw "Authentication not available";
  var done = false, ok = false;
  ctx.evaluatePolicyLocalizedReasonReply(2, argv[0], function (success) { ok = success; done = true; });
  while (!done) $.NSRunLoop.currentRunLoop.runUntilDate($.NSDate.dateWithTimeIntervalSinceNow(0.1));
  if (!ok) throw "Auth failed";
  return "OK";
}
`;
