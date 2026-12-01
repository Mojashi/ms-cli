import { Marked, type Tokens } from "marked";

/**
 * CLI で書いた本文（Markdown）を、Teams / Outlook がそのまま表示できる HTML にする。
 *
 * GitHub 風の Markdown をひととおり扱う: 見出し・段落・箇条書き / 番号付き（入れ子）・タスクリスト・
 * 太字 / 斜体 / 取り消し線・インラインコード / コードブロック・リンク / URL の自動リンク・引用・表・区切り線。
 * 加えて、チャットやメールの書き方に合わせて次のようにする。
 * - 段落の中の 1 つの改行もそのまま改行（<br>）にする
 * - 「・」「•」で始まる行も箇条書きにする
 * - 本文に書いた HTML タグは解釈せず文字として出す（`<tag>` は `<tag>` と表示される）
 * - 見出しは 3 段まで（#### 以下は <h3>。Teams が h4 以降を区別しないため）
 */
export function markdownToHtml(text: string): string {
  return markdown.parse(chatStyleToMarkdown(text.replace(/\r\n?/g, "\n")), { async: false });
}

/** CLI 引数に書かれた文字どおりの "\n" を改行に戻す */
export function unescapeNewlines(text: string): string {
  return text.replace(/\\n/g, "\n");
}

function escapeHtml(text: string): string {
  return text.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// Outlook は枠線の無い表を罫線なしで出すので、セルに線を引いておく（Teams は style を無視して自前の罫線を出す）
const CELL_STYLE = "border:1px solid #c8c8c8;padding:4px 8px";

const markdown = new Marked({
  gfm: true,
  breaks: true,
  // 項目の間に空行があっても項目を段落（<p>）にしない。Teams では行間が大きく空いてしまうため
  walkTokens(token) {
    if (token.type === "list") {
      token.loose = false;
      for (const item of (token as Tokens.List).items) item.loose = false;
    }
  },
  renderer: {
    html({ text }: Tokens.HTML | Tokens.Tag) {
      return escapeHtml(text);
    },
    heading({ tokens, depth }: Tokens.Heading) {
      const level = Math.min(depth, 3);
      return `<h${level}>${this.parser.parseInline(tokens)}</h${level}>\n`;
    },
    table(token: Tokens.Table) {
      const cell = (c: Tokens.TableCell, tag: "th" | "td") => {
        const align = c.align ? `;text-align:${c.align}` : "";
        return `<${tag} style="${CELL_STYLE}${align}">${this.parser.parseInline(c.tokens)}</${tag}>`;
      };
      const head = `<tr>${token.header.map((c) => cell(c, "th")).join("")}</tr>`;
      const body = token.rows.map((row) => `<tr>${row.map((c) => cell(c, "td")).join("")}</tr>`).join("");
      return `<table style="border-collapse:collapse"><thead>${head}</thead><tbody>${body}</tbody></table>\n`;
    },
  },
});

/**
 * チャットやメールで普通に書く形を、Markdown（CommonMark）が同じ意味に読む形へ直す。コードブロックの中は触らない。
 * - 「・」「•」で始まる行 → 「- 」の箇条書き
 * - リストの字下げは「スペース 2 つ（タブ 1 つ）で 1 段」と読む。CommonMark は親の記号の幅だけ下げないと
 *   入れ子にしない（「1. 」の下は 3 つ）ので、親の本文の位置まで下げ直す
 * - リストの直後の字下げしない行は、項目の続きではなく本文に戻ったものとして空行を挟む
 */
function chatStyleToMarkdown(text: string): string {
  const out: string[] = [];
  let inFence = false;
  // 開いているリスト項目の、本文が始まる桁（深さ順）。空なら今はリストの外
  let itemColumns: number[] = [];

  for (const raw of text.split("\n")) {
    if (/^\s*(```|~~~)/.test(raw)) inFence = !inFence;
    if (inFence || /^\s*(```|~~~)/.test(raw)) {
      out.push(raw);
      continue;
    }
    if (raw.trim() === "") {
      out.push(raw);
      continue;
    }
    const line = raw.replace(/^(\s*)[・•]\s*/, "$1- ");
    const indent = line.match(/^[ \t]*/)![0];
    const body = line.slice(indent.length);
    const marker = body.match(/^([-*+]|\d+[.)])\s+/);

    if (marker) {
      const depth = Math.min(indentDepth(indent), itemColumns.length);
      const column = depth === 0 ? 0 : itemColumns[depth - 1];
      itemColumns = [...itemColumns.slice(0, depth), column + marker[0].length];
      out.push(" ".repeat(column) + body);
    } else if (itemColumns.length > 0 && indent.length > 0) {
      out.push(" ".repeat(itemColumns[itemColumns.length - 1]) + body); // 項目の続きの行
    } else {
      if (itemColumns.length > 0 && out.length > 0 && out[out.length - 1].trim() !== "") out.push("");
      itemColumns = [];
      out.push(line);
    }
  }
  return out.join("\n");
}

function indentDepth(indent: string): number {
  const width = [...indent].reduce((w, ch) => w + (ch === "\t" ? 2 : 1), 0);
  return Math.floor(width / 2);
}

// --- 受け取った HTML を端末で読める文字にする ---

const BLOCK_TAG = /<(p|div|br|li|h[1-6]|table|tr|blockquote|pre|hr)\b/i;
const BREAK_AFTER = new Set(["p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "tr", "blockquote", "pre", "table", "ul", "ol"]);

function decodeEntities(text: string): string {
  return text
    .replace(/&nbsp;/g, " ")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'")
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&amp;/g, "&");
}

/**
 * Teams / Outlook の本文 HTML を、改行とリストの形を残した文字にする。
 * - 段落・見出し・表の行などの終わり、<br> → 改行
 * - 見出し → 「# 」、リスト項目 → 「- 」「1. 」を付け、入れ子はスペース 2 つずつ下げる
 * - 表のセル → 「 | 」区切り、区切り線 → 「---」
 * - 段落などのタグを含む HTML では、ソース中の改行は意味を持たないので捨てる（<pre> の中は残す）。
 *   タグを含まない本文（プレーンテキストのメッセージ）の改行はそのまま残す
 */
export function htmlToText(html: string): string {
  const source = html.replace(/\r\n?/g, "\n");
  const sourceNewlinesMatter = !BLOCK_TAG.test(source);
  const lists: { kind: "ul" | "ol"; next: number }[] = [];
  let out = "";
  let inPre = 0;
  let cellIndex = 0;

  for (const [token] of source.matchAll(/<[^>]*>|[^<]+/g)) {
    if (!token.startsWith("<")) {
      const text = decodeEntities(token);
      out += inPre > 0 || sourceNewlinesMatter ? text : text.replace(/\s*\n\s*/g, "");
      continue;
    }
    const m = token.match(/^<(\/?)([a-zA-Z0-9]+)/);
    if (!m) continue;
    const closing = m[1] === "/";
    const tag = m[2].toLowerCase();

    if (!closing && (tag === "ul" || tag === "ol")) lists.push({ kind: tag, next: 1 });
    else if (closing && (tag === "ul" || tag === "ol")) lists.pop();
    else if (!closing && tag === "li") {
      const list = lists[lists.length - 1];
      const bullet = list?.kind === "ol" ? `${list.next++}. ` : "- ";
      out += `\n${"  ".repeat(Math.max(lists.length - 1, 0))}${bullet}`;
    } else if (!closing && /^h[1-6]$/.test(tag)) out += `\n${"#".repeat(Number(tag[1]))} `;
    else if (!closing && tag === "br") out += "\n";
    else if (!closing && tag === "hr") out += "\n---\n";
    else if (!closing && tag === "tr") cellIndex = 0;
    else if (!closing && (tag === "td" || tag === "th")) out += cellIndex++ > 0 ? " | " : "";
    else if (!closing && tag === "blockquote") out += "\n> ";
    else if (tag === "pre") inPre += closing ? -1 : 1;
    if (closing && BREAK_AFTER.has(tag)) out += "\n";
    if (!closing && (tag === "p" || tag === "div" || tag === "pre") && !out.endsWith("\n") && !out.endsWith("> ")) {
      out += "\n";
    }
  }
  return out
    .split("\n")
    .map((l) => l.trimEnd())
    .join("\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}
