import { parseMailDate } from "./lib.js";

// Runs inside the Outlook page through chrome.scripting, so it is serialised on
// its own: nothing from this module's scope may be referenced in its body.
//
// The aim is a file that reads well as plain text and renders tidily, not a
// copy of the mail's layout. Outlook writes one <div> (or <p class=MsoNormal>)
// per line and an empty one between paragraphs, so lines are kept as hard line
// breaks and the empty blocks become the paragraph gaps.
//
// With preserveFormatting, the colour and emphasis a sender gave on purpose
// survive as well: what Markdown can say (bold, italic, strikethrough) is
// written as Markdown, and only colour, highlight and underline become one
// small <span> (or <u>) built here from an allowlist, never copied from the mail.
export function extractBodyMarkdown(options) {
  const preserve = options?.preserveFormatting === true;
  const WRAPPER_ID = "olm-pdf-document";
  const SKIP = new Set([
    "style", "script", "noscript", "template", "head", "title", "meta", "link",
    "button", "input", "select", "textarea", "svg", "img", "picture", "video",
    "audio", "canvas", "iframe", "object"
  ]);
  const BLOCK = new Set([
    "div", "section", "article", "header", "footer", "main", "aside", "nav",
    "address", "center", "form", "fieldset", "figure", "figcaption", "dl", "dt",
    "dd", "tbody", "thead", "tfoot", "tr", "td", "th", "caption", "li", "table"
  ]);
  const BODY_SELECTORS = [
    '[data-testid="message-body"]',
    '[aria-label="メッセージ本文"]',
    '[aria-label="Message body"]',
    '[role="document"]'
  ];
  const PANE_SELECTORS = [
    '[data-app-section="MailReadCompose"]',
    '[aria-label*="閲覧ウィンドウ"]',
    '[aria-label*="Reading pane"]'
  ];

  // The copy of the message placed for printing is never the message itself.
  const pick = (selectors, root) => {
    for (const selector of selectors) {
      for (const element of root.querySelectorAll(selector)) {
        if (!element.closest(`#${WRAPPER_ID}`) && element.textContent.trim()) return element;
      }
    }
    return null;
  };
  const pane = pick(PANE_SELECTORS, document);
  const body = pick(BODY_SELECTORS, pane || document);
  if (!body) return { ok: false, markdown: "" };

  const hidden = element => {
    try { return getComputedStyle(element).display === "none"; } catch { return false; }
  };
  // Full-width spaces are kept: Japanese mail indents with them on purpose.
  const collapse = value => value.replace(/[ \t\n\r\f ]+/g, " ");
  const escapeText = value => value
    .replace(/\\(?=[!-/:-@[-`{-~])/g, "\\\\")
    .replace(/([*`])/g, "\\$1");
  // Once HTML is written on purpose, text that only looks like a tag or an
  // entity must not become one when the file is rendered.
  const escapeMarkup = value => value
    .replace(/[\uE000-\uE002]/g, "")
    .replace(/<(?=[A-Za-z/!?])/g, "\\<")
    .replace(/&(?=#?[A-Za-z0-9]+;)/g, "\\&");
  // A line of a mail that happens to start like Markdown syntax must stay text,
  // or a "- 項目" line would turn the rest of the paragraph into a list.
  const escapeLineStart = value => value
    .replace(/^(#{1,6})(?=\s|$)/, "\\$1")
    .replace(/^>/, "\\>")
    .replace(/^([-+])(?=\s)/, "\\$1")
    .replace(/^(\d+)([.)])(?=\s)/, "$1\\$2");
  const isRule = value => /^(?:[-=_]\s*){3,}$/.test(value) || /^(?:\\\*\s*){3,}$/.test(value);
  const isEmpty = element => !element.textContent.replace(/[\s 　]+/g, "") &&
    !element.querySelector("hr, table");
  const linkTarget = anchor => {
    let href = anchor.href || "";
    try {
      const url = new URL(href);
      // Outlook rewrites links through Safe Links; the original is what a
      // reader of the archive wants to see and follow.
      if (/(^|\.)safelinks\.protection\.outlook\.com$/i.test(url.hostname) && url.searchParams.get("url")) {
        href = url.searchParams.get("url");
      }
    } catch { return ""; }
    if (!/^(https?:|mailto:)/i.test(href)) return "";
    return href.replace(/[ ()<>]/g, character => encodeURIComponent(character));
  };
  // CommonMark leaves "**" unrendered next to punctuation in CJK text, so only
  // text that starts and ends with a letter or digit is marked as bold.
  const canEmphasise = value => /^[\p{L}\p{N}]/u.test(value) && /[\p{L}\p{N}]$/u.test(value) && !value.includes("**");

  // ---- Formatting kept on purpose (preserveFormatting) ----
  // A styled stretch of text travels through the line as
  // OPEN key MID text CLOSE and is written out once the line is complete,
  // when its neighbours are known.
  const OPEN = "\uE000", MID = "\uE001", CLOSE = "\uE002";
  const computed = new Map();
  const css = element => {
    let style = computed.get(element);
    if (!style) {
      style = getComputedStyle(element);
      computed.set(element, style);
    }
    return style;
  };
  let colourContext = null;
  const toHex = value => {
    const source = String(value || "").trim();
    const rgb = source.match(/^rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:\s*[,/]\s*([\d.]+)(%?))?\s*\)$/i);
    if (rgb) {
      const alpha = rgb[4] === undefined ? 1 : Number(rgb[4]) / (rgb[5] ? 100 : 1);
      if (!(alpha > 0)) return "";
      return "#" + rgb.slice(1, 4).map(part => Math.round(Math.min(255, Number(part))).toString(16).padStart(2, "0")).join("");
    }
    const hex = source.match(/^#([0-9a-f]{3}|[0-9a-f]{6})$/i);
    if (hex) {
      const digits = hex[1].length === 3 ? [...hex[1]].map(digit => digit + digit).join("") : hex[1];
      return `#${digits.toLowerCase()}`;
    }
    // A colour name ("red") as Outlook keeps it in data-ogsc.
    if (!/^[a-z]+$/i.test(source)) return "";
    try {
      colourContext = colourContext || document.createElement("canvas").getContext("2d");
      colourContext.fillStyle = "#010203";
      colourContext.fillStyle = source;
      const named = colourContext.fillStyle;
      return /^#[0-9a-f]{6}$/i.test(named) && named !== "#010203" ? named.toLowerCase() : "";
    } catch {
      return "";
    }
  };
  const channels = hex => [1, 3, 5].map(at => parseInt(hex.slice(at, at + 2), 16));
  // Black, near-black and white are what text is anyway, in either theme.
  const isPlainText = hex => {
    const values = channels(hex);
    const high = Math.max(...values), low = Math.min(...values);
    return high - low <= 16 && (high <= 0x40 || low >= 0xf0);
  };
  const isPlainBackground = hex => Math.min(...channels(hex)) >= 0xf0;
  // The blues Outlook, Word and browsers paint links with: the archive's own
  // link styling says the same thing.
  const LINK_COLOURS = new Set(["#0000ff", "#0000ee", "#0563c1", "#0078d4", "#0066cc", "#1155cc", "#954f72", "#800080", "#551a8b", "#467886"]);
  const rootColour = toHex(css(body).color);
  let reference = body;
  const withReference = (element, task) => {
    const saved = reference;
    reference = element;
    try { return task(); } finally { reference = saved; }
  };
  // The colour a sender chose. Outlook's dark mode rewrites the colours it
  // shows and keeps the originals in data-ogsc / data-ogac, which win. A colour
  // set by a stylesheet shows as a change from the parent.
  const textColour = start => {
    const anchor = start.closest("a[href]");
    const inLink = Boolean(anchor && body.contains(anchor));
    for (let element = start; element && element !== body; element = element.parentElement) {
      const original = element.getAttribute("data-ogsc") || element.getAttribute("data-ogac");
      let value;
      let declared = true;
      if (original) {
        value = toHex(original);
      } else if (element.style?.color || (element.localName === "font" && element.hasAttribute("color"))) {
        value = toHex(css(element).color);
      } else if (element.parentElement && css(element).color !== css(element.parentElement).color) {
        value = toHex(css(element).color);
        declared = false;
      } else {
        continue;
      }
      if (!value || value === rootColour || isPlainText(value)) return "";
      if (inLink && ((element === anchor && !declared) || LINK_COLOURS.has(value))) return "";
      return value;
    }
    return "";
  };
  // Only an inline element marks text: a cell's or a block's background is
  // layout, and layout is not kept.
  const textBackground = start => {
    for (let element = start; element && element !== body; element = element.parentElement) {
      const display = css(element).display;
      if (display !== "inline" && display !== "contents") return "";
      const original = element.getAttribute("data-ogsb") || element.getAttribute("data-ogab");
      const value = original ? toHex(original) : toHex(css(element).backgroundColor);
      if (value) return isPlainBackground(value) ? "" : value;
    }
    return "";
  };
  const weight = element => {
    const value = css(element).fontWeight;
    return value === "bold" || value === "bolder" ? 700 : Number(value) || 400;
  };
  // Decorations are drawn from every ancestor but not inherited, so the
  // chain is read. A link's own underline is what makes it a link.
  const decorations = start => {
    const inLink = Boolean(start.closest("a[href]"));
    let underline = false, strike = false;
    for (let element = start; element && element !== body; element = element.parentElement) {
      const lines = css(element).textDecorationLine || css(element).textDecoration || "";
      if (!inLink && /underline/.test(lines)) underline = true;
      if (/line-through/.test(lines)) strike = true;
    }
    return { underline, strike };
  };
  // "" for text that looks like the rest of the mail.
  const styleKey = element => {
    if (!element) return "";
    const bold = weight(element) >= 600 && weight(reference) < 600;
    const italic = css(element).fontStyle !== "normal" && css(reference).fontStyle === "normal";
    const { underline, strike } = decorations(element);
    const colour = textColour(element);
    const background = textBackground(element);
    if (!bold && !italic && !underline && !strike && !colour && !background) return "";
    return `${+bold}${+italic}${+strike}${+underline}|${colour}|${background}`;
  };
  const readKey = key => {
    const [flags, colour, background] = key.split("|");
    return { bold: flags[0] === "1", italic: flags[1] === "1", strike: flags[2] === "1", underline: flags[3] === "1", colour, background };
  };
  const tokensOf = value => {
    const tokens = [];
    let at = 0;
    for (const match of value.matchAll(/\uE000([^\uE001]*)\uE001([^\uE002]*)\uE002/g)) {
      if (match.index > at) tokens.push({ key: "", text: value.slice(at, match.index) });
      tokens.push({ key: match[1], text: match[2] });
      at = match.index + match[0].length;
    }
    if (at < value.length) tokens.push({ key: "", text: value.slice(at) });
    return tokens;
  };
  // One run per stretch of one look: neighbouring runs of the same style and
  // the spaces between them become one, so a styled phrase gets one tag.
  const tidy = tokens => {
    const source = tokens.map(token => token.key && !token.text.trim() ? { key: "", text: token.text } : token);
    const merged = [];
    for (let index = 0; index < source.length; index++) {
      const token = source[index];
      const last = merged[merged.length - 1];
      if (last && last.key === token.key) {
        last.text += token.text;
      } else if (last && last.key && !token.key && !token.text.trim() && source[index + 1]?.key === last.key) {
        last.text += token.text + source[index + 1].text;
        index++;
      } else {
        merged.push({ ...token });
      }
    }
    let afterSpace = true;
    for (const token of merged) {
      token.text = token.text.replace(/ {2,}/g, " ");
      if (afterSpace) token.text = token.text.replace(/^ /, "");
      if (token.text) afterSpace = token.text.endsWith(" ");
    }
    for (let index = merged.length - 1; index >= 0; index--) {
      merged[index].text = merged[index].text.replace(/ +$/, "");
      if (merged[index].text) break;
    }
    return merged.filter(token => token.text);
  };
  // CommonMark's flanking rules decide whether "**" opens or closes; Japanese
  // text has no spaces, so a marker next to a 「」 or 。 can fail to render.
  const PUNCTUATION = /[\p{P}\p{S}]/u;
  const SPACE = /\s/u;
  const opens = (before, after) => Boolean(after) && !SPACE.test(after) &&
    (!PUNCTUATION.test(after) || !before || SPACE.test(before) || PUNCTUATION.test(before));
  const closes = (before, after) => Boolean(before) && !SPACE.test(before) &&
    (!PUNCTUATION.test(before) || !after || SPACE.test(after) || PUNCTUATION.test(after));
  const first = value => Array.from(value)[0] || "";
  const last = value => Array.from(value).pop() || "";
  const fits = (before, core, after, mark) => before !== mark[0] && after !== mark[0] &&
    !core.endsWith("\\") && opens(before, first(core)) && closes(last(core), after);
  const needsTag = style => Boolean(style.colour || style.background || style.underline || (style.strike && (style.bold || style.italic)));
  const styled = (style, core, before, after) => {
    const emphasis = style.bold && style.italic ? "***" : style.bold ? "**" : style.italic ? "*" : "";
    const strike = style.strike ? "~~" : "";
    // Inside a tag the markers sit between ">" and "<", where they always work.
    const marked = strike + emphasis + core + emphasis + strike;
    const properties = [];
    if (style.colour) properties.push(`color: ${style.colour}`);
    if (style.background) properties.push(`background-color: ${style.background}`);
    if (properties.length) {
      if (style.underline) properties.push("text-decoration: underline");
      return `<span style="${properties.join("; ")}">${marked}</span>`;
    }
    if (style.underline) return `<u>${marked}</u>`;
    if (emphasis && strike) return `<s>${emphasis}${core}${emphasis}</s>`;
    const mark = emphasis || strike;
    if (fits(before, core, after, mark)) return mark + core + mark;
    // 「重要」 is marked as 「**重要**」, which renders where **「重要」** does not.
    const [, lead, inner, tail] = core.match(/^([\p{P}\p{S}]*)(.*?)([\p{P}\p{S}]*)$/su);
    if (inner && fits(last(lead) || before, inner, first(tail) || after, mark)) return lead + mark + inner + mark + tail;
    const tags = [style.strike && "s", style.bold && "b", style.italic && "i"].filter(Boolean);
    return tags.map(tag => `<${tag}>`).join("") + core + tags.reverse().map(tag => `</${tag}>`).join("");
  };
  const firstOf = token => {
    if (!token.key) return first(token.text);
    if (/^\s/u.test(token.text)) return first(token.text);
    const style = readKey(token.key);
    if (needsTag(style)) return "<";
    return style.strike ? "~" : "*";
  };
  const renderTokens = tokens => {
    let out = "";
    tokens.forEach((token, index) => {
      if (!token.key) {
        out += token.text;
        return;
      }
      // Full-width spaces count as whitespace for CommonMark too: a "**" next
      // to "　" would not close, so every kind of space stays outside the marks.
      const [, lead, core, tail] = token.text.match(/^(\s*)(.*?)(\s*)$/su);
      const next = tokens[index + 1];
      out += lead + styled(readKey(token.key), core, lead ? last(lead) : last(out), tail ? first(tail) : next ? firstOf(next) : "") + tail;
    });
    return out;
  };

  const render = root => {
    const blocks = [];
    let lines = [];
    let line = "";
    const endLine = () => {
      let text, plain;
      if (preserve && line.includes(OPEN)) {
        const tokens = tidy(tokensOf(line));
        plain = tokens.map(token => token.text).join("");
        text = renderTokens(tokens);
      } else {
        text = plain = line.replace(/ {2,}/g, " ").replace(/^ +| +$/g, "");
      }
      line = "";
      if (!plain) return false;
      if (isRule(plain)) {
        endParagraph();
        blocks.push("---");
      } else {
        lines.push(escapeLineStart(text));
      }
      return true;
    };
    const endParagraph = () => {
      if (line) endLine();
      if (lines.length) blocks.push(lines.join("  \n"));
      lines = [];
    };
    const solid = text => {
      endParagraph();
      if (text) blocks.push(text);
    };
    // Runs the children and hands back what they added to the current line,
    // or null when they broke the line, which leaves nothing safe to wrap.
    const inline = node => {
      const before = { blocks: blocks.length, lines: lines.length, at: line.length };
      walk(node);
      if (blocks.length !== before.blocks || lines.length !== before.lines || line.length < before.at) return null;
      const segment = line.slice(before.at);
      line = line.slice(0, before.at);
      return segment;
    };

    const visit = node => {
      if (node.nodeType === Node.TEXT_NODE) {
        if (!preserve) {
          line += escapeText(collapse(node.data));
          return;
        }
        const text = escapeMarkup(escapeText(collapse(node.data)));
        const key = text.trim() ? styleKey(node.parentElement) : "";
        line += key ? `${OPEN}${key}${MID}${text}${CLOSE}` : text;
        return;
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return;
      const tag = node.localName;
      if (SKIP.has(tag) || node.id === WRAPPER_ID || hidden(node)) return;

      if (/divRplyFwdMsg$/i.test(node.id || "")) {
        // The header of the quoted message: a rule marks where it begins.
        solid("---");
        walk(node);
        endParagraph();
        return;
      }
      switch (tag) {
        case "br":
          if (!endLine()) endParagraph();
          return;
        case "hr":
          solid("---");
          return;
        case "h1": case "h2": case "h3": case "h4": case "h5": case "h6": {
          const text = withReference(node, () => render(node)).replace(/ {2}\n/g, " ").replace(/\n+/g, " ").trim();
          // The document's own title and sections sit above the body's headings.
          if (text) solid(`${"#".repeat(Math.min(6, Number(tag[1]) + 2))} ${text}`);
          return;
        }
        case "pre": {
          const text = node.textContent.replace(/\n+$/, "");
          if (text.trim()) solid(`\`\`\`\n${text}\n\`\`\``);
          return;
        }
        case "blockquote": {
          const text = render(node);
          if (text) solid(text.split("\n").map(row => row ? `> ${row}` : ">").join("\n"));
          return;
        }
        case "ul": case "ol": {
          const ordered = tag === "ol";
          const start = Number(node.getAttribute("start")) || 1;
          const items = [...node.children].filter(child => child.localName === "li" && !hidden(child));
          const text = items.map((item, index) => {
            const marker = ordered ? `${start + index}. ` : "- ";
            // An item stays one tight entry, nested list included.
            const content = (render(item) || "").replace(/\n{2,}/g, "\n");
            return marker + content.split("\n")
              .map((row, number) => number && row ? " ".repeat(marker.length) + row : row)
              .join("\n");
          }).join("\n");
          solid(text);
          return;
        }
        case "table":
          if (renderTable(node)) return;
          break;
        case "code": case "kbd": case "tt": case "samp": {
          const text = collapse(node.textContent).trim();
          if (text && !text.includes("`")) line += `\`${text}\``;
          else walk(node);
          return;
        }
        case "b": case "strong": {
          // With formatting kept, the computed style decides, as for a span.
          if (preserve) break;
          const segment = inline(node);
          if (segment === null) return;
          const [, lead, core, tail] = segment.match(/^( *)(.*?)( *)$/s);
          line += canEmphasise(core) ? `${lead}**${core}**${tail}` : segment;
          return;
        }
        case "a": {
          const href = linkTarget(node);
          const segment = inline(node);
          if (segment === null) return;
          const core = segment.trim();
          const shown = node.textContent.trim();
          if (!href || !core) {
            line += segment;
          } else if (/^mailto:/i.test(href) || shown === href || shown.replace(/\/$/, "") === href.replace(/\/$/, "")) {
            // A written-out address already says where it goes.
            line += /^mailto:/i.test(href) ? segment : `<${href}>`;
          } else {
            line += `[${core.replace(/([[\]])/g, "\\$1")}](${href})`;
          }
          return;
        }
        default:
          break;
      }

      // Outlook desktop writes every line as its own <p class=MsoNormal>, so
      // only other paragraphs are kept apart by a blank line.
      const paragraph = tag === "p" && !/\bMso/i.test(node.className || "");
      if (tag === "p" || BLOCK.has(tag)) {
        if (isEmpty(node)) {
          endParagraph();
          return;
        }
        if (paragraph) endParagraph(); else endLine();
        walk(node);
        if (paragraph) endParagraph(); else endLine();
        return;
      }
      walk(node);
    };
    const walk = node => {
      for (const child of node.childNodes) visit(child);
    };

    // Only a table that holds data becomes a Markdown table. Mail layouts and
    // signatures are built from tables too, and those read better as lines.
    const renderTable = table => {
      if (table.querySelector("table")) return false;
      // A header cell is bold by itself; only what differs from it is marked.
      const cell = element => withReference(element.localName === "th" ? element : reference, () => render(element)).replace(/ {2}\n/g, "<br>").replace(/\n+/g, "<br>").replace(/\|/g, "\\|").trim();
      let rows = [...table.rows]
        .filter(row => !hidden(row))
        .map(row => [...row.cells].map(cell));
      rows = rows.filter(row => row.some(Boolean));
      const width = Math.max(0, ...rows.map(row => row.length));
      const used = [...Array(width).keys()].filter(column => rows.some(row => row[column]));
      if (rows.length < 2 || used.length < 2) return false;
      if ([...table.querySelectorAll("td, th")].some(element => element.querySelector("ul, ol, blockquote, pre"))) return false;
      const lineOf = row => `| ${used.map(column => row[column] || " ").join(" | ")} |`;
      solid([
        lineOf(rows[0]),
        `| ${used.map(() => "---").join(" | ")} |`,
        ...rows.slice(1).map(lineOf)
      ].join("\n"));
      return true;
    };

    walk(root);
    endParagraph();
    return blocks.join("\n\n").replace(/\n{3,}/g, "\n\n").trim();
  };

  return { ok: true, markdown: render(body) };
}

const KIND_MARKS = [
  { match: /\.(?:xlsx|xlsm|xlsb|xls|csv)$/i, mark: "📊" },
  { match: /\.(?:docx|docm|doc|rtf)$/i, mark: "📝" },
  { match: /\.(?:pptx|pptm|ppt|pps)$/i, mark: "📽️" },
  { match: /\.pdf$/i, mark: "📕" },
  { match: /\.(?:png|jpe?g|gif|bmp|tiff?|webp|heic|svg)$/i, mark: "🖼️" },
  { match: /\.(?:zip|7z|rar|lzh|tar|gz)$/i, mark: "🗜️" },
  { match: /\.(?:txt|log|md|json|xml|html?)$/i, mark: "📄" },
  { match: /\.(?:dwg|dxf|step|stp|igs|iges|sldprt|sldasm|catpart)$/i, mark: "📐" },
  { match: /\.(?:msg|eml)$/i, mark: "✉️" }
];

// The same kinds the PDF marks with a coloured badge, as a character that
// survives in plain text. A mail attached to a mail has a subject for a name,
// so the scan's word for it decides when no extension does.
export function attachmentMark(item) {
  const name = String(item?.name || "");
  const kind = KIND_MARKS.find(entry => entry.match.test(name));
  if (kind) return kind.mark;
  return item?.mail ? "✉️" : "📎";
}

const WEEKDAYS = ["日", "月", "火", "水", "木", "金", "土"];

export function formatMailDate(value) {
  const instant = parseMailDate(value);
  if (!instant) return String(value || "").trim() || "不明";
  const pad = number => String(number).padStart(2, "0");
  return `${instant.getFullYear()}-${pad(instant.getMonth() + 1)}-${pad(instant.getDate())} (${WEEKDAYS[instant.getDay()]}) ${pad(instant.getHours())}:${pad(instant.getMinutes())}`;
}

const inlineText = value => String(value || "").replace(/\s+/g, " ").trim();
const escapeInline = value => inlineText(value).replace(/([\\*`[\]])/g, "\\$1");
const linkDestination = value => String(value || "").replace(/[ ()<>]/g, character => encodeURIComponent(character));

export function buildMarkdownDocument({ subject, sender, date, url, attachments, body }) {
  const title = inlineText(subject) || "件名なし";
  const files = (attachments || []).filter(item => inlineText(item?.name));
  const parts = [
    `# ${title.replace(/^#/, "\\#")}`,
    [
      `- **差出人**: ${escapeInline(sender) || "不明"}`,
      `- **受信日時**: ${formatMailDate(date)}`,
      url ? `- **元メール**: [Outlook で開く](${linkDestination(url)})` : null,
      files.length ? `- **添付**: ${files.length}件` : null
    ].filter(Boolean).join("\n")
  ];
  if (files.length) {
    parts.push(
      `## 📎 添付ファイル (${files.length}件)`,
      files.map((item, index) => {
        const name = escapeInline(item.name);
        const label = item.url ? `[${name}](${linkDestination(item.url)})` : name;
        return `${index + 1}. ${attachmentMark(item)} ${label}`;
      }).join("\n")
    );
  }
  parts.push("---", "## 本文", String(body || "").trim() || "*（本文を読み取れませんでした）*");
  return `${parts.join("\n\n")}\n`;
}

export function markdownFilename(pdfFilename) {
  return String(pdfFilename || "").replace(/\.pdf$/i, "") + ".md";
}

export function markdownDataUrl(text) {
  return `data:text/markdown;charset=utf-8,${encodeURIComponent(text)}`;
}
