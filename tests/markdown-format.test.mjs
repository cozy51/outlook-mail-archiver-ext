// Runs extractBodyMarkdown in a real Chromium page, so getComputedStyle,
// stylesheets and inheritance behave as they do in Outlook on the web.
// Every mail here is made up for the test; no real mail belongs in this repo.
import assert from "node:assert/strict";
import { createRequire } from "node:module";
import { extractBodyMarkdown } from "../markdown.js";

const require = createRequire(import.meta.url);
let chromium;
try {
  ({ chromium } = require("playwright"));
} catch {
  console.error("Playwright が見つかりません。`npm install` のあと `npx playwright install chromium` を実行してください。");
  process.exit(1);
}

const browser = await chromium.launch();
const page = await browser.newPage();
const source = extractBodyMarkdown.toString();

// The page is laid out like Outlook's reading pane. `theme` sets the colours
// Outlook gives the body itself, which must never be saved as a choice.
async function convert(html, { preserve = true, theme = "light", css = "" } = {}) {
  const colours = theme === "dark"
    ? "color: rgb(255, 255, 255); background: rgb(41, 41, 41);"
    : "color: rgb(36, 36, 36); background: rgb(255, 255, 255);";
  await page.setContent(`<!doctype html><html><head><style>
    [data-testid="message-body"] { ${colours} font-family: sans-serif; }
    ${css}
  </style></head><body>
    <div data-app-section="MailReadCompose">
      <div data-testid="message-body">${html}</div>
    </div>
  </body></html>`);
  const result = await page.evaluate(
    ([code, options]) => (0, eval)(`(${code})`)(options),
    [source, preserve === null ? undefined : { preserveFormatting: preserve }]
  );
  assert.equal(result.ok, true);
  return result.markdown;
}

const cases = [];
const test = (name, run) => cases.push({ name, run });

test("赤文字", async () => {
  assert.equal(
    await convert(`<div>本日の<span style="color:red">締切は17時</span>です。</div>`),
    `本日の<span style="color: #ff0000">締切は17時</span>です。`
  );
});

test("青文字(font color と RGB の正規化)", async () => {
  assert.equal(await convert(`<div><font color="#0070C0">参考情報</font></div>`), `<span style="color: #0070c0">参考情報</span>`);
  assert.equal(await convert(`<div><span style="color: rgb(0, 112, 192)">参考情報</span></div>`), `<span style="color: #0070c0">参考情報</span>`);
});

test("背景色(蛍光ペン)", async () => {
  assert.equal(
    await convert(`<div>会場は<span style="background:yellow;mso-highlight:yellow">第2会議室</span>に変更</div>`),
    `会場は<span style="background-color: #ffff00">第2会議室</span>に変更`
  );
  // A cell's or block's background is layout, not a highlight.
  assert.equal(await convert(`<div style="background:#ddeeff">お知らせ</div>`), "お知らせ");
});

test("CSS による太字(インライン・クラス)", async () => {
  assert.equal(await convert(`<div>必ず<span style="font-weight:bold">事前登録</span>してください</div>`), "必ず**事前登録**してください");
  assert.equal(
    await convert(`<div>必ず<span class="x_important">事前登録</span>してください</div>`, { css: ".x_important { font-weight: 700; }" }),
    "必ず**事前登録**してください"
  );
  assert.equal(await convert(`<div><b>Important</b> notice</div>`), "**Important** notice");
});

test("下線", async () => {
  assert.equal(await convert(`<div>提出先は<u>総務課</u>です</div>`), "提出先は<u>総務課</u>です");
  assert.equal(await convert(`<div><span style="text-decoration:underline">総務課</span></div>`), "<u>総務課</u>");
});

test("斜体", async () => {
  assert.equal(await convert(`<div>書名は<i>架空の手引き</i>です</div>`), "書名は*架空の手引き*です");
  assert.equal(await convert(`<div><span style="font-style:italic">draft</span> version</div>`), "*draft* version");
});

test("取り消し線", async () => {
  assert.equal(await convert(`<div>日程は<s>10日</s> 12日です</div>`), "日程は~~10日~~ 12日です");
  assert.equal(await convert(`<div><span style="text-decoration:line-through">旧価格</span></div>`), "~~旧価格~~");
});

test("複数書式の組み合わせは1つのspanに集約", async () => {
  assert.equal(
    await convert(`<div>注意:<span style="color:#C00000;background:#FFFF00;text-decoration:underline;font-weight:bold">返信必須</span>です</div>`),
    `注意:<span style="color: #c00000; background-color: #ffff00; text-decoration: underline">**返信必須**</span>です`
  );
  assert.equal(await convert(`<div>これは<b><i>重要</i></b>です</div>`), "これは***重要***です");
  // Stacked markers next to Japanese text cannot render, so a tag holds them.
  assert.equal(await convert(`<div>これは<b><s>中止</s></b>です</div>`), "これは<s>**中止**</s>です");
  assert.equal(
    await convert(`<div><span style="color:red"><b>赤い太字</b>と赤字</span></div>`),
    `<span style="color: #ff0000">**赤い太字**</span><span style="color: #ff0000">と赤字</span>`
  );
});

test("同じ書式の連続は1つにまとめる", async () => {
  assert.equal(
    await convert(`<div><span style="color:red">前半</span><span style="color:#FF0000">後半</span> <span style="color:red">続き</span></div>`),
    `<span style="color: #ff0000">前半後半 続き</span>`
  );
  assert.equal(await convert(`<div><b>一つ</b><strong>の強調</strong></div>`), "**一つの強調**");
});

test("親要素から継承した書式", async () => {
  assert.equal(
    await convert(`<div style="color:#00B050"><p class="MsoNormal">一行目</p><p class="MsoNormal"><span>二行目</span></p></div>`),
    `<span style="color: #00b050">一行目</span>  \n<span style="color: #00b050">二行目</span>`
  );
  assert.equal(
    await convert(`<div class="x_note"><span>注記</span></div>`, { css: ".x_note { color: #7030A0; font-style: italic; }" }),
    `<span style="color: #7030a0">*注記*</span>`
  );
  assert.equal(await convert(`<u><span>下線の<span>入れ子</span></span></u>`), "<u>下線の入れ子</u>");
});

test("複数行にまたがる装飾は行ごとに閉じる", async () => {
  assert.equal(await convert(`<div><b>一行目<br>二行目</b></div>`), "**一行目**  \n**二行目**");
  assert.equal(
    await convert(`<div style="color:red"><div>段落1</div><div><br></div><div>段落2</div></div>`),
    `<span style="color: #ff0000">段落1</span>\n\n<span style="color: #ff0000">段落2</span>`
  );
});

test("日本語の句読点・全角記号を含む強調", async () => {
  // **「重要」** would not render between Japanese letters; the marks go outside.
  assert.equal(await convert(`<div>これは<b>「重要」</b>です。</div>`), "これは「**重要**」です。");
  assert.equal(await convert(`<div>本日中に<b>提出してください。</b>以上</div>`), "本日中に**提出してください**。以上");
  assert.equal(await convert(`<div><b>【至急】</b></div>`), "**【至急】**");
  // A full-width space at the edge of the bold is whitespace to CommonMark,
  // so it goes outside the marks (the date line of a real-world style mail).
  assert.equal(
    await convert(`<div><b><span style="color:red">2024/5/12(日)以降　</span></b>図面登録に関して</div>`),
    `<span style="color: #ff0000">**2024/5/12(日)以降**</span>　図面登録に関して`
  );
  assert.equal(await convert(`<div>本日<b>　以降　</b>図面</div>`), "本日　**以降**　図面");
  assert.equal(await convert(`<div>以降<b>&nbsp;重要&nbsp;</b>です</div>`), "以降 **重要** です");
  // Nothing left to mark but punctuation: a tag still says it is bold.
  assert.equal(await convert(`<div>注<b>※</b>参照</div>`), "注<b>※</b>参照");
  // With a span, the markers sit between > and < and render as they are.
  assert.equal(
    await convert(`<div>これは<b style="color:red">「重要」</b>です</div>`),
    `これは<span style="color: #ff0000">**「重要」**</span>です`
  );
});

test("Markdown 記号と HTML らしき文字のエスケープ", async () => {
  assert.equal(await convert(`<div>必ず<b>*注意*</b>を&lt;script&gt;と書かない &amp;amp;</div>`), "必ず<b>\\*注意\\*</b>を\\<script>と書かない \\&amp;");
  assert.equal(await convert(`<div><b>a*b</b> c</div>`), "**a\\*b** c");
  assert.equal(await convert(`<div>- 項目<br># 見出しではない</div>`), "\\- 項目  \n\\# 見出しではない");
});

test("表内の装飾", async () => {
  const markdown = await convert(`<table>
    <tr><th>項目</th><th>状態</th></tr>
    <tr><td>見積</td><td><span style="color:red">未提出</span></td></tr>
    <tr><td><b>契約</b></td><td><span style="background:yellow">確認中</span></td></tr>
  </table>`);
  assert.equal(markdown, [
    "| 項目 | 状態 |",
    "| --- | --- |",
    `| 見積 | <span style="color: #ff0000">未提出</span> |`,
    `| **契約** | <span style="background-color: #ffff00">確認中</span> |`
  ].join("\n"));
});

test("ハイパーリンクと装飾の組み合わせ", async () => {
  // A plain link keeps Markdown's own link styling: no colour, no underline.
  assert.equal(
    await convert(`<div><a href="https://example.com/a" style="color:#0563C1;text-decoration:underline">案内ページ</a></div>`),
    "[案内ページ](https://example.com/a)"
  );
  assert.equal(
    await convert(`<div><a href="https://example.com/a"><span style="color:#0563C1">案内ページ</span></a></div>`),
    "[案内ページ](https://example.com/a)"
  );
  assert.equal(await convert(`<div><a href="https://example.com/a"><b>申込</b>はこちら</a></div>`), "[**申込**はこちら](https://example.com/a)");
  assert.equal(
    await convert(`<div><a href="https://example.com/a"><span style="color:red">至急</span></a></div>`),
    `[<span style="color: #ff0000">至急</span>](https://example.com/a)`
  );
  // Safe Links are still unwrapped.
  assert.equal(
    await convert(`<div><a href="https://jpn01.safelinks.protection.outlook.com/?url=https%3A%2F%2Fexample.com%2Fb&amp;data=x"><b>資料</b></a></div>`),
    "[**資料**](https://example.com/b)"
  );
});

test("ライトモード:既定の文字色・黒指定は保存しない", async () => {
  assert.equal(await convert(`<div>通常の文章です。</div>`), "通常の文章です。");
  assert.equal(await convert(`<div><span style="color:black">黒</span>と<span style="color:windowtext">既定</span>と<span style="color:#1F1F1F">濃灰</span></div>`), "黒と既定と濃灰");
  assert.equal(await convert(`<div><span style="color:#C00000">赤</span></div>`), `<span style="color: #c00000">赤</span>`);
});

test("ダークモード:Outlook が書き換えた色ではなく元の色を使う", async () => {
  // The body is white on dark grey; Outlook lightened the red and kept the original.
  assert.equal(await convert(`<div>通常の文章です。</div>`, { theme: "dark" }), "通常の文章です。");
  assert.equal(
    await convert(`<div><span style="color: rgb(255, 128, 128) !important;" data-ogsc="rgb(192, 0, 0)">赤</span></div>`, { theme: "dark" }),
    `<span style="color: #c00000">赤</span>`
  );
  assert.equal(
    await convert(`<div><span style="color: rgb(255, 255, 255) !important;" data-ogsc="rgb(0, 0, 0)">黒指定</span></div>`, { theme: "dark" }),
    "黒指定"
  );
  assert.equal(
    await convert(`<div><span style="background-color: rgb(80, 80, 0) !important;" data-ogsb="yellow">強調</span></div>`, { theme: "dark" }),
    `<span style="background-color: #ffff00">強調</span>`
  );
  assert.equal(
    await convert(`<div><span style="color: rgb(255, 255, 255);" data-ogsc="red"><b>至急</b></span></div>`, { theme: "dark" }),
    `<span style="color: #ff0000">**至急**</span>`
  );
});

test("不要な HTML・属性・CSS を出力しない", async () => {
  const markdown = await convert(`<div class="x_WordSection1" style="font-family:'Yu Gothic';font-size:10.5pt;line-height:150%;mso-fareast-language:JA">
    <p class="MsoNormal" style="margin:0" onclick="alert(1)"><span lang="EN-US" style="font-size:14pt;font-family:Meiryo;color:red;background-image:url(data:image/gif;base64,R0lGODlhAQABAAAAACw=)" onmouseover="alert(2)">赤字</span></p>
    <script>alert(3)</script>
    <p class="MsoNormal"><span style="font-size:20pt">大きな文字</span><o:p></o:p></p>
  </div>`);
  assert.equal(markdown, `<span style="color: #ff0000">赤字</span>  \n大きな文字`);
  assert.doesNotMatch(markdown, /font|mso|class=|lang=|on\w+=|script|url\(|base64/i);
});

test("書式保持 OFF では従来の出力のまま", async () => {
  const html = `<div>本日の<span style="color:red">締切</span>は<b>17時</b>、<u>総務課</u>へ。<i>架空</i><br>
    <a href="https://example.com/a" style="color:#0563C1">案内</a> &lt;b&gt;</div>
    <table><tr><th>項目</th><th>状態</th></tr><tr><td>見積</td><td><b>済</b></td></tr></table>`;
  const legacy = "本日の締切は**17時**、総務課へ。架空  \n[案内](https://example.com/a) <b>\n\n| 項目 | 状態 |\n| --- | --- |\n| 見積 | **済** |";
  assert.equal(await convert(html, { preserve: false }), legacy);
  // A caller that passes no options gets the same as before.
  assert.equal(await convert(html, { preserve: null }), legacy);
  assert.equal(await convert(`<div>これは<b>「重要」</b>です</div>`, { preserve: false }), "これは「重要」です");
});

test("既存の変換(引用・箇条書き・返信区切り・見出し)を維持", async () => {
  const markdown = await convert(`
    <div>本文<span style="color:red">赤</span></div>
    <ul><li><b>項目A</b></li><li>項目B</li></ul>
    <blockquote><div><span style="color:#0070C0">引用文</span></div></blockquote>
    <h2>節見出し</h2>
    <div id="x_divRplyFwdMsg"><b>From:</b> 架空 太郎</div>
    <div>以前のメール</div>`);
  assert.equal(markdown, [
    `本文<span style="color: #ff0000">赤</span>`,
    "- **項目A**\n- 項目B",
    `> <span style="color: #0070c0">引用文</span>`,
    "#### 節見出し",
    "---",
    "**From:** 架空 太郎",
    "以前のメール"
  ].join("\n\n"));
});

let failed = 0;
for (const { name, run } of cases) {
  try {
    await run();
    console.log(`ok - ${name}`);
  } catch (error) {
    failed++;
    console.log(`not ok - ${name}\n${error.message}`);
  }
}
await browser.close();
if (failed) {
  console.error(`${failed} / ${cases.length} format tests failed`);
  process.exit(1);
}
console.log(`format tests passed (${cases.length})`);
