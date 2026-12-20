import { PRESERVE_FORMATTING_KEY, describeAttachments, shouldClosePopupAfterSave, normalizeSaveFormat, storedPreserveFormatting, storedSaveFormat } from "./lib.js";

const button = document.querySelector("#save");
const status = document.querySelector("#status");
const senderInput = document.querySelector("#sender");
const pasteButton = document.querySelector("#paste");
const hint = document.querySelector("#hint");
const commentInput = document.querySelector("#comment");
const formatRadios = [...document.querySelectorAll('input[name="format"]')];
const noCommentCheckbox = document.querySelector("#no-comment");
const commentHint = document.querySelector("#comment-hint");
const preserveCheckbox = document.querySelector("#preserve-formatting");
const preserveHint = document.querySelector("#preserve-hint");
const FORMAT_KEY = "saveFormat";
const NO_COMMENT_KEY = "noComment";
const CLOSE_DELAY_MS = 1200;
const AUTO_SAVE_DELAY_MS = 500;
const COMMENT_HINT = "ファイル名の受信日時のあとに _コメント として入ります。";
const NO_COMMENT_HINT = "コメントなしで保存します。開いてから約0.5秒後に自動で保存します。";
const BUTTON_LABELS = {
  pdf: "📩 このメールを PDF 保存",
  markdown: "📩 このメールを Markdown 保存",
  both: "📩 このメールを PDF と Markdown で保存"
};

function selectedFormat() {
  return normalizeSaveFormat(formatRadios.find(radio => radio.checked)?.value);
}

function showFormat(format) {
  for (const radio of formatRadios) radio.checked = radio.value === format;
  button.textContent = BUTTON_LABELS[format];
}

// The choice is kept between uses: someone who archives in Markdown wants it
// every time, and should never have to pick it again.
showFormat("pdf");
chrome.storage.local.get(["saveFormat", "saveMarkdown"])
  .then(stored => showFormat(storedSaveFormat(stored)))
  .catch(() => {});
for (const radio of formatRadios) {
  radio.addEventListener("change", () => {
    const format = selectedFormat();
    showFormat(format);
    chrome.storage.local.set({ [FORMAT_KEY]: format }).catch(() => {});
  });
}

// "コメント不要" is kept between uses too. Someone who never adds a comment
// should not have to press the button either: the popup saves on its own.
function showNoComment(noComment) {
  noCommentCheckbox.checked = noComment;
  commentInput.disabled = noComment;
  commentHint.textContent = noComment ? NO_COMMENT_HINT : COMMENT_HINT;
}

const noCommentLoaded = chrome.storage.local.get(NO_COMMENT_KEY)
  .then(stored => { showNoComment(stored[NO_COMMENT_KEY] === true); })
  .catch(() => showNoComment(false));
noCommentCheckbox.addEventListener("change", () => {
  cancelAutoSave();
  showNoComment(noCommentCheckbox.checked);
  chrome.storage.local.set({ [NO_COMMENT_KEY]: noCommentCheckbox.checked }).catch(() => {});
});

// "元メールの文字色・装飾を保持する" applies to the Markdown only; it is on
// until the user turns it off, and the choice is kept between uses.
const PRESERVE_HINT_ON = "Markdownに文字色・背景色・太字・斜体・下線・取り消し線を残します。";
const PRESERVE_HINT_OFF = "従来どおりのMarkdownで保存します(太字以外の装飾は残しません)。";
function showPreserveFormatting(preserve) {
  preserveCheckbox.checked = preserve;
  preserveHint.textContent = preserve ? PRESERVE_HINT_ON : PRESERVE_HINT_OFF;
}
showPreserveFormatting(true);
const preserveLoaded = chrome.storage.local.get(PRESERVE_FORMATTING_KEY)
  .then(stored => showPreserveFormatting(storedPreserveFormatting(stored)))
  .catch(() => {});
preserveCheckbox.addEventListener("change", () => {
  cancelAutoSave();
  showPreserveFormatting(preserveCheckbox.checked);
  chrome.storage.local.set({ [PRESERVE_FORMATTING_KEY]: preserveCheckbox.checked }).catch(() => {});
});

// The manifest is the single source of truth for the version, so the heading
// never drifts from what the browser actually installed.
document.querySelector("#version").textContent = `v${chrome.runtime.getManifest().version}`;

const MANUAL_HINT = "Outlookに表示されている差出人名をコピーし、ここへ貼り付けてください。";

// Only the best match is shown. Listing the runners-up alongside it invites
// the question of which one is right, when the field itself already answers it.
async function detectSender() {
  try {
    const result = await chrome.runtime.sendMessage({ type: "detect-sender" });
    if (!result?.ok) throw new Error(result?.error || "差出人を取得できませんでした。");
    if (!result.sender) {
      const reasons = [];
      if (!result.diagnostics?.readingPane) reasons.push("閲覧ウィンドウを特定できません");
      if (!result.diagnostics?.recipientRow) reasons.push("宛先行を特定できません");
      hint.textContent = reasons.length
        ? `差出人を検出できません(${reasons.join("・")})。${MANUAL_HINT}`
        : MANUAL_HINT;
      return;
    }
    if (senderInput.value) return;
    senderInput.value = result.sender.name;
    hint.textContent = result.confident
      ? "差出人を自動入力しました。違っていれば直接修正してください。"
      : "差出人の候補を入力しました。念のため確認してください。";
  } catch {
    hint.textContent = MANUAL_HINT;
  }
}

const popupOpenedAt = Date.now();
let autoSaveCancelled = false;
let autoSaveTimer = null;

// Any sign that the user wants to do something by hand stops the automatic save,
// so it never fires while they are correcting the sender or changing the format.
function cancelAutoSave() {
  autoSaveCancelled = true;
  clearTimeout(autoSaveTimer);
  if (status.dataset.autoSave) {
    status.textContent = "";
    delete status.dataset.autoSave;
  }
}

for (const event of ["focus", "input"]) senderInput.addEventListener(event, cancelAutoSave);
for (const radio of formatRadios) radio.addEventListener("change", cancelAutoSave);
pasteButton.addEventListener("click", cancelAutoSave);

// Waits for the sender, since saving needs it; the 0.5 s counts from opening
// the popup, so a slow detection does not add to the wait.
Promise.all([detectSender(), noCommentLoaded, preserveLoaded]).then(() => {
  if (autoSaveCancelled || !noCommentCheckbox.checked || !senderInput.value.trim()) return;
  status.className = "";
  status.textContent = "コメント不要のため、まもなく自動で保存します…";
  status.dataset.autoSave = "1";
  const wait = Math.max(0, AUTO_SAVE_DELAY_MS - (Date.now() - popupOpenedAt));
  autoSaveTimer = setTimeout(() => {
    if (autoSaveCancelled || button.disabled) return;
    delete status.dataset.autoSave;
    button.click();
  }, wait);
});

pasteButton.addEventListener("click", async () => {
  status.className = "";
  try {
    const clipboardText = (await navigator.clipboard.readText()).trim();
    if (!clipboardText) throw new Error("クリップボードに文字がありません。");
    senderInput.value = clipboardText.replace(/\s+/g, " ");
    status.textContent = "差出人名を貼り付けました。";
    senderInput.focus();
  } catch (error) {
    status.className = "error";
    status.textContent = `貼り付けできませんでした: ${error.message || "クリップボードを確認してください。"}`;
  }
});

button.addEventListener("click", async () => {
  autoSaveCancelled = true;
  clearTimeout(autoSaveTimer);
  delete status.dataset.autoSave;
  const senderName = senderInput.value.trim();
  if (!senderName) {
    status.className = "error";
    status.textContent = "差出人名を候補から選ぶか、Outlookからコピーして貼り付けてください。";
    senderInput.focus();
    return;
  }
  button.disabled = true;
  status.className = "";
  const format = selectedFormat();
  status.textContent = format === "markdown" ? "Markdown を作成しています…" : "PDF を作成しています…";
  try {
    const comment = noCommentCheckbox.checked ? "" : commentInput.value.trim();
    const result = await chrome.runtime.sendMessage({ type: "save-current-mail", senderName, comment, format, preserveFormatting: preserveCheckbox.checked });
    if (!result.ok) throw new Error(result.error || "保存に失敗しました。");
    const saved = !result.filename ? ""
      : result.printDialog
        ? `Edgeの印刷画面を開きました。「プリンター」で「PDFとして保存」を選んでください。\n推奨ファイル名: ${result.filename}`
        : `保存しました: ${result.filename}`;
    const attachments = describeAttachments(result.attachments, { wells: result.attachmentWells, document: format === "markdown" ? "Markdown" : "PDF" });
    const markdown = result.markdownFilename
      ? `Markdownを「ダウンロード」フォルダーへ保存しました: ${result.markdownFilename}`
      : result.markdownError ? `Markdownは保存できませんでした: ${result.markdownError}` : "";
    status.textContent = [saved, attachments, markdown].filter(Boolean).join("\n");
    if (shouldClosePopupAfterSave(result)) {
      // A moment to read "保存しました" before the popup goes away.
      setTimeout(() => window.close(), CLOSE_DELAY_MS);
      return;
    }
  } catch (error) {
    status.className = "error";
    const message = error.message || "保存に失敗しました。";
    status.textContent = `${message}\n\n「失敗箇所」を確認すると、URL取得前かPDF作成時かを判別できます。`;
  }
  button.disabled = false;
});
