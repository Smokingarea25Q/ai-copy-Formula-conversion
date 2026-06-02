const sourceText = document.querySelector("#sourceText");
const convertBtn = document.querySelector("#convertBtn");
const clearBtn = document.querySelector("#clearBtn");
const sampleBtn = document.querySelector("#sampleBtn");
const preserveBreaks = document.querySelector("#preserveBreaks");
const filenameInput = document.querySelector("#filenameInput");
const mdFileInput = document.querySelector("#mdFileInput");
const fileDropZone = document.querySelector("#fileDropZone");
const inlineCount = document.querySelector("#inlineCount");
const blockCount = document.querySelector("#blockCount");
const statusText = document.querySelector("#status");

const sample = `下面是一段从 AI 复制来的内容：

当函数 $f(x)=ax^2+bx+c$ 时，它的判别式为 $\\Delta=b^2-4ac$。

如果 $a\\ne 0$，方程的两个根是：

$$
x=\\frac{-b\\pm\\sqrt{b^2-4ac}}{2a}
$$

把这段内容导出为 Word 后，上面的数学内容会变成可编辑公式。`;

let analyzeTimer = null;
const BLOCK_TAGS = new Set([
  "ADDRESS",
  "ARTICLE",
  "ASIDE",
  "BLOCKQUOTE",
  "DIV",
  "FIGURE",
  "FOOTER",
  "H1",
  "H2",
  "H3",
  "H4",
  "H5",
  "H6",
  "HEADER",
  "HR",
  "LI",
  "MAIN",
  "NAV",
  "OL",
  "P",
  "PRE",
  "SECTION",
  "TABLE",
  "UL",
]);
const DEFAULT_FILENAME = "ai-formulas-to-word.docx";
const IMAGE_EXTENSIONS = new Set(["png", "jpg", "jpeg", "gif", "webp", "svg"]);
const IMAGE_MIME_TYPES = {
  gif: "image/gif",
  jpeg: "image/jpeg",
  jpg: "image/jpeg",
  png: "image/png",
  svg: "image/svg+xml",
  webp: "image/webp",
};

function setStatus(message, isError = false) {
  statusText.textContent = message;
  statusText.classList.toggle("error", isError);
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = filename;
  document.body.appendChild(link);
  link.click();
  link.remove();
  URL.revokeObjectURL(url);
}

function sanitizeDocxFilename(filename) {
  let clean = filename.replace(/[<>:"/\\|?*\x00-\x1f]/g, "_").trim().replace(/^\.+|\.+$/g, "");
  clean = clean.replace(/\s+/g, " ");
  if (!clean) {
    clean = DEFAULT_FILENAME;
  }

  let stem = clean.toLowerCase().endsWith(".docx") ? clean.slice(0, -5).trim().replace(/^\.+|\.+$/g, "") : clean;
  if (!stem) {
    stem = DEFAULT_FILENAME.slice(0, -5);
  }

  const reserved = new Set([
    "CON",
    "PRN",
    "AUX",
    "NUL",
    "COM1",
    "COM2",
    "COM3",
    "COM4",
    "COM5",
    "COM6",
    "COM7",
    "COM8",
    "COM9",
    "LPT1",
    "LPT2",
    "LPT3",
    "LPT4",
    "LPT5",
    "LPT6",
    "LPT7",
    "LPT8",
    "LPT9",
  ]);
  if (reserved.has(stem.toUpperCase())) {
    stem = `${stem}_document`;
  }

  return `${stem}.docx`;
}

function filenameFromMarkdown(fileName) {
  const stem = fileName.replace(/\.(md|markdown)$/i, "");
  return sanitizeDocxFilename(stem || fileName);
}

function isMarkdownFile(file) {
  return /\.(md|markdown)$/i.test(file.name) || file.type === "text/markdown";
}

function fileImportPath(file) {
  return file.importPath || file.webkitRelativePath || file.name;
}

function normalizeImportPath(path) {
  return decodeURIComponent(path)
    .replace(/^<|>$/g, "")
    .replace(/\\/g, "/")
    .replace(/^\.\//, "")
    .split(/[?#]/)[0]
    .toLowerCase();
}

function extensionForPath(path) {
  const match = path.match(/\.([a-z0-9]+)$/i);
  return match ? match[1].toLowerCase() : "";
}

function basenameForPath(path) {
  return normalizeImportPath(path).split("/").pop() || "";
}

function isLocalImagePath(path) {
  const normalized = normalizeImportPath(path);
  if (!normalized || /^[a-z][a-z0-9+.-]*:/i.test(normalized) || normalized.startsWith("#")) {
    return false;
  }
  return IMAGE_EXTENSIONS.has(extensionForPath(normalized));
}

function isImageFile(file) {
  return IMAGE_EXTENSIONS.has(extensionForPath(file.name)) || file.type.startsWith("image/");
}

function findBundledFile(files, markdownPath) {
  const normalizedPath = normalizeImportPath(markdownPath);
  const pathExt = extensionForPath(normalizedPath);
  const candidatePaths = [normalizedPath, basenameForPath(normalizedPath)];

  if (pathExt === "svg") {
    for (const replacementExt of ["png", "jpg", "jpeg", "webp"]) {
      candidatePaths.push(normalizedPath.replace(/\.svg$/i, `.${replacementExt}`));
      candidatePaths.push(basenameForPath(normalizedPath).replace(/\.svg$/i, `.${replacementExt}`));
    }
  }

  for (const candidate of candidatePaths.filter(Boolean)) {
    const match = files.find((file) => {
      const importedPath = normalizeImportPath(fileImportPath(file));
      return importedPath === candidate || importedPath.endsWith(`/${candidate}`);
    });
    if (match) {
      return match;
    }
  }

  return null;
}

function fileToDataUri(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.addEventListener("load", () => {
      const result = String(reader.result || "");
      if (!result.startsWith("data:")) {
        reject(new Error("文件读取结果不是 data URI。"));
        return;
      }
      resolve(result);
    });
    reader.addEventListener("error", () => reject(reader.error || new Error("读取文件失败。")));
    reader.readAsDataURL(file);
  });
}

async function embedBundledImages(markdownText, files) {
  const imagePattern = /!\[([^\]]*)\]\(([^)\s]+)(?:\s+["'][^)]*["'])?\)/g;
  const replacements = [];
  const missing = [];

  for (const match of markdownText.matchAll(imagePattern)) {
    const imagePath = match[2].trim();
    if (!isLocalImagePath(imagePath)) {
      continue;
    }

    const imageFile = findBundledFile(files, imagePath);
    if (!imageFile || !isImageFile(imageFile)) {
      missing.push(imagePath);
      continue;
    }

    replacements.push({
      from: match[0],
      to: `![${match[1]}](${await fileToDataUri(imageFile)})`,
    });
  }

  let convertedText = markdownText;
  for (const replacement of replacements) {
    convertedText = convertedText.replace(replacement.from, replacement.to);
  }

  return { convertedText, embeddedCount: replacements.length, missing };
}

function fileFromEntry(entry, pathPrefix = "") {
  return new Promise((resolve, reject) => {
    entry.file(
      (file) => {
        file.importPath = `${pathPrefix}${file.name}`;
        resolve([file]);
      },
      reject
    );
  });
}

async function filesFromDirectoryEntry(entry, pathPrefix = "") {
  const reader = entry.createReader();
  const files = [];

  async function readBatch() {
    const entries = await new Promise((resolve, reject) => {
      reader.readEntries(resolve, reject);
    });
    if (!entries.length) {
      return;
    }

    for (const child of entries) {
      if (child.isFile) {
        files.push(...(await fileFromEntry(child, `${pathPrefix}${entry.name}/`)));
      } else if (child.isDirectory) {
        files.push(...(await filesFromDirectoryEntry(child, `${pathPrefix}${entry.name}/`)));
      }
    }

    await readBatch();
  }

  await readBatch();
  return files;
}

async function filesFromDataTransfer(dataTransfer) {
  const items = Array.from(dataTransfer?.items || []);
  if (!items.length || !items.some((item) => item.webkitGetAsEntry)) {
    return Array.from(dataTransfer?.files || []);
  }

  const files = [];
  for (const item of items) {
    const entry = item.webkitGetAsEntry?.();
    if (!entry) {
      continue;
    }
    if (entry.isFile) {
      files.push(...(await fileFromEntry(entry)));
    } else if (entry.isDirectory) {
      files.push(...(await filesFromDirectoryEntry(entry)));
    }
  }
  return files;
}

async function loadMarkdownFiles(files) {
  const allFiles = Array.from(files || []);
  const markdownFile = allFiles.find(isMarkdownFile);

  if (!markdownFile) {
    setStatus("请选择或拖入 .md / .markdown 文件。", true);
    return;
  }

  try {
    const text = await markdownFile.text();
    const { convertedText, embeddedCount, missing } = await embedBundledImages(text, allFiles);
    sourceText.value = convertedText;
    filenameInput.value = filenameFromMarkdown(markdownFile.name);

    if (missing.length) {
      setStatus(`已导入 ${markdownFile.name}；${missing.length} 个本地图片未随文件导入，导出时会缺图。`, true);
    } else if (embeddedCount) {
      setStatus(`已导入 ${markdownFile.name}，并内嵌 ${embeddedCount} 个图片。`);
    } else {
      setStatus(`已导入 ${markdownFile.name}`);
    }

    analyze();
    sourceText.focus();
  } catch (error) {
    setStatus(`读取文件失败：${error.message}`, true);
  }
}

async function analyze() {
  const response = await fetch("/api/analyze", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ text: sourceText.value }),
  });
  const result = await response.json();
  if (!result.ok) {
    return;
  }
  inlineCount.textContent = result.math.inline;
  blockCount.textContent = result.math.block;
}

function scheduleAnalyze() {
  window.clearTimeout(analyzeTimer);
  analyzeTimer = window.setTimeout(analyze, 160);
}

function normalizeInlineText(text) {
  return text.replace(/\u00a0/g, " ").replace(/[ \t\r\n]+/g, " ");
}

function trimBlock(text) {
  return text
    .replace(/[ \t]+\n/g, "\n")
    .replace(/\n[ \t]+/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function getDirectText(node) {
  return Array.from(node.childNodes)
    .filter((child) => child.nodeType === Node.TEXT_NODE)
    .map((child) => child.nodeValue)
    .join("");
}

function getMathFromElement(element) {
  const tag = element.tagName;
  const latex =
    element.getAttribute("data-latex") ||
    element.getAttribute("data-tex") ||
    element.getAttribute("aria-label");

  if (latex && /[\\^_{}=]/.test(latex)) {
    return `$${latex.trim().replace(/^\$+|\$+$/g, "")}$`;
  }

  if (tag === "MATH") {
    const annotation = element.querySelector('annotation[encoding*="tex" i]');
    const mathText = annotation?.textContent || element.textContent;
    if (mathText.trim()) {
      return `$${mathText.trim().replace(/^\$+|\$+$/g, "")}$`;
    }
  }

  const annotation = element.querySelector?.('annotation[encoding*="tex" i]');
  if (annotation?.textContent.trim()) {
    return `$${annotation.textContent.trim().replace(/^\$+|\$+$/g, "")}$`;
  }

  return "";
}

function inlineToMarkdown(node) {
  if (node.nodeType === Node.TEXT_NODE) {
    return normalizeInlineText(node.nodeValue || "");
  }
  if (node.nodeType !== Node.ELEMENT_NODE) {
    return "";
  }

  const element = node;
  const tag = element.tagName;

  if (tag === "SCRIPT" || tag === "STYLE" || tag === "NOSCRIPT") {
    return "";
  }
  if (element.classList.contains("katex-html")) {
    return "";
  }

  const math = getMathFromElement(element);
  if (math) {
    return math;
  }

  if (tag === "BR") {
    return "\n";
  }
  if (tag === "IMG") {
    return element.getAttribute("alt") || "";
  }

  const content = Array.from(element.childNodes).map(inlineToMarkdown).join("");
  const trimmed = content.trim();

  if (!trimmed) {
    return "";
  }
  if (tag === "CODE" && element.closest("pre") === null) {
    return `\`${trimmed.replace(/`/g, "\\`")}\``;
  }
  if (tag === "STRONG" || tag === "B") {
    return `**${trimmed}**`;
  }
  if (tag === "EM" || tag === "I") {
    return `*${trimmed}*`;
  }
  if (tag === "A") {
    const href = element.getAttribute("href");
    return href ? `[${trimmed}](${href})` : trimmed;
  }

  return content;
}

function childrenToBlocks(element) {
  const blocks = [];
  let inlineBuffer = "";

  for (const child of element.childNodes) {
    if (child.nodeType === Node.ELEMENT_NODE && BLOCK_TAGS.has(child.tagName)) {
      const inlineText = trimBlock(inlineBuffer);
      if (inlineText) {
        blocks.push(inlineText);
      }
      inlineBuffer = "";

      const blockText = htmlNodeToMarkdown(child);
      if (blockText) {
        blocks.push(blockText);
      }
    } else {
      inlineBuffer += inlineToMarkdown(child);
    }
  }

  const inlineText = trimBlock(inlineBuffer);
  if (inlineText) {
    blocks.push(inlineText);
  }

  return blocks;
}

function listItemToMarkdown(item, marker) {
  const nestedLists = [];
  let inlineText = "";

  for (const child of item.childNodes) {
    if (
      child.nodeType === Node.ELEMENT_NODE &&
      (child.tagName === "UL" || child.tagName === "OL")
    ) {
      const nested = htmlNodeToMarkdown(child)
        .split("\n")
        .map((line) => `  ${line}`)
        .join("\n");
      if (nested.trim()) {
        nestedLists.push(nested);
      }
    } else if (child.nodeType === Node.ELEMENT_NODE && BLOCK_TAGS.has(child.tagName)) {
      const blockText = htmlNodeToMarkdown(child);
      if (blockText) {
        inlineText += ` ${blockText}`;
      }
    } else {
      inlineText += inlineToMarkdown(child);
    }
  }

  const firstLine = `${marker} ${trimBlock(inlineText)}`;
  return [firstLine, ...nestedLists].filter(Boolean).join("\n");
}

function tableToMarkdown(table) {
  const rows = Array.from(table.querySelectorAll("tr")).map((row) =>
    Array.from(row.children)
      .filter((cell) => cell.tagName === "TH" || cell.tagName === "TD")
      .map((cell) => trimBlock(childrenToBlocks(cell).join(" ")).replace(/\|/g, "\\|"))
  );

  if (!rows.length) {
    return "";
  }

  const width = Math.max(...rows.map((row) => row.length));
  const normalizedRows = rows.map((row) => {
    const copy = [...row];
    while (copy.length < width) {
      copy.push("");
    }
    return copy;
  });
  const header = normalizedRows[0];
  const divider = Array.from({ length: width }, () => "---");
  const body = normalizedRows.slice(1);
  return [header, divider, ...body].map((row) => `| ${row.join(" | ")} |`).join("\n");
}

function htmlNodeToMarkdown(node) {
  if (node.nodeType === Node.TEXT_NODE) {
    return trimBlock(inlineToMarkdown(node));
  }
  if (node.nodeType !== Node.ELEMENT_NODE) {
    return "";
  }

  const element = node;
  const tag = element.tagName;

  if (tag === "SCRIPT" || tag === "STYLE" || tag === "NOSCRIPT") {
    return "";
  }
  if (tag === "HR") {
    return "---";
  }
  if (/^H[1-6]$/.test(tag)) {
    return `${"#".repeat(Number(tag.slice(1)))} ${trimBlock(inlineToMarkdown(element))}`;
  }
  if (tag === "P") {
    return trimBlock(inlineToMarkdown(element));
  }
  if (tag === "PRE") {
    const code = element.textContent.replace(/\n+$/g, "");
    return `\`\`\`\n${code}\n\`\`\``;
  }
  if (tag === "BLOCKQUOTE") {
    return childrenToBlocks(element)
      .join("\n\n")
      .split("\n")
      .map((line) => (line ? `> ${line}` : ">"))
      .join("\n");
  }
  if (tag === "UL" || tag === "OL") {
    return Array.from(element.children)
      .filter((child) => child.tagName === "LI")
      .map((item, index) => listItemToMarkdown(item, tag === "OL" ? `${index + 1}.` : "-"))
      .join("\n");
  }
  if (tag === "TABLE") {
    return tableToMarkdown(element);
  }
  if (tag === "BR") {
    return "\n";
  }

  const math = getMathFromElement(element);
  if (math) {
    return math;
  }

  if (BLOCK_TAGS.has(tag)) {
    return childrenToBlocks(element).join("\n\n");
  }

  return trimBlock(inlineToMarkdown(element));
}

function htmlToMarkdown(html) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  return childrenToBlocks(doc.body)
    .join("\n\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
}

function insertAtCursor(textarea, text) {
  const start = textarea.selectionStart;
  const end = textarea.selectionEnd;
  const before = textarea.value.slice(0, start);
  const after = textarea.value.slice(end);
  const separatorBefore = before && !before.endsWith("\n") ? "\n" : "";
  const separatorAfter = after && !text.endsWith("\n") ? "\n" : "";
  const insertion = `${separatorBefore}${text}${separatorAfter}`;
  textarea.value = `${before}${insertion}${after}`;
  const cursor = before.length + insertion.length;
  textarea.setSelectionRange(cursor, cursor);
}

function handlePaste(event) {
  const html = event.clipboardData?.getData("text/html");
  if (!html) {
    return;
  }

  const converted = htmlToMarkdown(html);
  const plainText = event.clipboardData?.getData("text/plain") || "";
  if (!converted || converted.trim() === plainText.trim()) {
    return;
  }

  event.preventDefault();
  insertAtCursor(sourceText, converted);
  setStatus("已按网页原始段落粘贴");
  analyze();
}

async function convert() {
  const text = sourceText.value.trim();
  if (!text) {
    setStatus("请先粘贴需要转换的内容。", true);
    return;
  }

  convertBtn.disabled = true;
  const filename = sanitizeDocxFilename(filenameInput.value);
  filenameInput.value = filename;
  setStatus("正在生成 Word 文档...");

  try {
    const response = await fetch("/api/convert", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text, preserveBreaks: preserveBreaks.checked, filename }),
    });

    if (!response.ok) {
      const result = await response.json().catch(() => ({}));
      throw new Error(result.error || "转换失败。");
    }

    const blob = await response.blob();
    const responseFilename = decodeURIComponent(response.headers.get("X-Download-Filename") || filename);
    downloadBlob(blob, responseFilename);
    setStatus(`已生成 ${responseFilename}`);
  } catch (error) {
    setStatus(error.message, true);
  } finally {
    convertBtn.disabled = false;
  }
}

sourceText.addEventListener("input", scheduleAnalyze);
sourceText.addEventListener("paste", handlePaste);
convertBtn.addEventListener("click", convert);
mdFileInput.addEventListener("change", () => {
  loadMarkdownFiles(mdFileInput.files);
  mdFileInput.value = "";
});
fileDropZone.addEventListener("dragover", (event) => {
  event.preventDefault();
  fileDropZone.classList.add("drag-over");
});
fileDropZone.addEventListener("dragleave", () => {
  fileDropZone.classList.remove("drag-over");
});
fileDropZone.addEventListener("drop", async (event) => {
  event.preventDefault();
  fileDropZone.classList.remove("drag-over");
  loadMarkdownFiles(await filesFromDataTransfer(event.dataTransfer));
});
clearBtn.addEventListener("click", () => {
  sourceText.value = "";
  setStatus("");
  analyze();
  sourceText.focus();
});
sampleBtn.addEventListener("click", () => {
  sourceText.value = sample;
  setStatus("");
  analyze();
  sourceText.focus();
});

analyze();
