"use strict";

const fileInput = document.getElementById("file-input");
const dropZone = document.getElementById("drop-zone");
const resultsSummary = document.getElementById("results-summary");
const resultsList = document.getElementById("results-list");
const emptyState = document.getElementById("empty-state");
const clearButton = document.getElementById("clear-button");

let documents = [];
let nextDocumentId = 0;
let scanInProgress = false;
const scanQueue = [];
const maxConcurrentScans = 2;

if (window.pdfjsLib) {
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    "https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js";
}

fileInput.addEventListener("change", (event) => {
  addFiles(event.target.files);
  fileInput.value = "";
});

dropZone.addEventListener("keydown", (event) => {
  if (event.key === "Enter" || event.key === " ") {
    event.preventDefault();
    fileInput.click();
  }
});

["dragenter", "dragover"].forEach((eventName) => {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add("is-dragging");
  });
});

["dragleave", "drop"].forEach((eventName) => {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove("is-dragging");
  });
});

dropZone.addEventListener("drop", (event) => {
  addFiles(event.dataTransfer.files);
});

clearButton.addEventListener("click", () => {
  if (scanInProgress) return;
  documents = [];
  renderResults();
});

async function addFiles(fileList) {
  const incomingFiles = Array.from(fileList);
  if (!incomingFiles.length) return;

  const existingFiles = new Set(
    documents.map((document) => `${document.file.name}\u0000${document.file.size}\u0000${document.file.lastModified}`)
  );
  const newFiles = incomingFiles.filter((file) => {
    const key = `${file.name}\u0000${file.size}\u0000${file.lastModified}`;
    if (existingFiles.has(key)) return false;
    existingFiles.add(key);
    return true;
  });

  if (!newFiles.length) return;

  const additions = newFiles.map((file) => ({
    id: nextDocumentId++,
    file,
    hash: null,
    textKey: null,
    status: "Queued",
    error: null
  }));
  documents = documents.concat(additions);
  scanQueue.push(...additions);
  renderResults();

  if (!scanInProgress) await processScanQueue();
}

async function processScanQueue() {
  scanInProgress = true;
  clearButton.disabled = true;

  while (scanQueue.length) {
    const workerCount = Math.min(maxConcurrentScans, scanQueue.length);
    await Promise.all(Array.from({ length: workerCount }, async () => {
      while (scanQueue.length) {
        const document = scanQueue.shift();
        await scanDocument(document);
        renderResults();
      }
    }));
  }

  scanInProgress = false;
  clearButton.disabled = documents.length === 0;
  renderResults();
}

async function scanDocument(document) {
  let buffer;
  try {
    buffer = await document.file.arrayBuffer();
    document.hash = await hashBuffer(buffer);
  } catch (error) {
    document.status = "Hash unavailable";
    document.error = error instanceof Error ? error.message : "Could not read this file.";
    return;
  }

  document.status = "Reading text…";
  renderResults();
  try {
    const extractedText = await extractText(document.file, buffer);
    if (extractedText) document.textKey = await hashText(extractedText);
    document.status = document.textKey ? "Scanned" : "Hash checked";
  } catch (error) {
    document.status = "Hash checked";
    document.error = error instanceof Error ? error.message : "Could not read this file.";
  }
}

async function hashBuffer(buffer) {
  const digest = await crypto.subtle.digest("SHA-256", buffer);
  return Array.from(new Uint8Array(digest))
    .map((byte) => byte.toString(16).padStart(2, "0"))
    .join("");
}

async function hashText(text) {
  const normalized = normalizeText(text);
  if (!normalized) return "";
  return hashBuffer(new TextEncoder().encode(normalized));
}

async function extractText(file, buffer) {
  const extension = file.name.split(".").pop().toLowerCase();

  if (extension === "pdf" || file.type === "application/pdf") {
    if (!window.pdfjsLib) throw new Error("PDF text reader did not load");
    const pdf = await window.pdfjsLib.getDocument({ data: new Uint8Array(buffer) }).promise;
    const pageTexts = [];
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber += 1) {
      const page = await pdf.getPage(pageNumber);
      const content = await page.getTextContent();
      pageTexts.push(content.items.map((item) => item.str || "").join(" "));
    }
    return pageTexts.join("\n");
  }

  if (extension === "docx" || file.type === "application/vnd.openxmlformats-officedocument.wordprocessingml.document") {
    if (!window.mammoth) throw new Error("DOCX text reader did not load");
    const result = await window.mammoth.extractRawText({ arrayBuffer: buffer });
    return result.value;
  }

  if (
    extension === "txt" ||
    extension === "md" ||
    extension === "csv" ||
    extension === "html" ||
    extension === "htm" ||
    file.type.startsWith("text/")
  ) {
    const contents = new TextDecoder().decode(buffer);
    if (extension === "html" || extension === "htm" || file.type === "text/html") {
      return new DOMParser().parseFromString(contents, "text/html").body.textContent || "";
    }
    return contents;
  }

  return "";
}

function normalizeText(text) {
  return text
    .normalize("NFKC")
    .replace(/\u00ad/g, "")
    .replace(/\s+/g, " ")
    .trim()
    .toLocaleLowerCase();
}

function findDuplicateGroups() {
  const parent = documents.map((_, index) => index);
  const find = (index) => {
    if (parent[index] !== index) parent[index] = find(parent[index]);
    return parent[index];
  };
  const union = (left, right) => {
    const leftRoot = find(left);
    const rightRoot = find(right);
    if (leftRoot !== rightRoot) parent[rightRoot] = leftRoot;
  };
  const seenHashes = new Map();
  const seenText = new Map();

  documents.forEach((document, index) => {
    if (document.hash) {
      if (seenHashes.has(document.hash)) union(index, seenHashes.get(document.hash));
      else seenHashes.set(document.hash, index);
    }
    if (document.textKey) {
      if (seenText.has(document.textKey)) union(index, seenText.get(document.textKey));
      else seenText.set(document.textKey, index);
    }
  });

  const groups = new Map();
  documents.forEach((document, index) => {
    const root = find(index);
    if (!groups.has(root)) groups.set(root, []);
    groups.get(root).push(document);
  });
  return Array.from(groups.values()).filter((group) => group.length > 1);
}

function renderResults() {
  const duplicateGroups = findDuplicateGroups();
  const duplicateCount = duplicateGroups.reduce((total, group) => total + group.length, 0);
  resultsList.replaceChildren();
  emptyState.hidden = documents.length > 0;
  clearButton.disabled = documents.length === 0 || scanInProgress;

  if (documents.length === 0) {
    resultsSummary.textContent = "Add files above to get started.";
    return;
  }

  const processingCount = documents.filter((document) =>
    document.status === "Queued" || document.status === "Reading text…"
  ).length;
  const summary = `${documents.length} ${documents.length === 1 ? "file" : "files"} scanned`;
  resultsSummary.textContent = processingCount ? `${summary} · checking ${processingCount}…` : summary;

  if (!duplicateGroups.length) {
    if (processingCount) return;
    const message = document.createElement("p");
    message.className = "unique-message";
    message.textContent = "No duplicates found. Your files are all unique based on the content we could check.";
    resultsList.append(message);
    return;
  }

  duplicateGroups.forEach((group) => {
    const exactMatch = group.some((document, index) =>
      group.slice(index + 1).some((other) => document.hash && document.hash === other.hash)
    );
    const section = document.createElement("section");
    section.className = "result-group";

    const heading = document.createElement("div");
    heading.className = "group-heading";

    const title = document.createElement("div");
    title.className = "group-title";
    const icon = document.createElement("span");
    icon.className = "duplicate-icon";
    icon.setAttribute("aria-hidden", "true");
    icon.textContent = "⧉";
    title.append(icon, document.createTextNode(`${group.length} matching files`));

    const tag = document.createElement("span");
    tag.className = "match-tag";
    tag.textContent = exactMatch ? "Exact match" : "Same text";
    heading.append(title, tag);
    section.append(heading);

    group.forEach((entry) => section.append(createFileRow(entry)));
    resultsList.append(section);
  });

  const uniqueCount = documents.length - duplicateCount;
  if (uniqueCount > 0 && !processingCount) {
    const message = document.createElement("p");
    message.className = "unique-message";
    message.textContent = `${uniqueCount} ${uniqueCount === 1 ? "other file is" : "other files are"} unique.`;
    resultsList.append(message);
  }
}

function createFileRow(entry) {
  const row = document.createElement("div");
  row.className = "file-row";

  const type = document.createElement("span");
  type.className = "file-type";
  type.textContent = getExtension(entry.file.name).slice(0, 4).toUpperCase() || "FILE";

  const info = document.createElement("div");
  info.className = "file-info";

  const name = document.createElement("div");
  name.className = "file-name";
  name.textContent = entry.file.name;
  name.title = entry.file.name;

  const meta = document.createElement("div");
  meta.className = "file-meta";
  meta.textContent = formatFileSize(entry.file.size);
  info.append(name, meta);

  const status = document.createElement("span");
  status.className = entry.status === "Hash unavailable" || entry.error ? "file-status error" : "file-status";
  status.textContent = entry.status === "Hash unavailable" ? entry.status : entry.error ? "Text unavailable" : entry.status;
  if (entry.error) status.title = entry.error;

  row.append(type, info, status);
  return row;
}

function getExtension(filename) {
  const dot = filename.lastIndexOf(".");
  return dot >= 0 ? filename.slice(dot + 1) : "";
}

function formatFileSize(bytes) {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}
