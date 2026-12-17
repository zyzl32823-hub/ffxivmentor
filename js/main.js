/*
 * main.js
 * 页面交互、Excel 文件记忆、职业/副本匹配、记录写入和图片归档。
 */
let selectedFileHandle = null;
let connectionSelectionVersion = 0;
let projectDirectoryHandle = null;
let loadedWorkbookData = null;
let currentWorkbook = null;
let selectedJob = null;
let selectedDuty = null;
let selectedImages = [];
let hasUnsavedChanges = false;
let recordRoleColorEnabled = false;
let dutyTypeRoleMode = "all";
let rouletteRoleMode = "all";
let historyViewMode = localStorage.getItem("ff14-history-view") || "list";
let historySortOrder = localStorage.getItem("ff14-history-sort") || "desc";
let historyRecords = [];
let editingRecordCount = null;
let historyWorkbookCache = null;
let historyRenderGeneration = 0;
let historyRenderTimer = null;
let cardMasonryObserver = null;
let cardMasonryFrame = 0;
let cardMasonryGeneration = 0;

// 横向编号顺序 + 等宽逐列瀑布流。
// 列数由当前容器实际宽度计算，并显式写入 grid-template-columns，
// 避免反复缩放时 auto-fit、旧列定位和异步测量互相竞争，造成卡片宽度不一致。
function updateCardMasonry() {
  const host = $("recordHistory");
  if (!host || !host.classList.contains("card-view")) return;
  const generation = ++cardMasonryGeneration;
  cancelAnimationFrame(cardMasonryFrame);
  cardMasonryFrame = requestAnimationFrame(() => {
    if (generation !== cardMasonryGeneration || !host.isConnected || !host.classList.contains("card-view")) return;
    const cards = Array.from(host.querySelectorAll(":scope > .record-item"));
    if (!cards.length) return;

    const hostRect = host.getBoundingClientRect();
    if (hostRect.width <= 0) return;
    const computed = getComputedStyle(host);
    const paddingX = (parseFloat(computed.paddingLeft) || 0) + (parseFloat(computed.paddingRight) || 0);
    const contentWidth = Math.max(1, host.clientWidth - paddingX);
    const gap = Math.max(0, parseFloat(computed.columnGap) || 14);
    const rowGap = Math.max(0, parseFloat(computed.rowGap) || 12);
    const rowUnit = Math.max(1, parseFloat(computed.gridAutoRows) || 4);
    const minCardWidth = 500;
    const columns = Math.max(1, Math.floor((contentWidth + gap) / (minCardWidth + gap)));

    // 固定显式等宽列，防止隐式网格列或内容最小宽度把个别卡片撑宽。
    host.style.gridTemplateColumns = `repeat(${columns}, minmax(0, 1fr))`;
    host.style.gridAutoFlow = "row";
    cards.forEach((card, index) => {
      card.style.gridColumn = String((index % columns) + 1);
      card.style.gridRow = "auto";
      card.style.gridRowEnd = "auto";
    });

    // 强制浏览器先完成新列宽布局，再按新宽度测量自然高度。
    void host.offsetWidth;
    const nextRowByColumn = Array(columns).fill(1);
    cards.forEach((card, index) => {
      const column = index % columns;
      const height = card.getBoundingClientRect().height;
      const span = Math.max(1, Math.ceil((height + rowGap + 0.5) / (rowUnit + rowGap)));
      const startRow = nextRowByColumn[column];
      card.style.gridRow = `${startRow} / span ${span}`;
      nextRowByColumn[column] = startRow + span;
    });
  });
}
function observeCardMasonry() {
  const host = $("recordHistory");
  if (cardMasonryObserver) cardMasonryObserver.disconnect();
  cardMasonryObserver = null;
  if (!host || !("ResizeObserver" in window)) return;
  cardMasonryObserver = new ResizeObserver(() => updateCardMasonry());
  cardMasonryObserver.observe(host);
  for (const card of host.querySelectorAll(":scope > .record-item")) cardMasonryObserver.observe(card);
}
window.addEventListener("resize", updateCardMasonry, { passive: true });
const imageObjectUrlCache = new Map();
const $ = id => document.getElementById(id);
const DB_NAME = "ff14-duty-manager";
const STORE_NAME = "settings";
const HANDLE_KEY = "excelFileHandle";
const PROJECT_KEY = "projectDirectoryHandle";
const PLUGIN_KEY = "pluginJsonFileHandle";
let insertAtCount = null;

function openHandleDatabase() {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => {
      if (!request.result.objectStoreNames.contains(STORE_NAME)) request.result.createObjectStore(STORE_NAME);
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}
async function saveHandle(key, handle) {
  const db = await openHandleDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).put(handle, key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}
async function getHandle(key) {
  const db = await openHandleDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readonly");
    const request = tx.objectStore(STORE_NAME).get(key);
    request.onsuccess = () => { db.close(); resolve(request.result || null); };
    request.onerror = () => { db.close(); reject(request.error); };
  });
}
async function deleteHandle(key) {
  const db = await openHandleDatabase();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).delete(key);
    tx.oncomplete = () => { db.close(); resolve(); };
    tx.onerror = () => { db.close(); reject(tx.error); };
  });
}

$("chooseProjectButton").addEventListener("click", async () => {
  if (!window.showDirectoryPicker) return alert("请使用最新版 Chrome 或 Edge 打开网页。");
  try {
    const folderHandle = await window.showDirectoryPicker({
      id: "ff14-project-folder", mode: "readwrite",
      ...(projectDirectoryHandle ? { startIn: projectDirectoryHandle } : {})
    });
    if (autoImportBusy) { alert("自动导入正在处理记录，请稍后再切换项目文件夹。"); return; }
    if (hasUnsavedChanges && !confirm("切换项目文件夹会放弃当前尚未保存的修改，确定继续吗？")) return;
    connectionSelectionVersion++;
    stopAutoImportMonitor();
    pluginJsonFileHandle = null;
    autoImportHistory = null;
    autoImportLastFingerprint = "";
    autoImportLastForcedCheckAt = 0;
    await deleteHandle(PLUGIN_KEY);
    projectDirectoryHandle = folderHandle;
    selectedFileHandle = null;
    await saveHandle(PROJECT_KEY, projectDirectoryHandle);
    await deleteHandle(HANDLE_KEY); // 清除旧版本保存的独立 Excel 句柄，避免再次读到旧文件。
    clearImageObjectUrlCache();
    historyRecords = [];
    currentWorkbook = null;
    loadedWorkbookData = null;
    $("projectFolderName").textContent = `项目：${projectDirectoryHandle.name}`;
    const loaded = await loadSelectedWorkbook();
    if (!loaded) throw new Error("项目文件夹已连接，但读取其中 data 文件夹里的 Excel 失败。");
    hasUnsavedChanges = false;
    updateRestoreButton();
  } catch (error) { if (error.name !== "AbortError") showError(error); }
});

$("restoreConnectionButton").addEventListener("click", restoreLastConnection);
$("reloadButton").addEventListener("click", reloadWorkbookSafely);
$("clearCacheButton").addEventListener("click", async () => {
  const button = $("clearCacheButton");
  if (!confirm("清除网页记住的旧 Excel 句柄和当前页面缓存，然后重新读取项目文件夹/data 中的工作簿？不会删除 Excel、图片或备份。")) return;
  button.disabled = true;
  try {
    clearImageObjectUrlCache();
    historyRecords = [];
    currentWorkbook = null;
    loadedWorkbookData = null;
    selectedFileHandle = null;
    await deleteHandle(HANDLE_KEY);
    if (!projectDirectoryHandle) projectDirectoryHandle = await getHandle(PROJECT_KEY);
    if (!projectDirectoryHandle) throw new Error("没有已连接的项目文件夹，请先点击「选择项目文件夹」。");
    const loaded = await loadSelectedWorkbook();
    if (!loaded) throw new Error("清除缓存后重新读取失败，请检查项目/data 中的 Excel。");
    setFormMessage("缓存已清除，已从项目文件夹/data 重新读取 Excel。");
    $("saveStatus").textContent = "已清除缓存并重新读取";
  } catch (error) { showError(error); }
  finally { button.disabled = false; updateRestoreButton(); }
});

// Excel 唯一来源：当前项目文件夹/data/中的工作簿。
// 不保存独立 Excel 文件句柄；每次读写都从项目目录重新取得文件句柄，避免旧句柄指向别处。
async function refreshWorkbookHandle() {
  if (!projectDirectoryHandle) throw new Error("请先选择项目文件夹。");
  let folderPermission = await projectDirectoryHandle.queryPermission({ mode: "readwrite" });
  if (folderPermission !== "granted") folderPermission = await projectDirectoryHandle.requestPermission({ mode: "readwrite" });
  if (folderPermission !== "granted") throw new Error("项目文件夹尚未获得读写授权，请点击恢复连接。");

  let dataDir;
  try { dataDir = await projectDirectoryHandle.getDirectoryHandle("data"); }
  catch (_) { throw new Error("项目文件夹中找不到 data 文件夹。请确认 data 文件夹与 index.html 位于项目目录内。"); }

  // 固定优先使用 duties.xlsx；如果用户给工作簿改了名字，则允许 data 目录中只有一个 .xlsx 文件。
  let handle = null;
  try { handle = await dataDir.getFileHandle("duties.xlsx"); } catch (error) { if (error.name !== "NotFoundError") throw error; }
  if (!handle) {
    const candidates = [];
    for await (const [name, entry] of dataDir.entries()) {
      if (entry.kind === "file" && /\.xlsx$/i.test(name)) candidates.push({ name, handle: entry });
    }
    if (candidates.length === 1) handle = candidates[0].handle;
    else if (candidates.length === 0) throw new Error("data 文件夹中没有 Excel 工作簿（.xlsx）。请将工作簿放入项目文件夹的 data 目录。");
    else throw new Error("data 文件夹中有多份 Excel，无法确定主工作簿。请将要使用的文件命名为 duties.xlsx，其余文件移出 data 文件夹。");
  }
  let permission = await handle.queryPermission({ mode: "readwrite" });
  if (permission !== "granted") permission = await handle.requestPermission({ mode: "readwrite" });
  if (permission !== "granted") throw new Error(`没有获得「${handle.name}」的读写授权。`);
  selectedFileHandle = handle;
  $("fileName").textContent = `Excel：data/${handle.name}`;
  return handle;
}

function isStaleFileError(error) {
  const message = String(error?.message || error || "");
  return error?.name === "InvalidStateError" || /state changed since it was read from disk|cached in an interface object/i.test(message);
}

// File 对象只是某一时刻的快照。Excel 外部保存可能使该快照失效，因此每次失败都重新取句柄和 File。
async function readWorkbookSnapshot() {
  let lastError;
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const handle = await refreshWorkbookHandle();
      let permission = await handle.queryPermission({ mode: "read" });
      if (permission !== "granted") permission = await handle.requestPermission({ mode: "read" });
      if (permission !== "granted") throw new Error("浏览器没有授予 Excel 读取权限。");
      const file = await handle.getFile();
      const bytes = await file.arrayBuffer();
      return { handle, file, bytes, version: { lastModified: file.lastModified, size: file.size } };
    } catch (error) {
      lastError = error;
      if (!isStaleFileError(error) || attempt === 2) break;
      await new Promise(resolve => setTimeout(resolve, 180 * (attempt + 1)));
    }
  }
  if (isStaleFileError(lastError)) {
    throw new Error("Excel 文件刚被外部程序替换或保存，浏览器读到的文件快照已失效。请先关闭 Excel 中的该工作簿，再点一次「重新读取」。");
  }
  throw lastError;
}

// 写入后重新打开文件并逐字节核验，只有磁盘内容确实等于待写入内容才算保存成功。
// XLSX 样式保留：从原始 XLSX 读取 cellXfs 索引，并在保存后的工作表 XML 中恢复样式引用。
function zipReadU16(bytes, offset) { return bytes[offset] | (bytes[offset + 1] << 8); }
function zipReadU32(bytes, offset) { return (bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24)) >>> 0; }
function zipWriteU16(view, offset, value) { view.setUint16(offset, value, true); }
function zipWriteU32(view, offset, value) { view.setUint32(offset, value >>> 0, true); }
function zipFindEndRecord(bytes) {
  const min = Math.max(0, bytes.length - 65557);
  for (let i = bytes.length - 22; i >= min; i--) if (zipReadU32(bytes, i) === 0x06054b50) return i;
  throw new Error("Excel 压缩包目录损坏，无法保留单元格样式。");
}
function zipParse(bytesLike) {
  const bytes = bytesLike instanceof Uint8Array ? bytesLike : new Uint8Array(bytesLike);
  const end = zipFindEndRecord(bytes), count = zipReadU16(bytes, end + 10), centralSize = zipReadU32(bytes, end + 12), centralOffset = zipReadU32(bytes, end + 16);
  if (count === 0xffff || centralSize === 0xffffffff || centralOffset === 0xffffffff) throw new Error("暂不支持超过 4GB 的 Excel 文件。");
  const decoder = new TextDecoder(); const entries = new Map(); let p = centralOffset;
  for (let i = 0; i < count; i++) {
    if (zipReadU32(bytes, p) !== 0x02014b50) throw new Error("Excel 压缩包目录条目无效。");
    const flags = zipReadU16(bytes, p + 8), method = zipReadU16(bytes, p + 10), time = zipReadU16(bytes, p + 12), date = zipReadU16(bytes, p + 14);
    const crc = zipReadU32(bytes, p + 16), compressedSize = zipReadU32(bytes, p + 20), size = zipReadU32(bytes, p + 24);
    const nameLength = zipReadU16(bytes, p + 28), extraLength = zipReadU16(bytes, p + 30), commentLength = zipReadU16(bytes, p + 32), localOffset = zipReadU32(bytes, p + 42);
    if (compressedSize === 0xffffffff || size === 0xffffffff || localOffset === 0xffffffff) throw new Error("暂不支持 ZIP64 格式的 Excel 文件。");
    const nameBytes = bytes.slice(p + 46, p + 46 + nameLength), name = decoder.decode(nameBytes);
    if (zipReadU32(bytes, localOffset) !== 0x04034b50) throw new Error("Excel 压缩包文件头无效。");
    const localNameLength = zipReadU16(bytes, localOffset + 26), localExtraLength = zipReadU16(bytes, localOffset + 28);
    const dataStart = localOffset + 30 + localNameLength + localExtraLength;
    entries.set(name, {name, nameBytes, flags, method, time, date, crc, compressedSize, size, compressed: bytes.slice(dataStart, dataStart + compressedSize)});
    p += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}
async function zipInflate(entry) {
  if (entry.method === 0) return entry.compressed.slice();
  if (entry.method !== 8) throw new Error(`Excel 使用了暂不支持的 ZIP 压缩方式：${entry.method}`);
  if (typeof DecompressionStream === "undefined") throw new Error("当前浏览器不支持 XLSX 样式保留所需的解压功能，请使用最新版 Chrome 或 Edge。");
  const stream = new Blob([entry.compressed]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
async function zipDeflate(bytes) {
  if (typeof CompressionStream === "undefined") throw new Error("当前浏览器不支持 XLSX 样式保留所需的压缩功能，请使用最新版 Chrome 或 Edge。");
  const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
let zipCrcTable;
function zipCrc32(bytes) {
  if (!zipCrcTable) { zipCrcTable = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1); zipCrcTable[n] = c >>> 0; } }
  let crc = 0xffffffff; for (const b of bytes) crc = zipCrcTable[(crc ^ b) & 255] ^ (crc >>> 8); return (crc ^ 0xffffffff) >>> 0;
}
async function zipBuild(entries) {
  const localParts = [], centralParts = []; let offset = 0;
  for (const entry of entries.values()) {
    const name = entry.nameBytes || new TextEncoder().encode(entry.name), data = entry.replacementBytes;
    let method = entry.method, compressed = entry.compressed, size = entry.size, crc = entry.crc;
    if (data) { compressed = await zipDeflate(data); method = 8; size = data.length; crc = zipCrc32(data); }
    const local = new Uint8Array(30 + name.length + compressed.length), lv = new DataView(local.buffer);
    zipWriteU32(lv, 0, 0x04034b50); zipWriteU16(lv, 4, 20); zipWriteU16(lv, 6, 0x0800); zipWriteU16(lv, 8, method);
    zipWriteU16(lv, 10, entry.time || 0); zipWriteU16(lv, 12, entry.date || 0); zipWriteU32(lv, 14, crc); zipWriteU32(lv, 18, compressed.length); zipWriteU32(lv, 22, size);
    zipWriteU16(lv, 26, name.length); zipWriteU16(lv, 28, 0); local.set(name, 30); local.set(compressed, 30 + name.length); localParts.push(local);
    const central = new Uint8Array(46 + name.length), cv = new DataView(central.buffer);
    zipWriteU32(cv, 0, 0x02014b50); zipWriteU16(cv, 4, 20); zipWriteU16(cv, 6, 20); zipWriteU16(cv, 8, 0x0800); zipWriteU16(cv, 10, method);
    zipWriteU16(cv, 12, entry.time || 0); zipWriteU16(cv, 14, entry.date || 0); zipWriteU32(cv, 16, crc); zipWriteU32(cv, 20, compressed.length); zipWriteU32(cv, 24, size);
    zipWriteU16(cv, 28, name.length); zipWriteU16(cv, 30, 0); zipWriteU16(cv, 32, 0); zipWriteU16(cv, 34, 0); zipWriteU16(cv, 36, 0); zipWriteU32(cv, 38, 0); zipWriteU32(cv, 42, offset); central.set(name, 46); centralParts.push(central);
    offset += local.length;
  }
  const centralSize = centralParts.reduce((n, p) => n + p.length, 0), end = new Uint8Array(22), ev = new DataView(end.buffer);
  zipWriteU32(ev, 0, 0x06054b50); zipWriteU16(ev, 4, 0); zipWriteU16(ev, 6, 0); zipWriteU16(ev, 8, entries.size); zipWriteU16(ev, 10, entries.size); zipWriteU32(ev, 12, centralSize); zipWriteU32(ev, 16, offset); zipWriteU16(ev, 20, 0);
  const total = offset + centralSize + end.length, result = new Uint8Array(total); let pos = 0;
  for (const part of localParts) { result.set(part, pos); pos += part.length; }
  for (const part of centralParts) { result.set(part, pos); pos += part.length; }
  result.set(end, pos); return result;
}
function xmlAttr(tag, name) {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const match = tag.match(new RegExp(`(?:^|\\s)${escaped}=["']([^"']*)["']`));
  return match ? match[1] : null;
}
function sheetPartPaths(entries, bytes) {
  const decoder = new TextDecoder();
  const workbookXml = decoder.decode(bytes.get("xl/workbook.xml"));
  const relsXml = decoder.decode(bytes.get("xl/_rels/workbook.xml.rels"));
  const relationships = new Map();
  for (const match of relsXml.matchAll(/<Relationship\b[^>]*\/?\s*>/g)) {
    const id = xmlAttr(match[0], "Id"), target = xmlAttr(match[0], "Target");
    if (!id || !target) continue;
    let path = target.replace(/^\//, "");
    if (!path.startsWith("xl/")) path = `xl/${path.replace(/^\.\//, "")}`;
    const parts = [];
    for (const part of path.split("/")) { if (part === "..") parts.pop(); else if (part !== ".") parts.push(part); }
    relationships.set(id, parts.join("/"));
  }
  const result = [];
  for (const match of workbookXml.matchAll(/<sheet\b[^>]*\/?\s*>/g)) {
    const tag = match[0], name = xmlAttr(tag, "name"), relId = xmlAttr(tag, "r:id");
    const path = relationships.get(relId);
    if (name && path) result.push({name, path});
  }
  return result;
}
function extractSheetData(xml) {
  const match = xml.match(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/);
  if (!match) throw new Error("工作表缺少有效的 sheetData 区域。");
  return match[0];
}
function parseSheetRows(sheetData) {
  const rows = new Map();
  for (const match of sheetData.matchAll(/<row\b[^>]*>[\s\S]*?<\/row>|<row\b[^>]*\/>/g)) {
    const tag = match[0], rowNo = Number(xmlAttr(tag, "r"));
    if (!Number.isInteger(rowNo) || rowNo < 1) continue;
    const cells = [...tag.matchAll(/<c\b[^>]*(?:\/>|>[\s\S]*?<\/c>)/g)].map(m => m[0]);
    rows.set(rowNo, {tag, cells});
  }
  return rows;
}
function cellHasPayload(cellTag) { return /<(?:v|is|f)\b/.test(cellTag); }
function workbookCellSignature(cell) {
  if (!cell) return null;
  return JSON.stringify([cell.t ?? null, cell.v ?? null, cell.f ?? null]);
}
function setCellAddress(cellTag, address) {
  return cellTag.replace(/^<c\b[^>]*>/, openTag => openTag.replace(/\br=["'][^"']*["']/, `r="${address}"`));
}
function mergeRowAttributes(originalTag, generatedTag) {
  const originalOpen = originalTag.match(/^<row\b[^>]*>/)?.[0] || "<row>";
  const generatedOpen = generatedTag.match(/^<row\b[^>]*>/)?.[0] || "<row>";
  const generatedNames = new Set([...generatedOpen.matchAll(/([A-Za-z_:][\w:.-]*)=["'][^"']*["']/g)].map(match => match[1]));
  const missing = [...originalOpen.matchAll(/([A-Za-z_:][\w:.-]*)=(["'][^"']*["'])/g)]
    .filter(match => !generatedNames.has(match[1]) && match[1] !== "r")
    .map(match => ` ${match[1]}=${match[2]}`).join("");
  return generatedOpen.replace(/>$/, `${missing}>`);
}
function cellColumnNumber(address) { return columnIndexFromAddress(address) + 1; }
function setCellStyle(cellTag, styleId) {
  return cellTag.replace(/^<c\b[^>]*>/, startTag => {
    const without = startTag.replace(/\s+s=["'][^"']*["']/g, "");
    return styleId ? without.replace(/\s*\/>$/, ` s="${styleId}"/>`).replace(/>$/, ` s="${styleId}">`) : without;
  });
}
function mergeOriginalBlankStyledCells(originalData, generatedData, workbook, sheetName, originalMap, originalAddresses) {
  const originalRows = parseSheetRows(originalData), generatedRows = parseSheetRows(generatedData);
  const sheet = workbook.Sheets[sheetName] || {}, originalCellTags = new Map();
  for (const row of originalRows.values()) for (const cellTag of row.cells) {
    const address = xmlAttr(cellTag, "r"); if (address) originalCellTags.set(address, cellTag);
  }
  const styleCandidates = new Map();
  for (const [rowNo, row] of originalRows) {
    for (const cellTag of row.cells) {
      const address = xmlAttr(cellTag, "r"), styleId = Number(xmlAttr(cellTag, "s") || 0);
      if (!address || !styleId || rowNo <= 1 || !cellHasPayload(cellTag)) continue;
      const col = cellColumnNumber(address);
      if (!styleCandidates.has(col)) styleCandidates.set(col, []);
      styleCandidates.get(col).push({row:rowNo, styleId});
    }
  }
  for (const candidates of styleCandidates.values()) candidates.sort((a,b)=>a.row-b.row);
  for (const [rowNo, row] of generatedRows) {
    row.cells = row.cells.map(cellTag => {
      const address = xmlAttr(cellTag, "r");
      if (!address) return cellTag;
      const currentCell = sheet[address];
      const originAddress = currentCell?.__ffxivOriginAddress;
      const originalCellTag = originAddress ? originalCellTags.get(originAddress) : null;
      if (originalCellTag && currentCell.__ffxivOriginalCellSignature === workbookCellSignature(currentCell)) {
        return setCellAddress(originalCellTag, address);
      }
      const hasCapturedStyle = Object.prototype.hasOwnProperty.call(currentCell || {}, "__ffxivStyleId");
      let styleId = hasCapturedStyle ? Number(sheet[address].__ffxivStyleId) : Number(originalMap[address] || 0);
      if (!hasCapturedStyle && !styleId && !originalAddresses.has(address)) {
        const candidates = styleCandidates.get(cellColumnNumber(address)) || [];
        const before = candidates.filter(item => item.row <= rowNo);
        styleId = before.length ? before[before.length-1].styleId : (candidates[0]?.styleId || 0);
      }
      return setCellStyle(cellTag, styleId);
    });
  }
  // SheetJS 不会写出原工作簿中纯格式、无值的单元格；将它们补回 sheetData。
  for (const [rowNo, row] of generatedRows) {
    const originalRow = originalRows.get(rowNo);
    if (originalRow) row.tag = mergeRowAttributes(originalRow.tag, row.tag);
  }
  for (const [rowNo, row] of originalRows) {
    const styledCells = row.cells.filter(cellTag => {
      const address = xmlAttr(cellTag, "r"), styleId = xmlAttr(cellTag, "s");
      return address && styleId != null && Number(styleId) > 0;
    });
    if (!styledCells.length) continue;
    let target = generatedRows.get(rowNo);
    if (!target) {
      const openTag = row.tag.match(/^<row\b[^>]*>/)?.[0] || `<row r="${rowNo}">`;
      target = {tag:openTag, cells:[]}; generatedRows.set(rowNo, target);
    }
    const existing = new Set(target.cells.map(cellTag => xmlAttr(cellTag, "r")));
    for (const cellTag of styledCells) {
      const address = xmlAttr(cellTag, "r");
      if (!existing.has(address)) target.cells.push(`<c r="${address}" s="${xmlAttr(cellTag, "s")}"/>`);
    }
  }
  const rowXml = [...generatedRows.entries()].sort((a,b)=>a[0]-b[0]).map(([rowNo,row]) => {
    const cells = row.cells.sort((a,b)=>cellColumnNumber(xmlAttr(a,"r")||"A1")-cellColumnNumber(xmlAttr(b,"r")||"A1"));
    const openTag = row.tag.match(/^<row\b[^>]*>/)?.[0] || `<row r="${rowNo}">`;
    return `${openTag.replace(/\s*\/>$/, ">")}${cells.join("")}</row>`;
  }).join("");
  return `<sheetData>${rowXml}</sheetData>`;
}
function workbookSheetCellSignature(sheet) {
  const cells = Object.keys(sheet || {}).filter(address => /^[A-Z]+[0-9]+$/.test(address)).sort();
  return JSON.stringify(cells.map(address => {
    const cell = sheet[address] || {};
    return [address, cell.t ?? null, cell.v ?? null, cell.f ?? null];
  }));
}
async function captureWorkbookCellStyles(workbook, originalBytes) {
  const entries = zipParse(originalBytes), decoder = new TextDecoder(), maps = {}, signatures = {}, cellAddresses = {};
  for (const sheetName of workbook.SheetNames) signatures[sheetName] = workbookSheetCellSignature(workbook.Sheets[sheetName]);
  const allBytes = new Map();
  for (const [name, entry] of entries) allBytes.set(name, await zipInflate(entry));
  const sheetParts = sheetPartPaths(entries, allBytes);
  for (const {name:sheetName, path} of sheetParts) {
    const entry = entries.get(path); if (!entry) continue;
    const xml = decoder.decode(await zipInflate(entry)), map = maps[sheetName] = {}, addresses = cellAddresses[sheetName] = new Set();
    for (const match of xml.matchAll(/<c\b[^>]*>/g)) {
      const address = xmlAttr(match[0], "r"), style = xmlAttr(match[0], "s");
      if (!address) continue;
      addresses.add(address);
      const id = Number(style || 0);
      if (id > 0) map[address] = id;
      const cell = workbook.Sheets[sheetName]?.[address];
      if (cell) {
        cell.__ffxivStyleId = id;
        cell.__ffxivOriginAddress = address;
        cell.__ffxivOriginalCellSignature = workbookCellSignature(cell);
      }
    }
  }
  return {entries, maps, sheetParts, signatures, cellAddresses};
}
function columnIndexFromAddress(address) {
  const letters = address.match(/^[A-Z]+/i)?.[0]?.toUpperCase() || "A";
  let n=0; for (const ch of letters) n=n*26+ch.charCodeAt(0)-64; return n-1;
}
async function restoreWorkbookCellStyles(outputBytes, styleSnapshot, workbook) {
  if (!styleSnapshot?.entries) return outputBytes;
  const originalEntries = styleSnapshot.entries;
  const outputEntries = zipParse(outputBytes), decoder = new TextDecoder(), encoder = new TextEncoder();
  const outputBytesMap = new Map();
  for (const [name, entry] of outputEntries) outputBytesMap.set(name, await zipInflate(entry));
  const outputParts = sheetPartPaths(outputEntries, outputBytesMap);
  const changedSheets = new Set();
  for (let i=0; i<workbook.SheetNames.length; i++) {
    const sheetName = workbook.SheetNames[i];
    if (workbookSheetCellSignature(workbook.Sheets[sheetName]) === styleSnapshot.signatures?.[sheetName]) continue;
    changedSheets.add(sheetName);
    const originalPart = styleSnapshot.sheetParts.find(part => part.name === sheetName);
    const outputPart = outputParts.find(part => part.name === sheetName) || outputParts[i];
    if (!originalPart || !outputPart) continue;
    const originalEntry = originalEntries.get(originalPart.path), outputEntry = outputEntries.get(outputPart.path);
    if (!originalEntry || !outputEntry) continue;
    const originalXml = decoder.decode(await zipInflate(originalEntry));
    const outputXml = decoder.decode(await zipInflate(outputEntry));
    const originalData = extractSheetData(originalXml), generatedData = extractSheetData(outputXml);
    const mergedData = mergeOriginalBlankStyledCells(originalData, generatedData, workbook, sheetName, styleSnapshot.maps[sheetName] || {}, styleSnapshot.cellAddresses?.[sheetName] || new Set());
    let mergedXml = originalXml.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, mergedData);
    const ref = workbook.Sheets[sheetName]?.["!ref"];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      for (const address of Object.keys(styleSnapshot.maps[sheetName] || {})) {
        const cell = XLSX.utils.decode_cell(address);
        range.s.r = Math.min(range.s.r, cell.r); range.s.c = Math.min(range.s.c, cell.c);
        range.e.r = Math.max(range.e.r, cell.r); range.e.c = Math.max(range.e.c, cell.c);
      }
      const fullRef = XLSX.utils.encode_range(range);
      mergedXml = mergedXml.replace(/<dimension\b[^>]*\bref=["'][^"']*["'][^>]*\/?\s*>/, tag => tag.replace(/\bref=["'][^"']*["']/, `ref="${fullRef}"`));
    }
    originalEntry.replacementBytes = encoder.encode(mergedXml);
  }
  // 如果 Records 使用 Excel 表格（Table），新增记录超出原表格范围时同步扩展表格引用。
  const recordsPart = styleSnapshot.sheetParts.find(part => part.name === "Records");
  const recordsSheet = workbook.Sheets["Records"];
  if (recordsPart && recordsSheet && changedSheets.has("Records")) {
    const relationPath = recordsPart.path.replace(/^xl\/worksheets\//, "xl/worksheets/_rels/") + ".rels";
    const relationEntry = originalEntries.get(relationPath);
    if (relationEntry) {
      const relationXml = decoder.decode(await zipInflate(relationEntry));
      const recordInfo = getRecordSheet(workbook);
      const lastDataRow = findLastDataRow(recordsSheet, Object.values(recordInfo.indexes), 0) + 1;
      for (const match of relationXml.matchAll(/<Relationship\b[^>]*\/?\s*>/g)) {
        const target = xmlAttr(match[0], "Target");
        if (!target || !/table/i.test(target)) continue;
        let tablePath = target.startsWith("/") ? target.replace(/^\//, "") : `xl/worksheets/${target}`;
        const parts = [];
        for (const part of tablePath.split("/")) { if (part === "..") parts.pop(); else if (part !== ".") parts.push(part); }
        tablePath = parts.join("/");
        const tableEntry = originalEntries.get(tablePath); if (!tableEntry) continue;
        let tableXml = decoder.decode(await zipInflate(tableEntry));
        const tableTag = tableXml.match(/<table\b[^>]*>/)?.[0];
        const tableRef = tableTag && xmlAttr(tableTag, "ref");
        if (!tableRef) continue;
        const tableRange = XLSX.utils.decode_range(tableRef);
        if (lastDataRow <= tableRange.e.r + 1) continue;
        tableRange.e.r = lastDataRow - 1;
        const expandedRef = XLSX.utils.encode_range(tableRange);
        tableXml = tableXml.replace(/(<table\b[^>]*\bref=["'])[^"']+(["'])/, `$1${expandedRef}$2`);
        tableXml = tableXml.replace(/(<autoFilter\b[^>]*\bref=["'])[^"']+(["'])/, `$1${expandedRef}$2`);
        tableEntry.replacementBytes = encoder.encode(tableXml);
      }
    }
  }
  return zipBuild(originalEntries);
}
function byteArraysEqual(left, right) {
  const a = new Uint8Array(left), b = new Uint8Array(right);
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

async function writeWorkbookBytes(output, sourceSnapshot, styleSnapshot, workbook) {
  // 以原始 XLSX 为底稿，只替换发生数据变化的工作表 sheetData；保留样式表、条件格式、表格、验证规则和其他元数据。
  output = await restoreWorkbookCellStyles(output, styleSnapshot, workbook);
  // 每次保存都重新从项目/data 目录取得句柄，不复用旧的 Excel 文件句柄。
  const targetHandle = await refreshWorkbookHandle();
  const latestSnapshot = await readWorkbookSnapshot();
  if (sourceSnapshot?.bytes && !byteArraysEqual(latestSnapshot.bytes, sourceSnapshot.bytes)) {
    throw new Error("data 文件夹中的 Excel 在网页读取后发生了变化。本次没有覆盖文件，请重新读取后再保存。");
  }

  // 完整覆盖整个 XLSX 文件，不做局部写入；close() 完成后再从同一路径重新取句柄核验。
  const writable = await targetHandle.createWritable({ keepExistingData: false });
  try {
    await writable.write(new Uint8Array(output));
    await writable.truncate(output.byteLength);
    await writable.close();
  } catch (error) {
    try { await writable.abort(); } catch (_) {}
    throw error;
  }

  const verifiedSnapshot = await readWorkbookSnapshot();
  if (!byteArraysEqual(verifiedSnapshot.bytes, output)) {
    throw new Error(`强制写入后核验失败：data/${verifiedSnapshot.file.name} 的磁盘内容与待写入内容不一致。`);
  }
  try {
    const checkWorkbook = XLSX.read(verifiedSnapshot.bytes, { type: "array", cellDates: true });
    const { rows } = getRecordSheet(checkWorkbook);
    if (!Array.isArray(rows)) throw new Error("Records 工作表无法读取。");
  } catch (error) {
    throw new Error(`写入后的 Excel 无法重新解析：${error.message || error}`);
  }
  selectedFileHandle = verifiedSnapshot.handle;
  return verifiedSnapshot;
}

async function reloadWorkbookSafely() {
  if (hasUnsavedChanges) {
    const saveFirst = confirm("当前有未保存修改。\n确定：保存后重新读取；取消：放弃修改并继续重新读取。");
    if (saveFirst) {
      const saved = await saveRecord({ force: true });
      if (!saved) return;
      return; // saveRecord 成功后已经重新读取。
    }
    if (!confirm("确定放弃当前未保存修改并重新读取 Excel 吗？")) return;
    hasUnsavedChanges = false;
  }
  const loaded = await loadSelectedWorkbook();
  if (loaded) {
    hasUnsavedChanges = false;
    $("saveStatus").textContent = "已从磁盘重新读取";
  }
}

function updateRestoreButton() {
  if ($("restoreConnectionButton")) {
    $("restoreConnectionButton").disabled = !projectDirectoryHandle;
  }
}

async function connectFromRememberedProject(requestPermission = false) {
  if (!projectDirectoryHandle) return false;
  let permission = await projectDirectoryHandle.queryPermission({ mode: "readwrite" });
  if (permission !== "granted" && requestPermission) permission = await projectDirectoryHandle.requestPermission({ mode: "readwrite" });
  if (permission !== "granted") return false;
  const loaded = await loadSelectedWorkbook();
  if (!loaded) return false;
  $("projectFolderName").textContent = `项目：${projectDirectoryHandle.name}`;
  return true;
}

async function restoreLastConnection() {
  const button = $("restoreConnectionButton");
  button.disabled = true;
  const oldText = button.textContent;
  button.textContent = "正在恢复……";
  try {
    if (!projectDirectoryHandle) projectDirectoryHandle = await getHandle(PROJECT_KEY);
    if (!projectDirectoryHandle) throw new Error("没有记住项目文件夹，请点击「选择项目文件夹」一次。");
    const connected = await connectFromRememberedProject(true);
    if (!connected) throw new Error("项目文件夹授权未完成。请再点击一次「恢复连接」。");
    setFormMessage("已从项目文件夹的 data 目录重新读取 Excel。");
    $("readStatus").textContent = "已连接";
  } catch (error) { showError(error); }
  finally { button.textContent = oldText; updateRestoreButton(); }
}

(async function restoreHandles() {
  try {
    if (!window.indexedDB) return;
    const startupVersion = connectionSelectionVersion;
    const rememberedProjectHandle = await getHandle(PROJECT_KEY);
    if (connectionSelectionVersion !== startupVersion) return;
    projectDirectoryHandle = rememberedProjectHandle;
    // 清理旧版本保存的独立 Excel 句柄；新版本只认项目目录/data 下的工作簿。
    await deleteHandle(HANDLE_KEY);
    if (connectionSelectionVersion !== startupVersion) return;
    updateRestoreButton();
    if (!projectDirectoryHandle) return;
    $("projectFolderName").textContent = `项目：${projectDirectoryHandle.name}`;
    const permission = await projectDirectoryHandle.queryPermission({ mode: "readwrite" });
    if (connectionSelectionVersion !== startupVersion) return;
    if (permission === "granted") await loadSelectedWorkbook();
    else $("readStatus").textContent = "项目待授权";
  } catch (error) {
    console.warn("恢复项目文件夹失败：", error);
    $("readStatus").textContent = "恢复失败 · 可重试";
    updateRestoreButton();
  }
})();

async function loadSelectedWorkbook() {
  try {
    if (!window.XLSX) throw new Error("没有加载内置 Excel 解析库，请确认 vendor/xlsx.full.min.js 文件完整且未被删除。");
    $("readStatus").textContent = "正在读取…";
    await loadCustomStickers();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const file = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes, { type: "array", cellDates: true });
    currentWorkbook = workbook;
    loadedWorkbookData = parseWorkbook(workbook);
    $("fileName").textContent = `Excel：${file.name}`;
    $("reloadButton").disabled = false;
    renderData(loadedWorkbookData);
    updateNextCount(workbook);
    showModificationReminderIfNeeded();
    await renderRecordHistory(workbook);
    $("readStatus").textContent = `已连接`;
    $("saveStatus").textContent = "无未保存修改";
    updateSaveAvailability();
    await restoreAutoImportForProject();
    return true;
  } catch (error) { showError(error); return false; }
}

function setContentTab(tab) {
  const showStatistics = tab === "statistics";
  $("historySection").hidden = showStatistics;
  $("statisticsSection").hidden = !showStatistics;
  $("recordsTabButton").classList.toggle("active", !showStatistics);
  $("statisticsTabButton").classList.toggle("active", showStatistics);
  $("recordsTabButton").setAttribute("aria-selected", String(!showStatistics));
  $("statisticsTabButton").setAttribute("aria-selected", String(showStatistics));
  localStorage.setItem("ff14-content-tab", tab);
}
$("recordsTabButton").addEventListener("click", () => setContentTab("records"));
$("statisticsTabButton").addEventListener("click", () => setContentTab("statistics"));
// 每次打开网页默认显示以往的导随记录，不沿用上次停留的统计页签。
localStorage.setItem("ff14-content-tab", "records");
setContentTab("records");

function setHistoryView(mode) {
  historyViewMode = mode;
  localStorage.setItem("ff14-history-view", mode);
  // 先更新按钮状态；历史容器的布局类等新内容准备好后再切换，避免旧内容套用新布局。
  $("listViewButton").classList.toggle("active", mode === "list");
  $("cardViewButton").classList.toggle("active", mode === "card");
  $("listViewButton").setAttribute("aria-pressed", String(mode === "list"));
  $("cardViewButton").setAttribute("aria-pressed", String(mode === "card"));
}
$("listViewButton").addEventListener("click", async () => { setHistoryView("list"); if (currentWorkbook) await renderRecordHistory(currentWorkbook); });
$("cardViewButton").addEventListener("click", async () => { setHistoryView("card"); if (currentWorkbook) await renderRecordHistory(currentWorkbook); });

// 双击记录：从事件路径中定位真实记录行，使用 Records 工作表行号作为唯一身份。
// 捕获阶段处理，避免表格内部控件/子节点的事件处理影响列表 -> 卡片切换。
async function handleHistoryRecordDoubleClick(event) {
  const path = typeof event.composedPath === "function" ? event.composedPath() : [event.target];
  const elements = path.filter(node => node instanceof Element);
  if (elements.some(node => node.matches("button, a, input, textarea, select, [contenteditable='true']"))) return;

  const host = $("recordHistory");
  const sourceCard = elements.find(node => node.matches(".record-item"));
  const sourceRow = elements.find(node => node.matches("tr[data-record-row]"));
  const source = historyViewMode === "card" ? sourceCard : sourceRow;
  if (!source || !currentWorkbook) return;

  const rowKey = String(source.dataset.recordRow || "");
  const targetMode = historyViewMode === "list" ? "card" : "list";
  if (!rowKey) return;

  event.preventDefault();
  event.stopPropagation();
  setHistoryView(targetMode);
  await renderRecordHistory(currentWorkbook);

  // 等待替换后的视图完成一次布局，再按同一工作表行号定位目标。
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
  const selector = targetMode === "card" ? ".record-item[data-record-row]" : "tbody tr[data-record-row]";
  const target = Array.from(host.querySelectorAll(selector)).find(item => String(item.dataset.recordRow) === rowKey);
  if (!target) return;
  target.scrollIntoView({ behavior: "auto", block: "center", inline: "nearest" });
  target.classList.remove("record-jump-highlight");
  void target.offsetWidth;
  target.classList.add("record-jump-highlight");
  window.setTimeout(() => target.classList.remove("record-jump-highlight"), 1300);
}
$("recordHistory").addEventListener("dblclick", handleHistoryRecordDoubleClick, true);

function updateHistorySortButton() {
  const button = $("historySortButton");
  if (!button) return;
  button.textContent = historySortOrder === "desc" ? "倒序 ↓" : "正序 ↑";
  button.setAttribute("aria-label", historySortOrder === "desc" ? "当前按次数倒序排列，点击切换为正序" : "当前按次数正序排列，点击切换为倒序");
}
$("historySortButton").addEventListener("click", async () => {
  historySortOrder = historySortOrder === "desc" ? "asc" : "desc";
  localStorage.setItem("ff14-history-sort", historySortOrder);
  updateHistorySortButton();
  if (currentWorkbook) await renderRecordHistory(currentWorkbook);
});
updateHistorySortButton();

function displayRecordDate(value) {
  let y, m, d;
  if (value instanceof Date && !Number.isNaN(value.getTime())) { y=value.getUTCFullYear(); m=value.getUTCMonth()+1; d=value.getUTCDate(); }
  else if (typeof value === "number" && Number.isFinite(value) && window.XLSX) {
    const parsed = XLSX.SSF.parse_date_code(value); if (parsed) { y=parsed.y; m=parsed.m; d=parsed.d; }
  } else {
    const text = String(value ?? "").trim();
    const match = text.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})/);
    if (match) { y=Number(match[1]); m=Number(match[2]); d=Number(match[3]); }
  }
  return y ? `${y}/${String(m).padStart(2,"0")}/${String(d).padStart(2,"0")}` : String(value || "");
}

let viewerImages = [];
let viewerImageIndex = 0;
let viewerZoom = 1;
let viewerPanX = 0;
let viewerPanY = 0;
let viewerDragging = false;
let viewerDragStart = null;
let viewerDidDrag = false;

function applyViewerTransform() {
  const image = $("imageViewerImage");
  image.style.transform = `translate(${viewerPanX}px, ${viewerPanY}px) scale(${viewerZoom})`;
  image.style.cursor = viewerZoom > 1 ? (viewerDragging ? "grabbing" : "grab") : "zoom-in";
  $("imageZoomOut").disabled = viewerZoom <= 1;
  $("imageZoomIn").disabled = viewerZoom >= 5;
}
function setViewerZoom(value) {
  viewerZoom = Math.min(5, Math.max(1, value));
  if (viewerZoom === 1) { viewerPanX = 0; viewerPanY = 0; }
  applyViewerTransform();
}
function showViewerImage(index) {
  if (!viewerImages.length) return;
  viewerImageIndex = (index + viewerImages.length) % viewerImages.length;
  $("imageViewerImage").src = viewerImages[viewerImageIndex];
  $("imageViewerIndex").textContent = `${viewerImageIndex + 1} / ${viewerImages.length}`;
  $("imageViewerPrev").hidden = viewerImages.length <= 1;
  $("imageViewerNext").hidden = viewerImages.length <= 1;
  setViewerZoom(1);
}
function openImageViewer(images, index = 0) {
  viewerImages = Array.isArray(images) ? images : [images];
  if (!viewerImages.length) return;
  const viewer = $("imageViewer");
  viewer.hidden = false;
  document.body.classList.add("image-viewer-open");
  showViewerImage(index);
}
function closeImageViewer() {
  $("imageViewer").hidden = true;
  $("imageViewerImage").removeAttribute("src");
  $("imageViewerImage").style.transform = "";
  viewerImages = [];
  document.body.classList.remove("image-viewer-open");
}
$("closeImageViewer").addEventListener("click", closeImageViewer);
$("imageViewerPrev").addEventListener("click", () => showViewerImage(viewerImageIndex - 1));
$("imageViewerNext").addEventListener("click", () => showViewerImage(viewerImageIndex + 1));
$("imageZoomIn").addEventListener("click", () => setViewerZoom(viewerZoom + 0.5));
$("imageZoomOut").addEventListener("click", () => setViewerZoom(viewerZoom - 0.5));
$("imageZoomReset").addEventListener("click", () => setViewerZoom(1));
$("imageViewer").addEventListener("click", event => { if (event.target === $("imageViewer") || event.target.classList.contains("image-viewer-stage")) closeImageViewer(); });
$("imageViewerImage").addEventListener("click", event => {
  event.stopPropagation();
  if (viewerDidDrag) { viewerDidDrag = false; return; }
  if (viewerZoom === 1) setViewerZoom(2);
  else setViewerZoom(1);
});
$("imageViewer").addEventListener("wheel", event => {
  if ($("imageViewer").hidden) return;
  event.preventDefault();
  setViewerZoom(viewerZoom + (event.deltaY < 0 ? 0.25 : -0.25));
}, { passive: false });
$("imageViewerImage").addEventListener("pointerdown", event => {
  if (viewerZoom <= 1) return;
  viewerDragging = true;
  viewerDidDrag = false;
  viewerDragStart = { x: event.clientX - viewerPanX, y: event.clientY - viewerPanY, pointerX: event.clientX, pointerY: event.clientY };
  event.currentTarget.setPointerCapture(event.pointerId);
  applyViewerTransform();
});
$("imageViewerImage").addEventListener("pointermove", event => {
  if (!viewerDragging || !viewerDragStart) return;
  if (Math.abs(event.clientX - viewerDragStart.pointerX) + Math.abs(event.clientY - viewerDragStart.pointerY) > 3) viewerDidDrag = true;
  viewerPanX = event.clientX - viewerDragStart.x;
  viewerPanY = event.clientY - viewerDragStart.y;
  applyViewerTransform();
});
function stopViewerDrag() { viewerDragging = false; viewerDragStart = null; applyViewerTransform(); }
$("imageViewerImage").addEventListener("pointerup", stopViewerDrag);
$("imageViewerImage").addEventListener("pointercancel", stopViewerDrag);
document.addEventListener("keydown", event => {
  if ($("imageViewer").hidden) return;
  if (event.key === "Escape") closeImageViewer();
  else if (event.key === "ArrowLeft" && viewerImages.length > 1) showViewerImage(viewerImageIndex - 1);
  else if (event.key === "ArrowRight" && viewerImages.length > 1) showViewerImage(viewerImageIndex + 1);
  else if (event.key === "+" || event.key === "=") setViewerZoom(viewerZoom + 0.5);
  else if (event.key === "-") setViewerZoom(viewerZoom - 0.5);
});

function clearImageObjectUrlCache() {
  for (const url of imageObjectUrlCache.values()) URL.revokeObjectURL(url);
  imageObjectUrlCache.clear();
}

async function loadRecordImage(path) {
  if (!projectDirectoryHandle || !path) return null;
  if (imageObjectUrlCache.has(path)) return imageObjectUrlCache.get(path);
  try {
    const parts = String(path).replace(/\\/g,"/").split("/").filter(Boolean);
    let dir = projectDirectoryHandle;
    for (const part of parts.slice(0,-1)) dir = await dir.getDirectoryHandle(part);
    const handle = await dir.getFileHandle(parts[parts.length-1]);
    const file = await handle.getFile();
    const url = URL.createObjectURL(file);
    imageObjectUrlCache.set(path, url);
    return url;
  } catch (_) { return null; }
}


function createRecordGallery(record) {
  const gallery = document.createElement("div");
  gallery.className = "record-gallery";
  // 图片异步填充，不阻塞卡片/列表切换；文字与记录主体先立即呈现。
  Promise.all((record.images || []).map(imageInfo => loadRecordImage(imageInfo.path))).then(loadedImages => {
    const images = loadedImages.filter(Boolean);
    images.forEach((src, index) => {
      const img = document.createElement("img"); img.src = src;
      img.alt = `导随记录图片 ${index + 1}`; img.loading = "lazy"; img.tabIndex = 0;
      img.setAttribute("role", "button"); img.setAttribute("aria-label", `查看第 ${index + 1} 张图片`);
      img.addEventListener("click", () => openImageViewer(images, index));
      img.addEventListener("keydown", event => { if (event.key === "Enter" || event.key === " ") { event.preventDefault(); openImageViewer(images, index); } });
      gallery.appendChild(img);
    });
  });
  return gallery;
}

function populateHistoryFilters() {
  if (!loadedWorkbookData) return;
  const fill = (id, values, firstLabel) => {
    const select = $(id), previous = select.value;
    select.replaceChildren();
    const first = document.createElement("option"); first.value = ""; first.textContent = firstLabel; select.appendChild(first);
    [...new Set(values.filter(Boolean))].forEach(value => {
      const option = document.createElement("option"); option.value = value; option.textContent = value; select.appendChild(option);
    });
    if ([...select.options].some(option => option.value === previous)) select.value = previous;
  };
  fill("filterRole", loadedWorkbookData.jobs.map(job => job.role), "全部职能");
  fill("filterJob", loadedWorkbookData.jobs.map(job => job.name), "全部职业");
  fill("filterDutyType", loadedWorkbookData.duties.map(duty => duty.type), "全部副本类型");
}

function getFilteredHistoryRecords() {
  const role = $("filterRole").value;
  const job = $("filterJob").value;
  const type = $("filterDutyType").value;
  const imagePresence = $("filterImagePresence")?.value || "";
  const keyword = normalizeName($("filterKeyword").value);
  const fromDate = $("filterDateFrom").value.trim();
  const toDate = $("filterDateTo").value.trim();
  const from = fromDate ? parseDateInput(fromDate) : null;
  const to = toDate ? parseDateInput(toDate) : null;
  if ((fromDate && !from) || (toDate && !to)) return [];
  const fromISO = from ? dateToISO(from) : "";
  const toISO = to ? dateToISO(to) : "";
  const hideEmpty = $("hideEmptyRecords")?.checked ?? true;
  return historyRecords.filter(record => {
    if (hideEmpty && !String(record.date || "").trim() && !String(record.job || "").trim() && !String(record.role || "").trim() && !String(record.duty || "").trim() && !String(record.comment || "").trim() && !(record.images || []).length) return false;
    if (role && (role === "未知" ? String(record.role || "").trim() !== "" : record.role !== role)) return false;
    if (job && record.job !== job) return false;
    if (type && record.type !== type) return false;
    if (imagePresence === "with" && !(record.images || []).length) return false;
    if (imagePresence === "without" && (record.images || []).length) return false;
    if (keyword && !normalizeName(`${record.duty || ""} ${record.comment || ""}`).includes(keyword)) return false;
    const dateValue = record.date ? parseDateInput(displayRecordDate(record.date)) : null;
    const date = dateValue ? dateToISO(dateValue) : "";
    if (fromISO && (!date || date < fromISO)) return false;
    if (toISO && (!date || date > toISO)) return false;
    return true;
  });
}

const ROLE_ONLY_OPTIONS = ["坦克", "治疗", "DPS"];
function isRoleOnlyValue(value) {
  return ROLE_ONLY_OPTIONS.find(role => normalizeName(role) === normalizeName(value)) || "";
}
function makeEditMatcher(items, value, label, kind) {
  const wrap = document.createElement("div");
  wrap.className = `edit-match-wrap edit-${kind}-wrap`;
  const input = document.createElement("input");
  input.type = "text";
  input.className = "record-edit-control";
  input.setAttribute("aria-label", label);
  input.value = value || "";
  input.dataset.field = kind;
  input.autocomplete = "off";
  const candidates = document.createElement("div");
  candidates.className = "match-result edit-match-result";
  candidates.hidden = true;
  const source = items;
  const choose = item => {
    input.value = item.name;
    input.dataset.selectedName = item.name;
    candidates.replaceChildren();
    candidates.hidden = true;
  };
  const show = () => renderCandidates(input.value, source, candidates, kind === "job" ? "职业" : "副本", choose);
  input.addEventListener("focus", show);
  input.addEventListener("click", show);
  input.addEventListener("input", () => { delete input.dataset.selectedName; show(); });
  wrap.append(input, candidates);
  return {wrap, input};
}

function uniqueImageFiles(existingFiles, incomingFiles) {
  const result = [...existingFiles];
  for (const file of incomingFiles) {
    if (!file || !String(file.type || "").startsWith("image/")) continue;
    const duplicate = result.some(item => item.name === file.name && item.size === file.size && item.lastModified === file.lastModified);
    if (!duplicate) result.push(file);
  }
  return result;
}

function clipboardEventImageFiles(event) {
  const items = Array.from(event.clipboardData?.items || []);
  return items.filter(item => item.kind === "file" && item.type.startsWith("image/"))
    .map((item, index) => {
      const blob = item.getAsFile();
      if (!blob) return null;
      const extension = (blob.type.split("/")[1] || "png").replace("jpeg", "jpg");
      return new File([blob], `clipboard-image-${Date.now()}-${index + 1}.${extension}`, {type: blob.type, lastModified: Date.now()});
    }).filter(Boolean);
}

function assignFilesToInput(input, files) {
  const transfer = new DataTransfer();
  for (const file of files) transfer.items.add(file);
  input.files = transfer.files;
}

function appendEditorImageFiles(input, status, incomingFiles) {
  const files = uniqueImageFiles(Array.from(input.files || []), incomingFiles);
  assignFilesToInput(input, files);
  status.textContent = files.length ? `已选择 ${files.length} 张图片` : "";
}

function makeRecordEditor(record) {
  const editor = document.createElement("div"); editor.className = "record-editor";
  const dateWrap = document.createElement("div"); dateWrap.className = "edit-date-row";
  const date = document.createElement("input"); date.type = "text"; date.className = "record-edit-control"; date.placeholder = ""; date.value = displayRecordDate(record.date); date.dataset.field = "date";
  const dateButton = document.createElement("button"); dateButton.type = "button"; dateButton.className = "calendar-button edit-calendar-button"; dateButton.title = "选择日期"; dateButton.setAttribute("aria-label", "选择日期");
  dateButton.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="5" width="17" height="16" rx="2" fill="none" stroke="currentColor" stroke-width="1.8"/><path d="M7.5 3v4M16.5 3v4M4 9.5h16" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>';
  const datePicker = document.createElement("input"); datePicker.type = "date"; datePicker.className = "edit-date-picker"; datePicker.tabIndex = -1; datePicker.setAttribute("aria-label", "从日历选择日期");
  dateButton.addEventListener("click", () => { if (datePicker.showPicker) datePicker.showPicker(); else datePicker.click(); });
  const syncEditDateFromPicker = () => {
    if (!datePicker.value) { date.value = ""; return; }
    const [y,m,d] = datePicker.value.split("-");
    date.value = `${y}/${m}/${d}`;
  };
  datePicker.addEventListener("input", syncEditDateFromPicker);
  datePicker.addEventListener("change", syncEditDateFromPicker);
  date.addEventListener("input", () => {
    const parsed = parseDateInput(date.value);
    datePicker.value = parsed ? dateToISO(parsed) : "";
  });
  date.addEventListener("blur", () => {
    const parsed = parseDateInput(date.value);
    if (parsed) { date.value = formatDateText(parsed); datePicker.value = dateToISO(parsed); }
  });
  const initialEditDate = parseDateInput(date.value);
  datePicker.value = initialEditDate ? dateToISO(initialEditDate) : "";
  dateWrap.append(date, dateButton, datePicker);
  const jobMatch = makeEditMatcher(loadedWorkbookData?.jobs || [], record.roleOnly ? record.role : record.job, "职业", "job");
  const dutyMatch = makeEditMatcher(loadedWorkbookData?.duties || [], record.duty, "副本", "duty");
  const comment = document.createElement("div"); comment.className = "record-edit-control comment-editor edit-comment-editor"; comment.contentEditable = "true"; comment.setAttribute("role", "textbox"); comment.setAttribute("aria-multiline", "true"); comment.dataset.field = "comment"; setCommentContent(comment, record.comment || ""); bindStickerEditor(comment);
  comment.addEventListener("paste", event => {
    const files = clipboardEventImageFiles(event);
    if (!files.length) return;
    event.preventDefault();
    appendEditorImageFiles(imageInput, imageStatus, files);
  });
  const dateLabel = document.createElement("label"); dateLabel.textContent = "日期"; dateLabel.appendChild(dateWrap);
  const jobLabel = document.createElement("label"); jobLabel.textContent = "职业"; jobLabel.appendChild(jobMatch.wrap);
  const dutyLabel = document.createElement("label"); dutyLabel.textContent = "副本"; dutyLabel.appendChild(dutyMatch.wrap);
  const commentLabel = document.createElement("div"); commentLabel.className = "edit-comment-label";
  const commentTitle = document.createElement("span"); commentTitle.textContent = "感言"; commentLabel.append(commentTitle);
  const commentWrap = document.createElement("div"); commentWrap.className = "comment-editor-wrap"; commentWrap.append(comment);
  const stickerButton = document.createElement("button"); stickerButton.type = "button"; stickerButton.className = "sticker-trigger"; stickerButton.textContent = "☺"; stickerButton.title = "表情包"; stickerButton.setAttribute("aria-label", "插入表情包"); stickerButton.addEventListener("click", () => openStickerPicker(comment, stickerButton)); commentWrap.append(stickerButton); commentLabel.append(commentWrap);

  const imageControls = document.createElement("div"); imageControls.className = "edit-image-controls";
  const imageLabel = document.createElement("label"); imageLabel.className = "edit-image-label"; imageLabel.textContent = "添加图片";
  const imageInput = document.createElement("input"); imageInput.type = "file"; imageInput.accept = "image/*"; imageInput.multiple = true; imageInput.className = "record-edit-control"; imageInput.dataset.field = "newImages";
  const imageStatus = document.createElement("span"); imageStatus.className = "edit-image-status"; imageStatus.textContent = "";
  imageInput.addEventListener("change", () => { imageStatus.textContent = imageInput.files.length ? `已选择 ${imageInput.files.length} 张图片` : ""; });
  imageLabel.append(imageInput);
  imageControls.append(imageLabel, imageStatus);
  const existingImageRow = document.createElement("div"); existingImageRow.className = "edit-existing-images";
  const existingImageText = document.createElement("span"); existingImageText.textContent = record.images.length ? `已有 ${record.images.length} 张图片` : "没有已上传图片";
  const clearImages = document.createElement("button"); clearImages.type = "button"; clearImages.className = "secondary-button edit-clear-images"; clearImages.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m-9 0 1 13h10l1-13M10 11v5m4-5v5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>'; clearImages.title = "清除已有图片"; clearImages.setAttribute("aria-label", "清除已有图片"); clearImages.dataset.field = "clearImages"; clearImages.dataset.clear = "false"; clearImages.disabled = !record.images.length;
  clearImages.addEventListener("click", () => { const clearing = clearImages.dataset.clear !== "true"; clearImages.dataset.clear = String(clearing); clearImages.innerHTML = clearing ? '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M9 7H4V2M4.5 7A8 8 0 1 1 4 14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>' : '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m-9 0 1 13h10l1-13M10 11v5m4-5v5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>'; clearImages.title = clearing ? "撤销清除" : "清除已有图片"; clearImages.setAttribute("aria-label", clearImages.title); clearImages.classList.toggle("pending-clear", clearing); });
  existingImageRow.append(existingImageText, clearImages);
  editor.append(dateLabel, jobLabel, dutyLabel, commentLabel, imageControls, existingImageRow);
  const actions = document.createElement("div"); actions.className = "record-edit-actions";
  const save = document.createElement("button"); save.type = "button"; save.className = "edit-save-button"; save.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 3.8h13.2L20 6.6v13.6H4z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/><path d="M7 4v6h9V4M7.5 20v-6h9v6" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linejoin="round"/></svg>'; save.title = "保存修改"; save.setAttribute("aria-label", "保存修改"); save.dataset.action = "save-edit"; save.addEventListener("click", () => saveRecordEdit(record, editor));
  const remove = document.createElement("button"); remove.type = "button"; remove.className = "delete-record-button"; remove.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="m6 6 12 12M18 6 6 18" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"/></svg>'; remove.title = "删除此条"; remove.setAttribute("aria-label", "删除此条"); remove.addEventListener("click", () => deleteRecord(record));
  const cancel = document.createElement("button"); cancel.type = "button"; cancel.className = "secondary-button edit-cancel-button"; cancel.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="m7 7 10 10M17 7 7 17" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>'; cancel.title = "取消"; cancel.setAttribute("aria-label", "取消"); cancel.addEventListener("click", () => { editingRecordCount = null; renderRecordHistory(currentWorkbook); });
  actions.append(remove, save, cancel); editor.appendChild(actions);
  return editor;
}

function makeRecordAction(record, editorHost) {
  const button = document.createElement("button");
  button.type = "button";
  button.className = "record-edit-button";
  button.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 16.8V20h3.2L18.9 8.3l-3.2-3.2L4 16.8Z" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/><path d="m14.8 6.1 3.1 3.1M4 20l4.1-.9" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round"/></svg>';
  button.title = record.editing ? "正在编辑" : "编辑记录";
  button.setAttribute("aria-label", button.title);
  button.disabled = Boolean(record.editing);
  button.addEventListener("click", () => { editingRecordCount = String(record.count); renderRecordHistory(currentWorkbook); });
  editorHost.appendChild(button);
}

async function saveRecordEdit(record, editor) {
  const saveButton = editor.querySelector('[data-action="save-edit"]');
  if (saveButton?.disabled) return;
  if (saveButton) { saveButton.disabled = true; saveButton.title = "正在保存……"; }
  const controls = [...editor.querySelectorAll("[data-field]")];
  const valueOf = field => { const control=editor.querySelector(`[data-field="${field}"]`); return field === "comment" ? commentPlainText(control) : (control?.value.trim() || ""); };
  const values = {date:valueOf("date"), job:valueOf("job"), duty:valueOf("duty"), comment:valueOf("comment")};
  let parsedDate = null;
  if (values.date) {
    parsedDate = parseDateInput(values.date);
    if (!parsedDate) { alert("日期格式无法识别或日期不存在。"); if (saveButton) { saveButton.disabled = false; saveButton.title = "保存修改"; } return; }
    values.date = formatDateText(parsedDate);
  }
  const resolveTyped = (raw, items, kind) => {
    if (!raw) return "";
    const candidates = kind === "job" ? [...items, ...ROLE_ONLY_OPTIONS.map(role => ({name:role, roleOnly:true}))] : items;
    const matches = matchName(raw, candidates).matches;
    if (matches.length) return matches[0].item.name;
    return raw;
  };
  values.job = resolveTyped(values.job, loadedWorkbookData?.jobs || [], "job");
  values.duty = resolveTyped(values.duty, loadedWorkbookData?.duties || [], "duty");
  const newImages = editor.querySelector('[data-field="newImages"]')?.files ? Array.from(editor.querySelector('[data-field="newImages"]') .files) : [];
  const clearExistingImages = editor.querySelector('[data-field="clearImages"]')?.dataset.clear === "true";
  let removedImagePaths = [];
  const createdImageNames = [];
  try {
    const {backupDir, imagesDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const file = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes, {type:"array", cellDates:true});
    const styleSnapshot = await captureWorkbookCellStyles(workbook, snapshot.bytes);
    const {sheet, indexes} = getRecordSheet(workbook);
    const recordsRange = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
    let rowIndex = -1;
    for (let r = recordsRange.s.r + 1; r <= recordsRange.e.r; r++) {
      const countCell = sheet[XLSX.utils.encode_cell({r, c:indexes["次数"]})];
      if (countCell && String(countCell.v) === String(record.count)) { rowIndex = r; break; }
    }
    if (rowIndex < 0) throw new Error(`找不到第 ${record.count} 次记录，请重新读取 Excel。`);

    // 编辑后内容与原记录完全一致，且没有新增/清除图片时，视为未发生修改。
    // 必须在 writeBackup 和 XLSX.write 之前判断，避免空保存生成备份或增加提醒计数。
    const cellValue = column => {
      const cell = sheet[XLSX.utils.encode_cell({r:rowIndex, c:column})];
      if (!cell || cell.v == null) return "";
      if (column === indexes["日期"]) return displayRecordDate(cell.v);
      return String(cell.v).trim();
    };
    const unchanged =
      cellValue(indexes["日期"]) === values.date &&
      cellValue(indexes["职业"]) === values.job &&
      cellValue(indexes["副本名"]) === values.duty &&
      cellValue(indexes["感言"]) === values.comment &&
      newImages.length === 0 && !clearExistingImages;
    if (unchanged) {
      editingRecordCount = null;
      await renderRecordHistory(workbook);
      $("saveStatus").textContent = "无未保存修改";
      return true;
    }

    const setValue = (column, value, isDate=false) => {
      const address = XLSX.utils.encode_cell({r:rowIndex, c:column});
      if (value === "") sheet[address] = {t:"s", v:""};
      else if (isDate) sheet[address] = {t:"s", v:formatDateText(value)};
      else sheet[address] = {t:"s", v:value};
    };
    setValue(indexes["日期"], parsedDate || "", Boolean(parsedDate));
    setValue(indexes["职业"], values.job);
    setValue(indexes["副本名"], values.duty);
    setValue(indexes["感言"], values.comment);

    if (newImages.length || clearExistingImages) {
      const imageSheet = getImagesSheet(workbook);
      let existingRows = XLSX.utils.sheet_to_json(imageSheet, {header:1, defval:""});
      const header = existingRows[0] || [];
      const idCol = header.indexOf("记录编号"), pathCol = header.indexOf("图片路径"), orderCol = header.indexOf("排序");
      if (clearExistingImages) {
        removedImagePaths = existingRows.slice(1).filter(row => String(row[idCol]) === String(record.count)).map(row => String(row[pathCol] || "")).filter(Boolean);
        existingRows = [header, ...existingRows.slice(1).filter(row => String(row[idCol]) !== String(record.count))];
        imageSheet["!ref"] = XLSX.utils.encode_range({s:{r:0,c:0},e:{r:Math.max(0,existingRows.length-1),c:Math.max(0,header.length-1)}});
        const rebuilt = XLSX.utils.aoa_to_sheet(existingRows);
        workbook.Sheets["Images"] = rebuilt;
      }
      const targetImageSheet = workbook.Sheets["Images"];
      const currentRows = XLSX.utils.sheet_to_json(targetImageSheet, {header:1, defval:""});
      let order = currentRows.slice(1).filter(row => String(row[idCol]) === String(record.count)).reduce((max,row) => Math.max(max, Number(row[orderCol]) || 0), 0);
      const rowsToAdd = [];
      for (const [index, imageFile] of newImages.entries()) {
        const extension = (imageFile.name.match(/\.[^.]+$/) || [""])[0].toLowerCase();
        const storedName = `${record.count}_${Date.now()}_edit${index+1}_${safeFileName(imageFile.name.replace(/\.[^.]+$/, ""))}${extension}`;
        const imageHandle = await imagesDir.getFileHandle(storedName, {create:true});
        const writable = await imageHandle.createWritable(); await writable.write(imageFile); await writable.close();
        createdImageNames.push(storedName);
        order++;
        const row = []; row[idCol] = record.count; row[pathCol] = `assets/images/${storedName}`; row[orderCol] = order; rowsToAdd.push(row);
      }
      if (rowsToAdd.length) writeRowsAfterLastData(targetImageSheet, rowsToAdd, [idCol, pathCol, orderCol], 0);
    }
    const backupName = await writeBackup(backupDir, file, snapshot.bytes);
    const output = XLSX.write(workbook, {bookType:"xlsx", type:"array", cellDates:true});
    await writeWorkbookBytes(output, snapshot, styleSnapshot, workbook);
    await recordTableModification();
    for (const path of removedImagePaths) { try { await removeProjectFile(path); } catch (cleanupError) { console.warn("图片文件清理失败：", cleanupError); } }
    editingRecordCount = null;
    await loadSelectedWorkbook();
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    return true;
  } catch (error) {
    if (createdImageNames.length && projectDirectoryHandle) { for (const name of createdImageNames) { try { const a=await projectDirectoryHandle.getDirectoryHandle("assets"); const d=await a.getDirectoryHandle("images"); await d.removeEntry(name); } catch (_) {} } }
    alert(`保存修改失败：${error.message || error}`);
  } finally {
    if (saveButton) { saveButton.disabled = false; saveButton.title = "保存修改"; }
  }
}

async function deleteRecord(record) {
  if (!confirm(`确定删除第 ${record.count} 次记录吗？删除后，后续编号会自动前移。`)) return;
  const deletedCount = Number(record.count);
  if (!Number.isFinite(deletedCount)) { alert("记录编号无效，无法删除。"); return; }
  try {
    const {backupDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const file = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes, {type:"array", cellDates:true});
    const styleSnapshot = await captureWorkbookCellStyles(workbook, snapshot.bytes);
    const {sheet, indexes} = getRecordSheet(workbook);
    const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
    let targetRow = -1;
    for (let r = range.s.r + 1; r <= range.e.r; r++) {
      const cell = sheet[XLSX.utils.encode_cell({r, c:indexes["次数"]})];
      if (cell && Number(cell.v) === deletedCount) { targetRow = r; break; }
    }
    if (targetRow < 0) throw new Error(`找不到第 ${deletedCount} 次记录，请重新读取 Excel。`);

    // 删除整行：向上移动后续单元格，保留单元格原有格式与属性。
    for (let r = targetRow; r < range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const targetAddress = XLSX.utils.encode_cell({r, c});
        const sourceAddress = XLSX.utils.encode_cell({r:r+1, c});
        if (sheet[sourceAddress]) sheet[targetAddress] = sheet[sourceAddress];
        else delete sheet[targetAddress];
      }
    }
    for (let c = range.s.c; c <= range.e.c; c++) delete sheet[XLSX.utils.encode_cell({r:range.e.r, c})];
    if (range.e.r > range.s.r + 1) sheet["!ref"] = XLSX.utils.encode_range({s:range.s, e:{r:range.e.r-1, c:range.e.c}});
    else sheet["!ref"] = XLSX.utils.encode_range({s:range.s, e:{r:range.s.r, c:range.e.c}});

    // 按原编号从小到大重新连续编号，并建立旧编号到新编号的映射。
    const updatedRows = XLSX.utils.sheet_to_json(sheet, {header:1, defval:"", raw:true});
    const countEntries = [];
    for (let r = 1; r < updatedRows.length; r++) {
      const cell = sheet[XLSX.utils.encode_cell({r, c:indexes["次数"]})];
      if (!cell || cell.v === "") continue;
      const oldNumber = Number(cell.v);
      if (Number.isFinite(oldNumber)) countEntries.push({cell, oldNumber});
    }
    const sortedOldNumbers = [...new Set(countEntries.map(item => item.oldNumber))].sort((a,b) => a-b);
    const countMap = new Map(sortedOldNumbers.map((oldNumber, index) => [oldNumber, index + 1]));
    for (const item of countEntries) {
      item.cell.v = countMap.get(item.oldNumber);
      item.cell.t = "n";
      delete item.cell.w;
    }

    const imagePathsToDelete = [];
    const imageSheet = workbook.Sheets["Images"];
    if (imageSheet) {
      const imageRows = XLSX.utils.sheet_to_json(imageSheet, {header:1, defval:"", raw:true});
      const headers = imageRows[0] || [];
      const idCol = headers.indexOf("记录编号"), pathCol = headers.indexOf("图片路径");
      if (idCol >= 0) {
        const keptRows = [headers];
        for (const row of imageRows.slice(1)) {
          const oldId = Number(row[idCol]);
          const newId = countMap.get(oldId);
          if (!newId) {
            if (pathCol >= 0 && row[pathCol]) imagePathsToDelete.push(String(row[pathCol]));
            continue;
          }
          row[idCol] = newId;
          keptRows.push(row);
        }
        workbook.Sheets["Images"] = XLSX.utils.aoa_to_sheet(keptRows);
      }
    }

    await writeBackup(backupDir, file, snapshot.bytes);
    const output = XLSX.write(workbook, {bookType:"xlsx", type:"array", cellDates:true});
    await writeWorkbookBytes(output, snapshot, styleSnapshot, workbook);
    await recordTableModification();

    for (const path of imagePathsToDelete) {
      try { await removeProjectFile(path); }
      catch (error) { console.warn("删除记录图片文件失败：", path, error); }
    }
    editingRecordCount = null;
    hasUnsavedChanges = false;
    await loadSelectedWorkbook();
  } catch (error) {
    alert(`删除记录失败：${error.message || error}`);
  }
}

async function removeProjectFile(relativePath) {
  if (!projectDirectoryHandle || !relativePath) return;
  if (imageObjectUrlCache.has(relativePath)) { URL.revokeObjectURL(imageObjectUrlCache.get(relativePath)); imageObjectUrlCache.delete(relativePath); }
  const parts = String(relativePath).replace(/\\/g,"/").split("/").filter(Boolean);
  let dir = projectDirectoryHandle;
  for (const part of parts.slice(0,-1)) dir = await dir.getDirectoryHandle(part);
  await dir.removeEntry(parts[parts.length-1]);
}

async function renderRecordHistory(workbook) {
  const host = $("recordHistory");
  const generation = ++historyRenderGeneration;
  // 只有工作簿对象变化（重新读取/保存后）才重新解析 Excel。
  // 普通筛选、排序和视图切换直接使用内存记录，避免反复解析整本工作簿。
  try {
    if (historyWorkbookCache !== workbook) {
      const { rows, indexes } = getRecordSheet(workbook);
      const imageRowsById = new Map();
      const imageSheet = workbook.Sheets["Images"];
      if (imageSheet) {
        const data = XLSX.utils.sheet_to_json(imageSheet, { header: 1, defval: "", raw: true });
        const headers = data[0] || [];
        const idCol = headers.indexOf("记录编号"), pathCol = headers.indexOf("图片路径"), orderCol = headers.indexOf("排序");
        if (idCol >= 0 && pathCol >= 0) for (const row of data.slice(1)) {
          if (row[idCol] === "" || !row[pathCol]) continue;
          const id = String(row[idCol]);
          if (!imageRowsById.has(id)) imageRowsById.set(id, []);
          imageRowsById.get(id).push({ id, path: String(row[pathCol]), order: Number(row[orderCol]) || 0 });
        }
      }
      const jobsByName = new Map((loadedWorkbookData?.jobs || []).map(x => [normalizeName(x.name), x]));
      const dutiesByName = new Map((loadedWorkbookData?.duties || []).map(x => [normalizeName(x.name), x]));
      historyRecords = rows.slice(1).map((row, rowOffset) => {
        const jobName = row[indexes["职业"]], dutyName = row[indexes["副本名"]];
        const jobInfo = jobsByName.get(normalizeName(jobName)) || {};
        const dutyInfo = dutiesByName.get(normalizeName(dutyName)) || {};
        const roleOnly = isRoleOnlyValue(jobName);
        return {
          // Excel 首行是表头，因此 rows 中的偏移 + 1 就是工作表零基行号。
          recordRow: rowOffset + 1,
          count: row[indexes["次数"]], date: row[indexes["日期"]], job: roleOnly ? "" : jobName,
          role: roleOnly || jobInfo.role || "", roleOnly: Boolean(roleOnly),
          duty: dutyName, level: dutyInfo.level ?? "", type: dutyInfo.type || "", comment: row[indexes["感言"]],
          images: (imageRowsById.get(String(row[indexes["次数"]])) || []).sort((a,b) => a.order-b.order)
        };
      }).filter(r => r.count !== "" && r.count !== undefined && r.count !== null);
      historyWorkbookCache = workbook;
    }
    renderStatistics();

    // 编辑态是界面状态，不放进缓存；每次渲染时更新即可。
    for (const record of historyRecords) record.editing = String(record.count) === editingRecordCount;
    populateHistoryFilters();
    const visibleRecords = getFilteredHistoryRecords();
    visibleRecords.sort((a,b) =>
      (Number(a.count || 0) - Number(b.count || 0)) * (historySortOrder === "asc" ? 1 : -1)
      || a.recordRow - b.recordRow
    );
    // 不在切换视图前等待全部图片预热；记录内容先构建，图片仍由画廊按需读取。
    if (generation !== historyRenderGeneration) return;

    // 先在脱离文档的片段中构建新内容，完成后一次性替换。
    // 筛选/排序过程中旧记录始终留在屏幕上，不再先清空造成页面跳动。
    const fragment = document.createDocumentFragment();
    if (!visibleRecords.length) {
      const empty = document.createElement("p"); empty.className = "empty-history";
      empty.textContent = historyRecords.length ? "没有符合当前筛选条件的记录。" : "还没有导随记录。";
      fragment.appendChild(empty);
    } else if (historyViewMode === "list") {
      const table = document.createElement("table"); table.className = "history-table";
      const colgroup = document.createElement("colgroup");
      ["count", "date", "job", "role", "type", "duty", "level", "comment", "image", "action"].forEach(name => {
        const col = document.createElement("col"); col.className = `col-${name}`; colgroup.appendChild(col);
      });
      table.appendChild(colgroup);
      const thead = document.createElement("thead"), headerRow = document.createElement("tr");
      ["次数","日期","职业","职能","副本类型","副本名称","副本等级","感言","图片","操作"].forEach(label => { const th=document.createElement("th"); th.textContent=label; headerRow.appendChild(th); });
      thead.appendChild(headerRow); table.appendChild(thead);
      const tbody=document.createElement("tbody");
      for (const record of visibleRecords) {
        const tr=document.createElement("tr");
        tr.dataset.recordRow = String(record.recordRow);
        tr.dataset.recordCount = String(record.count);
        tr.dataset.role = record.role || "";
        if (record.editing) {
          const countCell=document.createElement("td"); countCell.className="count-cell"; countCell.textContent=String(record.count); tr.appendChild(countCell);
          const controls=makeRecordEditor(record); controls.classList.add("table-record-editor");
          const editorCell=document.createElement("td"); editorCell.colSpan=9; editorCell.appendChild(controls); tr.appendChild(editorCell);
        } else {
          const values=[String(record.count ?? ""),displayRecordDate(record.date),record.roleOnly ? "-" : (record.job || ""),record.role,record.type,record.duty || "",record.level === "" ? "" : `${record.level}级`,record.comment || ""];
          values.forEach((value,index)=>{ const td=document.createElement("td"); if(index===7)renderCommentContent(td,value); else td.textContent=value; if(index===0)td.className="count-cell"; if(index===1)td.className="date-cell"; if(index===2)td.className="job-cell"; if(index===4)td.className="type-cell"; if(index===5)td.className="duty-cell"; if(index===6)td.className="level-cell"; if(index===7)td.className="comment-cell"; tr.appendChild(td); });
          const imageCell=document.createElement("td"); imageCell.className="image-cell";
          if(record.images.length){ const gallery=createRecordGallery(record); imageCell.appendChild(gallery); } else imageCell.textContent="—";
          tr.appendChild(imageCell);
          const actionCell=document.createElement("td"); actionCell.className="record-action-cell"; makeRecordAction(record, actionCell); tr.appendChild(actionCell);
        }
        tbody.appendChild(tr);
      }
      table.appendChild(tbody); fragment.appendChild(table);
    } else {
      // 卡片使用普通 CSS Grid 行流，不再逐卡片测量高度或运行 ResizeObserver。
      for (const record of visibleRecords) {
        const item=document.createElement("article"); item.className="record-item"; item.dataset.recordRow=String(record.recordRow); item.dataset.recordCount=String(record.count); item.dataset.role=["坦克","治疗","DPS"].includes(record.role) ? record.role : "";
        const top=document.createElement("div"); top.className="record-topline";
        const count=document.createElement("strong"); count.className="record-count"; count.textContent=String(record.count);
        const date=document.createElement("time"); date.className="record-date"; date.textContent=displayRecordDate(record.date); top.append(count,date); item.appendChild(top);
        if (record.editing) item.appendChild(makeRecordEditor(record));
        else {
          const meta=document.createElement("p"); meta.className="record-meta"; meta.textContent=record.roleOnly ? record.role : (record.job ? `${record.job}${record.role ? ` · ${record.role}` : ""}` : (record.role || "—")); item.appendChild(meta);
          const duty=document.createElement("div"); duty.className="card-duty";
          const type=document.createElement("span"); type.className="duty-type"; type.textContent=(record.type || "").trim().slice(0,1);
          const name=document.createElement("strong"); name.className="duty-name"; name.textContent=record.duty || "—";
          const level=document.createElement("span"); level.className="duty-level"; level.textContent=record.level === "" ? "" : `${record.level}级`; duty.append(type,name,level); item.appendChild(duty);
          if(record.comment){const comment=document.createElement("p"); comment.className="record-comment"; renderCommentContent(comment,record.comment); item.appendChild(comment);}
          if(record.images.length){const gallery=createRecordGallery(record); item.appendChild(gallery);}
          const actions=document.createElement("div"); actions.className="card-record-actions"; makeRecordAction(record, actions); item.appendChild(actions);
        }
        fragment.appendChild(item);
      }
    }
    // 若用户在异步图片读取期间又改变了筛选条件，丢弃过期结果。
    if (generation !== historyRenderGeneration) return;
    $("recordTotal").textContent = `显示 ${visibleRecords.length} / ${historyRecords.length} 条记录`;
    host.replaceChildren(fragment);
    host.classList.toggle("card-view", historyViewMode === "card");
    host.classList.toggle("list-view", historyViewMode === "list");
    host.classList.toggle("role-color-enabled", recordRoleColorEnabled);
    setHistoryView(historyViewMode);
    if (historyViewMode === "card") {
      observeCardMasonry();
      updateCardMasonry();
    } else {
      if (cardMasonryObserver) cardMasonryObserver.disconnect();
    }
    updateHistorySortButton();
  } catch (error) {
    if (generation !== historyRenderGeneration) return;
    $("recordTotal").textContent = "记录读取失败";
    const p = document.createElement("p"); p.className = "empty-history"; p.textContent = `无法显示导随记录：${error.message || error}`;
    host.replaceChildren(p);
  }
}

const DUTY_CHART_COLORS = ["#9b765f", "#6f8290", "#a18b5d", "#7d8b70", "#90758d", "#a06f68", "#6f8d89", "#9b895f", "#777d9a", "#9a806f", "#788b62", "#8b7180", "#a18a79", "#6d879f", "#9a9168", "#7b8d83"];
const ROLE_CHART_COLORS = {
  // 同一职能保持统一色相，但职业之间拉开明度与色相差，确保扇区肉眼可辨。
  "坦克": ["#244F78", "#3976A6", "#5B8FB8", "#183F68", "#4B6895", "#287D91", "#718DAF", "#3F5B80", "#4D86A0", "#315F91", "#789BB8", "#205B86"],
  "治疗": ["#326B43", "#55934F", "#79A95D", "#245A50", "#8A9D45", "#3D805F", "#669B79", "#47733A", "#9AAE68", "#28745A", "#6EAA91", "#4F8848"],
  "DPS": ["#873B43", "#B94F50", "#D16D5E", "#71323D", "#A64B67", "#C05B3F", "#934E58", "#D08072", "#7D2937", "#B85D69", "#A94735", "#CE777F"]
};
const MENTOR_ACHIEVEMENTS = [
  { level: 1, target: 10, reward: "无奖励" },
  { level: 2, target: 50, reward: "称号：良师益友" },
  { level: 3, target: 200, reward: "远征航空帽" },
  { level: 4, target: 500, reward: "称号：人生导师" },
  { level: 5, target: 1000, reward: "巨龙单眼镜" },
  { level: 6, target: 2000, reward: "天阳马笛" }
];
function statPercent(value, total) { return total > 0 ? `${(value / total * 100).toFixed(1)}%` : "0.0%"; }
function countByValue(records, getter) {
  const counts = new Map();
  for (const record of records) {
    const raw = String(getter(record) || "未填写").trim() || "未填写";
    counts.set(raw, (counts.get(raw) || 0) + 1);
  }
  return [...counts.entries()].map(([name, count]) => ({ name, count })).sort((a,b) => b.count-a.count || a.name.localeCompare(b.name, "zh-CN"));
}
function chartColor(item, index, kind, records) {
  if (kind === "role") {
    const key = item.name === "DPS" ? "DPS" : item.name;
    const palette = ROLE_CHART_COLORS[key];
    if (palette) return palette[index % palette.length];
  }
  if (kind === "job") {
    const role = records.find(r => (r.job || (r.roleOnly ? `${r.role}（职能记录）` : "未填写")) === item.name)?.role ||
      (item.name.startsWith("坦克") ? "坦克" : item.name.startsWith("治疗") ? "治疗" : item.name.startsWith("DPS") ? "DPS" : "");
    const palette = ROLE_CHART_COLORS[role];
    if (palette) {
      const sameRoleJobs = [...new Set(records.filter(r => r.role === role).map(r => r.job || (r.roleOnly ? `${r.role}（职能记录）` : "未填写")))].sort((a,b)=>a.localeCompare(b,"zh-CN"));
      return palette[Math.max(0, sameRoleJobs.indexOf(item.name)) % palette.length];
    }
  }
  return DUTY_CHART_COLORS[index % DUTY_CHART_COLORS.length];
}
function appendSvgPie(svg, data, total, colors, tooltip) {
  const ns = "http://www.w3.org/2000/svg", cx = 110, cy = 110, radius = 102;
  let angle = -Math.PI / 2;
  data.forEach((item, index) => {
    const slice = item.count / total * Math.PI * 2;
    const end = angle + slice;
    let pathData;
    if (item.count === total) pathData = `M ${cx} ${cy-radius} A ${radius} ${radius} 0 1 1 ${cx-0.001} ${cy-radius} Z`;
    else {
      const x1 = cx + radius * Math.cos(angle), y1 = cy + radius * Math.sin(angle);
      const x2 = cx + radius * Math.cos(end), y2 = cy + radius * Math.sin(end);
      pathData = `M ${cx} ${cy} L ${x1} ${y1} A ${radius} ${radius} 0 ${slice > Math.PI ? 1 : 0} 1 ${x2} ${y2} Z`;
    }
    const path = document.createElementNS(ns, "path");
    path.setAttribute("d", pathData); path.setAttribute("fill", colors[index]);
    path.setAttribute("stroke", "#222222"); path.setAttribute("stroke-width", "1.5");
    path.style.cursor = "pointer";
    const show = event => {
      tooltip.textContent = `${item.name}　${statPercent(item.count,total)}　${item.count} 次`;
      tooltip.hidden = false;
      const rect = tooltip.parentElement.getBoundingClientRect();
      const x = Math.min(Math.max(8, event.clientX - rect.left + 12), rect.width - 190);
      const y = Math.min(Math.max(8, event.clientY - rect.top + 12), rect.height - 42);
      tooltip.style.left = `${x}px`; tooltip.style.top = `${y}px`;
      path.setAttribute("stroke", "#e0c27d"); path.setAttribute("stroke-width", "3");
    };
    path.addEventListener("pointerenter", show);
    path.addEventListener("pointermove", show);
    path.addEventListener("pointerleave", () => { tooltip.hidden = true; path.setAttribute("stroke", "#222222"); path.setAttribute("stroke-width", "1.5"); });
    svg.appendChild(path); angle = end;
  });
  // 扇形图外沿增加与页面面板一致的暗金细框。
  const frame = document.createElementNS(ns, "circle");
  frame.setAttribute("cx", String(cx)); frame.setAttribute("cy", String(cy));
  frame.setAttribute("r", "106"); frame.setAttribute("fill", "none");
  frame.setAttribute("stroke", "#8a7344"); frame.setAttribute("stroke-width", "2");
  frame.setAttribute("pointer-events", "none");
  svg.appendChild(frame);
}
function renderPieChart(hostId, data, total, kind, records) {
  const host = $(hostId); host.replaceChildren();
  if (!total) { const empty=document.createElement("p"); empty.className="statistics-empty"; empty.textContent="暂无可统计记录"; host.appendChild(empty); return; }
  const wrap=document.createElement("div"); wrap.className="pie-chart-layout";
  const svg=document.createElementNS("http://www.w3.org/2000/svg","svg");
  svg.setAttribute("viewBox","0 0 220 220"); svg.setAttribute("class","pie-chart"); svg.setAttribute("role","img"); svg.setAttribute("aria-label",`总计 ${total} 条记录的扇形统计图`);
  const colors=data.map((item,index)=>chartColor(item,index,kind,records));
  const tooltip=document.createElement("div"); tooltip.className="chart-tooltip"; tooltip.hidden=true;
  appendSvgPie(svg,data,total,colors,tooltip);
  const legend=document.createElement("div"); legend.className="chart-legend";
  data.forEach((item,index)=>{
    const row=document.createElement("div"); row.className="chart-legend-row";
    const swatch=document.createElement("span"); swatch.className="chart-swatch"; swatch.style.backgroundColor=colors[index];
    const name=document.createElement("span"); name.className="chart-legend-name"; name.textContent=item.name;
    const value=document.createElement("span"); value.className="chart-legend-value"; value.textContent=`${item.count} · ${statPercent(item.count,total)}`;
    row.append(swatch,name,value); legend.appendChild(row);
  });
  const totalLine=document.createElement("div"); totalLine.className="chart-total"; totalLine.textContent=`总数 ${total} 条`;
  wrap.append(svg,legend,tooltip); host.append(wrap,totalLine);
}
function renderAchievements(total) {
  const host=$("achievementGrid"); host.replaceChildren();
  for (const achievement of MENTOR_ACHIEVEMENTS) {
    const done=total>=achievement.target, progress=Math.min(total/achievement.target,1)*100;
    const card=document.createElement("article"); card.className=`achievement-card${done?" achieved":""}`;
    const icon=document.createElement("div"); icon.className="achievement-emblem";
    const stars=document.createElement("span"); stars.className="achievement-stars"; stars.textContent="★".repeat(Math.min(achievement.level,3));
    const number=document.createElement("strong"); number.textContent=String(achievement.level);
    icon.append(stars,number);
    const info=document.createElement("div"); info.className="achievement-info";
    const title=document.createElement("h4"); title.textContent=`可靠的前辈${achievement.level}`;
    const description=document.createElement("p"); description.textContent=`参加并完成累计 ${achievement.target} 次随机任务：指导者任务`;
    const reward=document.createElement("p"); reward.className="achievement-reward"; reward.textContent=`奖励：${achievement.reward}`;
    info.append(title,description,reward);
    const state=document.createElement("div"); state.className="achievement-state";
    const badge=document.createElement("strong"); badge.textContent=done?"已达成":"未达成";
    const count=document.createElement("span"); count.textContent=`${Math.min(total,achievement.target).toLocaleString("zh-CN")} / ${achievement.target.toLocaleString("zh-CN")}`;
    state.append(badge,count);
    const bar=document.createElement("div"); bar.className="achievement-progress";
    const fill=document.createElement("span"); fill.style.width=`${progress}%`; bar.appendChild(fill);
    card.append(icon,info,state,bar); host.appendChild(card);
  }
}
let topDutiesExpanded = false;
function renderTopDuties(records,total) {
  const host=$("topDutiesList"); if(!host)return; host.replaceChildren();
  const mode=$("topDutiesMode")?.value || "all";
  const scoped = mode === "all" ? records : records.filter(r => r.type === mode);
  const denominator = scoped.length;
  const ranked=countByValue(scoped,r=>r.duty).filter(item=>item.name!=="未填写");
  const expandButton=$("topDutiesExpandButton");
  if (!ranked.length) {
    const p=document.createElement("p"); p.className="statistics-empty"; p.textContent="暂无副本记录"; host.appendChild(p);
    if(expandButton)expandButton.hidden=true;
    return;
  }
  const max=Math.max(...ranked.map(item=>item.count));
  const overflow=document.createElement("div"); overflow.id="topDutiesOverflow"; overflow.className="top-duties-overflow"; overflow.hidden=!topDutiesExpanded;
  ranked.forEach((item,index)=>{
    const row=document.createElement("div"); row.className="top-duty-row";
    const rank=document.createElement("span"); rank.className="top-duty-rank"; rank.textContent=String(index+1).padStart(2,"0");
    const name=document.createElement("span"); name.className="top-duty-name"; name.textContent=item.name;
    const track=document.createElement("span"); track.className="top-duty-track";
    const fill=document.createElement("span"); fill.style.width=`${item.count/max*100}%`; track.appendChild(fill);
    const value=document.createElement("span"); value.className="top-duty-value"; value.textContent=`${item.count} 次 · ${statPercent(item.count,denominator)}`;
    row.append(rank,name,track,value);
    if(index<10)host.appendChild(row); else overflow.appendChild(row);
  });
  if(ranked.length>10){
    host.appendChild(overflow);
    if(expandButton){
      expandButton.hidden=false;
      expandButton.textContent=topDutiesExpanded?`收起其余 ${ranked.length-10} 个`:`展开其余 ${ranked.length-10} 个`;
      expandButton.setAttribute("aria-expanded",String(topDutiesExpanded));
      expandButton.setAttribute("aria-controls",overflow.id);
    }
  }else if(expandButton){expandButton.hidden=true;expandButton.setAttribute("aria-expanded","false");}
}

function renderRouletteRates(records,total,roleMode="all") {
  const host=$("rouletteRates"); host.replaceChildren();
  host.dataset.roleMode = roleMode;
  const definitions=[
    {name:"主随率",test:r=>/主线任务|主线随机|主线剧情/.test(String(r.type||"")) || /帝国南方堡外围激战|最终决战天幕魔导城|魔导城普拉艾托里厄|南方堡外围激战|天幕魔导城|普拉艾托里厄/.test(String(r.duty||""))},
    {name:"行会令率",test:r=>/行会令/.test(String(r.type||"")) || /行会令/.test(String(r.duty||""))},
    {name:"波率",test:r=>/彷徨死灵/.test(String(r.duty||""))},
    // 极神率按副本类型“极神”统计，不以“歼殛战”名称代替类型。
    {name:"极神率",test:r=>String(r.type||"").trim()==="极神"}
  ];
  definitions.forEach(def=>{
    const count=records.reduce((sum,r)=>sum+(def.test(r)?1:0),0);
    const card=document.createElement("article"); card.className="roulette-rate-card"; card.dataset.roleMode=roleMode;
    const title=document.createElement("h4"); title.textContent=def.name;
    const percent=document.createElement("strong"); percent.className="roulette-rate-percent"; percent.textContent=statPercent(count,total);
    const detail=document.createElement("p"); detail.textContent=`${count.toLocaleString("zh-CN")} / ${total.toLocaleString("zh-CN")}`;
    const track=document.createElement("div"); track.className="rate-track";
    const fill=document.createElement("span"); fill.style.width=`${total?count/total*100:0}%`; track.appendChild(fill);
    card.append(title,percent,detail,track); host.appendChild(card);
  });
}
function setRoleSwitch(hostId, mode) {
  const host=$(hostId); if(!host) return;
  host.querySelectorAll("button[data-role]").forEach(button=>button.classList.toggle("active",button.dataset.role===mode));
}
let dailyTrendMode = "line";
let dailyDutyMode = "cards";
let activityPeriod = "day";
let activitySelectedDate = new Date();
let activityAllBuckets = [];
function localDay(date) { return new Date(date.getFullYear(), date.getMonth(), date.getDate()); }
function getActivityDays(records, start, end, includeEmpty=true) {
  const map = new Map();
  if(includeEmpty) for(let cursor=new Date(start);cursor<=end;cursor.setDate(cursor.getDate()+1)){const day=new Date(cursor),iso=dateToISO(day);map.set(iso,{date:day,iso,total:0,坦克:0,治疗:0,DPS:0});}
  records.forEach(record => {
    const parsed = record.date ? parseDateInput(displayRecordDate(record.date)) : null;
    if (!parsed) return;
    const day = localDay(parsed), item = map.get(dateToISO(day));
    if (!item) { if(!includeEmpty) map.set(dateToISO(day),{date:day,iso:dateToISO(day),total:0,坦克:0,治疗:0,DPS:0}); else return; }
    const target=map.get(dateToISO(day));
    target.total++;
    if (Object.prototype.hasOwnProperty.call(target, record.role)) target[record.role]++;
  });
  return [...map.values()];
}
function activityRecordsForDate(records, date) {
  const iso=dateToISO(date);
  return records.filter(r=>{const d=r.date?parseDateInput(displayRecordDate(r.date)):null;return d&&dateToISO(d)===iso;});
}
function escapeActivityText(value) {
  return String(value ?? "").replace(/[&<>"']/g, char => ({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[char]));
}
function renderActivityPie(records, date, options = {}) {
  const staticExport = options.staticExport === true;
  const dayRecords = activityRecordsForDate(records, date).sort((a, b) => {
    const rowA = Number(a.recordRow), rowB = Number(b.recordRow);
    return Number.isFinite(rowA) && Number.isFinite(rowB) && rowA && rowB ? rowA - rowB : 0;
  });
  // 饼图可按职能或副本类型分组；导出第二种样式使用副本类型。
  const groupByType = options.groupByType === true;
  const roleCounts = new Map();
  dayRecords.forEach(record => {
    const name = groupByType
      ? (String(record.type || '').trim() || '未分类')
      : (String(record.role || '').trim() || '未知');
    roleCounts.set(name, (roleCounts.get(name) || 0) + 1);
  });
  const total = dayRecords.length;
  if (!total) return '<div class="activity-empty">暂无记录</div>';

  const customRoleColors = ['#315f9c', '#39845a', '#b94b4b', '#8a68ad', '#b07845', '#4d8c91', '#a45f83', '#718b4d', '#647db0', '#ad765f'];
  let roleDefinitions;
  if (groupByType) {
    const typeOrder = ['迷宫','讨伐','大型','团队','高难','其他','未分类'];
    const names = [...roleCounts.keys()].sort((a,b) => {
      const ai = typeOrder.indexOf(a), bi = typeOrder.indexOf(b);
      return (ai < 0 ? 99 : ai) - (bi < 0 ? 99 : bi) || a.localeCompare(b,'zh-CN');
    });
    roleDefinitions = names.map((name,index) => ({name,key:'custom',color:chartColor({name},index,'type',dayRecords)}));
  } else {
    const standardRoleOrder = ['坦克', '治疗', 'DPS'];
    const customRoles = [...roleCounts.keys()].filter(name => !standardRoleOrder.includes(name) && name !== '未知').sort((a,b) => a.localeCompare(b,'zh-CN'));
    roleDefinitions = [
      { name: '坦克', key: 'tank', color: '#315f9c' },
      { name: '治疗', key: 'healer', color: '#39845a' },
      { name: 'DPS', key: 'dps', color: '#b94b4b' },
      ...customRoles.map((name,index) => ({name,key:'custom',color:customRoleColors[index % customRoleColors.length]})),
      { name: '未知', key: 'unknown', color: '#858585' }
    ];
  }
  const roles = roleDefinitions.filter(role => roleCounts.has(role.name)).map(role => ({...role,value:roleCounts.get(role.name)}));

  // SVG 固定使用正方形 viewBox，几何尺寸与 CSS 展示尺寸完全解耦。
  const cx = 60, cy = 60, radius = 54, innerRadius = 27;
  let angle = -Math.PI / 2;
  const slices = roles.map(role => {
    const sweep = role.value / total * Math.PI * 2;
    if (roles.length === 1) {
      return `<circle class="activity-pie-slice" ${staticExport ? "" : `data-from="${dateToISO(date)}" data-to="${dateToISO(date)}"`} data-role="${escapeActivityText(role.name)}" cx="${cx}" cy="${cy}" r="${(radius + innerRadius) / 2}" fill="none" stroke="${role.color}" stroke-width="${radius - innerRadius}"><title>${role.name} ${role.value} 次</title></circle>`;
    }
    const endAngle = angle + sweep;
    const x1 = cx + radius * Math.cos(angle), y1 = cy + radius * Math.sin(angle);
    const x2 = cx + radius * Math.cos(endAngle), y2 = cy + radius * Math.sin(endAngle);
    const ix2 = cx + innerRadius * Math.cos(endAngle), iy2 = cy + innerRadius * Math.sin(endAngle);
    const ix1 = cx + innerRadius * Math.cos(angle), iy1 = cy + innerRadius * Math.sin(angle);
    const largeArc = sweep > Math.PI ? 1 : 0;
    const path = `<path class="activity-pie-slice" ${staticExport ? "" : `data-from="${dateToISO(date)}" data-to="${dateToISO(date)}"`} data-role="${escapeActivityText(role.name)}" d="M ${x1.toFixed(3)} ${y1.toFixed(3)} A ${radius} ${radius} 0 ${largeArc} 1 ${x2.toFixed(3)} ${y2.toFixed(3)} L ${ix2.toFixed(3)} ${iy2.toFixed(3)} A ${innerRadius} ${innerRadius} 0 ${largeArc} 0 ${ix1.toFixed(3)} ${iy1.toFixed(3)} Z" fill="${role.color}"><title>${role.name} ${role.value} 次</title></path>`;
    angle = endAngle;
    return path;
  }).join('');

  const legend = roles.map(role =>
    `<div class="activity-day-legend-item role-${role.key}" style="color:${role.color}"><span>${escapeActivityText(role.name)}</span><b>${role.value}次</b></div>`
  ).join('');

  const dutyRecords = dayRecords.filter(record => String(record.duty || '').trim());
  const roleClass = { 坦克: 'tank', 治疗: 'healer', DPS: 'dps', dps: 'dps', tank: 'tank', healer: 'healer' };
  const dutyCards = dutyRecords.length
    ? dutyRecords.map((record, index) => {
        const roleValue = String(record.role || '').trim();
        const role = roleClass[roleValue] || roleClass[roleValue.toLowerCase()] || 'unknown';
        const name = escapeActivityText(record.duty);
        return staticExport
          ? `<li><div class="activity-duty-card role-${role}"><span class="activity-duty-index">${index + 1}.</span><span class="activity-duty-name">${name}</span></div></li>`
          : `<li><button type="button" class="activity-duty-card role-${role}" data-record-row="${Number(record.recordRow) || 0}" title="跳转到这条导随记录：${name}"><span class="activity-duty-index">${index + 1}.</span><span class="activity-duty-name">${name}</span></button></li>`;
      }).join('')
    : '<li class="activity-duty-empty">当天没有填写副本名称的记录</li>';
  const dutyRankings = countByValue(dutyRecords, record => record.duty).filter(item => item.name !== '未填写');
  const maxDutyCount = Math.max(1, ...dutyRankings.map(item => item.count));
  const firstRecordByDuty = new Map();
  dutyRecords.forEach(record => {
    const name = String(record.duty || '').trim();
    if (name && !firstRecordByDuty.has(name)) firstRecordByDuty.set(name, record);
  });
  const dutyBars = dutyRankings.length
    ? dutyRankings.map((item, index) => {
        const name = escapeActivityText(item.name);
        const row = Number(firstRecordByDuty.get(item.name)?.recordRow) || 0;
        return staticExport
          ? `<li><div class="top-duty-row activity-day-duty-rank-row"><span class="top-duty-rank">${String(index + 1).padStart(2, '0')}</span><span class="top-duty-name">${name}</span><span class="top-duty-track"><span style="width:${item.count / maxDutyCount * 100}%"></span></span><span class="top-duty-value">${item.count} 次</span></div></li>`
          : `<li><button type="button" class="top-duty-row activity-day-duty-rank-row" data-record-row="${row}" title="${name}：${item.count} 次，点击跳转到对应记录"><span class="top-duty-rank">${String(index + 1).padStart(2, '0')}</span><span class="top-duty-name">${name}</span><span class="top-duty-track"><span style="width:${item.count / maxDutyCount * 100}%"></span></span><span class="top-duty-value">${item.count} 次</span></button></li>`;
      }).join('')
    : '<li class="activity-duty-empty">当天没有填写副本名称的记录</li>';
  const dutyList = dailyDutyMode === 'bars'
    ? `<ol class="activity-day-duty-rankings">${dutyBars}</ol>`
    : `<ol>${dutyCards}</ol>`;

  return `<div class="activity-day-layout${options.hidePie ? ' activity-day-layout-no-pie' : ''}">
    ${options.hidePie ? '' : `<section class="activity-day-summary" aria-label="当日职能统计">
      <div class="activity-day-pie-wrap">
        <svg viewBox="0 0 120 120" class="activity-pie" role="img" aria-label="${dateToISO(date)} 共${total}次">
          ${slices}
          <g class="activity-pie-center-hit" ${staticExport ? "" : `data-from="${dateToISO(date)}" data-to="${dateToISO(date)}" role="button" tabindex="0" aria-label="仅筛选${dateToISO(date)}当日记录"`}>
            <circle class="activity-pie-center" cx="60" cy="60" r="${innerRadius - 1}" />
            <text x="60" y="57" text-anchor="middle" class="activity-pie-total">${total}</text>
            <text x="60" y="70" text-anchor="middle" class="activity-pie-unit">次</text>
          </g>
        </svg>
      </div>
      <div class="activity-day-legend">${legend}</div>
    </section>`}
    <section class="activity-day-duties" aria-label="当日副本记录">
      <div class="activity-day-duties-heading"><h4>当日副本 <span>${dutyRecords.length}</span></h4></div>
      ${dutyList}
    </section>
  </div>`;
}

function renderActivityTrend(days, clickable=true) {
  const host=$("dailyTrendChart"); if(!host)return;
  if(!days.length){host.innerHTML='<div class="activity-empty">暂无记录</div>';return;}
  const isAll=activityPeriod==="all", width=Math.max(560,days.length*74+72), height=190,left=50,right=22,top=18,bottom=52,plotW=width-left-right,plotH=height-top-bottom;
  const svgWidth=width, svgViewBox=`0 0 ${width} ${height}`;
  // 折线按每日总次数确定纵轴；并列柱状图按单根职能柱的最大次数确定纵轴，避免沿用总次数导致柱体过矮。
  const max=dailyTrendMode==="line"
    ? Math.max(1,...days.map(d=>d.total))
    : Math.max(1,...days.flatMap(d=>[d.坦克||0,d.治疗||0,d.DPS||0]));
  // 最高值不超过5时上限为5，超过5后按5的倍数向上取整。
  const axisMax=max<=5?5:Math.ceil(max/5)*5;
  const y=v=>top+plotH-v/axisMax*plotH;
  // 数据区域左右留白，避免首尾数据、数据点和柱子贴住纵轴刻度区域或图表边缘。
  const edgeInset=Math.min(30,plotW*0.12);
  const dataLeft=left+edgeInset,dataRight=width-right-edgeInset,dataPlotW=dataRight-dataLeft;
  const x=i=>dataLeft+(days.length===1?dataPlotW/2:i/(days.length-1)*dataPlotW);
  const dataX=x, dataY=y;
  let svg=`<svg class="daily-trend-svg ${isAll?'activity-wide-svg':''}" width="${svgWidth}" height="${height}" viewBox="${svgViewBox}" role="img" aria-label="导随次数统计">`;
  for(let v=1;v<=axisMax;v++){const tickY=dataY(v),isMajor=v%5===0;svg+=`<line class="${isMajor?'trend-gridline':'trend-minor-gridline'}" x1="${left}" y1="${tickY}" x2="${width-right}" y2="${tickY}"/>`;if(isMajor)svg+=`<text class="trend-axis-label" x="${left-8}" y="${tickY+4}" text-anchor="end">${v}</text>`;}
  if(dailyTrendMode==="line"){
    svg+=`<polyline class="trend-line" points="${days.map((d,i)=>`${dataX(i)},${dataY(d.total)}`).join(" ")}"/>`;
    days.forEach((d,i)=>{const label=d.label||`${String(d.date.getFullYear()).slice(-2)}/${String(d.date.getMonth()+1).padStart(2,'0')}/${String(d.date.getDate()).padStart(2,'0')}`;const yy=dataY(d.total);svg+=`<g class="activity-point" data-from="${d.from||d.iso}" data-to="${d.to||d.iso}"><circle class="trend-point" cx="${dataX(i)}" cy="${yy}" r="4"><title>${label}：${d.total}次</title></circle><text class="activity-value-label" x="${dataX(i)}" y="${Math.max(11,yy-8)}" text-anchor="middle">${d.total}</text><text class="trend-axis-label activity-date-label ${d.gap?'activity-gap-label':''}" x="${dataX(i)}" y="${height-12}" text-anchor="middle">${label}</text></g>`;});
  }else{
    // 所有统计周期统一使用坦克、治疗、DPS三根并列柱，不再堆叠。
    const roles=[["坦克","var(--role-tank-chart,#315f9c)"],["治疗","var(--role-healer-chart,#39845a)"],["DPS","var(--role-dps-chart,#b94b4b)"]];
    const daySpacing=days.length>1?dataPlotW/(days.length-1):dataPlotW;
    const groupW=Math.min(40,daySpacing*.78),barGap=1.5,barW=(groupW-barGap*2)/3;
    days.forEach((d,i)=>{
      const groupX=dataX(i)-groupW/2,base=dataY(0);
      roles.forEach(([role,color],ri)=>{
        const v=d[role]||0;if(!v)return;
        const x0=groupX+ri*(barW+barGap),x1=x0+barW,yy=dataY(v),hh=Math.max(1,base-yy),r=Math.min(2.5,barW/2,hh/2);
        const shape=`<path class="activity-bar" d="M ${x0} ${base} L ${x0} ${yy+r} Q ${x0} ${yy} ${x0+r} ${yy} L ${x1-r} ${yy} Q ${x1} ${yy} ${x1} ${yy+r} L ${x1} ${base} Z" fill="${color}"><title>${d.label||d.iso} · ${role}：${v}次</title></path>`;
        svg+=`<g class="activity-bar-group" data-from="${d.from||d.iso}" data-to="${d.to||d.iso}" data-role="${role}">${shape}<text class="activity-value-label activity-bar-value" x="${x0+barW/2}" y="${Math.min(base-2,yy+Math.min(hh/2+2,10))}" text-anchor="middle">${v}</text></g>`;
      });
      const label=d.label||`${String(d.date.getFullYear()).slice(-2)}/${String(d.date.getMonth()+1).padStart(2,'0')}/${String(d.date.getDate()).padStart(2,'0')}`;
      svg+=`<text class="trend-axis-label activity-date-label ${d.gap?'activity-gap-label':''}" data-from="${d.from||d.iso}" data-to="${d.to||d.iso}" x="${dataX(i)}" y="${height-12}" text-anchor="middle">${label}</text>`;
    });
  }
  svg+='</svg>';host.innerHTML=svg;
}
function compressActivityGaps(days) {
  const result=[];
  for(let i=0;i<days.length;){
    if(days[i].total!==0){result.push(days[i]);i++;continue;}
    let j=i;while(j<days.length&&days[j].total===0)j++;
    if(j-i>7){const first=days[i],last=days[j-1],fmt=d=>`${String(d.date.getFullYear()).slice(-2)}/${String(d.date.getMonth()+1).padStart(2,'0')}/${String(d.date.getDate()).padStart(2,'0')}`;result.push({date:first.date,lastDate:last.date,from:first.iso,to:last.iso,iso:first.iso,label:`${fmt(first)}-${fmt(last)}`,total:0,坦克:0,治疗:0,DPS:0,gap:true});}
    else result.push(...days.slice(i,j));
    i=j;
  }
  return result;
}

let activityPieResizeObserver = null;
function updateActivityPieSize() {
  const host = $("dailyTrendChart");
  const wrap = host?.querySelector(".activity-day-pie-wrap");
  if (!host || !wrap) return;
  const availableWidth = host.getBoundingClientRect().width || host.clientWidth;
  if (!availableWidth) return;
  // Use the chart's real rendered width, not a percentage of a grid track or its height.
  // This keeps the SVG square while scaling it down continuously on narrow layouts.
  const size = Math.round(Math.max(76, Math.min(176, availableWidth * 0.19)));
  wrap.style.width = `${size}px`;
  wrap.style.height = `${size}px`;
}
function observeActivityPieSize() {
  const host = $("dailyTrendChart");
  if (!host || !window.ResizeObserver || activityPieResizeObserver) return;
  activityPieResizeObserver = new ResizeObserver(() => updateActivityPieSize());
  activityPieResizeObserver.observe(host);
  updateActivityPieSize();
}
observeActivityPieSize();
window.addEventListener("resize", updateActivityPieSize, { passive: true });

function renderDailyTrend(records) {
  const exportOpenButton = $("activityExportOpenButton");
  const exportTriggerRow = exportOpenButton?.closest(".activity-export-trigger-row");
  if (exportOpenButton) exportOpenButton.hidden = activityPeriod !== "day";
  if (exportTriggerRow) exportTriggerRow.hidden = activityPeriod !== "day";
  const today=localDay(new Date()), preset=$("activityDayPreset"), custom=$("activityCustomDate");
  if(activityPeriod==="day"){
    const value=preset?.value||"today";
    if(value==="yesterday"){activitySelectedDate=new Date(today);activitySelectedDate.setDate(today.getDate()-1);}
    else if(value==="custom"&&custom?.value){activitySelectedDate=parseDateInput(custom.value.replaceAll("-","/"))||today;}
    else activitySelectedDate=today;
    const data=activityRecordsForDate(records,activitySelectedDate);$("activityCount").textContent=data.length.toLocaleString("zh-CN");$("activityPeriodLabel").textContent=`${activitySelectedDate.getFullYear()}/${String(activitySelectedDate.getMonth()+1).padStart(2,'0')}/${String(activitySelectedDate.getDate()).padStart(2,'0')}`;
    const chartToolbar=$("activityChartToolbar");
    if(chartToolbar){
      chartToolbar.hidden=Boolean($("activityCollapsibleContent")?.hidden);
      chartToolbar.innerHTML=`<div class="daily-trend-switch" role="group" aria-label="当日副本显示方式"><button type="button" data-duty-view="cards" class="${dailyDutyMode === 'cards' ? 'active' : ''}" aria-label="卡片显示" title="卡片显示" aria-pressed="${dailyDutyMode === 'cards'}"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3" y="3" width="8" height="8" rx="1"/><rect x="13" y="3" width="8" height="8" rx="1"/><rect x="3" y="13" width="8" height="8" rx="1"/><rect x="13" y="13" width="8" height="8" rx="1"/></svg></button><button type="button" data-duty-view="bars" class="${dailyDutyMode === 'bars' ? 'active' : ''}" aria-label="条形排行" title="条形排行" aria-pressed="${dailyDutyMode === 'bars'}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 6h18M3 12h18M3 18h18"/><path d="M3 6h11M3 12h7M3 18h15" stroke-width="2.6"/></svg></button></div>`;
    }
    $("dailyTrendChart").innerHTML=renderActivityPie(records,activitySelectedDate);
    updateActivityPieSize();
    return;
  }
  const chartToolbar=$("activityChartToolbar");if(chartToolbar){chartToolbar.hidden=Boolean($("activityCollapsibleContent")?.hidden);chartToolbar.innerHTML=`<div class="daily-trend-switch" role="group" aria-label="图表样式"><button type="button" data-chart="line" class="${dailyTrendMode === 'line' ? 'active' : ''}" aria-label="折线样式" title="折线" aria-pressed="${dailyTrendMode === 'line'}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M3 18 9 11l4 3 8-9"/><path d="M16 5h5v5"/></svg></button><button type="button" data-chart="bar" class="${dailyTrendMode === 'bar' ? 'active' : ''}" aria-label="柱形样式" title="柱形" aria-pressed="${dailyTrendMode === 'bar'}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 20V11h4v9M10 20V5h4v15M16 20v-7h4v7M2 20h20"/></svg></button></div>`;}
  let start,end;
  if(activityPeriod==="week"){end=today;start=new Date(today);start.setDate(today.getDate()-6);}
  else if(activityPeriod==="month"){end=today;start=new Date(today.getFullYear(),today.getMonth(),1);}
  else {const dated=records.map(r=>r.date?parseDateInput(displayRecordDate(r.date)):null).filter(Boolean).map(localDay).sort((a,b)=>a-b);start=dated[0]||today;end=today;}
  let days=getActivityDays(records,start,end,true);
  if(activityPeriod==="all"||activityPeriod==="month")days=compressActivityGaps(days);
  days=days.map(d=>({...d,from:d.from||d.iso,to:d.to||d.iso,label:d.label||`${String(d.date.getFullYear()).slice(-2)}/${String(d.date.getMonth()+1).padStart(2,'0')}/${String(d.date.getDate()).padStart(2,'0')}`}));
  $("activityCount").textContent=(activityPeriod==="all"?records.length:days.reduce((sum,d)=>sum+d.total,0)).toLocaleString("zh-CN");$("activityPeriodLabel").textContent=activityPeriod==="week"?"最近7天":activityPeriod==="month"?"本月":"总次数";
  renderActivityTrend(days);
  if(activityPeriod==="all"){const chart=$("dailyTrendChart");requestAnimationFrame(()=>{chart.scrollLeft=Math.max(0,chart.scrollWidth-chart.clientWidth);});}
}
async function jumpToActivityRecord(recordRow) {
  const rowNumber = Number(recordRow);
  if (!currentWorkbook || !Number.isInteger(rowNumber) || rowNumber < 1) return;

  // 先切回记录页，再清除所有可能遮挡目标记录的筛选条件。
  setContentTab("records");
  ["filterRole", "filterJob", "filterDutyType", "filterImagePresence", "filterKeyword", "filterDateFrom", "filterDateTo"].forEach(id => {
    const field = $(id);
    if (field) field.value = "";
  });

  await renderRecordHistory(currentWorkbook);
  // 等待记录列表完成 DOM 替换和布局后再定位，避免异步渲染时查询到旧节点。
  await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));

  const host = $("recordHistory");
  const selector = historyViewMode === "card"
    ? `.record-item[data-record-row="${rowNumber}"]`
    : `tbody tr[data-record-row="${rowNumber}"]`;
  let target = host.querySelector(selector);

  // 兜底：如果当前视图刚好处于切换/重绘过程中，再按工作表行号查找一次。
  if (!target) {
    await renderRecordHistory(currentWorkbook);
    await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
    target = host.querySelector(selector);
  }
  if (!target) return;

  target.scrollIntoView({ behavior: "smooth", block: "center", inline: "nearest" });
  target.classList.remove("record-jump-highlight");
  void target.offsetWidth;
  target.classList.add("record-jump-highlight");
  window.setTimeout(() => target.classList.remove("record-jump-highlight"), 1500);
}

async function jumpToActivityRange(from,to,role=""){
  const a=parseDateInput(from.replaceAll('-','/')),b=parseDateInput(to.replaceAll('-','/'));if(!a||!b)return;
  ["filterRole","filterJob","filterDutyType","filterImagePresence","filterKeyword"].forEach(id=>{const field=$(id);if(field)field.value="";});
  const roleFilter=$("filterRole");
  if(roleFilter){
    const selectedRole = String(role || "").trim();
    if(selectedRole && ![...roleFilter.options].some(option=>option.value===selectedRole)){
      const option=document.createElement("option");option.value=selectedRole;option.textContent=selectedRole;roleFilter.appendChild(option);
    }
    roleFilter.value=selectedRole;
  }
  $("filterDateFrom").value=formatDateText(a);$("filterDateTo").value=formatDateText(b);setContentTab("records");
  if(!currentWorkbook)return;
  await renderRecordHistory(currentWorkbook);
  const match=historyRecords.find(record=>{const d=record.date?parseDateInput(displayRecordDate(record.date)):null;return d&&localDay(d)>=localDay(a)&&localDay(d)<=localDay(b);});
  if(!match)return;
  const host=$("recordHistory"),selector=historyViewMode==="card"?`.record-item[data-record-row="${match.recordRow}"]`:`tbody tr[data-record-row="${match.recordRow}"]`,target=host.querySelector(selector);
  if(target){target.scrollIntoView({behavior:"smooth",block:"center"});target.classList.add("record-jump-highlight");setTimeout(()=>target.classList.remove("record-jump-highlight"),1300);}
}
// 当日副本卡片单独在统计图容器上使用捕获阶段监听，避免被内部图表/控件事件处理影响。
$("dailyTrendChart")?.addEventListener("click", event => {
  const dutyEntry = event.target instanceof Element ? event.target.closest(".activity-duty-card[data-record-row], .activity-day-duty-rank-row[data-record-row]") : null;
  if (!dutyEntry) return;
  event.preventDefault();
  event.stopPropagation();
  jumpToActivityRecord(dutyEntry.dataset.recordRow);
}, true);

// 在 document 捕获阶段统一接管统计图点击。图表会被 innerHTML 重绘，
// 不把监听器绑在会被替换的 SVG/图表节点上，避免动态渲染后点击失效。
function handleActivityChartFilterEvent(event) {
  const path = typeof event.composedPath === "function" ? event.composedPath() : [event.target];
  let chartMark = null;
  for (const node of path) {
    if (node && node.nodeType === 1 && typeof node.matches === "function" &&
        node.matches(".activity-pie-slice[data-role], .activity-pie-center-hit, .activity-bar-group[data-role]")) {
      chartMark = node;
      break;
    }
  }
  if (!chartMark) return;
  event.preventDefault();
  event.stopImmediatePropagation();
  const from = chartMark.getAttribute("data-from");
  const to = chartMark.getAttribute("data-to");
  const role = chartMark.classList.contains("activity-pie-center-hit") ? "" : (chartMark.getAttribute("data-role") || "");
  jumpToActivityRange(from, to, role).catch(error => console.error("统计图筛选失败：", error));
}
document.addEventListener("click", handleActivityChartFilterEvent, true);
document.addEventListener("keydown", event => {
  if (event.key !== "Enter" && event.key !== " ") return;
  const target = event.target;
  if (!target || target.nodeType !== 1 || !target.matches(".activity-pie-center-hit")) return;
  event.preventDefault();
  event.stopImmediatePropagation();
  jumpToActivityRange(target.getAttribute("data-from"), target.getAttribute("data-to"), "")
    .catch(error => console.error("统计图筛选失败：", error));
}, true);

$("historySection")?.addEventListener("click",event=>{
  const dutyViewButton=event.target.closest("#activityChartToolbar button[data-duty-view]");if(dutyViewButton){dailyDutyMode=dutyViewButton.dataset.dutyView;renderDailyTrend(historyRecords);return;}
  const chartButton=event.target.closest(".daily-trend-switch button[data-chart]");if(chartButton){dailyTrendMode=chartButton.dataset.chart;document.querySelectorAll(".daily-trend-switch button[data-chart]").forEach(b=>{const active=b===chartButton;b.classList.toggle("active",active);b.setAttribute("aria-pressed",String(active));});renderDailyTrend(historyRecords);return;}
  const periodButton=event.target.closest(".activity-period-switch button[data-period]");if(periodButton){activityPeriod=periodButton.dataset.period;document.querySelectorAll(".activity-period-switch button").forEach(b=>b.classList.toggle("active",b===periodButton));$("activityDayPreset").hidden=activityPeriod!=="day";$("activityCustomDate").hidden=activityPeriod!=="day"||$("activityDayPreset").value!=="custom";renderDailyTrend(historyRecords);return;}
  const point=event.target.closest("[data-from][data-to]");if(point)jumpToActivityRange(point.dataset.from,point.dataset.to);
});
$("activityCollapseButton")?.addEventListener("click",()=>{
  const button=$("activityCollapseButton"),content=$("activityCollapsibleContent");
  if(!button||!content)return;
  const expanded=button.getAttribute("aria-expanded")==="true";
  button.setAttribute("aria-expanded",String(!expanded));
  button.setAttribute("aria-label",expanded?"展开统计内容":"收起统计内容");
  button.title=expanded?"展开统计内容":"收起统计内容";
  content.hidden=expanded;
  const chartToolbar=$("activityChartToolbar");
  if(chartToolbar) chartToolbar.hidden=expanded;
});
$("topDutiesExpandButton")?.addEventListener("click",()=>{
  topDutiesExpanded=!topDutiesExpanded;
  renderTopDuties(historyRecords,historyRecords.length);
});
$("activityDayPreset")?.addEventListener("change",()=>{$("activityCustomDate").hidden=$("activityDayPreset").value!=="custom";if($("activityDayPreset").value!=="custom")renderDailyTrend(historyRecords);});
$("activityCustomDate")?.addEventListener("change",()=>renderDailyTrend(historyRecords));

// 当日记录图片导出：预览 DOM 与最终导出共用同一份结构和样式，避免预览/成图不一致。
let activityExportStyle = "cards";
function getActivityExportDate() {
  const value = $("activityExportDate")?.value;
  return value ? (parseDateInput(value.replaceAll("-", "/")) || localDay(new Date())) : localDay(new Date());
}
function getActivityExportRecords(date) {
  return activityRecordsForDate(historyRecords, date).slice().sort((a, b) => {
    const ra = Number(a.recordRow), rb = Number(b.recordRow);
    return Number.isFinite(ra) && Number.isFinite(rb) ? ra - rb : 0;
  });
}
function activityExportRoleClass(role) {
  const value = String(role || "").trim();
  const normalized = value.toLowerCase();
  if (value.includes("坦克") || normalized === "tank") return "tank";
  if (value.includes("治疗") || normalized === "healer") return "healer";
  if (normalized === "dps" || value.includes("DPS")) return "dps";
  return "unknown";
}
async function renderActivityExportPreview() {
  const host = $("activityExportPreview");
  if (!host) return;
  const date = getActivityExportDate();
  const records = getActivityExportRecords(date);
  const iso = dateToISO(date);
  const dateLabel = `${date.getFullYear()}年${date.getMonth()+1}月${date.getDate()}日`;
  const total = records.length;
  let content = "";
  if (!total) {
    content = '<div class="activity-export-empty">这一天还没有导随记录</div>';
  } else if (activityExportStyle === "cards") {
    const previousMode = dailyDutyMode;
    dailyDutyMode = "cards";
    content = `<div class="activity-export-existing-chart">${renderActivityPie(historyRecords, date, {staticExport:true})}</div>`;
    dailyDutyMode = previousMode;
  } else if (activityExportStyle === "bars") {
    const previousMode = dailyDutyMode;
    dailyDutyMode = "bars";
    content = `<div class="activity-export-existing-chart activity-export-type-pie">${renderActivityPie(historyRecords, date, {staticExport:true, groupByType:true})}</div>`;
    dailyDutyMode = previousMode;
  } else if (activityExportStyle === "details") {
    // 第三种保留现有记录条布局；序号为 Excel 中真实的导随次数。
    content = `<div class="activity-export-strips${recordRoleColorEnabled ? " role-color-enabled" : ""}">${records.map((record, index) => `
      <article class="activity-export-strip role-${activityExportRoleClass(record.role)}">
        <span class="activity-export-strip-index">${escapeActivityText(record.count ?? index + 1)}</span>
        <div class="activity-export-strip-main"><strong>${escapeActivityText(record.duty || "未填写副本")}</strong><span>${escapeActivityText(record.job || record.role || "未填写职业")}${record.role && record.job ? ` · ${escapeActivityText(record.role)}` : ""}</span></div>
        <span class="activity-export-strip-type">${escapeActivityText(String(record.type || "").trim().slice(0,1) || "—")}</span>
      </article>`).join("")}</div>`;
  } else {
    // 第四种沿用第三种记录条的视觉语言，重新组织为信息更完整的展开式记录卡，并加入感言。
    const completeCards = await Promise.all(records.map(async record => {
      const roleClass = activityExportRoleClass(record.role);
      const type = String(record.type || "").trim().slice(0, 1);
      const job = record.job || (record.roleOnly ? "" : "职业未填写");
      const role = record.role || "职能未填写";
      const level = record.level === "" || record.level == null ? "" : `Lv.${escapeActivityText(record.level)}`;
      const commentNode = document.createElement("div");
      commentNode.className = "activity-export-complete-comment";
      if (record.comment) renderCommentContent(commentNode, record.comment);
      const commentHtml = record.comment ? commentNode.innerHTML : "";
      const imageUrls = await Promise.all((record.images || []).map(imageInfo => loadRecordImage(imageInfo.path)));
      const imageHtml = imageUrls.filter(Boolean).map((src,index) => `<img class="activity-export-complete-image" src="${src}" alt="记录图片 ${index + 1}">`).join("");
      return `<article class="activity-export-complete-card role-${roleClass}">
        <div class="activity-export-complete-number">${escapeActivityText(record.count ?? "—")}</div>
        <div class="activity-export-complete-body">
          <header class="activity-export-complete-heading">${level ? `<span class="activity-export-complete-level">${level}</span>` : ""}<strong>${escapeActivityText(record.duty || "未填写副本")}</strong><i class="activity-export-complete-type">${escapeActivityText(type || "—")}</i></header>
          <div class="activity-export-complete-meta"><span>${escapeActivityText(job)}</span><span>·</span><span>${escapeActivityText(role)}</span></div>
        </div>
        ${commentHtml ? `<div class="activity-export-complete-comment">${commentHtml}</div>` : ""}
        ${imageHtml ? `<div class="activity-export-complete-images">${imageHtml}</div>` : ""}
      </article>`;
    }));
    content = `<div class="activity-export-complete-list${recordRoleColorEnabled ? " role-color-enabled" : ""}">${completeCards.join("")}</div>`;
  }
  host.innerHTML = `<section class="activity-share-canvas" data-theme="${escapeActivityText(document.documentElement.dataset.theme || "dark")}">
    <header class="activity-share-heading"><span class="activity-share-kicker">FFXIV · MENTOR RECORD</span><h3>导随记录</h3><p>${escapeActivityText(dateLabel)}</p><div class="activity-share-total"><strong>${total}</strong><span>次</span></div></header>
    <main class="activity-share-content">${content}</main>
    <footer class="activity-share-footer"><span>个人导随记录</span><span>${escapeActivityText(iso)}</span></footer>
  </section>`;
  // 直接读取主页面“以往的导随记录”标题的最终计算颜色，并写入导出标题行内样式。
  // 行内 important 会随 DOM 克隆进入 SVG/PNG，避免导出时主题变量或 CSS 级联导致颜色丢失。
  const mainHistoryHeading = document.querySelector("#historySection .history-heading h2");
  const exportHeading = host.querySelector(".activity-share-heading > h3");
  if (mainHistoryHeading && exportHeading) {
    const actualHeadingColor = getComputedStyle(mainHistoryHeading).color;
    exportHeading.style.setProperty("color", actualHeadingColor, "important");
  }
  // 将表情包和记录图片转成 data URL，确保 SVG/Canvas 导出时不引用 blob 外部资源。
  const exportImages = [...host.querySelectorAll(".activity-share-canvas img")];
  await Promise.all(exportImages.map(async img => {
    const src = img.getAttribute("src") || "";
    if (!src.startsWith("blob:")) return;
    try {
      const blob = await (await fetch(src)).blob();
      img.src = await new Promise((resolve,reject) => {
        const reader = new FileReader(); reader.onload = () => resolve(reader.result); reader.onerror = reject; reader.readAsDataURL(blob);
      });
    } catch (error) { img.remove(); }
  }));
  const status = $("activityExportStatus");
  if (status) status.textContent = total ? `共 ${total} 条记录` : "暂无记录，仍可导出空白日期卡片";
}
let activityExportScrollState = null;
function lockActivityExportPageScroll() {
  if (activityExportScrollState) return;
  const body = document.body;
  const html = document.documentElement;
  const scrollY = window.scrollY || window.pageYOffset || 0;
  activityExportScrollState = {
    scrollY,
    body: { position: body.style.position, top: body.style.top, width: body.style.width, overflow: body.style.overflow },
    htmlOverflow: html.style.overflow
  };
  body.style.position = "fixed";
  body.style.top = `-${scrollY}px`;
  body.style.width = "100%";
  body.style.overflow = "hidden";
  html.style.overflow = "hidden";
}
function unlockActivityExportPageScroll() {
  if (!activityExportScrollState) return;
  const state = activityExportScrollState;
  const body = document.body;
  const html = document.documentElement;
  body.style.position = state.body.position;
  body.style.top = state.body.top;
  body.style.width = state.body.width;
  body.style.overflow = state.body.overflow;
  html.style.overflow = state.htmlOverflow;
  activityExportScrollState = null;
  window.scrollTo(0, state.scrollY);
}
function openActivityExportDialog() {
  const dialog = $("activityExportDialog");
  if (!dialog) return;
  const selected = activitySelectedDate || localDay(new Date());
  $("activityExportDate").value = dateToISO(selected);
  activityExportStyle = "cards";
  dialog.querySelectorAll("[data-export-style]").forEach(button => { const active = button.dataset.exportStyle === activityExportStyle; button.classList.toggle("active", active); button.setAttribute("aria-pressed", String(active)); });
  renderActivityExportPreview();
  lockActivityExportPageScroll();
  if (typeof dialog.showModal === "function") dialog.showModal();
  else dialog.setAttribute("open", "");
}
function collectActivityExportStyles() {
  let css = "";
  for (const sheet of Array.from(document.styleSheets)) {
    try { css += Array.from(sheet.cssRules).map(rule => rule.cssText).join("\n"); }
    catch (error) { /* 跨域样式表无法读取时跳过；本地项目样式可正常内联。 */ }
  }
  return css;
}
async function renderActivityExportBlob() {
  const source = $("activityExportPreview")?.querySelector(".activity-share-canvas");
  if (!source) throw new Error("预览尚未生成");
  if (document.fonts?.ready) await document.fonts.ready;
  const exportWidth = Math.max(280, Math.ceil(source.clientWidth || 360));
  const exportHeight = Math.max(1, Math.ceil(source.scrollHeight));
  const clone = source.cloneNode(true);
  clone.style.width = `${exportWidth}px`;
  clone.style.minHeight = "0";
  clone.style.height = "auto";
  clone.style.boxSizing = "border-box";
  clone.style.fontFamily = getComputedStyle(document.body).fontFamily;
  const rootStyle = getComputedStyle(document.documentElement);
  ["--panel", "--panel-raised", "--text", "--muted", "--border", "--gold", "--gold-bright", "--gold-dark", "--control", "--page-bg"].forEach(name => {
    const value = rootStyle.getPropertyValue(name);
    if (value) clone.style.setProperty(name, value.trim());
  });
  // 导出 SVG 不能引用 file:// / http(s) 外部资源，否则绘制到 Canvas 后会污染画布，导致 toBlob 被浏览器拒绝。
  // 导出卡片本身使用纯 CSS 与内联 SVG；保留 data: 资源，剔除其余外部 url() 引用。
  const css = collectActivityExportStyles().replace(/url\((['\"]?)(.*?)\1\)/gi, (match, quote, path) => {
    const value = String(path || "").trim();
    return /^(data:|#)/i.test(value) ? match : "none";
  });
  const markup = new XMLSerializer().serializeToString(clone);
  const escapedCss = css.replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" xmlns:xhtml="http://www.w3.org/1999/xhtml" width="${exportWidth}" height="${exportHeight}" viewBox="0 0 ${exportWidth} ${exportHeight}"><foreignObject x="0" y="0" width="${exportWidth}" height="${exportHeight}"><div xmlns="http://www.w3.org/1999/xhtml" style="width:${exportWidth}px;height:${exportHeight}px;overflow:visible;margin:0;padding:0"><style>${escapedCss}</style>${markup}</div></foreignObject></svg>`;
  const url = URL.createObjectURL(new Blob([svg], {type:"image/svg+xml;charset=utf-8"}));
  try {
    const image = new Image(); image.decoding = "async"; image.src = url;
    await new Promise((resolve,reject)=>{image.onload=resolve;image.onerror=()=>reject(new Error("图片渲染失败，请尝试保存图片"));});
    const canvas = document.createElement("canvas"); canvas.width = exportWidth * 3; canvas.height = exportHeight * 3;
    const context = canvas.getContext("2d"); context.drawImage(image,0,0,canvas.width,canvas.height);
    return await new Promise((resolve,reject)=>canvas.toBlob(blob=>blob?resolve(blob):reject(new Error("无法生成 PNG 图片")),"image/png"));
  } finally { URL.revokeObjectURL(url); }
}
$("activityExportOpenButton")?.addEventListener("click", openActivityExportDialog);
$("activityExportCloseButton")?.addEventListener("click", () => $("activityExportDialog")?.close());
$("activityExportDialog")?.addEventListener("close", unlockActivityExportPageScroll);
$("activityExportDialog")?.addEventListener("click", event => { if (event.target === $("activityExportDialog")) $("activityExportDialog").close(); });
$("activityExportDate")?.addEventListener("change", renderActivityExportPreview);
$("activityExportDialog")?.addEventListener("click", event => {
  const button = event.target.closest("[data-export-style]");
  if (!button) return;
  activityExportStyle = button.dataset.exportStyle;
  $("activityExportDialog").querySelectorAll("[data-export-style]").forEach(item => { const active = item === button; item.classList.toggle("active", active); item.setAttribute("aria-pressed", String(active)); });
  renderActivityExportPreview();
});
$("activityExportCopyButton")?.addEventListener("click", async () => {
  const status = $("activityExportStatus");
  try {
    if (!navigator.clipboard?.write || typeof ClipboardItem === "undefined") throw new Error("当前浏览器不支持直接复制图片，请使用“保存图片”。");
    const png = await renderActivityExportBlob();
    await navigator.clipboard.write([new ClipboardItem({"image/png":png})]);
    status.textContent = "图片已复制，可以直接粘贴分享。";
  } catch (error) { status.textContent = error.message || "复制失败，请使用保存图片。"; }
});
$("activityExportDownloadButton")?.addEventListener("click", async () => {
  const status = $("activityExportStatus");
  try {
    const png = await renderActivityExportBlob();
    const url = URL.createObjectURL(png);
    const link = document.createElement("a");
    link.href = url; link.download = `导随记录_${dateToISO(getActivityExportDate())}.png`;
    document.body.appendChild(link); link.click(); link.remove();
    setTimeout(()=>URL.revokeObjectURL(url),1500);
    status.textContent = "图片已保存。";
  } catch (error) { status.textContent = error.message || "图片保存失败。"; }
});

function renderStatistics() {
  if (!$("achievementGrid")) return;
  // Records 中每一条有次数的记录都代表一次完成的随机任务；空记录也计入成就和总次数。
  const records=historyRecords;
  const total=records.length;
  $("statisticsSummary").textContent=`累计 ${total.toLocaleString("zh-CN")} 次`;
  renderDailyTrend(records);
  renderAchievements(total);
  renderPieChart("roleChart",countByValue(records,r=>r.role),total,"role",records);
  renderPieChart("jobChart",countByValue(records,r=>r.job || (r.roleOnly?`${r.role}（职能记录）`:"未填写")),total,"job",records);
  const dutyRoleRecords=dutyTypeRoleMode==="all"?records:records.filter(r=>r.role===dutyTypeRoleMode);
  renderPieChart("dutyTypeChart",countByValue(dutyRoleRecords,r=>r.type),dutyRoleRecords.length,"type",dutyRoleRecords);
  const dutyCard=$("dutyTypeStatCard"); if(dutyCard) dutyCard.dataset.roleMode=dutyTypeRoleMode;
  const rouletteHost=$("rouletteRates"); if(rouletteHost) rouletteHost.dataset.roleMode=rouletteRoleMode;
  setRoleSwitch("dutyTypeRoleSwitch",dutyTypeRoleMode); setRoleSwitch("rouletteRoleSwitch",rouletteRoleMode);
  const mode=$("topDutiesMode");
  if (mode) {
    const current=mode.value;
    // 下拉选项严格沿用 Excel「Duties」工作表中副本类型首次出现的顺序。
    // 这里只控制下拉栏选项顺序，不参与、更不改变副本排行的排序逻辑。
    const types=[...new Set((loadedWorkbookData?.duties || []).map(duty=>String(duty.type||"").trim()).filter(Boolean))];
    mode.replaceChildren();
    const all=document.createElement("option"); all.value="all"; all.textContent="全部副本"; mode.appendChild(all);
    types.forEach(type=>{const option=document.createElement("option");option.value=type;option.textContent=type;mode.appendChild(option);});
    mode.value=types.includes(current)?current:"all";
  }
  renderTopDuties(records,total);
  renderRouletteRates(rouletteRoleMode==="all"?records:records.filter(r=>r.role===rouletteRoleMode),rouletteRoleMode==="all"?total:records.filter(r=>r.role===rouletteRoleMode).length,rouletteRoleMode);
}
$("topDutiesMode")?.addEventListener("change",()=>{topDutiesExpanded=false;renderTopDuties(historyRecords,historyRecords.length);});
$("dutyTypeRoleSwitch")?.addEventListener("click",event=>{const button=event.target.closest("button[data-role]");if(!button)return;dutyTypeRoleMode=button.dataset.role;renderStatistics();});
$("rouletteRoleSwitch")?.addEventListener("click",event=>{const button=event.target.closest("button[data-role]");if(!button)return;rouletteRoleMode=button.dataset.role;renderStatistics();});
$("recordRoleColorButton")?.addEventListener("click",()=>{recordRoleColorEnabled=!recordRoleColorEnabled;const button=$("recordRoleColorButton");button.setAttribute("aria-pressed",String(recordRoleColorEnabled));const host=$("recordHistory");host.classList.toggle("role-color-enabled",recordRoleColorEnabled);if(host.classList.contains("card-view")){updateCardMasonry();}});

function scheduleHistoryRender(delay = 90) {
  if (historyRenderTimer) clearTimeout(historyRenderTimer);
  historyRenderTimer = setTimeout(() => {
    historyRenderTimer = null;
    if (currentWorkbook) renderRecordHistory(currentWorkbook);
  }, delay);
}
["filterRole", "filterJob", "filterDutyType", "filterImagePresence", "hideEmptyRecords"].forEach(id => {
  $(id).addEventListener("change", () => scheduleHistoryRender(0));
});
$("filterKeyword").addEventListener("input", () => scheduleHistoryRender(140));
$("clearFiltersButton").addEventListener("click", () => {
  ["filterRole", "filterJob", "filterDutyType", "filterImagePresence", "filterKeyword", "filterDateFrom", "filterDateTo", "filterDateFromPicker", "filterDateToPicker"].forEach(id => { $(id).value = ""; });
  $("hideEmptyRecords").checked = true;
  if (currentWorkbook) renderRecordHistory(currentWorkbook);
});

function renderData(data) {
  renderJobs(data.jobs); renderDuties(data.duties);
  $("summary").textContent = `职业：${data.jobs.length} 条（职业外号 ${data.jobAliasCount} 条）；副本：${data.duties.length} 条（副本外号 ${data.dutyAliasCount} 条）；识别到 ${data.dutyGroupCount} 组副本资料。`;
  const messages = [];
  if (data.duplicateJobs.length) messages.push(`职业名称重复：${data.duplicateJobs.join("、")}`);
  if (data.duplicateDuties.length) messages.push(`副本名称重复：${data.duplicateDuties.join("、")}`);
  messages.push(...data.warnings);
  const box = $("warnings"); box.replaceChildren();
  const p = document.createElement("p"); p.className = messages.length ? "warning" : "success";
  p.textContent = messages.length ? "发现需要检查的数据：" : "没有发现重复名称或缺失字段。"; box.appendChild(p);
  if (messages.length) { const ul = document.createElement("ul"); messages.forEach(m => { const li = document.createElement("li"); li.textContent = m; ul.appendChild(li); }); box.appendChild(ul); }
}
function renderJobs(jobs) {
  const tbody = document.querySelector("#jobsTable tbody"); tbody.replaceChildren();
  jobs.forEach(job => { const tr = document.createElement("tr"); addCell(tr, job.name); addCell(tr, job.role); addCell(tr, job.aliases.join("、") || "—"); tbody.appendChild(tr); });
}
function renderDuties(duties) {
  const tbody = document.querySelector("#dutiesTable tbody"); tbody.replaceChildren();
  duties.forEach(duty => { const tr = document.createElement("tr"); addCell(tr, duty.name); addCell(tr, duty.level); addCell(tr, duty.type); addCell(tr, duty.aliases.join("、") || "—"); tbody.appendChild(tr); });
}
function addCell(row, value) { const td = document.createElement("td"); td.textContent = value; row.appendChild(td); }

// 名称匹配：正式名称/外号完全匹配 > 片段匹配 > 少量错字容错。
function removeActionPrefix(text) {
  const prefixes = ["来一把", "来个", "打个", "排个", "刷个", "打一把", "打", "刷", "排", "进", "去"];
  for (const prefix of prefixes) if (text.startsWith(prefix) && text.length > prefix.length) return text.slice(prefix.length);
  return text;
}
function editDistance(a, b) {
  const dp = Array.from({ length: a.length + 1 }, () => Array(b.length + 1).fill(0));
  for (let i = 0; i <= a.length; i++) dp[i][0] = i;
  for (let j = 0; j <= b.length; j++) dp[0][j] = j;
  for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++) dp[i][j] = Math.min(dp[i-1][j]+1, dp[i][j-1]+1, dp[i-1][j-1]+(a[i-1]===b[j-1]?0:1));
  return dp[a.length][b.length];
}
function bestSubstringDistance(query, target, threshold) {
  let best = Infinity;
  const minLength = Math.max(1, query.length - threshold), maxLength = Math.min(target.length, query.length + threshold);
  for (let length = minLength; length <= maxLength; length++) for (let start = 0; start <= target.length - length; start++) {
    const d = editDistance(query, target.slice(start, start + length)); if (d < best) best = d; if (best === 0) return 0;
  }
  return best;
}
function matchName(rawInput, items) {
  const query = normalizeName(rawInput);
  if (!query) return { query: "", matches: [] };
  const scored=[];
  for(const item of items){
    const names=[item.name,...(item.aliases||[])].map(normalizeName).filter(Boolean);
    let score=-1,reason="";
    if(names.some(n=>n===query)){score=100;reason="完全匹配";}
    else if(names.some(n=>n.includes(query))){score=80;reason="名称片段";}
    else if(query.length>=3){const threshold=query.length>=9?2:1;const distance=Math.min(...names.map(n=>bestSubstringDistance(query,n,threshold)));if(distance<=threshold){score=60-distance;reason="近似匹配";}}
    if(score>=0)scored.push({item,score,reason});
  }
  scored.sort((a,b)=>b.score-a.score||a.item.name.localeCompare(b.item.name,"zh-CN"));
  return {query,matches:scored};
}
function renderCandidates(raw, items, box, kind, onChoose) {
  const query = normalizeName(raw);
  box.replaceChildren();
  const candidateItems = kind === "职业" ? [...items, ...ROLE_ONLY_OPTIONS.map(role => ({ name: role, role, roleOnly: true, aliases: [] }))] : items;
  const matches = query ? matchName(raw, candidateItems).matches : candidateItems.map(item => ({ item, reason: "" }));
  if (!matches.length) {
    if (query) {
      const note = document.createElement("div");
      note.className = "candidate-empty";
      note.textContent = `没有匹配的${kind}`;
      box.appendChild(note);
      box.hidden = false;
    } else {
      box.hidden = true;
    }
    return;
  }
  const list = document.createElement("div");
  list.className = "candidate-list";
  let roleDividerAdded = false;
  matches.forEach(({ item }) => {
    if (kind === "职业" && item.roleOnly && !roleDividerAdded) {
      const divider = document.createElement("div"); divider.className = "candidate-divider"; divider.textContent = "职能"; list.appendChild(divider); roleDividerAdded = true;
    }
    const option = document.createElement("button");
    option.type = "button";
    option.className = "candidate-option";
    if (kind === "职业") {
      if (item.roleOnly) option.classList.add("candidate-role-option");
      option.textContent = item.name;
    } else {
      option.classList.add("duty-candidate-option");
      const main = document.createElement("span");
      main.className = "candidate-duty-main";
      const type = document.createElement("span");
      type.className = "candidate-duty-type";
      type.textContent = item.type || "";
      const name = document.createElement("span");
      name.className = "candidate-duty-name";
      name.textContent = item.name;
      main.append(type, document.createTextNode(type.textContent ? " " : ""), name);
      const level = document.createElement("span");
      level.className = "candidate-duty-level";
      level.textContent = item.level === "" ? "" : `${item.level}级`;
      option.append(main, level);
    }
    // 阻止输入框因失焦而先关闭候选，用户只需点击一次完成选择。
    option.addEventListener("mousedown", event => event.preventDefault());
    option.addEventListener("click", () => onChoose(item));
    list.appendChild(option);
  });
  box.appendChild(list);
  box.hidden = false;
}

function showJobCandidates() {
  if (loadedWorkbookData) renderCandidates($("jobInput").value, loadedWorkbookData.jobs, $("jobCandidates"), "职业", chooseJob);
}
function showDutyCandidates() {
  if (loadedWorkbookData) renderCandidates($("dutyInput").value, loadedWorkbookData.duties, $("dutyCandidates"), "副本", chooseDuty);
}
$("jobInput").addEventListener("focus", showJobCandidates);
$("jobInput").addEventListener("click", showJobCandidates);
$("dutyInput").addEventListener("focus", showDutyCandidates);
$("dutyInput").addEventListener("click", showDutyCandidates);
$("jobInput").addEventListener("input",()=>{
  selectedJob=null;markChanged();
  if(loadedWorkbookData)renderCandidates($("jobInput").value,loadedWorkbookData.jobs,$("jobCandidates"),"职业",chooseJob);
});
$("dutyInput").addEventListener("input",()=>{
  selectedDuty=null;markChanged();
  if(loadedWorkbookData)renderCandidates($("dutyInput").value,loadedWorkbookData.duties,$("dutyCandidates"),"副本",chooseDuty);
});
// 点击控件以外的位置时收起候选列表。
document.addEventListener("pointerdown", event => {
  if (!event.target.closest(".job-field")) $("jobCandidates").hidden = true;
  if (!event.target.closest(".duty-field")) $("dutyCandidates").hidden = true;
  document.querySelectorAll(".edit-match-wrap").forEach(wrap => {
    if (!wrap.contains(event.target)) { const popup = wrap.querySelector(".edit-match-result"); if (popup) popup.hidden = true; }
  });
});

function chooseJob(job){selectedJob=job;$("jobInput").value=job.name;$("jobCandidates").replaceChildren();$("jobCandidates").hidden=true;markChanged();}
function chooseDuty(duty){selectedDuty=duty;$("dutyInput").value=duty.name;$("dutyCandidates").replaceChildren();$("dutyCandidates").hidden=true;markChanged();}

// 一键填入常用副本：优先关联工作簿中的正式副本条目。
$("dutyWaveButton").addEventListener("click", () => {
  const targetName = "讨伐彷徨死灵";
  const targetKey = normalizeName(targetName);
  const matchedDuty = (loadedWorkbookData?.duties || []).find(duty => normalizeName(duty.name) === targetKey || (duty.aliases || []).some(alias => normalizeName(alias) === targetKey));
  if (matchedDuty) {
    chooseDuty(matchedDuty);
  } else {
    selectedDuty = { name: targetName };
    $("dutyInput").value = targetName;
    $("dutyCandidates").replaceChildren();
    $("dutyCandidates").hidden = true;
    markChanged();
  }
});

// 日期输入支持 261225、26.12.25、26/12/25、2026-12-25 等格式。
function parseDateInput(value) {
  const s = String(value || "").trim(); if (!s) return null;
  let m;
  if ((m = s.match(/^(\d{2})(\d{2})(\d{2})$/))) return validDate(2000+Number(m[1]), Number(m[2]), Number(m[3]));
  if ((m = s.match(/^(\d{2})[./-](\d{1,2})[./-](\d{1,2})$/))) return validDate(2000+Number(m[1]), Number(m[2]), Number(m[3]));
  if ((m = s.match(/^(\d{4})[./-](\d{1,2})[./-](\d{1,2})$/))) return validDate(Number(m[1]), Number(m[2]), Number(m[3]));
  if ((m = s.match(/^(\d{4})(\d{2})(\d{2})$/))) return validDate(Number(m[1]), Number(m[2]), Number(m[3]));
  return null;
}
function validDate(y,m,d) { const date = new Date(y,m-1,d); return date.getFullYear()===y && date.getMonth()===m-1 && date.getDate()===d ? date : null; }
function dateToISO(date) { return `${date.getFullYear()}-${String(date.getMonth()+1).padStart(2,"0")}-${String(date.getDate()).padStart(2,"0")}`; }
function formatDateText(date) { return `${date.getFullYear()}/${String(date.getMonth()+1).padStart(2,"0")}/${String(date.getDate()).padStart(2,"0")}`; }
// 新增和编辑日期统一写入 yyyy/mm/dd 文本；读取旧工作簿时仍兼容 Excel 日期序列。
const recordDateInput = $("recordDate");
const recordDatePicker = $("recordDatePicker");
recordDateInput.addEventListener("input", () => {
  const parsed = parseDateInput(recordDateInput.value);
  recordDatePicker.value = parsed ? dateToISO(parsed) : "";
  markChanged();
});
recordDateInput.addEventListener("blur", () => {
  const parsed = parseDateInput(recordDateInput.value);
  if (parsed) recordDateInput.value = formatDateText(parsed);
});
$("calendarButton").addEventListener("click", () => {
  if (typeof recordDatePicker.showPicker === "function") recordDatePicker.showPicker();
  else recordDatePicker.click();
});
const syncRecordDateFromPicker = () => {
  if (!recordDatePicker.value) {
    recordDateInput.value = "";
  } else {
    const [y,m,d] = recordDatePicker.value.split("-").map(Number);
    const date = validDate(y,m,d);
    recordDateInput.value = date ? `${y}/${String(m).padStart(2,"0")}/${String(d).padStart(2,"0")}` : "";
  }
  markChanged();
};
recordDatePicker.addEventListener("input", syncRecordDateFromPicker);
recordDatePicker.addEventListener("change", syncRecordDateFromPicker);

function bindFilterDate(inputId, buttonId, pickerId) {
  const input = $(inputId), button = $(buttonId), picker = $(pickerId);
  const render = () => scheduleHistoryRender(120);
  const syncPickerFromText = () => {
    const parsed = parseDateInput(input.value);
    picker.value = parsed ? dateToISO(parsed) : "";
  };
  button.addEventListener("click", () => { if (picker.showPicker) picker.showPicker(); else picker.click(); });
  const syncTextFromPicker = () => {
    if (!picker.value) input.value = "";
    else {
      const [y,m,d] = picker.value.split("-").map(Number);
      input.value = `${y}/${String(m).padStart(2,"0")}/${String(d).padStart(2,"0")}`;
    }
    render();
  };
  picker.addEventListener("input", syncTextFromPicker);
  picker.addEventListener("change", syncTextFromPicker);
  input.addEventListener("input", () => { syncPickerFromText(); render(); });
  input.addEventListener("blur", () => {
    const parsed = parseDateInput(input.value);
    if (parsed) { input.value = formatDateText(parsed); syncPickerFromText(); render(); }
  });
  syncPickerFromText();
}
bindFilterDate("filterDateFrom", "filterDateFromButton", "filterDateFromPicker");
bindFilterDate("filterDateTo", "filterDateToButton", "filterDateToPicker");
let basicStickerCategories = [];
let customStickers = [];
let stickerTarget = null;
let activeStickerCategory = "";
let activeStickerTab = "category";
const stickerPicker = $("stickerPicker");
const stickerImagePattern = /\.(png|jpe?g|gif|webp|avif)$/i;
const stickerCodePattern = /^[a-zA-Z0-9_\-\u4e00-\u9fff]{1,40}$/;
const stickerRepositoryTreeApi = "https://api.github.com/repos/zyzl32823-hub/ffxivmentor/git/trees/main?recursive=1";
const deployedStickerCacheKey = "ffxivmentor-deployed-basic-stickers-v2";
const deployedStickerCacheMaxAge = 30 * 60 * 1000;
let deployedStickerMemoryCache = null;
let deployedStickerMemoryCacheAt = 0;
function allBasicStickers() { return basicStickerCategories.flatMap(category => category.stickers); }
function allAvailableStickers() { return [...allBasicStickers(), ...customStickers]; }
function commentPlainText(editor) {
  if (!editor) return "";
  let output = "";
  const walk = node => {
    if (node.nodeType === Node.TEXT_NODE) { output += node.nodeValue || ""; return; }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    if (node.matches("img.inline-sticker")) { output += `{${node.dataset.stickerCode || "sticker"}}`; return; }
    if (node.tagName === "BR") { output += "\n"; return; }
    for (const child of node.childNodes) walk(child);
    if (["DIV","P"].includes(node.tagName) && node.nextSibling) output += "\n";
  };
  for (const child of editor.childNodes) walk(child);
  return output.replace(/\u00a0/g, " ").replace(/\u200B/g, "").trim();
}
function appendCommentText(editor, value) {
  const parts = String(value || "").split("\n");
  parts.forEach((part, index) => {
    if (part) editor.append(document.createTextNode(part));
    if (index < parts.length - 1) editor.append(document.createElement("br"));
  });
}
function setCommentContent(editor, value) {
  if (!editor) return;
  editor.replaceChildren();
  const text = String(value || "").replace(/\r\n?/g, "\n");
  const pattern = /\{([a-zA-Z0-9_\-\u4e00-\u9fff]{1,40})\}/g;
  let last = 0, match;
  while ((match = pattern.exec(text))) {
    appendCommentText(editor, text.slice(last, match.index));
    const sticker = allAvailableStickers().find(item => item.code === match[1]);
    if (sticker) editor.append(createInlineSticker(sticker));
    else appendCommentText(editor, match[0]);
    last = pattern.lastIndex;
  }
  appendCommentText(editor, text.slice(last));
}
function createInlineSticker(sticker) {
  const img = document.createElement("img");
  img.className = "inline-sticker"; img.alt = `{${sticker.code}}`; img.title = `{${sticker.code}}`;
  img.dataset.stickerCode = sticker.code; img.src = sticker.url; img.draggable = false;
  return img;
}
function renderCommentContent(container, value) {
  container.replaceChildren();
  const text = String(value || "");
  const pattern = /\{([a-zA-Z0-9_\-\u4e00-\u9fff]{1,40})\}/g;
  let last = 0, match;
  while ((match = pattern.exec(text))) {
    container.append(document.createTextNode(text.slice(last, match.index)));
    const sticker = allAvailableStickers().find(item => item.code === match[1]);
    if (sticker) container.append(createInlineSticker(sticker));
    else container.append(document.createTextNode(match[0]));
    last = pattern.lastIndex;
  }
  container.append(document.createTextNode(text.slice(last)));
}
function stickerCategoryInfo(folderName) {
  const match = String(folderName).match(/^(\d+)\s+(.+)$/u);
  return {
    name: folderName,
    displayName: match ? match[2].trim() : folderName,
    orderNumber: match ? Number(match[1]) : null
  };
}
function sortStickerCategories(categories) {
  return categories.sort((a, b) => {
    const aNumbered = Number.isFinite(a.orderNumber);
    const bNumbered = Number.isFinite(b.orderNumber);
    if (aNumbered && bNumbered) return a.orderNumber - b.orderNumber || a.name.localeCompare(b.name, "zh-CN", {numeric:true});
    if (aNumbered !== bNumbered) return aNumbered ? -1 : 1;
    return a.displayName.localeCompare(b.displayName, "zh-CN", {numeric:true});
  });
}
async function readStickerCategoryFolder(folderHandle, categoryName) {
  const stickers = [];
  let iconUrl = "";
  for await (const [name, handle] of folderHandle.entries()) {
    if (handle.kind !== "file") continue;
    if (/\.ico$/i.test(name)) {
      const iconFile = await handle.getFile();
      iconUrl = URL.createObjectURL(iconFile);
      continue;
    }
    if (!stickerImagePattern.test(name)) continue;
    const code = name.replace(/\.[^.]+$/, "");
    if (!stickerCodePattern.test(code)) continue;
    const file = await handle.getFile();
    stickers.push({code, url:URL.createObjectURL(file), fileName:name, localObjectUrl:true, category:categoryName});
  }
  stickers.sort((a,b) => a.fileName.localeCompare(b.fileName, "zh-CN", {numeric:true}));
  return {...stickerCategoryInfo(categoryName), iconUrl, stickers};
}
async function readLocalBasicCategories() {
  const categories = [];
  if (!projectDirectoryHandle) return categories;
  try {
    const stickersDir = await projectDirectoryHandle.getDirectoryHandle("stickers");
    const basicDir = await stickersDir.getDirectoryHandle("basic");
    for await (const [name, handle] of basicDir.entries()) {
      if (handle.kind !== "directory") continue;
      categories.push(await readStickerCategoryFolder(handle, name));
    }
  } catch (_) {}
  return sortStickerCategories(categories);
}
async function readLocalCustomStickers() {
  const found = [];
  if (!projectDirectoryHandle) return found;
  try {
    const stickersDir = await projectDirectoryHandle.getDirectoryHandle("stickers");
    const dir = await stickersDir.getDirectoryHandle("custom");
    for await (const [name, handle] of dir.entries()) {
      if (handle.kind !== "file" || !stickerImagePattern.test(name)) continue;
      const code = name.replace(/\.[^.]+$/, "");
      if (!stickerCodePattern.test(code)) continue;
      const file = await handle.getFile();
      found.push({code, url:URL.createObjectURL(file), fileName:name, localObjectUrl:true});
    }
  } catch (_) {}
  return found.sort((a,b) => a.fileName.localeCompare(b.fileName, "zh-CN", {numeric:true}));
}
function encodeGithubRawPath(path) {
  return path.split("/").map(encodeURIComponent).join("/");
}
function readCachedDeployedStickerTree() {
  if (deployedStickerMemoryCache && Date.now() - deployedStickerMemoryCacheAt < deployedStickerCacheMaxAge) {
    return deployedStickerMemoryCache;
  }
  try {
    const cached = JSON.parse(localStorage.getItem(deployedStickerCacheKey) || "null");
    if (cached && Array.isArray(cached.categories)) {
      deployedStickerMemoryCache = cached.categories;
      deployedStickerMemoryCacheAt = Number(cached.savedAt) || 0;
      return deployedStickerMemoryCache;
    }
  } catch (_) {}
  return null;
}
function saveDeployedStickerCache(categories) {
  deployedStickerMemoryCache = categories;
  deployedStickerMemoryCacheAt = Date.now();
  try {
    localStorage.setItem(deployedStickerCacheKey, JSON.stringify({savedAt:deployedStickerMemoryCacheAt, categories}));
  } catch (_) {}
}
async function readDeployedBasicCategories() {
  const cached = readCachedDeployedStickerTree();
  if (cached && Date.now() - deployedStickerMemoryCacheAt < deployedStickerCacheMaxAge) return cached;
  try {
    // 一次读取整个仓库文件树，避免逐个分类请求 GitHub Contents API 导致请求数量迅速累积。
    const response = await fetch(stickerRepositoryTreeApi, {
      headers: {Accept: "application/vnd.github+json"},
      cache: "no-store"
    });
    if (!response.ok) throw new Error(`GitHub Tree API ${response.status} ${response.statusText}`);
    const result = await response.json();
    if (!result || !Array.isArray(result.tree)) throw new Error("GitHub Tree API 返回的数据结构不正确");
    const prefix = "stickers/basic/";
    const categoryNames = new Set();
    for (const entry of result.tree) {
      if (!entry || entry.type !== "tree" || !String(entry.path || "").startsWith(prefix)) continue;
      const remainder = entry.path.slice(prefix.length);
      if (remainder && !remainder.includes("/")) categoryNames.add(remainder);
    }
    const categories = [...categoryNames].map(categoryName => {
      const categoryPath = `${prefix}${categoryName}/`;
      let iconUrl = "";
      const stickers = result.tree.flatMap(entry => {
        if (!entry || entry.type !== "blob" || !String(entry.path || "").startsWith(categoryPath)) return [];
        const relativeName = entry.path.slice(categoryPath.length);
        if (!relativeName || relativeName.includes("/")) return [];
        const fileName = relativeName;
        const url = new URL(`/${encodeGithubRawPath(entry.path)}`, location.origin).href;
        if (/\.ico$/i.test(fileName)) { iconUrl = url; return []; }
        if (!stickerImagePattern.test(fileName)) return [];
        const code = fileName.replace(/\.[^.]+$/, "");
        return stickerCodePattern.test(code) ? [{code, url, fileName, category:categoryName}] : [];
      }).sort((a,b) => a.fileName.localeCompare(b.fileName, "zh-CN", {numeric:true}));
      return {...stickerCategoryInfo(categoryName), iconUrl, stickers};
    });
    const sorted = sortStickerCategories(categories);
    saveDeployedStickerCache(sorted);
    return sorted;
  } catch (error) {
    console.warn("读取 GitHub 预设表情包失败，将尝试使用上次缓存：", error);
    const stale = readCachedDeployedStickerTree();
    return stale || null;
  }
}
async function loadCustomStickers() {
  // basic 是同一个逻辑目录：GitHub 仓库中的内容与用户已连接项目目录中的 stickers/basic 内容合并显示。
  // 两边同名分类合并；同一分类中若表情 code 重复，以本地文件为准，便于用户覆盖或补充预设表情。
  const [deployedCategories, localBasicCategories, customFound] = await Promise.all([
    readDeployedBasicCategories(),
    readLocalBasicCategories(),
    readLocalCustomStickers()
  ]);
  const merged = new Map();
  for (const category of [...(deployedCategories || []), ...localBasicCategories]) {
    let target = merged.get(category.name);
    if (!target) {
      target = {
        ...category,
        stickers: [],
        _stickerByCode: new Map()
      };
      merged.set(category.name, target);
    }
    if (category.iconUrl) target.iconUrl = category.iconUrl;
    for (const sticker of category.stickers || []) {
      target._stickerByCode.set(sticker.code, sticker);
    }
  }
  basicStickerCategories = sortStickerCategories([...merged.values()].map(category => {
    const stickers = [...category._stickerByCode.values()].sort((a, b) =>
      a.fileName.localeCompare(b.fileName, "zh-CN", {numeric:true})
    );
    delete category._stickerByCode;
    return {...category, stickers};
  }));
  customStickers = customFound;
  if (!basicStickerCategories.some(category => category.name === activeStickerCategory)) {
    activeStickerCategory = basicStickerCategories[0]?.name || "";
  }
}
function activeCommentEditor() { return stickerTarget && stickerTarget.isConnected ? stickerTarget : $("commentInput"); }
function insertNodeAtCursor(editor, node) {
  editor.focus();
  const selection = window.getSelection();
  if (!selection || !selection.rangeCount || !editor.contains(selection.anchorNode)) {
    editor.append(node); return;
  }
  const range = selection.getRangeAt(0); range.deleteContents(); range.insertNode(node);
  range.setStartAfter(node); range.collapse(true); selection.removeAllRanges(); selection.addRange(range);
}
function insertSticker(sticker) {
  const editor = activeCommentEditor(); if (!editor) return;
  insertNodeAtCursor(editor, createInlineSticker(sticker));
  editor.dispatchEvent(new Event("input", {bubbles:true}));
  closeStickerPicker();
}
function renderStickerPicker() {
  const tabs = $("stickerPickerTabs");
  const grid = $("stickerPickerGrid");
  tabs.replaceChildren();
  grid.replaceChildren();
  const setActiveTab = (type, categoryName = "") => {
    activeStickerTab = type;
    if (type === "category") activeStickerCategory = categoryName;
    renderStickerPicker();
  };
  const customTab = document.createElement("button");
  customTab.type = "button";
  customTab.className = "sticker-custom-tab";
  customTab.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M20.8 8.7c0 5.1-8.8 11-8.8 11s-8.8-5.9-8.8-11A4.7 4.7 0 0 1 12 6.1a4.7 4.7 0 0 1 8.8 2.6Z" fill="none" stroke="currentColor" stroke-width="2.1" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  customTab.title = "个人表情";
  customTab.setAttribute("aria-label", "个人表情");
  customTab.setAttribute("role", "tab");
  const customActive = activeStickerTab === "custom";
  customTab.classList.toggle("active", customActive);
  customTab.setAttribute("aria-selected", String(customActive));
  customTab.addEventListener("click", () => setActiveTab("custom"));
  tabs.append(customTab);

  basicStickerCategories.forEach(category => {
    const button = document.createElement("button");
    button.type = "button";
    button.className = "sticker-category-tab";
    button.setAttribute("role", "tab");
    const active = activeStickerTab === "category" && activeStickerCategory === category.name;
    button.classList.toggle("active", active);
    button.setAttribute("aria-selected", String(active));
    button.title = category.displayName;
    button.setAttribute("aria-label", category.displayName);
    if (category.iconUrl) {
      const icon = document.createElement("img");
      icon.src = category.iconUrl;
      icon.alt = "";
      button.append(icon);
    } else {
      const label = document.createElement("span");
      label.className = "sticker-category-fallback";
      label.textContent = category.displayName;
      button.append(label);
    }
    button.addEventListener("click", () => setActiveTab("category", category.name));
    tabs.append(button);
  });
  const category = basicStickerCategories.find(item => item.name === activeStickerCategory);
  const list = activeStickerTab === "custom" ? customStickers : (category?.stickers || []);
  if (list.length) {
    list.forEach(sticker => {
      const button=document.createElement("button"); button.type="button"; button.className="custom-sticker-option"; button.title=`{${sticker.code}}`;
      const img=document.createElement("img"); img.src=sticker.url; img.alt=sticker.code; button.append(img);
      button.addEventListener("click", () => insertSticker(sticker)); grid.append(button);
    });
  } else if (activeStickerTab === "custom") {
    const empty=document.createElement("p"); empty.className="sticker-empty";
    empty.textContent = "暂无个人表情，请将个人表情图片放入项目文件夹的 stickers/custom 目录。";
    grid.append(empty);
  }
}
async function openStickerPicker(editor, trigger) {
  stickerTarget = editor;
  const ownerCard = trigger.closest(".record-item");
  document.querySelectorAll(".record-item.sticker-picker-open").forEach(item => item.classList.remove("sticker-picker-open"));
  ownerCard?.classList.add("sticker-picker-open");
  await loadCustomStickers();
  renderStickerPicker();
  const wrap = trigger.closest(".comment-editor-wrap");
  if (wrap && stickerPicker.parentElement !== wrap) wrap.append(stickerPicker);
  stickerPicker.hidden = false;
  const triggerRect = trigger.getBoundingClientRect();
  const wrapRect = (wrap || trigger.parentElement).getBoundingClientRect();
  const panel = stickerPicker.querySelector(".sticker-picker-panel");
  const width = Math.min(360, window.innerWidth - 20, Math.max(240, wrapRect.width));
  panel.style.width = `${width}px`;
  const panelHeight = Math.min(panel.getBoundingClientRect().height, window.innerHeight - 20);
  let left = triggerRect.left - wrapRect.left;
  left = Math.max(0, Math.min(left, wrapRect.width - width));
  let top = triggerRect.top - wrapRect.top - panelHeight - 8;
  if (top < 0) top = triggerRect.bottom - wrapRect.top + 8;
  stickerPicker.style.left = `${left}px`;
  stickerPicker.style.top = `${top}px`;
}
function bindStickerEditor(editor) {
  editor.addEventListener("keydown", event => {
    if (event.isComposing || (event.key !== " " && event.key !== "Enter")) return;
    const selection = window.getSelection();
    if (!selection || !selection.rangeCount || !selection.isCollapsed) return;
    const range = selection.getRangeAt(0);
    const node = range.startContainer;
    if (node.nodeType === Node.TEXT_NODE && editor.contains(node)) {
      const before = node.nodeValue.slice(0, range.startOffset);
      const match = before.match(/\{([a-zA-Z0-9_\-\u4e00-\u9fff]{1,40})\}$/);
      if (match) {
        const sticker = allAvailableStickers().find(item => item.code === match[1]);
        if (sticker) {
          event.preventDefault();
          const start = range.startOffset - match[0].length;
          node.deleteData(start, match[0].length);
          const insertRange = document.createRange();
          insertRange.setStart(node, start);
          insertRange.collapse(true);
          const img = createInlineSticker(sticker);
          insertRange.insertNode(img);
          const trailingSpace = document.createTextNode(" ");
          img.after(trailingSpace);
          insertRange.setStartAfter(trailingSpace);
          insertRange.collapse(true);
          selection.removeAllRanges();
          selection.addRange(insertRange);
          editor.dispatchEvent(new Event("input", {bubbles:true}));
          return;
        }
      }
    }
    if (event.key === "Enter") {
      const currentRange = selection.getRangeAt(0);
      if (!editor.contains(currentRange.startContainer) && currentRange.startContainer !== editor) return;
      event.preventDefault();
      const lineBreak = document.createElement("br");
      currentRange.deleteContents();
      currentRange.insertNode(lineBreak);
      const caretSpacer = document.createTextNode("\u200B");
      lineBreak.after(caretSpacer);
      const caret = document.createRange();
      caret.setStart(caretSpacer, caretSpacer.length);
      caret.collapse(true);
      selection.removeAllRanges();
      selection.addRange(caret);
      editor.dispatchEvent(new Event("input", {bubbles:true}));
    }
  });
}
function closeStickerPicker() {
  stickerPicker.hidden = true;
  document.querySelectorAll(".record-item.sticker-picker-open").forEach(item => item.classList.remove("sticker-picker-open"));
}
$("closeStickerPicker").addEventListener("click", closeStickerPicker);
document.addEventListener("pointerdown", event => {
  if (stickerPicker.hidden) return;
  if (stickerPicker.contains(event.target) || event.target.closest?.(".sticker-trigger")) return;
  closeStickerPicker();
});
document.addEventListener("keydown", event => { if (event.key === "Escape" && !stickerPicker.hidden) closeStickerPicker(); });
document.querySelectorAll("[data-sticker-trigger]").forEach(button => button.addEventListener("click", () => {
  const editor=$(button.dataset.stickerTrigger); openStickerPicker(editor, button);
}));
bindStickerEditor($("commentInput"));

$("commentInput").addEventListener("input", markChanged);
$("commentInput").addEventListener("paste", event => {
  const files = clipboardEventImageFiles(event);
  if (!files.length) return;
  event.preventDefault();
  addNewRecordImages(files);
});

function addNewRecordImages(incomingFiles) {
  selectedImages = uniqueImageFiles(selectedImages, incomingFiles);
  renderImageList(); markChanged();
}

$("imageInput").addEventListener("change", () => addNewRecordImages(Array.from($("imageInput").files || [])));
function renderImageList() {
  const box = $("imageList"); box.replaceChildren();
  if (!selectedImages.length) { box.textContent = "尚未添加图片"; return; }
  selectedImages.forEach((file,index) => {
    const item = document.createElement("div"); item.className = "image-item";
    if (file.type.startsWith("image/")) { const img = document.createElement("img"); img.src = URL.createObjectURL(file); img.onload = () => URL.revokeObjectURL(img.src); item.appendChild(img); }
    const name = document.createElement("span"); name.textContent = `${file.name}（${Math.ceil(file.size/1024)} KB）`; item.appendChild(name);
    const remove = document.createElement("button"); remove.type = "button"; remove.textContent = "移除"; remove.addEventListener("click", () => { selectedImages.splice(index,1); renderImageList(); markChanged(); }); item.appendChild(remove); box.appendChild(item);
  });
}

document.querySelector(".entry-panel").addEventListener("input", event => {
  if (event.target.matches("input, textarea, select") && !["batchSaveQuantity"].includes(event.target.id)) markChanged();
});
document.querySelector(".entry-panel").addEventListener("change", event => {
  if (event.target.matches('input[type="file"], input, textarea, select') && !["batchSaveQuantity"].includes(event.target.id)) markChanged();
});
function markChanged() { hasUnsavedChanges = true; $("saveStatus").textContent = "有未保存修改"; updateSaveAvailability(); }
function updateSaveAvailability() { const ready = Boolean(selectedFileHandle && loadedWorkbookData); $("saveRecordButton").disabled = !ready; $("batchSaveButton").disabled = !ready; }
function setFormMessage(message, isError=false) { $("formMessage").textContent = message; $("formMessage").className = isError ? "warning" : "hint"; }
window.addEventListener("beforeunload", event => { if (hasUnsavedChanges) { event.preventDefault(); event.returnValue = ""; } });

function getRecordSheet(workbook) {
  const sheet = workbook.Sheets["Records"]; if (!sheet) throw new Error('找不到 Records 工作表。');
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: true });
  const headers = rows[0] || [];
  const required = ["日期","次数","职业","副本名","感言"];
  const indexes = {}; required.forEach(h => { indexes[h] = headers.indexOf(h); if (indexes[h] < 0) throw new Error(`Records 工作表缺少「${h}」列表头。`); });
  return { sheet, rows, indexes };
}

// 不使用工作表 !ref 的末行作为新增位置：Excel 常会因为预设格式、边框或整列样式
// 把 !ref 扩展到第 2000 行甚至更远。这里逐行检查真正的数据列，只认有实际内容的行。
function isCellDataPresent(cell) {
  if (!cell) return false;
  if (cell.f) return true;
  return cell.v !== undefined && cell.v !== null && String(cell.v).trim() !== "";
}
function findLastDataRow(sheet, dataColumns, headerRow = 0) {
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  for (let r = range.e.r; r > headerRow; r--) {
    for (const c of dataColumns) {
      if (c < 0 || c == null) continue;
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (isCellDataPresent(cell)) return r;
    }
  }
  return headerRow;
}
function compactDataRows(sheet, dataColumns, headerRow = 0) {
  // 旧版本可能已经把真实记录写在第 2000 行。先把所有真实数据行按原顺序
  // 收拢到表头下方，避免新记录继续跟在错误的远端行后面。
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const savedRows = [];
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    const savedCells = new Map();
    for (const c of dataColumns) {
      if (c < 0 || c == null) continue;
      const cell = sheet[XLSX.utils.encode_cell({ r, c })];
      if (isCellDataPresent(cell)) savedCells.set(c, { ...cell });
    }
    if (savedCells.size) savedRows.push(savedCells);
  }
  // 只清理数据列中真实存在的值，不碰其他列和纯格式单元格。
  for (let r = headerRow + 1; r <= range.e.r; r++) {
    for (const c of dataColumns) {
      if (c < 0 || c == null) continue;
      const address = XLSX.utils.encode_cell({ r, c });
      if (isCellDataPresent(sheet[address])) delete sheet[address];
    }
  }
  savedRows.forEach((savedCells, index) => {
    const targetRow = headerRow + 1 + index;
    for (const [c, savedCell] of savedCells) {
      const address = XLSX.utils.encode_cell({ r: targetRow, c });
      const existing = sheet[address];
      const movedCell = { ...savedCell };
      if (existing?.s && !movedCell.s) movedCell.s = existing.s;
      sheet[address] = movedCell;
    }
  });
  return { count: savedRows.length, lastRow: headerRow + savedRows.length };
}
function writeRowsAfterLastData(sheet, rowsToWrite, dataColumns, headerRow = 0) {
  if (!rowsToWrite.length) return [];
  // 同时修复旧版本已写到远端行的记录，再计算真正的新增位置。
  compactDataRows(sheet, dataColumns, headerRow);
  const firstRow = findLastDataRow(sheet, dataColumns, headerRow) + 1;
  const writtenRows = [];
  rowsToWrite.forEach((row, offset) => {
    const rowIndex = firstRow + offset;
    writtenRows.push(rowIndex);
    for (let c = 0; c < row.length; c++) {
      if (row[c] === undefined) continue;
      const address = XLSX.utils.encode_cell({ r: rowIndex, c });
      const value = row[c];
      sheet[address] = typeof value === "number" ? { t: "n", v: value } : { t: "s", v: String(value) };
    }
  });
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  range.e.r = Math.max(range.e.r, firstRow + rowsToWrite.length - 1);
  const maxColumn = Math.max(...dataColumns.filter(c => Number.isInteger(c)), 0, ...rowsToWrite.map(row => row.length - 1));
  range.e.c = Math.max(range.e.c, maxColumn);
  sheet["!ref"] = XLSX.utils.encode_range(range);
  return writtenRows;
}
function getNextRecordCount(workbook) {
  const { rows, indexes } = getRecordSheet(workbook); let max = 0;
  for (let i=1;i<rows.length;i++) { const n = Number(rows[i][indexes["次数"]]); if (Number.isFinite(n) && n>max) max=n; }
  return max+1;
}
function updateNextCount(workbook) {
  const next = getNextRecordCount(workbook);
  if (insertAtCount !== null && insertAtCount > next) insertAtCount = null;
  const display = $("nextCount");
  display.textContent = String(insertAtCount ?? next);
  display.classList.toggle("insert-mode", insertAtCount !== null);
  $("entryTitle").textContent = insertAtCount === null ? "新增导随记录" : "插入导随记录";
}

function attachNumberStepper(input, wrapperClass = "") {
  const wrapper = document.createElement("span");
  wrapper.className = `number-stepper ${wrapperClass}`.trim();
  const controls = document.createElement("span");
  controls.className = "number-stepper-controls";
  const makeButton = (label, delta, ariaLabel) => {
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = label;
    button.setAttribute("aria-label", ariaLabel);
    button.tabIndex = -1;
    // 阻止指针按下时输入框失焦；点击步进符号只修改数值，不结束编辑。
    button.addEventListener("pointerdown", event => event.preventDefault());
    button.addEventListener("mousedown", event => event.preventDefault());
    button.addEventListener("click", event => {
      event.preventDefault();
      event.stopPropagation();
      const min = input.min === "" ? -Infinity : Number(input.min);
      const max = input.max === "" ? Infinity : Number(input.max);
      const step = Number(input.step) > 0 ? Number(input.step) : 1;
      const current = input.value.trim() === "" ? (delta > 0 ? (Number.isFinite(min) ? min : 0) : (Number.isFinite(max) ? max : 0)) : Number(input.value);
      const next = Math.min(max, Math.max(min, current + delta * step));
      input.value = String(next);
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.dispatchEvent(new Event("change", { bubbles: true }));
    });
    return button;
  };
  controls.append(makeButton("▴", 1, "增加数值"), makeButton("▾", -1, "减少数值"));
  input.replaceWith(wrapper);
  wrapper.append(input, controls);
  return wrapper;
}

// 批量数量框也使用同一套无底色符号步进器。
const batchQuantityInput = $("batchSaveQuantity");
if (batchQuantityInput && !batchQuantityInput.closest(".number-stepper")) {
  attachNumberStepper(batchQuantityInput, "batch-quantity-stepper");
}

function editNextCount() {
  if (!loadedWorkbookData || !selectedFileHandle) return;
  const current = insertAtCount ?? getNextRecordCount(currentWorkbook);
  const originalValue = String(current);
  const previousInsertAtCount = insertAtCount;
  const input = document.createElement("input");
  input.type = "number"; input.min = "1"; input.max = String(getNextRecordCount(currentWorkbook));
  input.step = "1"; input.value = originalValue; input.className = "count-edit-input";
  const display = $("nextCount");
  const stepper = attachNumberStepper(input, "count-edit-stepper");
  display.replaceWith(stepper);
  input.focus(); input.select();
  let finished = false;
  const finish = () => {
    if (finished) return;
    finished = true;
    const rawValue = input.value.trim();
    const value = Number(rawValue);
    const changed = rawValue !== originalValue;

    // 清空后离开：取消指定插入，恢复最新编号和新增模式。
    if (!rawValue) {
      insertAtCount = null;
    } else if (!changed) {
      // 仅打开/查看编号但没有修改，不得意外切换到插入模式。
      insertAtCount = previousInsertAtCount;
    } else if (Number.isInteger(value) && value >= 1 && value <= getNextRecordCount(currentWorkbook)) {
      // 最新编号代表“新增”而不是“插入”；无论此前是否处于插入模式，
      // 选择回最新编号都应清除插入状态。
      const latestCount = getNextRecordCount(currentWorkbook);
      insertAtCount = value === latestCount ? null : value;
    } else {
      insertAtCount = previousInsertAtCount;
      alert(`请输入 1 到 ${getNextRecordCount(currentWorkbook)} 之间的记录编号。`);
    }

    const button = document.createElement("button");
    button.id = "nextCount"; button.type = "button"; button.className = "count-display";
    button.title = "点击指定插入编号";
    button.textContent = String(insertAtCount ?? getNextRecordCount(currentWorkbook));
    button.classList.toggle("insert-mode", insertAtCount !== null);
    button.addEventListener("click", editNextCount);
    // 替换整个步进器容器，避免残留箭头或重复嵌套。
    stepper.replaceWith(button);
    $("entryTitle").textContent = insertAtCount === null ? "新增导随记录" : "插入导随记录";
  };
  input.addEventListener("keydown", event => {
    if (event.key === "Enter") { event.preventDefault(); finish(); }
    if (event.key === "Escape") {
      event.preventDefault();
      input.value = originalValue;
      finish();
    }
  });
  input.addEventListener("blur", finish, { once: true });
}
$("nextCount").addEventListener("click", editNextCount);

function getImagesSheet(workbook) {
  let sheet = workbook.Sheets["Images"];
  if (!sheet) { sheet = XLSX.utils.aoa_to_sheet([["记录编号","图片路径","排序"]]); workbook.Sheets["Images"] = sheet; workbook.SheetNames.push("Images"); }
  const rows = XLSX.utils.sheet_to_json(sheet,{header:1,defval:"",raw:true});
  const headers = rows[0] || [];
  for (const h of ["记录编号","图片路径","排序"]) if (!headers.includes(h)) throw new Error(`Images 工作表缺少「${h}」列表头。`);
  return sheet;
}
function safeFileName(name) { return String(name).replace(/[\\/:*?"<>|]/g,"_").replace(/[. ]+$/g,"") || "image"; }
async function requestRW(handle) { let p = await handle.queryPermission({mode:"readwrite"}); if (p!=="granted") p=await handle.requestPermission({mode:"readwrite"}); if (p!=="granted") throw new Error("浏览器未授予文件写入权限。"); }
async function getProjectFolders() {
  if (!projectDirectoryHandle) {
    throw new Error("请先选择项目文件夹。Excel 固定读取项目文件夹/data 中的工作簿。");
  }

  await requestRW(projectDirectoryHandle);

  // Excel、图片和备份都归属于同一个项目文件夹；工作簿固定从 data 目录读取。
  let dataDir;
  try {
    dataDir = await projectDirectoryHandle.getDirectoryHandle("data", { create: true });
  } catch (error) {
    throw new Error(`无法访问项目文件夹中的 data 目录：${error.message || error}`);
  }

  try {
    const assetsDir = await projectDirectoryHandle.getDirectoryHandle("assets", { create: true });
    const imagesDir = await assetsDir.getDirectoryHandle("images", { create: true });
    const backupDir = await dataDir.getDirectoryHandle("backups", { create: true });
    return { dataDir, imagesDir, backupDir };
  } catch (error) {
    throw new Error(`项目文件夹已找到，但创建/访问 assets/images 或 data/backups 目录失败：${error.message || error}。请检查项目文件夹是否有写入权限。`);
  }
}
const backupTasks = new Map();
async function getBackupFingerprintBytes(buffer) {
  if (globalThis.crypto?.subtle) {
    const digest = await crypto.subtle.digest("SHA-256", buffer);
    return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, "0")).join("");
  }
  // file:// 等非安全上下文没有 SubtleCrypto 时使用 64 位 FNV-1a 作为回退指纹。
  let hash = 14695981039346656037n;
  for (const byte of new Uint8Array(buffer)) {
    hash ^= BigInt(byte);
    hash = BigInt.asUintN(64, hash * 1099511628211n);
  }
  return hash.toString(16).padStart(16, "0");
}
async function writeBackup(backupDir, file, sourceBytes = null) {
  const bytes = sourceBytes || await file.arrayBuffer();
  const fingerprint = await getBackupFingerprintBytes(bytes);
  const baseName = `duties_备份_${fingerprint}`;
  if (backupTasks.has(baseName)) return backupTasks.get(baseName);
  const task = (async () => {
    let suffix = 0;
    while (true) {
      const name = `${baseName}${suffix ? `_${suffix}` : ""}.xlsx`;
      let handle;
      try {
        handle = await backupDir.getFileHandle(name);
        const existing = await handle.getFile();
        if (existing.size === file.size) {
          const oldBytes = new Uint8Array(await existing.arrayBuffer());
          const newBytes = new Uint8Array(bytes);
          let identical = oldBytes.length === newBytes.length;
          for (let i = 0; identical && i < oldBytes.length; i++) if (oldBytes[i] !== newBytes[i]) identical = false;
          if (identical) return name;
        }
        suffix++;
      } catch (error) {
        if (error.name !== "NotFoundError") throw error;
        handle = await backupDir.getFileHandle(name, {create:true});
        const writable = await handle.createWritable();
        await writable.write(bytes);
        await writable.close();
        return name;
      }
    }
  })();
  backupTasks.set(baseName, task);
  try { return await task; }
  finally { backupTasks.delete(baseName); }
}

$("saveRecordButton").addEventListener("click", () => saveRecord({force:true, quantity:1}));
$("batchSaveButton").addEventListener("click", () => {
  const quantity = Number.parseInt($("batchSaveQuantity").value, 10);
  if (!Number.isInteger(quantity) || quantity < 1 || quantity > 500) { alert("请输入 1 到 500 之间的批量保存数量。"); return; }
  saveRecord({force:true, quantity, batch:true});
});

async function saveRecord(options = {}) {
  const force = options.force !== false;
  const quantity = Number.isInteger(options.quantity) ? options.quantity : 1;
  const button = options.batch ? $("batchSaveButton") : $("saveRecordButton");
  const originalText = button.textContent;
  $("saveRecordButton").disabled = true;
  $("batchSaveButton").disabled = true;
  button.disabled = true; button.textContent = "正在保存……";
  const createdImageNames = [];
  let writeCompleted = false;
  try {
    if (!selectedFileHandle || !loadedWorkbookData) throw new Error("请先选择项目文件夹，并确认 data 目录中有 Excel 工作簿。");
    if (!Number.isInteger(quantity) || quantity < 1 || quantity > 500) throw new Error("保存数量必须为 1 到 500。");
    const dateText = $("recordDate").value.trim();
    const date = dateText ? parseDateInput(dateText) : null;
    if (dateText && !date) throw new Error("日期格式无法识别或日期不存在，请检查日期后重试");
    if (date) { $("recordDate").value = formatDateText(date); recordDatePicker.value = dateToISO(date); }
    if (!force && $("jobInput").value.trim() && !selectedJob) throw new Error("职业已填写但尚未从候选结果中选择正式名称；也可以留空。");
    if (!force && $("dutyInput").value.trim() && !selectedDuty) throw new Error("副本已填写但尚未从候选结果中选择正式名称；也可以留空。");
    const comment = commentPlainText($("commentInput"));
    const {imagesDir,backupDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const currentFile = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes,{type:"array",cellDates:true});
    const styleSnapshot = await captureWorkbookCellStyles(workbook, snapshot.bytes);
    const {sheet:recordsSheet,indexes} = getRecordSheet(workbook);
    const nextCount = getNextRecordCount(workbook);
    const startCount = insertAtCount ?? nextCount;
    if (startCount < 1 || startCount > nextCount) throw new Error(`插入编号必须在 1 到 ${nextCount} 之间。`);
    await writeBackup(backupDir,currentFile,snapshot.bytes);

    const typedJob = $("jobInput").value.trim();
    const typedDuty = $("dutyInput").value.trim();
    const forcedJob = force && typedJob ? (matchName(typedJob, [...(loadedWorkbookData?.jobs || []), ...ROLE_ONLY_OPTIONS.map(name => ({name}))]).matches[0]?.item.name || typedJob) : "";
    const forcedDuty = force && typedDuty ? (matchName(typedDuty, loadedWorkbookData?.duties || []).matches[0]?.item.name || typedDuty) : "";
    const jobValue = selectedJob?.name || forcedJob;
    const dutyValue = selectedDuty?.name || forcedDuty;
    const newRows = [];
    for (let i=0; i<quantity; i++) {
      const row = [];
      row[indexes["日期"]] = date ? formatDateText(date) : "";
      row[indexes["次数"]] = startCount + i;
      row[indexes["职业"]] = jobValue;
      row[indexes["副本名"]] = dutyValue;
      row[indexes["感言"]] = comment;
      newRows.push(row);
    }

    let shiftedImagePathsToDelete = [];
    if (insertAtCount !== null) {
      insertRecordRows(recordsSheet, indexes, startCount, newRows);
      shiftedImagePathsToDelete = await shiftImageRecordIds(workbook, startCount, quantity, createdImageNames);
    } else {
      writeRowsAfterLastData(recordsSheet, newRows, Object.values(indexes), 0);
    }
    if (date) {
      const {rows} = getRecordSheet(workbook);
      for (let i=1; i<rows.length; i++) {
        const count = Number(rows[i][indexes["次数"]]);
        if (count >= startCount && count < startCount + quantity) {
          const address = XLSX.utils.encode_cell({r:i,c:indexes["日期"]});
          recordsSheet[address] = {t:"s",v:formatDateText(date)};
        }
      }
    }

    if (selectedImages.length) {
      const imagesSheet = getImagesSheet(workbook);
      const imageRows = [];
      for (let recordOffset=0; recordOffset<quantity; recordOffset++) {
        const recordNo = startCount + recordOffset;
        for (let i=0; i<selectedImages.length; i++) {
          const file = selectedImages[i];
          const extension = (file.name.match(/\.[^.]+$/) || [""])[0].toLowerCase();
          const storedName = `${recordNo}_${Date.now()}_${recordOffset+1}_${i+1}_${safeFileName(file.name.replace(/\.[^.]+$/, ""))}${extension}`;
          const imageHandle = await imagesDir.getFileHandle(storedName,{create:true});
          const writable = await imageHandle.createWritable(); await writable.write(file); await writable.close();
          createdImageNames.push(storedName);
          imageRows.push([recordNo,`assets/images/${storedName}`,i+1]);
        }
      }
      const imageRowsRaw = XLSX.utils.sheet_to_json(imagesSheet, {header:1,defval:"",raw:true});
      const imageHeaders = imageRowsRaw[0] || [];
      const imageColumns = ["记录编号","图片路径","排序"].map(name => imageHeaders.indexOf(name));
      if (imageColumns.some(index => index < 0)) throw new Error("Images 工作表表头不完整，无法保存图片关联。");
      writeRowsAfterLastData(imagesSheet,imageRows,imageColumns,0);
    }

    const output = XLSX.write(workbook,{bookType:"xlsx",type:"array",cellDates:true});
    await writeWorkbookBytes(output,snapshot,styleSnapshot,workbook);
    writeCompleted = true;
    for (const path of shiftedImagePathsToDelete) { try { await removeProjectFile(path); } catch (cleanupError) { console.warn("顺延图片旧文件清理失败：", path, cleanupError); } }
    hasUnsavedChanges = false;
    setFormMessage(`${insertAtCount !== null ? `从第${startCount}次开始插入` : `从第${startCount}次开始保存`} ${quantity} 条导随记录。`);
    await recordTableModification(quantity);
    clearForm(false);
    insertAtCount = null;
    await loadSelectedWorkbook();
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    return true;
  } catch (error) {
    if (writeCompleted) {
      hasUnsavedChanges = false;
      $("saveStatus").textContent = "已保存 · 刷新异常";
      setFormMessage(`记录已经写入 Excel。后续操作提示：${error.message || error}`,true);
      return true;
    }
    if (createdImageNames.length && projectDirectoryHandle) {
      try { const a=await projectDirectoryHandle.getDirectoryHandle("assets"); const d=await a.getDirectoryHandle("images"); for (const name of createdImageNames) await d.removeEntry(name); } catch (_) {}
    }
    hasUnsavedChanges = true;
    $("saveStatus").textContent = `保存失败：${error.message || error}`;
    setFormMessage(`保存失败：${error.message || error}`,true);
    return false;
  } finally {
    button.textContent = originalText;
    updateSaveAvailability();
  }
}

function insertRecordRows(sheet, indexes, startCount, rowsToInsert) {
  const columns = Object.values(indexes);
  compactDataRows(sheet, columns, 0);
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  const countCol = indexes["次数"];
  let insertRow = range.e.r + 1;
  for (let r=1; r<=range.e.r; r++) {
    const n = Number(sheet[XLSX.utils.encode_cell({r,c:countCol})]?.v);
    if (Number.isFinite(n) && n >= startCount) { insertRow = r; break; }
  }
  const endRow = range.e.r;
  for (let r=endRow; r>=insertRow; r--) {
    for (let c=range.s.c; c<=range.e.c; c++) {
      const from = XLSX.utils.encode_cell({r,c});
      const to = XLSX.utils.encode_cell({r:r+rowsToInsert.length,c});
      if (sheet[from]) sheet[to] = {...sheet[from]}; else delete sheet[to];
    }
  }
  for (let r=insertRow+rowsToInsert.length; r<=endRow+rowsToInsert.length; r++) {
    const cell = sheet[XLSX.utils.encode_cell({r,c:countCol})];
    const n = Number(cell?.v);
    if (cell && Number.isFinite(n) && n >= startCount) sheet[XLSX.utils.encode_cell({r,c:countCol})] = {...cell,t:"n",v:n+rowsToInsert.length};
  }
  rowsToInsert.forEach((row,offset) => {
    const r = insertRow + offset;
    row.forEach((value,c) => { if (value !== undefined) sheet[XLSX.utils.encode_cell({r,c})] = typeof value === "number" ? {t:"n",v:value} : {t:"s",v:String(value)}; });
  });
  range.e.r = endRow + rowsToInsert.length;
  sheet["!ref"] = XLSX.utils.encode_range(range);
}

async function shiftImageRecordIds(workbook, startCount, amount, createdImageNames) {
  const sheet = workbook.Sheets["Images"];
  if (!sheet) return [];
  const rows = XLSX.utils.sheet_to_json(sheet,{header:1,defval:"",raw:true});
  const header = rows[0] || [];
  const idCol = header.indexOf("记录编号"), pathCol = header.indexOf("图片路径");
  if (idCol < 0 || pathCol < 0) throw new Error("Images 工作表缺少「记录编号」或「图片路径」列。");
  const oldPaths = [];
  for (let r=1; r<rows.length; r++) {
    const id = Number(rows[r][idCol]);
    if (!Number.isFinite(id) || id < startCount) continue;
    const idAddress = XLSX.utils.encode_cell({r,c:idCol});
    sheet[idAddress] = {t:"n",v:id+amount};
    const oldPath = String(rows[r][pathCol] || "").trim();
    if (!oldPath) continue;
    const parts = oldPath.replace(/\\/g,"/").split("/").filter(Boolean);
    let dir = projectDirectoryHandle;
    for (const part of parts.slice(0,-1)) dir = await dir.getDirectoryHandle(part);
    const oldHandle = await dir.getFileHandle(parts[parts.length-1]);
    const oldFile = await oldHandle.getFile();
    const newName = `${id+amount}_${Date.now()}_shift_${parts[parts.length-1].replace(/^\d+_/,"")}`;
    const newHandle = await dir.getFileHandle(newName,{create:true});
    const writable = await newHandle.createWritable();
    await writable.write(oldFile);
    await writable.close();
    createdImageNames.push(newName);
    const newPath = [...parts.slice(0,-1),newName].join("/");
    sheet[XLSX.utils.encode_cell({r,c:pathCol})] = {t:"s",v:newPath};
    oldPaths.push(oldPath);
  }
  return oldPaths;
}

function getModificationCounterKey() {
  return `ff14-duty-table-modifications:${projectDirectoryHandle?.name || "project"}:${selectedFileHandle?.name || "workbook"}`;
}
const modificationReminderText = "亲爱的战斗指导者，您已经修改了20次导随记录，请注意备份和删除data文件夹里backups文件夹内的备份表格。内存王者可以无视此条提醒。";
function clearModificationReminder() {
  if ($("formMessage").textContent === modificationReminderText) setFormMessage("");
}
function showModificationReminderIfNeeded() {
  let count = 0, reminded = 0;
  try {
    count = Number.parseInt(localStorage.getItem(getModificationCounterKey()) || "0",10) || 0;
    reminded = Number.parseInt(localStorage.getItem(`${getModificationCounterKey()}:reminded`) || "0",10) || 0;
  } catch (_) {}
  // 只在刚好达到提醒节点时恢复提示；第21次及之后不再让上一轮提示常驻。
  if (reminded > 0 && count === reminded && count % 20 === 0) {
    setFormMessage(modificationReminderText);
  } else {
    clearModificationReminder();
  }
}
async function recordTableModification(amount = 1) {
  const key = getModificationCounterKey();
  let count = 0, reminded = 0;
  try {
    count = Number.parseInt(localStorage.getItem(key) || "0",10) || 0;
    reminded = Number.parseInt(localStorage.getItem(`${key}:reminded`) || "0",10) || 0;
  } catch (_) {}
  count += Math.max(1, Number(amount) || 1);
  try { localStorage.setItem(key,String(count)); } catch (_) {}
  const threshold = Math.floor(count / 20) * 20;
  if (threshold > reminded) {
    try { localStorage.setItem(`${key}:reminded`,String(threshold)); } catch (_) {}
    setFormMessage(modificationReminderText);
  } else if (count > reminded) {
    // 离开20次提醒节点（例如第21次修改）后，清除上一轮提醒。
    clearModificationReminder();
  }
}

$("clearFormButton").addEventListener("click", () => { if (hasUnsavedChanges && !confirm("当前表单有未保存内容，确定清空吗？")) return; clearForm(true); });

const importDialog = $("importDialog");
let importPreviewRows = [];

// 自动导入：插件文件句柄保存在 IndexedDB；通过定时读取文件快照检测变化。
let pluginJsonFileHandle = null;
let autoImportTimer = null;
let autoImportBusy = false;
let autoImportHistory = null;
let autoImportLastFingerprint = "";
let autoImportLastForcedCheckAt = 0;
let autoImportGeneration = 0;
let autoImportInitCandidates = [];
const AUTO_IMPORT_INTERVAL = 2500;

const downloadProjectButton = $("downloadProjectButton");
const projectDownloadDialog = $("projectDownloadDialog");
const projectDownloadWrap = downloadProjectButton.closest(".project-download-wrap");
const autoUploadHelpWrap = downloadProjectButton.closest(".auto-upload-help-wrap");
const setProjectDownloadOpen = (open) => {
  projectDownloadDialog.hidden = !open;
  downloadProjectButton.setAttribute("aria-expanded", String(open));
  autoUploadHelpWrap.classList.toggle("project-download-open", open);
};
downloadProjectButton.addEventListener("click", (event) => {
  event.stopPropagation();
  setProjectDownloadOpen(projectDownloadDialog.hidden);
});
projectDownloadDialog.addEventListener("click", (event) => event.stopPropagation());
document.addEventListener("click", (event) => {
  if (!event.target.closest(".project-download-wrap")) setProjectDownloadOpen(false);
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !projectDownloadDialog.hidden) {
    setProjectDownloadOpen(false);
    downloadProjectButton.focus();
  }
});

$("autoUploadTestButton").addEventListener("click", () => {
  const button = $("autoUploadTestButton");
  const controls = $("autoImportActions");
  const willShow = controls.hidden;
  controls.hidden = !willShow;
  button.setAttribute("aria-expanded", String(willShow));
});

const autoUploadHelpButton = $("autoUploadHelpButton");
const autoUploadHelpPopup = $("autoUploadHelpPopup");
autoUploadHelpButton.addEventListener("click", (event) => {
  event.stopPropagation();
  const willShow = autoUploadHelpPopup.hidden;
  autoUploadHelpPopup.hidden = !willShow;
  autoUploadHelpButton.setAttribute("aria-expanded", String(willShow));
});
document.addEventListener("click", (event) => {
  if (!event.target.closest(".auto-upload-help-wrap")) {
    autoUploadHelpPopup.hidden = true;
    autoUploadHelpButton.setAttribute("aria-expanded", "false");
  }
});
document.addEventListener("keydown", (event) => {
  if (event.key === "Escape" && !autoUploadHelpPopup.hidden) {
    autoUploadHelpPopup.hidden = true;
    autoUploadHelpButton.setAttribute("aria-expanded", "false");
    autoUploadHelpButton.focus();
  }
});

function setAutoImportStatus(message, isError = false) {
  const status = $("autoImportStatus");
  if (!status) return;
  status.textContent = message;
  status.classList.toggle("warning", Boolean(isError));
  status.classList.toggle("status", !isError);
}
function updateAutoImportControls() {
  const toggle = $("toggleAutoImportButton");
  if (!toggle) return;
  toggle.disabled = !pluginJsonFileHandle;
  toggle.textContent = autoImportTimer ? "暂停自动监视" : "开始自动监视";
}
function stopAutoImportMonitor() {
  if (autoImportTimer) clearInterval(autoImportTimer);
  autoImportTimer = null;
  autoImportGeneration++;
  updateAutoImportControls();
}
function startAutoImportMonitor() {
  if (autoImportTimer || !pluginJsonFileHandle) return;
  autoImportTimer = setInterval(() => pollPluginJsonFile(false), AUTO_IMPORT_INTERVAL);
  updateAutoImportControls();
  pollPluginJsonFile(true);
}
function parsePluginJsonText(sourceText) {
  let records;
  try { records = JSON.parse(sourceText); }
  catch (_) {
    try { records = JSON.parse(`[${sourceText}]`); }
    catch { throw new Error("不支持的 JSON 文件格式。"); }
  }
  if (!Array.isArray(records)) {
    if (records && typeof records === "object") records = [records];
    else throw new Error("不支持的 JSON 文件格式。");
  }
  if (!records.every(record => record && typeof record === "object" && !Array.isArray(record))) {
    throw new Error("不支持的 JSON 文件格式。");
  }
  return records;
}
function isEligiblePluginRecord(record) {
  return /随机任务\s*[:：]?\s*指导者任务/.test(String(record?.RouletteType ?? ""))
    && record?.IsCompleted !== false
    && String(record?.IsCompleted).trim().toLowerCase() !== "false";
}
function normalizeIdentityText(value) {
  return String(value ?? "").normalize("NFKC").trim().replace(/\s+/g, " ").toLowerCase();
}
function normalizeIdentityDate(value) {
  const raw = String(value ?? "").normalize("NFKC").trim();
  const explicit = raw.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})/);
  if (explicit) return `${explicit[1]}/${explicit[2].padStart(2, "0")}/${explicit[3].padStart(2, "0")}`;
  const date = importDateValue(value);
  return normalizeIdentityText(date).replace(/[.-]/g, "/");
}
function normalizeIdentityTime(value) {
  const text = String(value ?? "").normalize("NFKC").trim();
  const match = text.match(/(?:^|[T\s])(\d{1,2}):(\d{2})(?::(\d{2}))?/);
  if (match) return `${match[1].padStart(2, "0")}:${match[2]}:${(match[3] || "00").padStart(2, "0")}`;
  return normalizeIdentityText(text);
}
function pluginRecordIdentityFields(record) {
  return [
    normalizeIdentityText(record?.RouletteType),
    normalizeIdentityDate(record?.Date),
    normalizeIdentityTime(record?.StartedAt),
    normalizeIdentityTime(record?.EndedAt),
    normalizeIdentityText(record?.ContentName),
    normalizeIdentityText(record?.JobName)
  ];
}
async function getPluginRecordHash(record) {
  if (!globalThis.crypto?.subtle) throw new Error("当前浏览器环境不支持 SHA-256，无法安全启用自动去重。请使用最新版 Chrome 或 Edge。 ");
  const payload = JSON.stringify(pluginRecordIdentityFields(record));
  const digest = await crypto.subtle.digest("SHA-256", new TextEncoder().encode(payload));
  return Array.from(new Uint8Array(digest), byte => byte.toString(16).padStart(2, "0")).join("");
}
function pluginRecordToImportRow(record) {
  return {
    date: importDateValue(record.Date),
    job: canonicalImportName(record.JobName, loadedWorkbookData?.jobs || []),
    duty: canonicalImportName(record.ContentName, loadedWorkbookData?.duties || []),
    comment: "",
    imageText: "",
    _sourceRecord: record
  };
}
async function getProjectDataDirectoryForImport() {
  if (!projectDirectoryHandle) throw new Error("请先连接项目文件夹。");
  await requestRW(projectDirectoryHandle);
  return projectDirectoryHandle.getDirectoryHandle("data");
}
async function readAutoImportHistory() {
  const dataDir = await getProjectDataDirectoryForImport();
  let handle;
  try { handle = await dataDir.getFileHandle("import-history.json"); }
  catch (error) { if (error.name === "NotFoundError") return null; throw error; }
  const file = await handle.getFile();
  let parsed;
  try { parsed = JSON.parse(await file.text()); }
  catch { throw new Error("data/import-history.json 格式损坏。为避免重复导入，自动监视已暂停，请勿删除或覆盖该文件。"); }
  if (!parsed || parsed.version !== 1 || !Array.isArray(parsed.imported)) {
    throw new Error("data/import-history.json 内容不符合当前版本格式。为避免重复导入，自动监视已暂停。");
  }
  return { version: 1, imported: new Set(parsed.imported.filter(value => typeof value === "string")) };
}
async function writeAutoImportHistory(history) {
  const dataDir = await getProjectDataDirectoryForImport();
  const handle = await dataDir.getFileHandle("import-history.json", { create: true });
  const content = JSON.stringify({ version: 1, imported: Array.from(history.imported) }, null, 2);
  const writable = await handle.createWritable();
  try { await writable.write(content); await writable.close(); }
  catch (error) { try { await writable.abort(); } catch (_) {} throw error; }
  const verified = JSON.parse(await (await handle.getFile()).text());
  const verifiedIds = new Set(Array.isArray(verified.imported) ? verified.imported : []);
  if (verifiedIds.size !== history.imported.size || Array.from(history.imported).some(id => !verifiedIds.has(id))) {
    throw new Error("导入历史写入后核验失败。");
  }
}
function getPluginMatchKey(record) {
  const row = pluginRecordToImportRow(record);
  const parts = [normalizeIdentityDate(row.date), normalizeIdentityText(row.job), normalizeIdentityText(row.duty)];
  return parts.every(Boolean) ? JSON.stringify(parts) : "";
}
function getWorkbookMatchSequence() {
  if (!currentWorkbook) return [];
  const { rows, indexes } = getRecordSheet(currentWorkbook);
  const result = [];
  for (let index = 1; index < rows.length; index++) {
    const row = rows[index] || [];
    const record = {
      Date: row[indexes["日期"]],
      JobName: row[indexes["职业"]],
      ContentName: row[indexes["副本名"]]
    };
    const key = getPluginMatchKey(record);
    if (key) result.push({ key, excelRow: index + 1 });
  }
  return result;
}
function findLongestOrderedPluginMatches(pluginRecords, workbookRecords) {
  const pluginPositions = new Map();
  pluginRecords.forEach((record, index) => {
    const key = getPluginMatchKey(record);
    if (!key) return;
    if (!pluginPositions.has(key)) pluginPositions.set(key, []);
    pluginPositions.get(key).push(index);
  });
  let pairCount = 0;
  for (const item of workbookRecords) pairCount += pluginPositions.get(item.key)?.length || 0;
  const matches = [];
  if (pairCount <= 500000) {
    // Hunt–Szymanski：以最长公共子序列方式匹配，保留双方记录的先后顺序。
    const tails = [], tailNodes = [];
    for (let excelIndex = 0; excelIndex < workbookRecords.length; excelIndex++) {
      const positions = pluginPositions.get(workbookRecords[excelIndex].key) || [];
      for (let p = positions.length - 1; p >= 0; p--) {
        const pluginIndex = positions[p];
        let low = 0, high = tails.length;
        while (low < high) {
          const middle = (low + high) >> 1;
          if (tails[middle] < pluginIndex) low = middle + 1;
          else high = middle;
        }
        const node = { pluginIndex, excelIndex, previous: low > 0 ? tailNodes[low - 1] : null };
        if (low === tails.length || pluginIndex < tails[low]) {
          tails[low] = pluginIndex;
          tailNodes[low] = node;
        }
      }
    }
    let node = tailNodes.length ? tailNodes[tailNodes.length - 1] : null;
    while (node) { matches.push({ pluginIndex: node.pluginIndex, excelIndex: node.excelIndex }); node = node.previous; }
    matches.reverse();
  } else {
    // 极端重复数据时避免构造过大的匹配图，改用有界前瞻的顺序匹配。
    let i = 0, j = 0;
    while (i < workbookRecords.length && j < pluginRecords.length) {
      if (workbookRecords[i].key === getPluginMatchKey(pluginRecords[j])) {
        matches.push({ pluginIndex: j, excelIndex: i }); i++; j++; continue;
      }
      let nextPlugin = -1, nextExcel = -1;
      for (let step = 1; step <= 80 && j + step < pluginRecords.length; step++) {
        if (workbookRecords[i].key === getPluginMatchKey(pluginRecords[j + step])) { nextPlugin = step; break; }
      }
      for (let step = 1; step <= 80 && i + step < workbookRecords.length; step++) {
        if (workbookRecords[i + step].key === getPluginMatchKey(pluginRecords[j])) { nextExcel = step; break; }
      }
      if (nextPlugin >= 0 && (nextExcel < 0 || nextPlugin <= nextExcel)) j += nextPlugin;
      else if (nextExcel >= 0) i += nextExcel;
      else { i++; j++; }
    }
  }
  return matches;
}
function openAutoImportInitialization(pluginRecords) {
  const workbookRecords = getWorkbookMatchSequence();
  const matches = findLongestOrderedPluginMatches(pluginRecords, workbookRecords);
  autoImportInitCandidates = matches.map(match => pluginRecords[match.pluginIndex]);
  autoImportInitSourceRecords = pluginRecords;
  const body = $("autoImportInitTableBody");
  body.replaceChildren();
  autoImportInitCandidates.forEach((record, index) => {
    const row = pluginRecordToImportRow(record);
    const tr = document.createElement("tr");
    for (const key of ["date", "job", "duty"]) {
      const td = document.createElement("td");
      td.textContent = String(row[key] || "");
      tr.append(td);
    }
    const checkCell = document.createElement("td");
    checkCell.className = "import-check-column";
    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = true;
    checkbox.className = "import-row-check auto-import-match-check";
    checkbox.dataset.index = String(index);
    checkCell.append(checkbox);
    tr.append(checkCell);
    body.append(tr);
  });
  $("autoImportInitSummary").textContent = `找到 ${matches.length} 条可能已经导入的记录。请取消勾选匹配错误的记录。`;
  $("autoImportInitEmpty").hidden = matches.length > 0;
  $("autoImportInitEmpty").textContent = "没有找到可匹配的旧记录。确认后，插件文件中的记录将作为待导入记录处理。";
  $("autoImportInitTableWrap").hidden = matches.length === 0;
  if (!$("autoImportInitDialog").open) $("autoImportInitDialog").showModal();
  document.documentElement.classList.add("import-dialog-open");
  document.body.classList.add("import-dialog-open");
}
function closeAutoImportInitialization() {
  if ($("autoImportInitDialog").open) $("autoImportInitDialog").close();
  document.documentElement.classList.remove("import-dialog-open");
  document.body.classList.remove("import-dialog-open");
}
$("closeAutoImportInitButton").addEventListener("click", closeAutoImportInitialization);
$("autoImportInitDialog").addEventListener("click", event => { if (event.target === $("autoImportInitDialog")) closeAutoImportInitialization(); });
$("autoImportInitDialog").addEventListener("close", () => {
  document.documentElement.classList.remove("import-dialog-open");
  document.body.classList.remove("import-dialog-open");
});
$("confirmAutoImportInitButton").addEventListener("click", async () => {
  const button = $("confirmAutoImportInitButton");
  button.disabled = true;
  const originalText = button.textContent;
  button.textContent = "正在保存匹配结果……";
  try {
    const selected = autoImportInitCandidates.filter((record, index) => $("autoImportInitTableBody").querySelector(`.auto-import-match-check[data-index="${index}"]`)?.checked);
    const history = { version: 1, imported: new Set() };
    for (const record of selected) history.imported.add(await getPluginRecordHash(record));
    await writeAutoImportHistory(history);
    autoImportHistory = history;
    autoImportLastFingerprint = "";
    closeAutoImportInitialization();
    setAutoImportStatus(`已确认 ${selected.length} 条旧记录，自动监视已启动`);
    startAutoImportMonitor();
  } catch (error) {
    setAutoImportStatus(`初始化失败：${error.message || error}`, true);
    alert(error.message || String(error));
  } finally {
    button.textContent = originalText;
    button.disabled = false;
  }
});
async function prepareAutoImportForHandle(requestPermission = false) {
  if (!pluginJsonFileHandle) throw new Error("请先选择插件文件。");
  if (!projectDirectoryHandle || !currentWorkbook) throw new Error("请先连接项目文件夹并读取 Excel。");
  let permission = await pluginJsonFileHandle.queryPermission({ mode: "read" });
  if (permission !== "granted" && requestPermission) permission = await pluginJsonFileHandle.requestPermission({ mode: "read" });
  if (permission !== "granted") {
    setAutoImportStatus("插件文件需要重新授权", true);
    updateAutoImportControls();
    return;
  }
  const file = await pluginJsonFileHandle.getFile();
  if (!/\.json$/i.test(file.name)) throw new Error("所选文件不是 JSON 文件。");
  const records = parsePluginJsonText(await file.text()).filter(isEligiblePluginRecord);
  const history = await readAutoImportHistory();
  if (!history) {
    stopAutoImportMonitor();
    autoImportHistory = null;
    openAutoImportInitialization(records);
    setAutoImportStatus(`已读取 ${records.length} 条有效记录，等待确认首次匹配`);
    return;
  }
  autoImportHistory = history;
  autoImportLastFingerprint = "";
  startAutoImportMonitor();
  setAutoImportStatus("自动监视已启动");
}
$("choosePluginFileButton").addEventListener("click", async () => {
  if (!window.showOpenFilePicker) {
    alert("当前浏览器不支持选择并持续读取本地文件。请使用最新版 Chrome 或 Edge。");
    return;
  }
  if (!projectDirectoryHandle || !currentWorkbook) {
    alert("请先连接项目文件夹并读取 Excel。");
    return;
  }
  try {
    const handles = await window.showOpenFilePicker({ id: "ff14-plugin-json", multiple: false });
    const handle = handles[0];
    if (!handle) return;
    stopAutoImportMonitor();
    pluginJsonFileHandle = handle;
    autoImportHistory = null;
    autoImportLastFingerprint = "";
    autoImportLastForcedCheckAt = 0;
    await saveHandle(PLUGIN_KEY, pluginJsonFileHandle);
    updateAutoImportControls();
    await prepareAutoImportForHandle(true);
  } catch (error) {
    if (error.name !== "AbortError") setAutoImportStatus(`选择失败：${error.message || error}`, true);
  }
});
$("toggleAutoImportButton").addEventListener("click", async () => {
  if (autoImportTimer) {
    stopAutoImportMonitor();
    setAutoImportStatus("自动监视已暂停");
    return;
  }
  try {
    if (!pluginJsonFileHandle) throw new Error("请先选择插件文件。");
    await prepareAutoImportForHandle(true);
  } catch (error) { setAutoImportStatus(`无法启动：${error.message || error}`, true); }
});
async function restoreAutoImportForProject() {
  if (!projectDirectoryHandle || !currentWorkbook) return;
  if (!pluginJsonFileHandle) {
    try { pluginJsonFileHandle = await getHandle(PLUGIN_KEY); }
    catch (_) { pluginJsonFileHandle = null; }
  }
  if (!pluginJsonFileHandle) { updateAutoImportControls(); return; }
  updateAutoImportControls();
  if (autoImportTimer) return;
  try {
    const permission = await pluginJsonFileHandle.queryPermission({ mode: "read" });
    if (permission !== "granted") {
      setAutoImportStatus("插件文件待授权，点击「开始自动监视」恢复", true);
      return;
    }
    const history = await readAutoImportHistory();
    if (!history) {
      setAutoImportStatus("等待首次匹配，请点击「开始自动监视」");
      return;
    }
    autoImportHistory = history;
    autoImportLastFingerprint = "";
    autoImportLastForcedCheckAt = 0;
    startAutoImportMonitor();
  } catch (error) {
    setAutoImportStatus(`恢复监视失败：${error.message || error}`, true);
  }
}
function findLastOccupiedWorksheetRow(sheet) {
  let lastRow = 0;
  for (const [address, cell] of Object.entries(sheet || {})) {
    if (!/^[A-Z]+\d+$/i.test(address) || !isCellDataPresent(cell)) continue;
    const decoded = XLSX.utils.decode_cell(address);
    if (decoded.r > lastRow) lastRow = decoded.r;
  }
  return lastRow;
}
async function appendAutoImportedRecords(records) {
  if (!records.length) return;
  if (hasUnsavedChanges) throw new Error("当前表单还有未保存修改，自动导入暂缓；保存或清空当前编辑后会自动继续。");
  const { backupDir } = await getProjectFolders();
  const snapshot = await readWorkbookSnapshot();
  const workbook = XLSX.read(snapshot.bytes, { type: "array", cellDates: true });
  const styleSnapshot = await captureWorkbookCellStyles(workbook, snapshot.bytes);
  const { sheet, indexes } = getRecordSheet(workbook);
  const firstRow = findLastOccupiedWorksheetRow(sheet) + 1;
  let nextCount = getNextRecordCount(workbook);
  const previousRow = Math.max(0, firstRow - 1);
  const columns = Object.values(indexes);
  records.forEach((record, offset) => {
    const rowIndex = firstRow + offset;
    const values = {
      "日期": importDateValue(record.Date),
      "次数": nextCount++,
      "职业": canonicalImportName(record.JobName, loadedWorkbookData?.jobs || []),
      "副本名": canonicalImportName(record.ContentName, loadedWorkbookData?.duties || []),
      "感言": ""
    };
    for (const [header, column] of Object.entries(indexes)) {
      const value = values[header];
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: column });
      const previousAddress = XLSX.utils.encode_cell({ r: previousRow, c: column });
      const previousCell = sheet[previousAddress];
      const styleId = previousCell?.s ?? styleSnapshot.maps?.Records?.[previousAddress];
      const cell = typeof value === "number" ? { t: "n", v: value } : { t: "s", v: String(value ?? "") };
      if (Number.isInteger(styleId) && styleId > 0) cell.s = styleId;
      sheet[address] = cell;
    }
  });
  const range = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
  range.e.r = Math.max(range.e.r, firstRow + records.length - 1);
  range.e.c = Math.max(range.e.c, ...columns);
  sheet["!ref"] = XLSX.utils.encode_range(range);
  await writeBackup(backupDir, snapshot.file, snapshot.bytes);
  const output = XLSX.write(workbook, { bookType: "xlsx", type: "array", cellDates: true });
  await writeWorkbookBytes(output, snapshot, styleSnapshot, workbook);
  await recordTableModification(records.length);
  await loadSelectedWorkbook();
  $("saveStatus").textContent = "自动导入已保存";
  $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
}
async function pollPluginJsonFile(forceRead = false) {
  if (autoImportBusy || !autoImportTimer || !pluginJsonFileHandle || !autoImportHistory) return;
  const generation = autoImportGeneration;
  const fileHandle = pluginJsonFileHandle;
  const history = autoImportHistory;
  autoImportBusy = true;
  try {
    const permission = await fileHandle.queryPermission({ mode: "read" });
    if (generation !== autoImportGeneration) return;
    if (permission !== "granted") {
      stopAutoImportMonitor();
      setAutoImportStatus("插件文件授权已失效，点击「开始自动监视」重新授权", true);
      return;
    }
    const firstFile = await fileHandle.getFile();
    if (generation !== autoImportGeneration) return;
    const firstFingerprint = `${firstFile.lastModified}:${firstFile.size}`;
    const forceContentCheck = forceRead || Date.now() - autoImportLastForcedCheckAt >= 15000;
    if (!forceContentCheck && firstFingerprint === autoImportLastFingerprint) return;
    await new Promise(resolve => setTimeout(resolve, 300));
    const stableFile = await fileHandle.getFile();
    if (generation !== autoImportGeneration) return;
    const stableFingerprint = `${stableFile.lastModified}:${stableFile.size}`;
    if (firstFingerprint !== stableFingerprint) {
      setAutoImportStatus("插件文件正在写入，稍后重新检查");
      return;
    }
    const sourceText = await stableFile.text();
    autoImportLastForcedCheckAt = Date.now();
    let allRecords;
    try { allRecords = parsePluginJsonText(sourceText); }
    catch (error) {
      setAutoImportStatus("插件文件可能尚未写入完成，稍后重试");
      return;
    }
    const eligible = allRecords.filter(isEligiblePluginRecord);
    const newRecords = [];
    const pendingHashes = new Set();
    for (const record of eligible) {
      const hash = await getPluginRecordHash(record);
      if (generation !== autoImportGeneration) return;
      if (!history.imported.has(hash) && !pendingHashes.has(hash)) {
        pendingHashes.add(hash);
        newRecords.push({ record, hash });
      }
    }
    if (!newRecords.length) {
      autoImportLastFingerprint = stableFingerprint;
      setAutoImportStatus(`自动监视中 · ${eligible.length} 条记录 · 暂无新增`);
      return;
    }
    if (generation !== autoImportGeneration || !autoImportTimer) return;
    if (hasUnsavedChanges) {
      setAutoImportStatus(`发现 ${newRecords.length} 条新增记录，等待当前编辑保存后追加`);
      return;
    }
    setAutoImportStatus(`发现 ${newRecords.length} 条新增记录，正在追加到最后……`);
    await appendAutoImportedRecords(newRecords.map(item => item.record));
    for (const item of newRecords) history.imported.add(item.hash);
    try { await writeAutoImportHistory(history); }
    catch (historyError) {
      stopAutoImportMonitor();
      setAutoImportStatus(`记录已写入 Excel，但去重历史保存失败：${historyError.message || historyError}。请先处理历史文件，勿重新启动监视。`, true);
      return;
    }
    if (generation !== autoImportGeneration) return;
    autoImportHistory = history;
    autoImportLastFingerprint = stableFingerprint;
    setAutoImportStatus(`自动导入完成 · 新增 ${newRecords.length} 条 · 继续监视中`);
  } catch (error) {
    setAutoImportStatus(`自动监视遇到问题：${error.message || error}`, true);
  } finally {
    autoImportBusy = false;
  }
}

function openImportDialog() {
  const latestCount = currentWorkbook ? getNextRecordCount(currentWorkbook) : 1;
  $("importStartNumber").value = String(Number.isFinite(latestCount) && latestCount > 0 ? latestCount : 1);
  if (!importDialog.open) importDialog.showModal();
  document.documentElement.classList.add("import-dialog-open");
  document.body.classList.add("import-dialog-open");
}
function closeImportDialog() {
  if (importDialog.open) importDialog.close();
  document.documentElement.classList.remove("import-dialog-open");
  document.body.classList.remove("import-dialog-open");
}
$("openImportDialogButton").addEventListener("click", openImportDialog);
$("closeImportDialogButton").addEventListener("click", closeImportDialog);
importDialog.addEventListener("click", event => { if (event.target === importDialog) closeImportDialog(); });
importDialog.addEventListener("close", () => {
  document.documentElement.classList.remove("import-dialog-open");
  document.body.classList.remove("import-dialog-open");
});
$("selectImportFileButton").addEventListener("click", () => $("importFileInput").click());
function normalizeImportHeader(value) {
  return String(value ?? "").normalize("NFKC").trim().toLowerCase().replace(/[\s_　-]/g, "");
}
function importHeaderIndex(headers, names) {
  const normalized = headers.map(normalizeImportHeader);
  for (const name of names) {
    const index = normalized.indexOf(normalizeImportHeader(name));
    if (index >= 0) return index;
  }
  for (const name of names) {
    const key = normalizeImportHeader(name);
    const index = normalized.findIndex(value => value && (value.includes(key) || key.includes(value)));
    if (index >= 0) return index;
  }
  return -1;
}
function importNameMatch(value, items) {
  const key = normalizeName(value);
  if (!key) return false;
  return (items || []).some(item => [item.name, ...(item.aliases || [])].some(name => normalizeName(name) === key));
}
function canonicalImportName(value, items) {
  const key = normalizeName(value);
  const match = (items || []).find(item => [item.name, ...(item.aliases || [])].some(name => normalizeName(name) === key));
  return match ? match.name : String(value ?? "").trim();
}
function importSampleMatch(values, items) {
  const candidates = values.map(value => String(value ?? "").trim()).filter(Boolean);
  for (let i = candidates.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [candidates[i], candidates[j]] = [candidates[j], candidates[i]];
  }
  return candidates.slice(0, 5).some(value => importNameMatch(value, items));
}
function importDateValue(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return `${value.getFullYear()}/${String(value.getMonth()+1).padStart(2,"0")}/${String(value.getDate()).padStart(2,"0")}`;
  }
  if (typeof value === "number" && Number.isFinite(value) && value > 0 && value < 100000) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y) return `${parsed.y}/${String(parsed.m).padStart(2,"0")}/${String(parsed.d).padStart(2,"0")}`;
  }
  const text = String(value ?? "").trim();
  if (/^\d{5}(?:\.\d+)?$/.test(text)) {
    const parsed = XLSX.SSF.parse_date_code(Number(text));
    if (parsed && parsed.y) return `${parsed.y}/${String(parsed.m).padStart(2,"0")}/${String(parsed.d).padStart(2,"0")}`;
  }
  const parsed = parseDateInput(text);
  return parsed ? formatDateText(parsed) : text;
}
function importLooksLikeDate(value) {
  if (value instanceof Date) return !Number.isNaN(value.getTime());
  const text = String(value ?? "").trim();
  if (/^\d{5}(?:\.\d+)?$/.test(text)) return Boolean(XLSX.SSF.parse_date_code(Number(text)));
  return Boolean(parseDateInput(text));
}
function detectImportTable(rows) {
  const jobs = loadedWorkbookData?.jobs || [];
  const duties = loadedWorkbookData?.duties || [];
  const headerAliases = {
    date: ["日期","记录日期","导随日期","时间","date","recorddate"],
    job: ["职业","职业名称","使用职业","job","jobname"],
    duty: ["副本名","副本名称","副本","任务名称","讨伐任务","内容名称","duty","dutyname"],
    comment: ["感言","备注","感想","评论","评语","心得","comment","remark"],
    taskType: ["任务类型","任务类别","任务分类"],
    completion: ["有完成情况"]
  };
  let best = null;
  const scanLimit = Math.min(rows.length, 40);
  for (let headerRow = 0; headerRow < scanLimit; headerRow++) {
    const headers = rows[headerRow] || [];
    const dataRows = rows.slice(headerRow + 1).filter(row => row.some(value => String(value ?? "").trim() !== ""));
    if (!dataRows.length) continue;
    const columns = {};
    for (const [kind, aliases] of Object.entries(headerAliases)) columns[kind] = importHeaderIndex(headers, aliases);
    if (columns.job < 0 || columns.duty < 0) {
      for (let col = 0; col < headers.length; col++) {
        const sample = dataRows.slice(0, 30).map(row => row[col]);
        if (columns.job < 0 && importSampleMatch(sample, jobs)) columns.job = col;
        else if (columns.duty < 0 && importSampleMatch(sample, duties)) columns.duty = col;
      }
    }
    if (columns.date < 0) {
      for (let col = 0; col < headers.length; col++) {
        if (dataRows.slice(0, 8).filter(row => importLooksLikeDate(row[col])).length >= 1) { columns.date = col; break; }
      }
    }
    const score = [columns.date, columns.job, columns.duty, columns.comment].filter(index => index >= 0).length;
    if (!best || score > best.score) best = { headerRow, headers, dataRows, columns, score };
    if (score === 4) break;
  }
  if (!best || best.score < 3 || best.columns.job < 0 || best.columns.duty < 0) {
    throw new Error("无法识别表头。请确认表格中有日期、职业和副本相关列；职业/副本列也支持通过现有数据库名称及外号识别。");
  }
  return best;
}
function renderImportPreview() {
  const body = $("importPreviewTableBody"); body.replaceChildren();
  importPreviewRows.forEach((row, index) => {
    const tr = document.createElement("tr");
    ["date", "job", "duty", "comment", "imageText"].forEach(key => {
      const td = document.createElement("td");
      td.textContent = String(row[key] || (key === "imageText" ? "—" : ""));
      if (key !== "imageText") {
        td.classList.add("import-editable-cell");
        td.title = "点击编辑此项";
        td.addEventListener("click", () => {
          if (td.querySelector("input, textarea")) return;
          const editor = document.createElement(key === "comment" ? "textarea" : "input");
          editor.value = String(row[key] ?? "");
          editor.className = "import-cell-editor";
          if (key === "date") editor.placeholder = "YYYY/MM/DD";
          td.replaceChildren(editor);
          editor.focus();
          const commit = () => { row[key] = editor.value.trim(); td.textContent = row[key]; };
          editor.addEventListener("blur", commit, { once: true });
          editor.addEventListener("keydown", event => {
            if (event.key === "Enter" && (key !== "comment" || !event.shiftKey)) { event.preventDefault(); editor.blur(); }
            if (event.key === "Escape") { editor.value = String(row[key] ?? ""); editor.blur(); }
          });
        });
      }
      tr.append(td);
    });
    const checkCell = document.createElement("td"); checkCell.className = "import-check-column";
    const checkbox = document.createElement("input"); checkbox.type = "checkbox"; checkbox.checked = true; checkbox.className = "import-row-check"; checkbox.dataset.index = String(index); checkCell.append(checkbox); tr.append(checkCell); body.append(tr);
  });
  $("importPreviewEmpty").hidden = importPreviewRows.length > 0;
  $("importPreviewTableWrap").hidden = importPreviewRows.length === 0;
  $("confirmImportButton").disabled = importPreviewRows.length === 0;
}
$("importFileInput").addEventListener("change", async event => {
  const file = event.target.files?.[0];
  $("importFileName").textContent = file ? file.name : "尚未选择文件";
  importPreviewRows = []; renderImportPreview();
  if (!file) return;
  try {
    let rows = [];
    let jsonRecords = null;
    if (/\.json$/i.test(file.name)) {
      jsonRecords = parsePluginJsonText(await file.text());
      importPreviewRows = jsonRecords.filter(isEligiblePluginRecord).map(record => pluginRecordToImportRow(record));
    } else if (/\.(xlsx|xls|csv|ods|tsv)$/i.test(file.name)) {
      const bytes = await file.arrayBuffer();
      const sourceBook = XLSX.read(bytes, {type:"array", cellDates:true});
      const sourceSheet = sourceBook.Sheets.Records || sourceBook.Sheets[sourceBook.SheetNames[0]];
      if (!sourceSheet) throw new Error("文件中没有可读取的工作表。");
      rows = XLSX.utils.sheet_to_json(sourceSheet, {header:1, defval:"", raw:true});
      const detected = detectImportTable(rows);
      const {dataRows, columns} = detected;
      const taskTypeIndex = columns.taskType;
      const completionIndex = columns.completion;
      const hasRandomTaskMarker = taskTypeIndex >= 0 && dataRows.some(row => String(row[taskTypeIndex] ?? "").includes("随机任务"));
      importPreviewRows = dataRows
        .filter(row => {
          if (hasRandomTaskMarker && !/随机任务\s*[:：]?\s*指导者任务/.test(String(row[taskTypeIndex] ?? ""))) return false;
          if (completionIndex >= 0) {
            const completion = String(row[completionIndex] ?? "").trim().toLowerCase();
            if (["false", "0", "否", "未完成"].includes(completion)) return false;
          }
          return true;
        })
        .map(row => ({
          date: columns.date >= 0 ? importDateValue(row[columns.date]) : "",
          job: columns.job >= 0 ? canonicalImportName(row[columns.job], loadedWorkbookData?.jobs || []) : "",
          duty: columns.duty >= 0 ? canonicalImportName(row[columns.duty], loadedWorkbookData?.duties || []) : "",
          comment: columns.comment >= 0 ? String(row[columns.comment] ?? "").trim() : "",
          imageText: ""
        }))
        .filter(item => [item.date, item.job, item.duty, item.comment].some(value => String(value ?? "").trim() !== ""));
      if (!importPreviewRows.length) throw new Error("表格中没有符合导入条件的记录（随机任务仅保留指导者任务，完成情况为 false 的记录会跳过）。");
      renderImportPreview();
      $("importFileName").textContent = `${file.name} · 识别到表头第 ${detected.headerRow + 1} 行，共 ${importPreviewRows.length} 条记录`;
      return;
    } else {
      throw new Error("不支持此文件类型。");
    }
    if (!importPreviewRows.length) throw new Error("文件中没有符合导入条件的指导者任务完成记录。");
    renderImportPreview();
    $("importFileName").textContent = `${file.name} · 共 ${importPreviewRows.length} 条记录`;
  } catch (error) {
    importPreviewRows = []; renderImportPreview();
    $("importFileName").textContent = `${file.name}（读取失败：${error.message || error}）`;
  }
});
$("confirmImportButton").addEventListener("click", async () => {
  const selected = importPreviewRows.filter((row, index) => $("importPreviewTableBody").querySelector(`.import-row-check[data-index="${index}"]`)?.checked);
  if (!selected.length) { alert("请至少勾选一条要导入的记录。"); return; }
  if (!selectedFileHandle || !loadedWorkbookData || !currentWorkbook) { alert("请先连接项目文件夹并读取 Excel。"); return; }
  const startCount = Number.parseInt($("importStartNumber").value, 10);
  const nextCount = getNextRecordCount(currentWorkbook);
  if (!Number.isInteger(startCount) || startCount < 1 || startCount > nextCount) { alert(`导入起始编号必须在 1 到 ${nextCount} 之间。`); return; }
  if (!confirm(`确定从第 ${startCount} 次开始导入 ${selected.length} 条记录吗？`)) return;
  const button = $("confirmImportButton"), originalText = button.textContent, createdFiles = [];
  button.disabled = true; button.textContent = "正在导入……";
  try {
    const {backupDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    const workbook = XLSX.read(snapshot.bytes, {type:"array", cellDates:true});
    const styleSnapshot = await captureWorkbookCellStyles(workbook, snapshot.bytes);
    const {sheet, indexes} = getRecordSheet(workbook);
    const rowsToInsert = selected.map((item, offset) => {
      const row = [];
      row[indexes["日期"]] = item.date;
      row[indexes["次数"]] = startCount + offset;
      row[indexes["职业"]] = item.job;
      row[indexes["副本名"]] = item.duty;
      row[indexes["感言"]] = item.comment;
      return row;
    });
    await writeBackup(backupDir, snapshot.file, snapshot.bytes);
    insertRecordRows(sheet, indexes, startCount, rowsToInsert);
    const oldImagePaths = await shiftImageRecordIds(workbook, startCount, selected.length, createdFiles);
    const output = XLSX.write(workbook, {bookType:"xlsx", type:"array", cellDates:true});
    await writeWorkbookBytes(output, snapshot, styleSnapshot, workbook);
    if (autoImportHistory && selected.some(item => item._sourceRecord)) {
      for (const item of selected) if (item._sourceRecord) autoImportHistory.imported.add(await getPluginRecordHash(item._sourceRecord));
      await writeAutoImportHistory(autoImportHistory);
    }
    for (const path of oldImagePaths) { try { await removeProjectFile(path); } catch (cleanupError) { console.warn("旧图片文件清理失败：", path, cleanupError); } }
    await recordTableModification(selected.length);
    hasUnsavedChanges = false;
    await loadSelectedWorkbook();
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    setFormMessage(`已成功导入 ${selected.length} 条导随记录。`);
    closeImportDialog();
  } catch (error) { showError(error); }
  finally { button.textContent = originalText; button.disabled = importPreviewRows.length === 0; }
});
function clearForm(markClean=true) {
  $("recordDate").value=""; $("recordDatePicker").value=""; $("jobInput").value=""; $("dutyInput").value=""; $("commentInput").replaceChildren(); $("imageInput").value="";
  selectedJob=null; selectedDuty=null; selectedImages=[];
  $("jobCandidates").replaceChildren(); $("dutyCandidates").replaceChildren(); $("jobCandidates").hidden=true; $("dutyCandidates").hidden=true; renderImageList();
  if (markClean) { hasUnsavedChanges=false; $("saveStatus").textContent="无未保存修改"; }
}

function showError(error) { console.error(error); $("readStatus").textContent=`状态：操作失败。${error.message||error}`; setFormMessage(error.message||String(error),true); }

setHistoryView(historyViewMode);
