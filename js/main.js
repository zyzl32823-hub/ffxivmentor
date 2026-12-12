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
    if (hasUnsavedChanges && !confirm("切换项目文件夹会放弃当前尚未保存的修改，确定继续吗？")) return;
    connectionSelectionVersion++;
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
function byteArraysEqual(left, right) {
  const a = new Uint8Array(left), b = new Uint8Array(right);
  if (a.length !== b.length) return false;
  for (let i = 0; i < a.length; i++) if (a[i] !== b[i]) return false;
  return true;
}

async function writeWorkbookBytes(output, sourceSnapshot) {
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
    await renderRecordHistory(workbook);
    $("readStatus").textContent = `已连接`;
    $("saveStatus").textContent = "无未保存修改";
    updateSaveAvailability();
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
    if (role && record.role !== role) return false;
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
  const comment = document.createElement("textarea"); comment.className = "record-edit-control"; comment.placeholder = ""; comment.value = record.comment || ""; comment.rows = 3; comment.dataset.field = "comment";
  const dateLabel = document.createElement("label"); dateLabel.textContent = "日期"; dateLabel.appendChild(dateWrap);
  const jobLabel = document.createElement("label"); jobLabel.textContent = "职业"; jobLabel.appendChild(jobMatch.wrap);
  const dutyLabel = document.createElement("label"); dutyLabel.textContent = "副本"; dutyLabel.appendChild(dutyMatch.wrap);
  const commentLabel = document.createElement("label"); commentLabel.className = "edit-comment-label"; commentLabel.textContent = "感言"; commentLabel.appendChild(comment);

  const imageLabel = document.createElement("label"); imageLabel.className = "edit-image-label"; imageLabel.textContent = "添加图片";
  const imageInput = document.createElement("input"); imageInput.type = "file"; imageInput.accept = "image/*"; imageInput.multiple = true; imageInput.className = "record-edit-control"; imageInput.dataset.field = "newImages";
  const imageStatus = document.createElement("span"); imageStatus.className = "edit-image-status"; imageStatus.textContent = "";
  imageInput.addEventListener("change", () => { imageStatus.textContent = imageInput.files.length ? `已选择 ${imageInput.files.length} 张图片` : ""; });
  imageLabel.append(imageInput, imageStatus);
  const existingImageRow = document.createElement("div"); existingImageRow.className = "edit-existing-images";
  const existingImageText = document.createElement("span"); existingImageText.textContent = record.images.length ? `已有 ${record.images.length} 张图片` : "没有已上传图片";
  const clearImages = document.createElement("button"); clearImages.type = "button"; clearImages.className = "secondary-button edit-clear-images"; clearImages.innerHTML = '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m-9 0 1 13h10l1-13M10 11v5m4-5v5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>'; clearImages.title = "清除已有图片"; clearImages.setAttribute("aria-label", "清除已有图片"); clearImages.dataset.field = "clearImages"; clearImages.dataset.clear = "false"; clearImages.disabled = !record.images.length;
  clearImages.addEventListener("click", () => { const clearing = clearImages.dataset.clear !== "true"; clearImages.dataset.clear = String(clearing); clearImages.innerHTML = clearing ? '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M9 7H4V2M4.5 7A8 8 0 1 1 4 14" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/></svg>' : '<svg viewBox="0 0 24 24" aria-hidden="true" focusable="false"><path d="M4 7h16M9 7V4h6v3m-9 0 1 13h10l1-13M10 11v5m4-5v5" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/></svg>'; clearImages.title = clearing ? "撤销清除" : "清除已有图片"; clearImages.setAttribute("aria-label", clearImages.title); clearImages.classList.toggle("pending-clear", clearing); });
  existingImageRow.append(existingImageText, clearImages);
  editor.append(dateLabel, jobLabel, dutyLabel, commentLabel, imageLabel, existingImageRow);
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
  const valueOf = field => editor.querySelector(`[data-field="${field}"]`)?.value.trim() || "";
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
    const {sheet, indexes} = getRecordSheet(workbook);
    const recordsRange = XLSX.utils.decode_range(sheet["!ref"] || "A1:A1");
    let rowIndex = -1;
    for (let r = recordsRange.s.r + 1; r <= recordsRange.e.r; r++) {
      const countCell = sheet[XLSX.utils.encode_cell({r, c:indexes["次数"]})];
      if (countCell && String(countCell.v) === String(record.count)) { rowIndex = r; break; }
    }
    if (rowIndex < 0) throw new Error(`找不到第 ${record.count} 次记录，请重新读取 Excel。`);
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
    await writeWorkbookBytes(output, snapshot);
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
    await writeWorkbookBytes(output, snapshot);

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

async function addEmptyRecords() {
  const quantity = Number.parseInt($("emptyRecordQuantity").value, 10);
  if (!Number.isInteger(quantity) || quantity < 1 || quantity > 500) { alert("请输入 1 到 500 之间的空记录数量。"); return; }
  const button = $("addEmptyRecordsButton"); button.disabled = true; button.textContent = "正在添加……";
  try {
    const {backupDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const file = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes, {type:"array", cellDates:true});
    const {sheet, rows, indexes} = getRecordSheet(workbook);
    let nextCount = 1;
    for (let i=1; i<rows.length; i++) {
      const n = Number(rows[i][indexes["次数"]]);
      if (Number.isFinite(n) && n >= nextCount) nextCount = n + 1;
    }
    const emptyRows = [];
    for (let i=0; i<quantity; i++) {
      const row = [];
      row[indexes["次数"]] = nextCount + i;
      for (const key of ["日期", "职业", "副本名", "感言"]) row[indexes[key]] = "";
      emptyRows.push(row);
    }
    writeRowsAfterLastData(sheet, emptyRows, Object.values(indexes), 0);
    const backupName = await writeBackup(backupDir, file, snapshot.bytes);
    const output = XLSX.write(workbook, {bookType:"xlsx", type:"array", cellDates:true});
    await writeWorkbookBytes(output, snapshot);
    await loadSelectedWorkbook();
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    $("recordTotal").scrollIntoView({behavior:"smooth", block:"nearest"});
  } catch (error) { alert(`添加空记录失败：${error.message || error}`); }
  finally { button.textContent = "添加空记录"; button.disabled = !(selectedFileHandle && loadedWorkbookData); }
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
          values.forEach((value,index)=>{ const td=document.createElement("td"); td.textContent=value; if(index===0)td.className="count-cell"; if(index===1)td.className="date-cell"; if(index===2)td.className="job-cell"; if(index===4)td.className="type-cell"; if(index===5)td.className="duty-cell"; if(index===6)td.className="level-cell"; if(index===7)td.className="comment-cell"; tr.appendChild(td); });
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
        const item=document.createElement("article"); item.className="record-item"; item.dataset.recordRow=String(record.recordRow); item.dataset.recordCount=String(record.count); item.dataset.role=record.role || "";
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
          if(record.comment){const comment=document.createElement("p"); comment.className="record-comment"; comment.textContent=record.comment; item.appendChild(comment);}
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
function renderTopDuties(records,total) {
  const host=$("topDutiesList"); host.replaceChildren();
  const mode=$("topDutiesMode")?.value || "all";
  const scoped = mode === "all" ? records : records.filter(r => r.type === mode);
  const denominator = scoped.length;
  const ranked=countByValue(scoped,r=>r.duty).filter(item=>item.name!=="未填写").slice(0,10);
  if (!ranked.length) { const p=document.createElement("p"); p.className="statistics-empty"; p.textContent="暂无副本记录"; host.appendChild(p); return; }
  // 总 TOP 10：严格按出现次数从高到低。副本类型顺序只用于下拉选项，不参与排行。
  // countByValue 已按数量降序排列，slice(0, 10) 后保持原顺序即可。
  const max=Math.max(...ranked.map(item=>item.count));
  ranked.forEach((item,index)=>{
    const row=document.createElement("div"); row.className="top-duty-row";
    const rank=document.createElement("span"); rank.className="top-duty-rank"; rank.textContent=String(index+1).padStart(2,"0");
    const name=document.createElement("span"); name.className="top-duty-name"; name.textContent=item.name;
    const track=document.createElement("span"); track.className="top-duty-track";
    const fill=document.createElement("span"); fill.style.width=`${item.count/max*100}%`; track.appendChild(fill);
    const value=document.createElement("span"); value.className="top-duty-value"; value.textContent=`${item.count} 次 · ${statPercent(item.count,denominator)}`;
    row.append(rank,name,track,value); host.appendChild(row);
  });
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
function renderStatistics() {
  if (!$("achievementGrid")) return;
  // Records 中每一条有次数的记录都代表一次完成的随机任务；空记录也计入成就和总次数。
  const records=historyRecords;
  const total=records.length;
  $("statisticsSummary").textContent=`累计 ${total.toLocaleString("zh-CN")} 次`;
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
    const all=document.createElement("option"); all.value="all"; all.textContent="总 TOP 10"; mode.appendChild(all);
    types.forEach(type=>{const option=document.createElement("option");option.value=type;option.textContent=`${type} TOP 10`;mode.appendChild(option);});
    mode.value=types.includes(current)?current:"all";
  }
  renderTopDuties(records,total);
  renderRouletteRates(rouletteRoleMode==="all"?records:records.filter(r=>r.role===rouletteRoleMode),rouletteRoleMode==="all"?total:records.filter(r=>r.role===rouletteRoleMode).length,rouletteRoleMode);
}
$("topDutiesMode")?.addEventListener("change",()=>renderTopDuties(historyRecords,historyRecords.length));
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
$("addEmptyRecordsButton").addEventListener("click", addEmptyRecords);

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
$("commentInput").addEventListener("input", markChanged);

$("imageInput").addEventListener("change", () => {
  const incoming = Array.from($("imageInput").files || []);
  for (const file of incoming) if (!selectedImages.some(x => x.name===file.name && x.size===file.size && x.lastModified===file.lastModified)) selectedImages.push(file);
  renderImageList(); markChanged();
});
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
  if (event.target.matches("input, textarea, select") && !["emptyRecordQuantity"].includes(event.target.id)) markChanged();
});
document.querySelector(".entry-panel").addEventListener("change", event => {
  if (event.target.matches('input[type="file"], input, textarea, select') && !["emptyRecordQuantity"].includes(event.target.id)) markChanged();
});
function markChanged() { hasUnsavedChanges = true; $("saveStatus").textContent = "有未保存修改"; updateSaveAvailability(); }
function updateSaveAvailability() { const ready = Boolean(selectedFileHandle && loadedWorkbookData); $("saveRecordButton").disabled = !ready; if ($("addEmptyRecordsButton")) $("addEmptyRecordsButton").disabled = !ready; }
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
function updateNextCount(workbook) { $("nextCount").textContent = String(getNextRecordCount(workbook)); }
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

$("saveRecordButton").addEventListener("click", () => saveRecord({force:true}));
async function saveRecord(options = {}) {
  // 保存按钮允许手动输入名称；匹配不到候选时保留原文本写入。
  const force = options.force !== false;
  const button = $("saveRecordButton");
  button.disabled = true; button.textContent = "正在保存……";
  const createdImageNames = [];
  let writeCompleted = false;
  try {
    if (!selectedFileHandle || !loadedWorkbookData) throw new Error("请先选择项目文件夹，并确认 data 目录中有 Excel 工作簿。");
    const dateText = $("recordDate").value.trim();
    const date = dateText ? parseDateInput(dateText) : null;
    if (dateText && !date) throw new Error("日期格式无法识别或日期不存在，请检查日期后重试");
    if (date) { $("recordDate").value = formatDateText(date); recordDatePicker.value = dateToISO(date); }
    if (!force && $("jobInput").value.trim() && !selectedJob) throw new Error("职业已填写但尚未从候选结果中选择正式名称；也可以留空。");
    if (!force && $("dutyInput").value.trim() && !selectedDuty) throw new Error("副本已填写但尚未从候选结果中选择正式名称；也可以留空。");
    const comment = $("commentInput").value.trim();
    const {imagesDir,backupDir} = await getProjectFolders();
    const snapshot = await readWorkbookSnapshot();
    selectedFileHandle = snapshot.handle;
    const currentFile = snapshot.file;
    const workbook = XLSX.read(snapshot.bytes,{type:"array",cellDates:true});
    const {sheet:recordsSheet,indexes} = getRecordSheet(workbook);
    const recordCount = getNextRecordCount(workbook);
    const backupName = await writeBackup(backupDir,currentFile,snapshot.bytes);

    const imageRows = [];
    for (let i=0;i<selectedImages.length;i++) {
      const file = selectedImages[i];
      const extension = (file.name.match(/\.[^.]+$/) || [""])[0].toLowerCase();
      const storedName = `${recordCount}_${Date.now()}_${i+1}_${safeFileName(file.name.replace(/\.[^.]+$/,""))}${extension}`;
      const imageHandle = await imagesDir.getFileHandle(storedName,{create:true});
      const writable = await imageHandle.createWritable(); await writable.write(file); await writable.close();
      createdImageNames.push(storedName);
      imageRows.push([recordCount,`assets/images/${storedName}`,i+1]);
    }

    const newRow = [];
    newRow[indexes["日期"]] = date ? formatDateText(date) : "";
    newRow[indexes["次数"]] = recordCount;
    const typedJob = $("jobInput").value.trim();
    const typedDuty = $("dutyInput").value.trim();
    const forcedJob = force && typedJob ? (matchName(typedJob, [...(loadedWorkbookData?.jobs || []), ...ROLE_ONLY_OPTIONS.map(name => ({name}))]).matches[0]?.item.name || typedJob) : "";
    const forcedDuty = force && typedDuty ? (matchName(typedDuty, loadedWorkbookData?.duties || []).matches[0]?.item.name || typedDuty) : "";
    newRow[indexes["职业"]] = selectedJob?.name || forcedJob;
    newRow[indexes["副本名"]] = selectedDuty?.name || forcedDuty;
    newRow[indexes["感言"]] = comment;
    const [appendedRowIndex] = writeRowsAfterLastData(recordsSheet, [newRow], Object.values(indexes), 0);
    if (date) {
      const dateCellAddress = XLSX.utils.encode_cell({r: appendedRowIndex, c: indexes["日期"]});
      // 日期以标准文本写入工作簿，避免 Excel 因列宽或日期序列格式显示为 ####；网页仍统一格式化显示。
      recordsSheet[dateCellAddress] = {t:"s", v:formatDateText(date)};
    }
    if (imageRows.length) {
      const imagesSheet = getImagesSheet(workbook);
      const imageRowsRaw = XLSX.utils.sheet_to_json(imagesSheet, { header: 1, defval: "", raw: true });
      const imageHeaders = imageRowsRaw[0] || [];
      const imageColumns = ["记录编号", "图片路径", "排序"].map(name => imageHeaders.indexOf(name));
      if (imageColumns.some(index => index < 0)) throw new Error("Images 工作表表头不完整，无法保存图片关联。");
      writeRowsAfterLastData(imagesSheet, imageRows, imageColumns, 0);
    }

    const output = XLSX.write(workbook,{bookType:"xlsx",type:"array",cellDates:true});
    await writeWorkbookBytes(output, snapshot);
    writeCompleted = true;

    hasUnsavedChanges = false;
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    setFormMessage(`第${recordCount}次导随记录已写入「${selectedFileHandle.name}」，并已从磁盘重新读取核验。`);
    clearForm(false);
    await loadSelectedWorkbook();
    $("saveStatus").textContent = "已保存";
    $("lastSaved").textContent = `上次保存：${new Date().toLocaleString()}`;
    return true;
  } catch (error) {
    if (writeCompleted) {
      // Excel 已经成功写入；后续界面刷新即使出错，也不能删除图片或谎报保存失败。
      hasUnsavedChanges = false;
      $("saveStatus").textContent = "已保存 · 刷新异常";
      setFormMessage(`记录已经写入 Excel。后续操作提示：${error.message || error}`,true);
      return true;
    } else {
      // Excel 写入失败时，尽量删除本次已复制但未能建立关联的图片文件。
      if (createdImageNames.length && projectDirectoryHandle) {
        try { const a=await projectDirectoryHandle.getDirectoryHandle("assets"); const d=await a.getDirectoryHandle("images"); for (const name of createdImageNames) await d.removeEntry(name); } catch (_) {}
      }
      hasUnsavedChanges = true;
      $("saveStatus").textContent = `保存失败：${error.message || error}`;
      setFormMessage(`保存失败：${error.message || error}`,true);
    }
    return false;
  } finally {
    button.textContent = "保存记录";
    updateSaveAvailability();
  }
}

$("clearFormButton").addEventListener("click", () => { if (hasUnsavedChanges && !confirm("当前表单有未保存内容，确定清空吗？")) return; clearForm(true); });
function clearForm(markClean=true) {
  $("recordDate").value=""; $("recordDatePicker").value=""; $("jobInput").value=""; $("dutyInput").value=""; $("commentInput").value=""; $("imageInput").value="";
  selectedJob=null; selectedDuty=null; selectedImages=[];
  $("jobCandidates").replaceChildren(); $("dutyCandidates").replaceChildren(); $("jobCandidates").hidden=true; $("dutyCandidates").hidden=true; renderImageList();
  if (markClean) { hasUnsavedChanges=false; $("saveStatus").textContent="无未保存修改"; }
}

function showError(error) { console.error(error); $("readStatus").textContent=`状态：操作失败。${error.message||error}`; setFormMessage(error.message||String(error),true); }

setHistoryView(historyViewMode);
