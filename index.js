const STORAGE_KEYS = {
  printerData: "printerData",
  selectedPrinter: "selectedPrinter",
  // Tên file Excel và thời điểm nhập gần nhất (hiện ở đầu danh sách)
  importInfo: "printerDataImport",
};

// Số dòng tiêu đề ở đầu sheet Excel cần bỏ qua
const EXCEL_HEADER_ROWS = 3;

const EXCEL_COLUMN_INDEX = {
  department: 2,
  shortDepartment: 3,
  requester: 4,
  officer: 5,
  representative: 6,
  representativeStaff: 7,
  daysW4: 8,
  monthW4: 9,
};

const REQUIRED_FIELDS = [
  "department",
  "shortDepartment",
  "requester",
  "officer",
  "representative",
  "representativeStaff",
];

const TABLE_FIELDS = Object.keys(EXCEL_COLUMN_INDEX);

const HISTORY_SEARCH_FIELDS = [
  "department",
  "shortDepartment",
  "requester",
  "officer",
  "representative",
  "representativeStaff",
];

// Lịch sử được đọc một lần rồi giữ trong bộ nhớ, ô tìm kiếm chỉ lọc trên bản này
let historyCache = [];
// Danh sách đơn vị đang hiển thị (đọc từ localStorage)
let listCache = [];

const getElement = (id) => document.getElementById(id);

const icon = (name, className = "icon") =>
  `<svg class="${className}" aria-hidden="true"><use href="#i-${name}"></use></svg>`;

// So khớp tìm kiếm: không phân biệt hoa thường, có dấu hay không
function searchKey(value) {
  return String(value ?? "")
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/[đĐ]/g, "d")
    .toLowerCase()
    .replace(/\s+/g, " ")
    .trim();
}

const pad2 = (value) => String(value).padStart(2, "0");

function formatDay(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  return `${pad2(date.getDate())}/${pad2(date.getMonth() + 1)}/${date.getFullYear()}`;
}

function formatTime(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  return `${pad2(date.getHours())}:${pad2(date.getMinutes())}`;
}

/* ---------- Thông báo nhỏ góc màn hình ---------- */

const TOAST_ICONS = { success: "check", warning: "alert", error: "alert", info: "info" };

function showToast(message, type = "info", duration = 4000) {
  const stack = getElement("toastStack");
  if (!stack) return;

  const toast = document.createElement("div");
  toast.className = `toast toast-${type}`;
  toast.innerHTML = `${icon(TOAST_ICONS[type] || "info")}<span></span>`;
  toast.querySelector("span").textContent = message;
  stack.append(toast);

  // Tối đa 3 thông báo cùng lúc
  while (stack.children.length > 3) stack.firstElementChild.remove();
  setTimeout(() => toast.classList.add("is-leaving"), duration);
  setTimeout(() => toast.remove(), duration + 300);
}

function saveJson(key, value) {
  localStorage.setItem(key, JSON.stringify(value));
}

function loadJson(key, fallback = null) {
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : fallback;
  } catch (error) {
    console.error(`Không đọc được dữ liệu localStorage: ${key}`, error);
    return fallback;
  }
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function formatDate(iso) {
  const day = formatDay(iso);
  return day ? `${day} ${formatTime(iso)}` : "";
}

function formatBytes(bytes) {
  if (!bytes) return "0 KB";
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(0)} KB`;
  if (bytes < 1024 ** 3) return `${(bytes / 1024 ** 2).toFixed(1)} MB`;
  return `${(bytes / 1024 ** 3).toFixed(1)} GB`;
}

/* =========================
   ĐỌC EXCEL & BẢNG DỮ LIỆU
   ========================= */

function cleanExcelValue(value) {
  if (value === undefined || value === null) return "";

  const text = String(value);

  // Nếu trong Excel cố ý nhập &nbsp; thì chuyển thành khoảng trắng không ngắt dòng
  if (text.includes("&nbsp;")) {
    return text.replace(/&nbsp;/gi, " ");
  }

  return text
    .replace(/ /g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function mapExcelRow(row) {
  return Object.fromEntries(
    Object.entries(EXCEL_COLUMN_INDEX).map(([key, index]) => [
      key,
      cleanExcelValue(row[index]),
    ]),
  );
}

function hasRequiredData(row) {
  return REQUIRED_FIELDS.every((field) => Boolean(row[field]));
}

const isExcelFile = (file) => /\.(xlsx|xls)$/i.test(file?.name || "");

async function readExcelFile(file) {
  if (typeof XLSX === "undefined") {
    showToast(
      "Chưa tải được thư viện đọc Excel. Kiểm tra kết nối mạng rồi tải lại trang.",
      "error",
      7000,
    );
    return;
  }

  try {
    const data = new Uint8Array(await file.arrayBuffer());
    const workbook = XLSX.read(data, { type: "array" });
    const sheet = workbook.Sheets[workbook.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

    const filledRows = rows
      .slice(EXCEL_HEADER_ROWS)
      .filter((row) => row?.some((cell) => String(cell ?? "").trim()));
    const dataRows = filledRows.map(mapExcelRow).filter(hasRequiredData);

    if (!dataRows.length) {
      showToast(
        "Không tìm thấy dòng dữ liệu hợp lệ nào trong file Excel (dữ liệu bắt đầu từ dòng 4, cột C → J).",
        "error",
        7000,
      );
      return;
    }

    saveJson(STORAGE_KEYS.printerData, dataRows);
    saveJson(STORAGE_KEYS.importInfo, {
      fileName: file.name,
      importedAt: new Date().toISOString(),
    });
    renderTable(dataRows);

    const skipped = filledRows.length - dataRows.length;
    showToast(
      `Đã nhập ${dataRows.length} đơn vị từ “${file.name}”` +
        (skipped ? `, bỏ qua ${skipped} dòng thiếu thông tin.` : "."),
      skipped ? "warning" : "success",
      skipped ? 6000 : 4000,
    );
  } catch (error) {
    console.error("Lỗi đọc file Excel", error);
    showToast("Không đọc được file Excel. Hãy kiểm tra lại file.", "error", 6000);
  }
}

/* =========================
   DANH SÁCH ĐƠN VỊ & TỔNG QUAN
   ========================= */

function renderTable(data) {
  listCache = Array.isArray(data) ? data : [];
  renderList();
  renderStats();
}

// Lần in gần nhất của từng phòng ban (theo lịch sử)
function lastPrintedByDepartment() {
  const latest = new Map();
  historyCache.forEach((item) => {
    const key = searchKey(item.meta?.department);
    const at = item.printedAt || item.createdAt;
    if (key && at && (!latest.has(key) || at > latest.get(key).at)) {
      latest.set(key, { at, count: item.printCount || 1 });
    }
  });
  return latest;
}

function formatDayMonth(day, month) {
  const d = String(day ?? "").trim();
  const m = String(month ?? "").trim();
  if (!d && !m) return "";
  return `${/^\d+$/.test(d) ? pad2(d) : d || "…"}/${/^\d+$/.test(m) ? pad2(m) : m || "…"}`;
}

function renderList() {
  const tbody = document.querySelector("#printerTable tbody");
  const keywordRaw = getElement("listSearch").value.trim();
  const keyword = searchKey(keywordRaw);
  const printed = lastPrintedByDepartment();

  const rows = listCache
    .map((row, index) => ({ row, index }))
    .filter(
      ({ row }) =>
        !keyword ||
        searchKey(TABLE_FIELDS.map((field) => row[field]).join(" ")).includes(keyword),
    );

  const hasData = listCache.length > 0;
  getElement("listEmpty").hidden = hasData;
  getElement("listTable").hidden = !hasData;
  getElement("listSearch").closest(".search").hidden = !hasData;
  getElement("listCount").textContent = keyword
    ? `${rows.length} / ${listCache.length}`
    : String(listCache.length);

  const info = loadJson(STORAGE_KEYS.importInfo, null);
  getElement("listSource").textContent =
    hasData && info?.fileName
      ? `Từ file “${info.fileName}” · nhập lúc ${formatDate(info.importedAt)}`
      : "Bấm “Soạn hồ sơ” ở đơn vị cần lập hồ sơ.";

  if (hasData && !rows.length) {
    tbody.innerHTML = `<tr class="no-results"><td colspan="9">Không có đơn vị nào khớp “${escapeHtml(keywordRaw)}”.</td></tr>`;
    return;
  }

  tbody.innerHTML = rows
    .map(({ row, index }) => {
      const department = escapeHtml(row.department);
      const short = String(row.shortDepartment ?? "").trim();
      const shortLine =
        short && searchKey(short) !== searchKey(row.department)
          ? `<div class="cell-sub">Ký: ${escapeHtml(short)}</div>`
          : "";
      const last = printed.get(searchKey(row.department));
      const status = last
        ? `<span class="status status-done" title="In lúc ${formatDate(last.at)}">${icon("check")}${formatDay(last.at)}</span>`
        : `<span class="status status-none">Chưa in</span>`;

      return `
        <tr data-index="${index}">
          <td class="col-index">${index + 1}</td>
          <td class="col-dept"><div class="cell-main">${department}</div>${shortLine}</td>
          <td data-label="Người đề nghị">${escapeHtml(row.requester)}</td>
          <td data-label="Cán bộ">${escapeHtml(row.officer)}</td>
          <td data-label="Đại diện đơn vị sử dụng">${escapeHtml(row.representative)}</td>
          <td data-label="Nhân viên đại diện">${escapeHtml(row.representativeStaff)}</td>
          <td data-label="Ngày thu hồi" class="nowrap">${formatDayMonth(row.daysW4, row.monthW4) || '<span class="cell-sub">—</span>'}</td>
          <td data-label="Lần in gần nhất">${status}</td>
          <td class="col-action">
            <button type="button" class="btn btn-primary btn-sm" data-open="${index}">
              ${icon("pen")}<span>Soạn hồ sơ</span>
            </button>
          </td>
        </tr>`;
    })
    .join("");
}

function renderStats() {
  const info = loadJson(STORAGE_KEYS.importInfo, null);
  getElement("statUnits").textContent = String(listCache.length);
  getElement("statUnitsHint").textContent = listCache.length
    ? info?.fileName
      ? `File: ${info.fileName}`
      : "Đã có danh sách"
    : "Chưa nhập file Excel";

  const total = historyCache.length;
  const prints = historyCache.reduce((sum, item) => sum + (item.printCount || 1), 0);
  getElement("statPrinted").textContent = String(total);
  getElement("statPrintedHint").textContent = total
    ? `Tổng cộng ${prints} lần in`
    : "Chưa in hồ sơ nào";

  const now = new Date();
  const monthKey = `${now.getFullYear()}-${pad2(now.getMonth() + 1)}`;
  const inMonth = historyCache.filter((item) => {
    const date = new Date(item.printedAt || item.createdAt);
    return `${date.getFullYear()}-${pad2(date.getMonth() + 1)}` === monthKey;
  });
  const units = new Set(inMonth.map((item) => searchKey(item.meta?.department)).filter(Boolean));
  getElement("statMonthLabel").textContent = `In trong tháng ${pad2(now.getMonth() + 1)}/${now.getFullYear()}`;
  getElement("statMonth").textContent = String(inMonth.length);
  getElement("statMonthHint").textContent = inMonth.length
    ? `${units.size} đơn vị`
    : "Chưa có hồ sơ trong tháng";

  const latest = historyCache.reduce((best, item) => {
    const at = item.printedAt || item.createdAt;
    return !best || at > (best.printedAt || best.createdAt) ? item : best;
  }, null);
  const latestAt = latest && (latest.printedAt || latest.createdAt);
  getElement("statLast").textContent = latest ? formatDay(latestAt) : "—";
  getElement("statLastHint").textContent = latest
    ? `${formatTime(latestAt)} · ${latest.meta?.department || "Không rõ đơn vị"}`
    : "Chưa in hồ sơ nào";

  const badge = getElement("historyBadge");
  badge.hidden = !total;
  badge.textContent = String(total);
}

// Đọc lại lịch sử (không giải nén) để cập nhật tổng quan và cột "Lần in gần nhất"
async function loadHistorySummary() {
  try {
    historyCache = await HistoryStore.list();
  } catch (error) {
    console.error("Không đọc được lịch sử", error);
    historyCache = [];
  }
  renderList();
  renderStats();
}

function loadDataFromLocalStorage() {
  renderTable(loadJson(STORAGE_KEYS.printerData, []) || []);
}

/* =========================
   MODAL IN HỒ SƠ
   ========================= */

function setModalOpen(modalId, open) {
  getElement(modalId).classList.toggle("active", open);
  document.body.classList.toggle(
    "modal-open",
    Boolean(document.querySelector(".modal.active")),
  );
}

// Hồ sơ trong lịch sử đang được mở lại để sửa ({ id, createdAt }); null: soạn hồ sơ mới
let editingRecord = null;

function setEditingRecord(record) {
  editingRecord = record;
  const badge = getElement("modalEditBadge");
  badge.hidden = !record;
  badge.textContent = record ? `Đang sửa bản in lúc ${formatDate(record.createdAt)}` : "";
  getElement("modalTitle").textContent = record ? "Sửa hồ sơ đã in" : "Soạn hồ sơ";
  getElement("btnSaveHistory").hidden = !record;
}

// _index giúp trang A4 lưu ngược thay đổi vào đúng dòng của danh sách.
// restore: { id, html, createdAt } để mở lại hồ sơ đã in (A4.js đọc window.pendingA4Restore)
function openModal(selectedData, index, restore = null) {
  saveJson(STORAGE_KEYS.selectedPrinter, { ...selectedData, _index: index });
  window.pendingA4Restore = restore;
  setEditingRecord(restore ? { id: restore.id, createdAt: restore.createdAt } : null);
  getElement("modalSubtitle").textContent = [
    selectedData.department,
    selectedData.requester && `Người đề nghị: ${selectedData.requester}`,
  ]
    .filter(Boolean)
    .join(" · ");
  getElement("modalIframe").src = "A4.html";
  setModalOpen("modal", true);
}

function confirmDiscardChanges() {
  if (!getEditor()?.isDirty()) return true;
  return confirm(
    editingRecord
      ? "Hồ sơ đã sửa nhưng chưa lưu. Đóng và bỏ các thay đổi?"
      : "Hồ sơ đã sửa nhưng chưa in. Đóng và bỏ các thay đổi?",
  );
}

function closeModal() {
  if (!confirmDiscardChanges()) return;

  setModalOpen("modal", false);
  setEditingRecord(null);
  window.pendingA4Restore = null;
  getElement("modalIframe").src = "about:blank";
}

function getIframeDocument() {
  const iframe = getElement("modalIframe");
  return iframe?.contentDocument || iframe?.contentWindow?.document || null;
}

// API do A4.js cung cấp (null nếu trang A4 chưa tải xong)
function getEditor() {
  try {
    return getElement("modalIframe").contentWindow?.A4Editor || null;
  } catch {
    return null;
  }
}

// Chép giá trị người dùng đã nhập vào ô input/textarea/select sang bản sao
function copyFormValues(sourceRoot, cloneRoot) {
  const sourceFields = sourceRoot.querySelectorAll("input, textarea, select");
  const clonedFields = cloneRoot.querySelectorAll("input, textarea, select");

  sourceFields.forEach((source, index) => {
    const cloneField = clonedFields[index];
    if (!cloneField) return;

    if (source.tagName === "TEXTAREA") {
      cloneField.textContent = source.value;
      return;
    }

    if (source.tagName === "SELECT") {
      Array.from(cloneField.options).forEach((option, optionIndex) => {
        option.toggleAttribute(
          "selected",
          Boolean(source.options[optionIndex]?.selected),
        );
      });
      return;
    }

    if (source.type === "checkbox" || source.type === "radio") {
      cloneField.toggleAttribute("checked", source.checked);
    }

    cloneField.setAttribute("value", source.value);
  });
}

function readCssText(sheet) {
  try {
    return [...sheet.cssRules].map((rule) => rule.cssText).join("\n");
  } catch {
    return null; // trình duyệt không cho đọc (vd. mở bằng file://)
  }
}

// Nhúng thẳng CSS vào bản chụp: sau này A4.css có sửa thì hồ sơ đã lưu
// vẫn hiện và in lại đúng như lúc in. Không đọc được CSS thì giữ thẻ <link>.
function inlineStylesheets(doc, clone) {
  const sourceLinks = doc.querySelectorAll('link[rel~="stylesheet"]');
  const clonedLinks = clone.querySelectorAll('link[rel~="stylesheet"]');

  sourceLinks.forEach((link, index) => {
    const css = link.sheet ? readCssText(link.sheet) : null;
    if (css === null || !clonedLinks[index]) return;

    const style = doc.createElement("style");
    style.dataset.source = link.getAttribute("href") || "";
    style.textContent = css;
    clonedLinks[index].replaceWith(style);
  });
}

// Tạo bản HTML tĩnh của hồ sơ để lưu lịch sử:
// - bỏ <script> để khi xem lại không bị A4.js điền đè dữ liệu của hồ sơ đang chọn
// - bỏ bảng điều khiển, nút thêm/xoá dòng và các trang không in (giảm dung lượng)
// - nhúng CSS và thêm <base> để bản lưu tự hiển thị đúng, không phụ thuộc A4.css sau này
function createSnapshotHTML(doc) {
  const clone = doc.documentElement.cloneNode(true);
  copyFormValues(doc, clone);
  inlineStylesheets(doc, clone);

  clone
    .querySelectorAll("script, button, [data-editor-ui], .is-excluded")
    .forEach((element) => element.remove());
  clone
    .querySelectorAll("[contenteditable]")
    .forEach((element) => element.removeAttribute("contenteditable"));
  clone.querySelector("body")?.classList.remove("is-editing", "panel-collapsed");
  // Chỉ dùng trên màn hình soạn: số tờ A4 (khoảng trống giữa các tờ đã bị bỏ ở trên), ô đang chọn
  clone.querySelectorAll(".page").forEach((page) => page.style.removeProperty("--sheets"));
  clone
    .querySelectorAll(".is-cell-selected, .is-selecting-cells")
    .forEach((element) => element.classList.remove("is-cell-selected", "is-selecting-cells"));

  // Lưu kèm thông tin bảng điều khiển để sau này mở lại hồ sơ mà sửa tiếp được
  try {
    const savedState = doc.defaultView?.A4Editor?.getSavedState?.();
    if (savedState) clone.setAttribute("data-a4-state", JSON.stringify(savedState));
  } catch (error) {
    console.error("Không lưu được thông tin soạn hồ sơ kèm bản chụp", error);
  }

  const head = clone.querySelector("head");
  if (head && !head.querySelector("base")) {
    const base = doc.createElement("base");
    base.href = doc.baseURI;
    head.prepend(base);
  }

  return `<!DOCTYPE html>\n${clone.outerHTML}`;
}

function getSelectedMeta() {
  // Ưu tiên thông tin đã sửa trên trang A4
  const editorMeta = getEditor()?.getMeta();
  if (editorMeta) return editorMeta;

  const selected = loadJson(STORAGE_KEYS.selectedPrinter, {});
  return Object.fromEntries(
    TABLE_FIELDS.map((field) => [field, selected[field] || ""]),
  );
}

// Hồ sơ mới: thêm vào lịch sử. Hồ sơ mở lại từ lịch sử: ghi đè đúng bản ghi đó.
async function saveSnapshotToHistory(html, { printed = true } = {}) {
  try {
    const meta = getSelectedMeta();
    if (editingRecord) {
      await HistoryStore.update(editingRecord.id, { meta, html, printed });
    } else {
      await HistoryStore.add({ meta, html });
    }
    await loadHistorySummary();
    return true;
  } catch (error) {
    console.error("Không lưu được lịch sử", error);
    showToast("Không lưu được hồ sơ vào lịch sử: " + error.message, "error", 7000);
    return false;
  }
}

// "Lưu thay đổi": cập nhật hồ sơ đang sửa trong lịch sử mà không in
async function saveHistoryChanges() {
  const doc = getIframeDocument();
  if (!editingRecord || doc?.readyState !== "complete" || !doc.body?.children.length) return;

  const editor = getEditor();
  editor?.layout?.();
  const button = getElement("btnSaveHistory");
  await withBusyButton(button, "Đang lưu…", async () => {
    const saved = await saveSnapshotToHistory(createSnapshotHTML(doc), { printed: false });
    if (!saved) return;
    editor?.markSaved();
    showToast("Đã lưu thay đổi vào lịch sử.", "success");
  });
}

function printIframe() {
  const doc = getIframeDocument();
  if (doc?.readyState !== "complete" || !doc.body?.children.length) {
    showToast("Hồ sơ chưa tải xong, vui lòng đợi một chút rồi bấm in lại.", "warning");
    return;
  }

  const editor = getEditor();
  // Tính lại thu gọn / chỗ sang trang với nội dung mới nhất trước khi chụp và in
  editor?.layout?.();
  const issues = editor?.getIssues() || [];
  if (issues.length) {
    const preview = issues.slice(0, 8).join("\n- ");
    const more = issues.length > 8 ? `\n... và ${issues.length - 8} mục khác` : "";
    if (!confirm(`Hồ sơ còn ${issues.length} mục cần kiểm tra:\n- ${preview}${more}\n\nVẫn in?`)) {
      return;
    }
  }

  // Chụp nội dung ngay trước khi in, việc nén/lưu chạy nền nên không làm chậm hộp thoại in
  saveSnapshotToHistory(createSnapshotHTML(doc)).then((saved) => {
    if (saved && editingRecord) showToast("Đã cập nhật hồ sơ trong lịch sử.", "success");
  });
  editor?.markSaved();

  const iframeWindow = getElement("modalIframe").contentWindow;
  iframeWindow.focus();
  iframeWindow.print();
}

/* =========================
   XUẤT WORD
   ========================= */

function formatLocalDate(date) {
  const pad = (value) => String(value).padStart(2, "0");
  return `${date.getFullYear()}-${pad(date.getMonth() + 1)}-${pad(date.getDate())}`;
}

// Ví dụ: "Hồ sơ sửa chữa - Phòng Kỹ thuật - 2026-11-03.docx"
function buildWordFileName(meta, date = new Date()) {
  const name = ["Hồ sơ sửa chữa", meta?.department, formatLocalDate(date)]
    .filter(Boolean)
    .join(" - ")
    .replace(/[\\/:*?"<>|]+/g, "-")
    .replace(/\s+/g, " ")
    .trim();
  return `${name.slice(0, 150)}.docx`;
}

function buildWordTitle(meta) {
  return ["Hồ sơ sửa chữa", meta?.department].filter(Boolean).join(" - ");
}

// Nút đang chạy việc: khoá lại, đổi chữ (giữ biểu tượng), xong thì trả như cũ
async function withBusyButton(button, label, task) {
  const original = button.innerHTML;
  const text = button.querySelector("span:not(.count-badge)");
  button.disabled = true;
  button.classList.add("is-busy");
  if (text) text.textContent = label;
  else button.textContent = label;
  try {
    return await task();
  } finally {
    button.disabled = false;
    button.classList.remove("is-busy");
    button.innerHTML = original;
  }
}

async function downloadWord(html, meta, date) {
  try {
    const blob = await DocxExport.fromHtml(html, { title: buildWordTitle(meta) });
    const fileName = buildWordFileName(meta, date);
    downloadFile(blob, fileName, DocxExport.MIME);
    showToast(`Đã tải file Word “${fileName}”.`, "success");
    return true;
  } catch (error) {
    console.error("Lỗi xuất Word", error);
    showToast("Không xuất được file Word: " + error.message, "error", 7000);
    return false;
  }
}

// Xuất đúng những văn bản đang chọn in, với nội dung đang sửa trên trang A4
async function exportWord() {
  const doc = getIframeDocument();
  if (doc?.readyState !== "complete" || !doc.body?.children.length) {
    showToast("Hồ sơ chưa tải xong, vui lòng đợi một chút rồi bấm xuất lại.", "warning");
    return;
  }
  if (!doc.querySelector(".page:not(.is-excluded)")) {
    showToast('Chưa chọn văn bản nào. Hãy tích chọn ở mục "Văn bản cần in".', "warning", 6000);
    return;
  }

  const button = getElement("btnExportWord");
  getEditor()?.layout?.();
  await withBusyButton(button, "Đang xuất…", async () => {
    const saved = await downloadWord(createSnapshotHTML(doc), getSelectedMeta());
    // Nội dung đã nằm trong file Word -> đóng cửa sổ không cần hỏi lại
    if (saved) getEditor()?.markSaved();
  });
}

async function exportHistoryWord(id, button) {
  const item = findHistoryItem(id);
  await withBusyButton(button, "Đang xuất…", async () => {
    const html = await loadHistoryHtml(id);
    if (!html) {
      showToast("Không tìm thấy hồ sơ.", "error");
      return;
    }
    await downloadWord(
      prepareHistoryHtml(html),
      item?.meta,
      item ? new Date(item.createdAt) : new Date(),
    );
  });
}

/* =========================
   LỊCH SỬ HỒ SƠ ĐÃ IN
   ========================= */

async function openHistoryModal() {
  setModalOpen("historyModal", true);
  getElement("historySearch").focus();
  await refreshHistory();
}

function closeHistoryModal() {
  setModalOpen("historyModal", false);
}

async function refreshHistory() {
  try {
    historyCache = await HistoryStore.list();
  } catch (error) {
    console.error("Không đọc được lịch sử", error);
    historyCache = [];
    getElement("historyList").innerHTML = `
      <div class="empty-state">
        <span class="empty-icon">${icon("alert")}</span>
        <h3>Không đọc được lịch sử</h3>
        <p>${escapeHtml(error.message)}</p>
      </div>`;
    return;
  }

  renderHistoryList();
  renderHistorySummary();
  // Tổng quan và cột "Lần in gần nhất" ở trang chính dùng chung dữ liệu này
  renderList();
  renderStats();
}

async function renderHistorySummary() {
  const summary = getElement("historySummary");
  const parts = [`${historyCache.length} hồ sơ`];

  const estimate = await HistoryStore.estimateUsage().catch(() => null);
  if (estimate?.quota) {
    parts.push(
      `đã dùng ${formatBytes(estimate.usage)} / ${formatBytes(estimate.quota)} bộ nhớ trình duyệt`,
    );
  }

  summary.textContent = parts.join(" · ");
}

function getFilteredHistory() {
  const keyword = searchKey(getElement("historySearch").value);
  if (!keyword) return historyCache;

  return historyCache.filter((item) =>
    searchKey(
      HISTORY_SEARCH_FIELDS.map((field) => item.meta?.[field]).join(" "),
    ).includes(keyword),
  );
}

function renderHistoryList() {
  const container = getElement("historyList");
  const history = getFilteredHistory();

  if (!history.length) {
    container.innerHTML = historyCache.length
      ? `<div class="empty-state">
           <span class="empty-icon">${icon("search")}</span>
           <h3>Không có hồ sơ nào khớp từ khoá</h3>
           <p>Thử tìm theo tên phòng ban, người đề nghị hoặc cán bộ.</p>
         </div>`
      : `<div class="empty-state">
           <span class="empty-icon">${icon("history")}</span>
           <h3>Chưa có hồ sơ nào được in</h3>
           <p>Mỗi lần bấm “In hồ sơ”, bản đang in được lưu vào đây để xem, in lại hoặc xuất Word sau này.</p>
         </div>`;
    return;
  }

  const rows = history
    .map((item, index) => {
      const id = escapeHtml(item.id);
      const times =
        item.printCount > 1
          ? `<span class="times-badge" title="In lần gần nhất ${formatDate(item.printedAt)}">In ${item.printCount} lần</span>`
          : "";

      return `
        <tr>
          <td class="col-index">${index + 1}</td>
          <td>
            <div class="cell-main nowrap">${formatDay(item.createdAt)}${times}</div>
            <div class="cell-sub">${formatTime(item.createdAt)}${
              item.printCount > 1 ? ` · gần nhất ${formatDate(item.printedAt)}` : ""
            }${item.updatedAt ? ` · đã sửa ${formatDate(item.updatedAt)}` : ""}</div>
          </td>
          <td><div class="cell-main">${escapeHtml(item.meta?.department)}</div></td>
          <td>${escapeHtml(item.meta?.requester)}</td>
          <td>${escapeHtml(item.meta?.officer)}</td>
          <td class="col-action">
            <div class="row-actions">
              <button type="button" class="btn btn-primary btn-sm" data-action="edit" data-id="${id}" title="Mở lại để sửa như lúc soạn, rồi in lại hoặc lưu">${icon("pen")}<span>Sửa</span></button>
              <button type="button" class="btn btn-secondary btn-sm" data-action="view" data-id="${id}" title="Mở hồ sơ ở tab mới">${icon("eye")}<span>Xem</span></button>
              <button type="button" class="btn btn-secondary btn-sm" data-action="reprint" data-id="${id}" title="In lại hồ sơ này">${icon("printer")}<span>In lại</span></button>
              <button type="button" class="btn btn-secondary btn-sm" data-action="word" data-id="${id}" title="Tải file Word (.docx)">${icon("word")}<span>Word</span></button>
              <button type="button" class="icon-btn icon-btn-danger" data-action="delete" data-id="${id}" title="Xoá hồ sơ này" aria-label="Xoá hồ sơ">${icon("trash")}</button>
            </div>
          </td>
        </tr>
      `;
    })
    .join("");

  container.innerHTML = `
    <table class="data-table">
      <thead>
        <tr>
          <th class="col-index">#</th>
          <th>Thời gian in</th>
          <th>Phòng ban</th>
          <th>Người đề nghị</th>
          <th>Cán bộ</th>
          <th class="col-action">Thao tác</th>
        </tr>
      </thead>
      <tbody>${rows}</tbody>
    </table>
  `;
}

/* ---------- Xem / in lại hồ sơ đã lưu ---------- */

// CSS của biểu mẫu A4 trước bản nâng cấp 03/11/2026, dành cho hồ sơ lưu từ trước đó
const LEGACY_CSS_FILE = "history-legacy.css";
const PRINT_FRAME_TIMEOUT_MS = 15000;

// Thanh "In hồ sơ này" trong cửa sổ xem lại (không in ra giấy)
const HISTORY_VIEW_CSS = `
  .history-view-bar {
    position: fixed; right: 16px; bottom: 16px; z-index: 50;
    display: flex; align-items: center; gap: 10px;
    padding: 8px 8px 8px 14px; border-radius: 10px;
    color: #fff; background: #1e3a8a; box-shadow: 0 6px 16px rgba(15, 23, 42, 0.3);
    font: 13px/1.4 "Segoe UI", system-ui, Arial, sans-serif;
  }
  .history-view-bar button {
    margin: 0; padding: 7px 16px; border: 0; border-radius: 6px;
    color: #1e3a8a; background: #fff; cursor: pointer;
    font: 600 13px/1.2 "Segoe UI", system-ui, Arial, sans-serif;
  }
  .history-view-bar button:hover { background: #dbeafe; }
  .history-view-bar button.is-primary { color: #fff; background: #2563eb; }
  .history-view-bar button.is-primary:hover { background: #1d4ed8; }
  @media print { .history-view-bar { display: none !important; } }
`;

// Nút "Sửa hồ sơ này" trong tab xem: báo về trang danh sách (tab đã mở tab xem) rồi đóng tab
function viewEditScript(id) {
  const message = JSON.stringify({ source: "history-view", type: "edit", id });
  return (
    `if (window.opener && !window.opener.closed) {` +
    ` window.opener.postMessage(${message}, location.origin === "null" ? "*" : location.origin);` +
    ` window.close(); }` +
    ` else { alert("Trang Quản lý sửa chữa đã đóng. Hãy mở lại trang đó, vào Lịch sử rồi bấm Sửa."); }`
  );
}

function findHistoryItem(id) {
  return historyCache.find((entry) => entry.id === id);
}

function buildHistoryTitle(item) {
  return ["Hồ sơ", item?.meta?.department, formatDate(item?.createdAt)]
    .filter(Boolean)
    .join(" – ");
}

async function loadHistoryHtml(id) {
  try {
    return await HistoryStore.getHtml(id);
  } catch (error) {
    console.error("Không đọc được hồ sơ trong lịch sử", error);
    return null;
  }
}

// Hồ sơ lưu trước bản nâng cấp: các trang là div.WordSection…, chưa có lớp .page
function isLegacySnapshot(doc) {
  return !doc.querySelector(".page") && Boolean(doc.querySelector('[class*="WordSection"]'));
}

// Chuẩn bị bản lưu trước khi xem / in lại / xuất Word:
// - đường dẫn tương đối (A4.css...) luôn tính theo thư mục dự án đang mở,
//   kể cả khi bản lưu được tạo lúc mở bằng cổng / địa chỉ khác
// - hồ sơ cũ dùng lại CSS cũ: CSS hiện tại không khớp cấu trúc cũ nên vỡ bố cục, lộ tên cần ẩn
function prepareHistoryHtml(html, { title = "", toolbar = "", editId = "" } = {}) {
  const doc = new DOMParser().parseFromString(html, "text/html");
  const head = doc.head;

  head.querySelectorAll("base").forEach((element) => element.remove());
  const base = doc.createElement("base");
  base.href = new URL("A4.html", location.href).href;
  head.prepend(base);

  if (isLegacySnapshot(doc)) {
    head.querySelectorAll('link[rel~="stylesheet"]').forEach((link) => link.remove());
    const link = doc.createElement("link");
    link.rel = "stylesheet";
    link.href = new URL(LEGACY_CSS_FILE, location.href).href;
    head.append(link);

    // Bản cũ còn nút "Thêm dòng / Xoá dòng" và vùng sửa trực tiếp
    doc.querySelectorAll("script, button").forEach((element) => element.remove());
    doc
      .querySelectorAll("[contenteditable]")
      .forEach((element) => element.removeAttribute("contenteditable"));
    // Đánh dấu từng trang để xuất Word nhận ra
    doc
      .querySelectorAll('body > [class*="WordSection"]')
      .forEach((section) => section.classList.add("page"));
  }

  if (title) doc.title = title;

  if (toolbar) {
    const style = doc.createElement("style");
    style.textContent = HISTORY_VIEW_CSS;
    head.append(style);

    const bar = doc.createElement("aside");
    bar.className = "history-view-bar";
    const label = doc.createElement("span");
    label.textContent = toolbar;
    const button = doc.createElement("button");
    button.type = "button";
    button.textContent = "In hồ sơ này";
    button.setAttribute("onclick", "window.print()");
    bar.append(label);
    // Hồ sơ mẫu cũ (trước 03/11/2026) không mở lại để sửa được
    if (editId && !isLegacySnapshot(doc)) {
      const edit = doc.createElement("button");
      edit.type = "button";
      edit.className = "is-primary";
      edit.textContent = "Sửa hồ sơ này";
      edit.title = "Mở lại ở trang Quản lý sửa chữa để sửa như lúc soạn";
      edit.setAttribute("onclick", viewEditScript(editId));
      bar.append(edit);
    }
    bar.append(button);
    doc.body.append(bar);
  }

  return `<!DOCTYPE html>\n${doc.documentElement.outerHTML}`;
}

async function viewHistory(id) {
  // Mở cửa sổ trước khi chờ dữ liệu để trình duyệt không coi là popup tự bật
  const win = window.open("", "_blank");
  if (!win) {
    showToast(
      "Trình duyệt đang chặn cửa sổ bật lên. Hãy cho phép popup cho trang này.",
      "warning",
      7000,
    );
    return;
  }

  const html = await loadHistoryHtml(id);
  if (!html) {
    win.close();
    showToast("Không tìm thấy hồ sơ.", "error");
    return;
  }

  const item = findHistoryItem(id);
  const page = prepareHistoryHtml(html, {
    title: buildHistoryTitle(item),
    toolbar: item ? `Bản lưu lúc ${formatDate(item.createdAt)}` : "Bản lưu",
    editId: id,
  });
  // Mở bằng địa chỉ blob thay cho document.write: tải lại tab vẫn ra đúng hồ sơ
  win.location.replace(
    URL.createObjectURL(new Blob([page], { type: "text/html;charset=utf-8" })),
  );
}

// Mở lại hồ sơ đã in trong cửa sổ soạn để sửa như lúc chưa in
async function editHistory(id) {
  if (!findHistoryItem(id)) historyCache = await HistoryStore.list().catch(() => historyCache);
  const item = findHistoryItem(id);
  const html = await loadHistoryHtml(id);
  if (!html) {
    showToast("Không tìm thấy hồ sơ.", "error");
    return;
  }

  if (isLegacySnapshot(new DOMParser().parseFromString(html, "text/html"))) {
    showToast(
      "Hồ sơ này lưu theo mẫu cũ (trước 03/11/2026) nên không mở lại để sửa được. Bấm “Xem” để in lại.",
      "warning",
      8000,
    );
    return;
  }

  // Đang soạn dở một hồ sơ khác: hỏi trước khi thay
  if (getElement("modal").classList.contains("active") && !confirmDiscardChanges()) return;

  // Dòng tương ứng trong danh sách (để "Lưu vào danh sách" vẫn dùng được)
  const meta = item?.meta || {};
  const rows = loadJson(STORAGE_KEYS.printerData, []) || [];
  const index = rows.findIndex(
    (row) => searchKey(row.department) && searchKey(row.department) === searchKey(meta.department),
  );

  closeHistoryModal();
  openModal(index >= 0 ? rows[index] : meta, index >= 0 ? index : undefined, {
    id,
    html,
    createdAt: item?.createdAt,
  });
}

// Dựng hồ sơ trong một iframe ẩn và chỉ trả về khi CSS, phông chữ đã tải xong
// (trước đây lệnh in chạy lúc CSS chưa tải nên bản in mất hết định dạng)
function loadPrintFrame(html) {
  getElement("historyPrintFrame")?.remove();

  const iframe = document.createElement("iframe");
  iframe.id = "historyPrintFrame";
  iframe.title = "Bản in lại hồ sơ";
  iframe.tabIndex = -1;
  iframe.setAttribute("aria-hidden", "true");
  Object.assign(iframe.style, {
    position: "fixed",
    right: "0",
    bottom: "0",
    width: "0",
    height: "0",
    border: "0",
    visibility: "hidden",
  });

  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () => reject(new Error("Quá thời gian tải hồ sơ.")),
      PRINT_FRAME_TIMEOUT_MS,
    );

    iframe.addEventListener(
      "load",
      async () => {
        clearTimeout(timer);
        await iframe.contentDocument?.fonts?.ready;
        resolve(iframe);
      },
      { once: true },
    );

    iframe.srcdoc = html;
    document.body.append(iframe);
  });
}

async function reprintHistory(id, button) {
  await withBusyButton(button, "Đang in…", async () => {
    const html = await loadHistoryHtml(id);
    if (!html) {
      showToast("Không tìm thấy hồ sơ.", "error");
      return;
    }

    try {
      const frame = await loadPrintFrame(
        prepareHistoryHtml(html, { title: buildHistoryTitle(findHistoryItem(id)) }),
      );
      frame.contentWindow.focus();
      frame.contentWindow.print();
    } catch (error) {
      console.error("Lỗi in lại hồ sơ", error);
      showToast("Không in lại được hồ sơ: " + error.message, "error", 7000);
    }
  });
}

async function deleteHistory(id) {
  const item = findHistoryItem(id);
  const label = item
    ? `hồ sơ ${item.meta?.department || ""} in lúc ${formatDate(item.createdAt)}`.replace(/\s+/g, " ")
    : "bản ghi này";
  if (!confirm(`Bạn có chắc muốn xoá ${label} không?`)) return;

  await HistoryStore.remove(id);
  await refreshHistory();
  showToast("Đã xoá hồ sơ khỏi lịch sử.", "success");
}

async function clearHistory() {
  if (!historyCache.length) return;
  if (
    !confirm(
      `Bạn có chắc muốn xoá toàn bộ ${historyCache.length} hồ sơ trong lịch sử không?\nNên bấm "Xuất sao lưu" trước khi xoá.`,
    )
  ) {
    return;
  }

  await HistoryStore.clear();
  await refreshHistory();
  showToast("Đã xoá toàn bộ lịch sử.", "success");
}

function downloadFile(content, fileName, type) {
  const blob = new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = fileName;
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

async function exportHistoryJson() {
  const history = await HistoryStore.exportAll();
  if (!history.length) {
    showToast("Chưa có dữ liệu lịch sử để sao lưu.", "warning");
    return;
  }

  const today = formatLocalDate(new Date());
  const fileName = `lich-su-ho-so-da-in-${today}.json`;
  downloadFile(JSON.stringify(history), fileName, "application/json;charset=utf-8");
  showToast(`Đã sao lưu ${history.length} hồ sơ vào “${fileName}”.`, "success");
}

async function importHistoryJson(file) {
  try {
    const records = JSON.parse(await file.text());
    const imported = await HistoryStore.importAll(records);
    await refreshHistory();
    showToast(
      imported
        ? `Đã nhập ${imported} hồ sơ (bỏ qua hồ sơ đã có).`
        : "Không có hồ sơ mới: tất cả đã có trong lịch sử.",
      imported ? "success" : "info",
    );
  } catch (error) {
    console.error("Lỗi nhập file sao lưu", error);
    showToast("File sao lưu không hợp lệ.", "error");
  }
}

/* =========================
   KHỞI TẠO
   ========================= */

function closeTopModal() {
  const openModals = document.querySelectorAll(".modal.active");
  const top = openModals[openModals.length - 1];
  if (top?.id === "historyModal") closeHistoryModal();
  else if (top?.id === "modal") closeModal();
}

function bindEvents() {
  getElement("fileInput").addEventListener("change", (event) => {
    const file = event.target.files[0];
    if (file) readExcelFile(file);
    event.target.value = ""; // cho phép chọn lại cùng một file
  });

  getElement("btnHeaderHistory").addEventListener("click", openHistoryModal);
  getElement("btnHistory").addEventListener("click", openHistoryModal);
  getElement("btnPrint").addEventListener("click", printIframe);
  getElement("btnSaveHistory").addEventListener("click", saveHistoryChanges);
  getElement("btnExportWord").addEventListener("click", exportWord);
  getElement("btnCloseModal").addEventListener("click", closeModal);

  getElement("historySearch").addEventListener("input", renderHistoryList);
  getElement("btnExportHistory").addEventListener("click", exportHistoryJson);
  getElement("btnImportHistory").addEventListener("click", () =>
    getElement("historyImportInput").click(),
  );
  getElement("historyImportInput").addEventListener("change", (event) => {
    const file = event.target.files[0];
    if (file) importHistoryJson(file);
    event.target.value = "";
  });
  getElement("btnClearHistory").addEventListener("click", clearHistory);
  getElement("btnCloseHistory").addEventListener("click", closeHistoryModal);

  getElement("historyList").addEventListener("click", (event) => {
    const button = event.target.closest("button[data-action]");
    if (!button) return;

    const { action, id } = button.dataset;
    if (action === "edit") editHistory(id);
    else if (action === "view") viewHistory(id);
    else if (action === "reprint") reprintHistory(id, button);
    else if (action === "word") exportHistoryWord(id, button);
    else if (action === "delete") deleteHistory(id);
  });

  // Danh sách đơn vị: nút "Soạn hồ sơ", bấm đúp vào dòng cũng mở
  const listBody = document.querySelector("#printerTable tbody");
  listBody.addEventListener("click", (event) => {
    const button = event.target.closest("button[data-open]");
    if (!button) return;
    const index = Number(button.dataset.open);
    if (listCache[index]) openModal(listCache[index], index);
  });
  listBody.addEventListener("dblclick", (event) => {
    const row = event.target.closest("tr[data-index]");
    if (!row || event.target.closest("button")) return;
    const index = Number(row.dataset.index);
    if (listCache[index]) openModal(listCache[index], index);
  });

  const listSearch = getElement("listSearch");
  listSearch.addEventListener("input", renderList);
  listSearch.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && listSearch.value) {
      event.stopPropagation();
      listSearch.value = "";
      renderList();
    }
  });

  document.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      closeTopModal();
      return;
    }

    // Ctrl+K hoặc "/" để tìm trong danh sách (khi không mở cửa sổ nào)
    const typing = event.target.closest?.("input, textarea, [contenteditable='true']");
    const isFind =
      ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "k") ||
      (event.key === "/" && !typing);
    if (isFind && !document.querySelector(".modal.active")) {
      event.preventDefault();
      listSearch.focus();
      listSearch.select();
    }
  });

  bindFileDrop();

  // Tin nhắn từ trang A4 trong iframe (Ctrl+P, lưu thay đổi vào danh sách)
  // và từ tab "Xem" hồ sơ đã in (nút "Sửa hồ sơ này")
  window.addEventListener("message", (event) => {
    const data = event.data || {};
    if (
      data.source === "history-view" &&
      data.type === "edit" &&
      typeof data.id === "string" &&
      (event.origin === location.origin || event.origin === "null")
    ) {
      window.focus();
      editHistory(data.id);
      return;
    }

    if (event.source !== getElement("modalIframe").contentWindow) return;

    const { source, type } = event.data || {};
    if (source !== "a4-editor") return;

    if (type === "print") printIframe();
    else if (type === "list-updated") loadDataFromLocalStorage();
  });
}

// Kéo thả file Excel vào bất kỳ đâu trên trang để nhập danh sách
function bindFileDrop() {
  const overlay = getElement("dropOverlay");
  let depth = 0;
  const hasFiles = (event) => [...(event.dataTransfer?.types || [])].includes("Files");
  const hide = () => {
    depth = 0;
    overlay.hidden = true;
  };

  document.addEventListener("dragenter", (event) => {
    if (!hasFiles(event) || document.querySelector(".modal.active")) return;
    event.preventDefault();
    depth += 1;
    overlay.hidden = false;
  });
  document.addEventListener("dragover", (event) => {
    if (hasFiles(event) && !overlay.hidden) event.preventDefault();
  });
  document.addEventListener("dragleave", () => {
    depth = Math.max(0, depth - 1);
    if (!depth) overlay.hidden = true;
  });
  document.addEventListener("drop", (event) => {
    if (overlay.hidden) return;
    event.preventDefault();
    hide();
    const file = event.dataTransfer.files[0];
    if (isExcelFile(file)) readExcelFile(file);
    else showToast("Chỉ nhận file Excel (.xlsx, .xls).", "warning");
  });
}

document.addEventListener("DOMContentLoaded", () => {
  bindEvents();
  loadDataFromLocalStorage();
  loadHistorySummary();

  HistoryStore.requestPersistence();
  HistoryStore.migrateLegacy()
    .then((count) => {
      if (count) {
        console.info(`Đã chuyển ${count} hồ sơ lịch sử cũ sang IndexedDB.`);
        loadHistorySummary();
      }
    })
    .catch((error) => console.error("Lỗi chuyển lịch sử cũ", error));
});
