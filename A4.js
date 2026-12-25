/* =========================================================
   BIỂU MẪU A4 – BẢNG ĐIỀU KHIỂN SOẠN HỒ SƠ
   - Dữ liệu hồ sơ nằm trong `state`; mọi phần tử data-field trên trang được vẽ lại từ đó.
   - Người ký cố định, quy tắc tự động, mẫu câu chữ lưu ở localStorage (a4Settings).
   - Trang cha (index.html) dùng window.A4Editor để lấy thông tin khi in / lưu lịch sử.
   ========================================================= */

"use strict";

/* =========================
   CẤU HÌNH
   ========================= */

const STORAGE_KEYS = {
  selectedPrinter: "selectedPrinter",
  printerData: "printerData",
  settings: "a4Settings",
  ui: "a4EditorUi",
};

// Các trường lấy từ file Excel, có thể lưu ngược vào danh sách
const EXCEL_FIELDS = [
  "department",
  "shortDepartment",
  "requester",
  "officer",
  "representative",
  "representativeStaff",
  "daysW4",
  "monthW4",
];

// Giá trị không có trong Excel. Sửa trên bảng điều khiển rồi bấm "Lưu làm mặc định".
const FACTORY_DEFAULTS = {
  planOffice: "Phan Nhật Mạnh",
  planOfficeHidden: true,
  techBefore: "Nguyễn Văn Toàn",
  // Đơn vị là Phòng BĐKT: người ký cột "Đơn vị sử dụng" ở BB trước sửa chữa (thay tên trong Excel)
  techUnitBefore: "Nguyễn Đức Dũng",
  techAfter: "Nguyễn Văn Toàn",
  functional1: "Lê Tuấn Cường",
  functional1Position: "NVKH",
  functional2: "Vũ Hải Hà",
  functional2Position: "NVKT",
  receiver: "Đào Thị Thanh",
  accountant: "Dương Thị Lan Thu",
  substituteGiver: "Đặng Thị Ngọc Ngà",
  docSymbol: "TTr-",
};

// Danh sách tên, mỗi dòng một người
const FACTORY_RULES = {
  // Lãnh đạo đơn vị vẫn ký nhưng không in tên
  hiddenOfficerNames: "Nguyễn Thị Thu",
  // Người đề nghị thuộc Phòng Kế hoạch: tờ trình không cần thêm cột ký của đơn vị
  requestersWithoutUnitColumn: "Lê Tuấn Cường",
  // Chữ viết tắt sau "TTr-" và ở dòng "Lưu:" của tờ trình. Mỗi dòng "Tên phòng: viết tắt"
  deptCodes: [
    "Văn phòng: VP",
    "Kế hoạch: KH",
    "Tổ chức cán bộ: TCCB",
    "Tài chính: TC",
    "Bảo đảm kỹ thuật: BĐKT",
    "Phòng AIP: AIP",
    "Phòng Bản đồ - Phương thức bay: BĐPTB",
    "Trung tâm CSDL-HK: CSDL",
    "Phòng NOTAM Quốc tế: NOF",
    "Phòng An toàn chất lượng: ATCL",
    "Trung tâm Aro/Ais Nội Bài: NB",
    "Phòng Nghiệp vụ: NV",
  ].join("\n"),
};

// Tuỳ chọn được ghi nhớ ngay khi bật/tắt
const FACTORY_OPTIONS = {
  linkBroken: true,
  linkRecovered: true,
  // Văn bản dài hơn một trang: tự thu gọn khoảng cách, chỗ ký, ô bảng, cỡ chữ cho vừa một trang
  autoFit: true,
};

// Tuỳ chọn tự tính theo quy tắc, trừ khi người dùng tự bật/tắt cho hồ sơ đang soạn
const AUTO_TOGGLES = {
  hideOfficer: (s) => nameInList(s.officer, s.hiddenOfficerNames),
  showUnitColumn: (s) =>
    !nameInList(s.requester, s.requestersWithoutUnitColumn),
};

const DATE_ROWS = [
  { label: "Tờ trình", day: "toTrinhDay", month: "toTrinhMonth" },
  { label: "Phiếu báo hỏng", day: "baoHongDay", month: "baoHongMonth" },
  { label: "BB trước sửa chữa", day: "truocDay", month: "truocMonth" },
  { label: "BB sau sửa chữa", day: "sauDay", month: "sauMonth" },
  { label: "BB thu hồi", day: "daysW4", month: "monthW4" },
  { label: "BB căn cứ (thu hồi)", day: "canCuDay", month: "canCuMonth" },
];

// Cột của bảng thu hồi tự điền từ bảng vật tư tờ trình
const LINKED_COLUMNS = ["name", "unit", "qty"];

// Bấm chỗ hiển thị trên trang thì nhảy tới ô nhập tương ứng
const FIELD_INPUT_ALIAS = {
  giver: () => "giverOverride",
  deptCode: () => "deptCodeOverride",
  unitSignBefore: () =>
    usesTechUnitSigner() ? "techUnitBefore" : "representative",
};

// Nhận ra đơn vị là Phòng Bảo đảm kỹ thuật (viết đủ, viết tắt BĐKT, có/không dấu)
const TECH_DEPARTMENT_PATTERN = /\b(bao dam|dam bao) ky thuat\b|\bbdkt\b/;

// Tăng khi cần sửa giá trị cũ đã lưu trong trình duyệt (xem migrateSettings)
const SETTINGS_VERSION = 2;

const PANEL_GROUPS = [
  {
    id: "unit",
    title: "Thông tin đơn vị",
    open: true,
    hint: "Lấy từ file Excel. Sửa ở đây chỉ áp dụng cho hồ sơ này; bấm “Lưu vào danh sách” để giữ cho các lần sau.",
    fields: [
      { key: "department", label: "Phòng ban", required: true },
      { key: "shortDepartment", label: "Tên đơn vị ở chỗ ký", required: true },
      {
        key: "requester",
        label: "Người đề nghị",
        people: true,
        required: true,
      },
      {
        key: "officer",
        label: "Lãnh đạo đơn vị ký",
        people: true,
        required: true,
        toggle: { key: "hideOfficer", label: "Ẩn tên khi in" },
      },
      {
        key: "representative",
        label: "Đại diện đơn vị sử dụng (ký biên bản)",
        people: true,
        required: true,
      },
      {
        key: "representativeStaff",
        label: "Nhân viên đại diện đơn vị",
        people: true,
        required: true,
      },
    ],
    actions: [
      { action: "save-to-list", label: "Lưu vào danh sách", primary: true },
    ],
  },
  {
    id: "equipment",
    title: "Thiết bị sửa chữa",
    open: true,
    hint: "Nhập một lần, tự hiện ở cả hai biên bản kiểm tra và phiếu báo hỏng.",
    fields: [
      {
        key: "equipmentName",
        label: "Tên vật tư thiết bị",
        multiline: true,
        required: true,
      },
      { key: "serialNumber", label: "Số S/N (nếu có)" },
    ],
  },
  {
    id: "dates",
    title: "Ngày tháng & số văn bản",
    open: true,
    build: buildDatesGroup,
  },
  {
    id: "signers",
    title: "Người ký cố định",
    hint: "Sửa ở đây áp dụng cho hồ sơ này. Bấm “Lưu làm mặc định” để dùng cho các hồ sơ sau.",
    fields: [
      {
        key: "planOffice",
        label: "Phòng Kế hoạch",
        people: true,
        required: true,
        toggle: { key: "planOfficeHidden", label: "Ẩn tên khi in" },
      },
      {
        key: "techBefore",
        label: "Phòng BĐKT – BB trước sửa chữa",
        people: true,
        required: true,
      },
      {
        key: "techUnitBefore",
        label: "Đơn vị sử dụng – BB trước sửa chữa, khi đơn vị là Phòng BĐKT",
        people: true,
        placeholder: "Để trống = dùng tên trong Excel",
      },
      {
        key: "techAfter",
        label: "Phòng BĐKT – BB sau sửa chữa",
        people: true,
        required: true,
      },
      {
        key: "functional1",
        label: "Đại diện đơn vị chức năng 1",
        people: true,
        required: true,
        position: "functional1Position",
      },
      {
        key: "functional2",
        label: "Đại diện đơn vị chức năng 2",
        people: true,
        required: true,
        position: "functional2Position",
      },
      {
        key: "receiver",
        label: "Bên nhận – Kho trung tâm",
        people: true,
        required: true,
      },
      {
        key: "accountant",
        label: "Kế toán tài sản",
        people: true,
        required: true,
      },
      {
        key: "substituteGiver",
        label: "Bên giao thay khi người đề nghị là kế toán",
        people: true,
      },
      {
        key: "giverOverride",
        label: "Bên giao BB thu hồi (để trống = tự động)",
        people: true,
      },
    ],
    actions: [
      { action: "save-defaults", label: "Lưu làm mặc định", primary: true },
      { action: "reset-defaults", label: "Khôi phục gốc" },
    ],
  },
  {
    id: "options",
    title: "Tuỳ chọn trình bày",
    toggles: [
      {
        key: "autoFit",
        label: "Tự thu gọn để mỗi văn bản vừa 1 trang",
      },
      { key: "showUnitColumn", label: "Tờ trình có cột ký của đơn vị" },
      { key: "linkBroken", label: "Phiếu báo hỏng: tự điền tên thiết bị" },
      { key: "linkRecovered", label: "BB thu hồi: tự điền vật tư từ tờ trình" },
    ],
    actions: [
      { action: "relink-recovered", label: "Tự điền lại bảng thu hồi" },
    ],
  },
  {
    id: "rules",
    title: "Quy tắc tự động",
    hint: "Mỗi dòng một mục. Áp dụng khi mở hồ sơ; vẫn sửa tay được cho từng hồ sơ.",
    fields: [
      {
        key: "hiddenOfficerNames",
        label: "Lãnh đạo đơn vị luôn ẩn tên khi in",
        textarea: true,
      },
      {
        key: "requestersWithoutUnitColumn",
        label: "Người đề nghị không cần cột ký đơn vị trên tờ trình",
        textarea: true,
      },
      {
        key: "deptCodes",
        label: "Chữ viết tắt phòng ban (mỗi dòng “Tên phòng: viết tắt”)",
        textarea: true,
        rows: 8,
      },
    ],
    actions: [
      { action: "save-defaults", label: "Lưu làm mặc định", primary: true },
    ],
  },
  { id: "pages", title: "Văn bản cần in", open: true, build: buildPagesGroup },
];

const PANEL_FIELDS = PANEL_GROUPS.flatMap((group) => group.fields || []);
const REQUIRED_FIELDS = new Set([
  ...PANEL_FIELDS.filter((f) => f.required).map((f) => f.key),
  "unitSignBefore",
  "deptCode",
]);
const PEOPLE_FIELDS = PANEL_FIELDS.filter((f) => f.people).map((f) => f.key);

const FIELD_LABELS = (() => {
  const labels = {
    giver: "Bên giao",
    unitSignBefore: "Đơn vị sử dụng ký – BB trước sửa chữa",
    year: "Năm",
    docNumber: "Số",
    docSymbol: "Ký hiệu",
    deptCode: "Viết tắt phòng",
    functional1Position: "Chức vụ",
    functional2Position: "Chức vụ",
  };
  DATE_ROWS.forEach(({ label, day, month }) => {
    labels[day] = `Ngày – ${label}`;
    labels[month] = `Tháng – ${label}`;
  });
  PANEL_FIELDS.forEach((field) => {
    labels[field.key] = field.label;
  });
  return labels;
})();

/* =========================
   TIỆN ÍCH
   ========================= */

function onReady(callback) {
  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", callback);
  } else {
    callback();
  }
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

function saveJson(key, value) {
  try {
    localStorage.setItem(key, JSON.stringify(value));
    return true;
  } catch (error) {
    console.error(`Không lưu được dữ liệu localStorage: ${key}`, error);
    return false;
  }
}

const toText = (value) =>
  value === undefined || value === null ? "" : String(value);

const normalizeName = (value) =>
  toText(value).normalize("NFC").trim().toLowerCase();

const isSameName = (a, b) => normalizeName(a) === normalizeName(b);

const splitLines = (text) =>
  toText(text)
    .split(/[\n,;]/)
    .map((item) => item.trim())
    .filter(Boolean);

// Bỏ dấu tiếng Việt để so khớp: "Bảo đảm kỹ thuật" -> "bao dam ky thuat"
const plainText = (value) =>
  normalizeName(value)
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/đ/g, "d");

function nameInList(name, listText) {
  if (!normalizeName(name)) return false;
  return splitLines(listText).some((item) => isSameName(item, name));
}

// "Phòng Bản đồ - Phương thức bay" → "ban do phuong thuc bay" (bỏ dấu, ký tự đặc biệt, chữ Phòng/Trung tâm)
function deptKey(text) {
  return toText(text)
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "")
    .replace(/[đĐ]/g, "d")
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, " ")
    .trim()
    .replace(/^(phong|trung tam)\s+/, "");
}

// Tìm chữ viết tắt theo tên phòng ban: tên phòng chứa đủ các chữ của một dòng trong danh sách
// (dòng dài nhất được ưu tiên); không thấy thì xem tên phòng có sẵn chữ viết tắt không (vd. "Phòng BĐKT")
function findDeptCode(department, codesText) {
  const words = new Set(deptKey(department).split(" ").filter(Boolean));
  if (!words.size) return "";

  const hasAll = (key) => key.split(" ").every((word) => words.has(word));
  const entries = splitLines(codesText)
    .map((line) => line.match(/^(.*?)\s*[:=]\s*([^:=]+)$/))
    .filter(Boolean)
    .map(([, name, code]) => ({ key: deptKey(name), code: code.trim() }))
    .filter((entry) => entry.key && entry.code)
    .sort((a, b) => b.key.length - a.key.length);

  const match =
    entries.find((entry) => hasAll(entry.key)) ||
    entries.find((entry) => hasAll(deptKey(entry.code)));
  return match ? match.code : "";
}

// Tạo phần tử DOM gọn: h("button", { class: "btn" }, "Nội dung")
function h(tag, attrs = {}, ...children) {
  const element = document.createElement(tag);

  Object.entries(attrs).forEach(([name, value]) => {
    if (value === null || value === undefined || value === false) return;
    if (name === "class") element.className = value;
    else if (name === "text") element.textContent = value;
    else element.setAttribute(name, value === true ? "" : String(value));
  });

  children.flat(Infinity).forEach((child) => {
    if (child === null || child === undefined || child === false) return;
    element.append(child instanceof Node ? child : String(child));
  });

  return element;
}

// Nghị định 30/2020/NĐ-CP: ngày dưới 10 và tháng 1, 2 phải thêm số 0 phía trước
function formatDatePart(value, part) {
  const text = toText(value).trim();
  if (!/^\d{1,2}$/.test(text)) return text;

  const number = Number(text);
  const needsZero = part === "day" ? number < 10 : number < 3;
  return needsZero ? `0${number}` : String(number);
}

function todayParts() {
  const today = new Date();
  return {
    day: String(today.getDate()),
    month: String(today.getMonth() + 1),
    year: String(today.getFullYear()),
  };
}

function flash(element) {
  element.classList.remove("flash");
  void element.offsetWidth; // chạy lại hiệu ứng khi bấm liên tiếp
  element.classList.add("flash");
  setTimeout(() => element.classList.remove("flash"), 1300);
}

function showToast(message, type = "info") {
  let container = document.querySelector(".toast-container");
  if (!container) {
    container = h("div", {
      class: "toast-container",
      "data-editor-ui": "",
      role: "status",
      "aria-live": "polite",
    });
    document.body.append(container);
  }

  const toast = h("div", { class: `toast toast-${type}`, text: message });
  container.append(toast);
  setTimeout(() => toast.classList.add("is-leaving"), 3500);
  setTimeout(() => toast.remove(), 3900);
}

/* =========================
   TRẠNG THÁI
   ========================= */

let settings = null;
let state = {};
let sourceRow = {};
let excludedDocs = new Set();
let dirty = false;
let panel = null;
let templateBar = null;
let activeTemplateBlock = null;
let currentIssues = [];

const manualToggles = new Set();
const factoryTemplates = new Map();
const rowTemplates = new Map();
const renderedText = new WeakMap();

const isEmbedded = window.parent && window.parent !== window;

// Sửa giá trị đã "Lưu làm mặc định" ở bản cũ mà nay không còn đúng
function migrateSettings(saved) {
  const version = Number(saved.version) || 1;
  const defaults = { ...saved.defaults };

  // v2: Phòng BĐKT ở BB trước sửa chữa đổi từ Nguyễn Đức Dũng sang Nguyễn Văn Toàn
  // (Nguyễn Đức Dũng chuyển sang ký cột Đơn vị sử dụng khi đơn vị là Phòng BĐKT)
  if (version < 2 && isSameName(defaults.techBefore, "Nguyễn Đức Dũng")) {
    delete defaults.techBefore;
  }

  return { ...saved, defaults };
}

function loadSettings() {
  const saved = migrateSettings(loadJson(STORAGE_KEYS.settings, {}) || {});
  return {
    version: SETTINGS_VERSION,
    defaults: { ...FACTORY_DEFAULTS, ...saved.defaults },
    rules: { ...FACTORY_RULES, ...saved.rules },
    options: { ...FACTORY_OPTIONS, ...saved.options },
    excludedDocs: Array.isArray(saved.excludedDocs) ? saved.excludedDocs : [],
    templates: { ...saved.templates },
  };
}

function saveSettings() {
  if (!saveJson(STORAGE_KEYS.settings, settings)) {
    showToast("Không lưu được cài đặt vào trình duyệt.", "error");
  }
}

function createInitialState(row) {
  const blankDates = Object.fromEntries(
    DATE_ROWS.flatMap(({ day, month }) => [
      [day, ""],
      [month, ""],
    ]),
  );
  const excelValues = Object.fromEntries(
    EXCEL_FIELDS.map((key) => [key, toText(row[key])]),
  );

  return {
    ...blankDates,
    ...excelValues,
    ...settings.defaults,
    ...settings.rules,
    ...settings.options,
    hideOfficer: false,
    showUnitColumn: true,
    giverOverride: "",
    deptCodeOverride: "",
    equipmentName: "",
    serialNumber: "",
    docNumber: "",
    year: todayParts().year,
  };
}

// Người đề nghị là kế toán tài sản thì không thể vừa giao vừa ký kế toán → dùng người thay
function getAutoGiver() {
  return isSameName(state.requester, state.accountant)
    ? state.substituteGiver
    : state.requester;
}

const isTechDepartment = (department) =>
  TECH_DEPARTMENT_PATTERN.test(plainText(department));

// Đơn vị là Phòng BĐKT thì cột "Đơn vị sử dụng" ở BB trước sửa chữa dùng người ký riêng
function usesTechUnitSigner() {
  return (
    isTechDepartment(state.department) &&
    Boolean(toText(state.techUnitBefore).trim())
  );
}

const getAutoDeptCode = () => findDeptCode(state.department, state.deptCodes);

// Giá trị cuối cùng để hiển thị (đã tính các trường tự động)
function buildView() {
  const view = {
    ...state,
    giver: toText(state.giverOverride).trim() || getAutoGiver(),
    deptCode: toText(state.deptCodeOverride).trim() || getAutoDeptCode(),
    unitSignBefore: usesTechUnitSigner()
      ? state.techUnitBefore
      : state.representative,
  };

  Object.entries(AUTO_TOGGLES).forEach(([key, compute]) => {
    view[key] = manualToggles.has(key) ? state[key] : compute(state);
  });

  return view;
}

function markDirty() {
  dirty = true;
}

function setField(key, value) {
  state[key] = value;

  if (key in AUTO_TOGGLES) manualToggles.add(key);
  if (key in FACTORY_OPTIONS) {
    settings.options[key] = value;
    saveSettings();
  }

  markDirty();
  render();
}

function setFields(patch) {
  Object.assign(state, patch);
  markDirty();
  refreshPanelInputs();
  render();
}

/* =========================
   VẼ TRANG
   ========================= */

function getPages() {
  return Array.from(document.querySelectorAll(".page"));
}

function render() {
  const view = buildView();
  renderDocument(view);
  renderPages();
  syncLinkedTables(view);
  renderPanelState(view);
  renderIssues(view);
  scheduleLayout();
}

function renderDocument(view) {
  document.querySelectorAll(".page [data-field]").forEach((element) => {
    renderField(element, view[element.dataset.field]);
  });

  document.querySelectorAll(".page [data-hidden-by]").forEach((element) => {
    element.classList.toggle(
      "is-name-hidden",
      Boolean(view[element.dataset.hiddenBy]),
    );
  });

  document.querySelectorAll(".page [data-shown-by]").forEach((element) => {
    element.classList.toggle("is-hidden", !view[element.dataset.shownBy]);
  });
}

function renderField(element, rawValue) {
  const { format, blank } = element.dataset;
  let text = toText(rawValue).trim();
  if (format === "day" || format === "month")
    text = formatDatePart(text, format);

  element.classList.toggle("is-empty", !text && blank === undefined);

  const content = text || blank || "";
  // Không ghi lại DOM nếu không đổi, tránh làm nhảy con trỏ khi đang gõ gần đó
  if (renderedText.get(element) === content) return;
  renderedText.set(element, content);

  if (format === "trung-tam") {
    const match = content.match(/^(.*?trung tâm)\s+(.+)$/i);
    if (match) {
      element.replaceChildren(match[1], document.createElement("br"), match[2]);
      return;
    }
  }

  element.textContent = content;
}

function renderPages() {
  let firstFound = false;

  getPages().forEach((page) => {
    const excluded = excludedDocs.has(page.dataset.doc);
    page.classList.toggle("is-excluded", excluded);
    page.classList.toggle("is-first-printed", !excluded && !firstFound);
    if (!excluded) firstFound = true;
  });

  document.querySelectorAll("[data-doc-toggle]").forEach((input) => {
    input.checked = !excludedDocs.has(input.dataset.docToggle);
  });
}

// Gắn nhãn, chặn gõ trực tiếp vào ô tự điền (bấm vào sẽ mở ô nhập bên trái)
function prepareFieldElements(root = document) {
  root.querySelectorAll(".page [data-field]").forEach((element) => {
    const key = element.dataset.field;
    const label = FIELD_LABELS[key] || key;

    element.contentEditable = "false";
    element.dataset.label = label;
    element.title = `Bấm để sửa: ${label}`;
    element.classList.toggle("is-optional", !REQUIRED_FIELDS.has(key));
  });
}

/* =========================
   KIỂM TRA TRƯỚC KHI IN
   ========================= */

function collectIssues(view) {
  const issues = [];
  const isPrinted = (element) =>
    !element.closest(".is-excluded, .is-hidden, .is-name-hidden");

  const missingInputs = new Set();
  REQUIRED_FIELDS.forEach((key) => {
    if (toText(view[key]).trim()) return;

    const used = Array.from(
      document.querySelectorAll(`.page [data-field="${key}"]`),
    ).some(isPrinted);
    // Nhiều chỗ trên trang cùng lấy từ một ô nhập thì chỉ nhắc một lần
    const inputKey = FIELD_INPUT_ALIAS[key]?.() || key;
    if (!used || missingInputs.has(inputKey)) return;

    missingInputs.add(inputKey);
    issues.push({ label: `Chưa nhập: ${FIELD_LABELS[key]}`, key });
  });

  getTables().forEach((table) => {
    if (!isPrinted(table)) return;

    const title = table.closest(".page").dataset.title;
    getDataRows(table).forEach((row, index) => {
      const nameCell = row.querySelector('[data-col="name"]');
      if (nameCell && !nameCell.textContent.trim()) {
        issues.push({
          label: `${title}: dòng ${index + 1} chưa có tên`,
          cell: nameCell,
        });
      }
    });
  });

  if (getPages().every((page) => excludedDocs.has(page.dataset.doc))) {
    issues.push({ label: "Chưa chọn văn bản nào để in" });
  }

  return issues;
}

function renderIssues(view) {
  currentIssues = collectIssues(view);
  const box = panel.querySelector("[data-issues]");

  if (!currentIssues.length) {
    box.className = "panel-issues is-ok";
    box.replaceChildren(
      h("strong", { text: "✓ Đã đủ thông tin, sẵn sàng in" }),
    );
    return;
  }

  box.className = "panel-issues has-issues";
  box.replaceChildren(
    h("strong", { text: `Cần kiểm tra (${currentIssues.length})` }),
    h(
      "ul",
      {},
      currentIssues.map((issue, index) =>
        h(
          "li",
          {},
          h(
            "button",
            {
              type: "button",
              class: "issue-link",
              "data-action": "focus-issue",
              "data-index": index,
            },
            issue.label,
          ),
        ),
      ),
    ),
  );
}

function focusIssue(issue) {
  if (!issue) return;

  if (issue.key) {
    focusPanelField(issue.key);
    return;
  }

  if (issue.cell) {
    issue.cell.scrollIntoView({ behavior: "smooth", block: "center" });
    issue.cell.focus({ preventScroll: true });
    flash(issue.cell);
  }
}

/* =========================
   BẢNG: THÊM / XOÁ DÒNG, TỰ ĐIỀN
   ========================= */

function getTables() {
  return Array.from(document.querySelectorAll(".page table[data-table]"));
}

function getTable(name) {
  return document.querySelector(`.page table[data-table="${name}"]`);
}

// Bỏ qua các dòng chỉ để hiển thị khi sang trang (khoảng trống, tiêu đề bảng lặp lại)
function getDataRows(table) {
  return table?.tBodies[0]
    ? Array.from(table.tBodies[0].rows).filter(
        (row) => !row.hasAttribute("data-editor-ui"),
      )
    : [];
}

/* ---------- Lưới ô (tính cả ô đã gộp) ---------- */

// grid[r][c] = ô đang phủ dòng r, cột c của phần thân bảng; pos: ô -> dòng, cột, số dòng, số cột
function buildGrid(table) {
  const rows = getDataRows(table);
  const grid = rows.map(() => []);
  const pos = new Map();

  rows.forEach((row, r) => {
    let c = 0;
    Array.from(row.cells).forEach((cell) => {
      while (grid[r][c]) c += 1;
      const rs = Math.max(1, Math.min(cell.rowSpan || 1, rows.length - r));
      const cs = Math.max(1, cell.colSpan || 1);
      for (let i = 0; i < rs; i += 1) {
        for (let j = 0; j < cs; j += 1) grid[r + i][c + j] = cell;
      }
      pos.set(cell, { r, c, rs, cs });
      c += cs;
    });
  });

  return { rows, grid, pos };
}

function setSpan(cell, name, value) {
  if (value > 1) cell.setAttribute(name, String(value));
  else cell.removeAttribute(name);
}

const isMerged = (cell) => cell.rowSpan > 1 || cell.colSpan > 1;

// Chèn ô vào dòng đúng vị trí cột: trước ô đầu tiên nằm bên phải cột đó
function insertCellAt(row, cell, column, pos) {
  const next = Array.from(row.cells).find(
    (other) => other !== cell && (pos.get(other)?.c ?? Infinity) > column,
  );
  row.insertBefore(cell, next || null);
}

// Vị trí cột của ô data-col trong dòng mẫu (dòng mẫu không có ô gộp)
function columnOf(table, col) {
  const template = rowTemplates.get(table.dataset.table);
  return template
    ? Array.from(template.cells).findIndex((cell) => cell.dataset.col === col)
    : -1;
}

// Dòng mới chen vào giữa vùng đã gộp dọc: ô gộp dài thêm một dòng (như Word),
// dòng mới bỏ các ô nằm dưới ô gộp đó
function extendMergesInto(table, refRow, newRow) {
  const { rows, grid, pos } = buildGrid(table);
  const r = rows.indexOf(refRow);
  if (r < 0) return;

  const covered = new Set();
  new Set(grid[r]).forEach((cell) => {
    const p = pos.get(cell);
    if (!p || p.r + p.rs - 1 <= r) return;
    setSpan(cell, "rowspan", p.rs + 1);
    for (let c = p.c; c < p.c + p.cs; c += 1) covered.add(c);
  });

  const cells = Array.from(newRow.cells);
  covered.forEach((c) => cells[c]?.remove());
}

// Xoá một dòng nằm trong vùng đã gộp: ô gộp ngắn lại một dòng;
// ô gộp bắt đầu ở chính dòng này chuyển xuống dòng dưới, giữ nguyên chữ
function detachRowFromMerges(table, row) {
  const { rows, grid, pos } = buildGrid(table);
  const r = rows.indexOf(row);
  const next = rows[r + 1];

  new Set(grid[r]).forEach((cell) => {
    const p = pos.get(cell);
    if (!p || p.rs <= 1) return;
    setSpan(cell, "rowspan", p.rs - 1);
    if (p.r === r && next) insertCellAt(next, cell, p.c, pos);
  });
}

const rowText = (row) =>
  Array.from(row.cells)
    .slice(1)
    .map((cell) => cell.textContent.trim())
    .join("|");

function initTables() {
  getTables().forEach((table) => {
    const [firstRow] = getDataRows(table);
    if (!firstRow) return;

    // Dòng đầu trong HTML là mẫu cho các dòng thêm sau (giữ chữ mặc định như "Hỏng...")
    rowTemplates.set(table.dataset.table, firstRow.cloneNode(true));
    getDataRows(table).forEach(decorateRow);
    renumber(table);

    // Nút nằm đè ngay dưới bảng, không chiếm chỗ: trang trên màn hình dài đúng như khi in
    table.after(
      h(
        "div",
        { class: "table-add-row-wrap", "data-editor-ui": "" },
        h(
          "button",
          {
            type: "button",
            class: "table-add-row",
            "data-action": "row-append",
            "data-table-id": table.dataset.table,
            title: "Thêm dòng cuối bảng (Ctrl+Enter khi đang gõ trong bảng)",
          },
          "+ Thêm dòng",
        ),
      ),
    );
  });
}

function decorateRow(row) {
  const cell = row.cells[0];
  if (!cell) return;

  cell.classList.add("col-stt");
  cell.removeAttribute("contenteditable");
  cell.replaceChildren(
    h("span", { class: "row-no" }),
    h(
      "span",
      { class: "row-tools", "data-editor-ui": "", contenteditable: "false" },
      h(
        "button",
        {
          type: "button",
          tabindex: "-1",
          "data-action": "row-add",
          title: "Thêm dòng bên dưới (Ctrl+Enter)",
          "aria-label": "Thêm dòng",
        },
        "+",
      ),
      h(
        "button",
        {
          type: "button",
          tabindex: "-1",
          "data-action": "row-delete",
          title: "Xoá dòng này",
          "aria-label": "Xoá dòng",
        },
        "×",
      ),
    ),
  );
}

function createRow(table) {
  const row = rowTemplates.get(table.dataset.table).cloneNode(true);
  decorateRow(row);
  return row;
}

function renumber(table) {
  getDataRows(table).forEach((row, index) => {
    const number = row.querySelector(".row-no");
    if (number) number.textContent = String(index + 1);
  });
}

function addRowAfter(table, refRow, { manual = true, focus = true } = {}) {
  const row = createRow(table);
  // Dòng người dùng tự thêm không bị tự xoá khi đồng bộ bảng thu hồi
  if (manual) row.dataset.manualRow = "1";

  if (refRow) {
    extendMergesInto(table, refRow, row);
    refRow.after(row);
  } else {
    table.tBodies[0].append(row);
  }

  renumber(table);
  if (focus) row.querySelector('[contenteditable="true"]')?.focus();
  return row;
}

function removeRow(row) {
  const table = row.closest("table");
  const rows = getDataRows(table);
  const template = rowTemplates.get(table.dataset.table);
  const hasContent = rowText(row) !== rowText(template);

  if (hasContent && !confirm(`Xoá dòng ${rows.indexOf(row) + 1} của bảng?`)) {
    return;
  }

  if (rows.length === 1) {
    row.replaceWith(createRow(table));
    showToast("Bảng cần ít nhất một dòng nên đã làm trống dòng này.");
  } else {
    detachRowFromMerges(table, row);
    row.remove();
  }

  renumber(table);
  onTablesChanged();
  layoutAll();
}

function onTablesChanged() {
  markDirty();
  const view = buildView();
  syncLinkedTables(view);
  renderIssues(view);
  scheduleLayout();
}

function handleCellInput(cell) {
  const table = cell.closest("table[data-table]");

  // Ô đã gõ tay thì không bị tự điền đè nữa
  if (["recovered", "broken"].includes(table.dataset.table)) {
    cell.dataset.touched = "1";
    unmarkLinked(cell);
  }

  onTablesChanged();
}

function syncLinkedTables(view) {
  const supplies = getTable("supplies");
  const recovered = getTable("recovered");

  if (supplies && recovered) {
    if (view.linkRecovered) mirrorRows(supplies, recovered);
    else recovered.querySelectorAll("td.is-linked").forEach(unmarkLinked);
  }

  const brokenCell = getDataRows(getTable("broken"))[0]?.querySelector(
    '[data-col="name"]',
  );
  if (brokenCell) {
    if (view.linkBroken)
      linkCell(brokenCell, toText(view.equipmentName).trim());
    else unmarkLinked(brokenCell);
  }
}

// Bảng thu hồi = vật tư cũ tháo ra của các vật tư mua mới trong tờ trình
function mirrorRows(source, target) {
  const sourceRows = getDataRows(source);
  let targetRows = getDataRows(target);

  while (targetRows.length < sourceRows.length) {
    addRowAfter(target, targetRows.at(-1), { manual: false, focus: false });
    targetRows = getDataRows(target);
  }

  const isAutoRow = (row) =>
    !row.dataset.manualRow && !row.querySelector("[data-touched]");
  while (
    targetRows.length > Math.max(sourceRows.length, 1) &&
    isAutoRow(targetRows.at(-1))
  ) {
    targetRows.pop().remove();
  }
  renumber(target);

  // Ô đã gộp dọc ở tờ trình: mỗi dòng bên dưới vẫn lấy chữ của ô gộp
  const sourceGrid = buildGrid(source).grid;
  sourceRows.forEach((_, index) => {
    LINKED_COLUMNS.forEach((column) => {
      const from = sourceGrid[index]?.[columnOf(source, column)];
      const to = targetRows[index]?.querySelector(`[data-col="${column}"]`);
      if (from && to) linkCell(to, cellText(from));
    });
  });
}

function linkCell(cell, value) {
  if (cell.dataset.touched) {
    unmarkLinked(cell);
    return;
  }

  cell.classList.add("is-linked");
  cell.title = "Tự điền – gõ vào ô để sửa riêng";
  if (cellText(cell) !== value) {
    cell.replaceChildren();
    appendTextLines(cell, value);
  }
}

// Chữ trong ô, giữ chỗ xuống dòng (<br>) thành "\n"; khoảng trắng đặc biệt (&nbsp;) thành dấu cách
function cellText(cell) {
  return cell.innerText.replace(/[^\S\n]/g, " ").trim();
}

function unmarkLinked(cell) {
  cell.classList.remove("is-linked");
  cell.removeAttribute("title");
}

function relinkRecovered() {
  getTable("recovered")
    ?.querySelectorAll("[data-col][data-touched]")
    .forEach((cell) => delete cell.dataset.touched);

  setField("linkRecovered", true);
  showToast("Đã tự điền lại tên, ĐVT, số lượng từ bảng tờ trình.", "success");
}

/* =========================
   GỘP Ô / TÁCH Ô (như Word)
   - Kéo chuột qua nhiều ô (hoặc bấm một ô rồi Shift + bấm ô khác) -> "Gộp ô".
   - Đứng trong ô đã gộp -> "Tách ô" để trả lại như cũ.
   - Không gộp cột STT để số thứ tự luôn đúng.
   ========================= */

let cellSelection = null; // { table, anchor, focus, cells }
let cellDrag = null;
let cellBar = null;

function isSelectableCell(cell) {
  return Boolean(
    cell?.tagName === "TD" &&
      !cell.classList.contains("col-stt") &&
      !cell.closest("[data-editor-ui]") &&
      cell.closest(".page table[data-table] > tbody"),
  );
}

// Vùng chữ nhật giữa hai ô, nới ra để chứa trọn các ô đã gộp cắt ngang (như Word)
function selectionArea(table, a, b) {
  const { rows, grid, pos } = buildGrid(table);
  const pa = pos.get(a);
  const pb = pos.get(b);
  if (!pa || !pb) return null;

  let r1 = Math.min(pa.r, pb.r);
  let r2 = Math.max(pa.r + pa.rs, pb.r + pb.rs) - 1;
  let c1 = Math.min(pa.c, pb.c);
  let c2 = Math.max(pa.c + pa.cs, pb.c + pb.cs) - 1;

  let grown = true;
  while (grown) {
    grown = false;
    for (let r = r1; r <= r2; r += 1) {
      for (let c = c1; c <= c2; c += 1) {
        const p = pos.get(grid[r]?.[c]);
        if (!p) continue;
        if (p.r < r1) [r1, grown] = [p.r, true];
        if (p.r + p.rs - 1 > r2) [r2, grown] = [p.r + p.rs - 1, true];
        if (p.c < c1) [c1, grown] = [p.c, true];
        if (p.c + p.cs - 1 > c2) [c2, grown] = [p.c + p.cs - 1, true];
      }
    }
  }

  const cells = [];
  for (let r = r1; r <= r2; r += 1) {
    for (let c = c1; c <= c2; c += 1) {
      const cell = grid[r]?.[c];
      if (cell && !cells.includes(cell)) cells.push(cell);
    }
  }
  return { rows, r1, r2, c1, c2, cells };
}

function setCellSelection(table, anchor, focus) {
  clearCellHighlight();
  const area = selectionArea(table, anchor, focus);
  if (!area) return;

  cellSelection = { table, anchor, focus, cells: area.cells };
  area.cells.forEach((cell) => cell.classList.add("is-cell-selected"));
}

function clearCellHighlight() {
  document
    .querySelectorAll(".is-cell-selected")
    .forEach((cell) => cell.classList.remove("is-cell-selected"));
}

function clearCellSelection() {
  clearCellHighlight();
  cellSelection = null;
  updateCellBar();
}

function buildCellBar() {
  cellBar = h(
    "div",
    {
      class: "cell-bar",
      "data-editor-ui": "",
      role: "toolbar",
      "aria-label": "Gộp ô bảng",
      hidden: true,
    },
    h("span", { class: "cell-bar-status" }),
    h(
      "button",
      {
        type: "button",
        class: "btn btn-small btn-primary",
        "data-action": "cells-merge",
        title: "Gộp các ô đã chọn thành một ô",
      },
      "Gộp ô",
    ),
    h(
      "button",
      {
        type: "button",
        class: "btn btn-small",
        "data-action": "cells-split",
        title: "Tách ô đã gộp trở lại như cũ",
      },
      "Tách ô",
    ),
    h(
      "button",
      {
        type: "button",
        class: "btn btn-small",
        "data-action": "cells-clear",
        title: "Bỏ chọn (Esc)",
      },
      "Bỏ chọn",
    ),
  );

  // Giữ nguyên ô đang chọn khi bấm nút trên thanh
  cellBar.addEventListener("mousedown", (event) => event.preventDefault());
  document.body.append(cellBar);
}

// Ô đã gộp đang có con trỏ (để hiện nút "Tách ô")
function focusedMergedCell() {
  const cell = document.activeElement?.closest?.("td");
  return isSelectableCell(cell) && isMerged(cell) ? cell : null;
}

function updateCellBar() {
  if (!cellBar) return;

  const multi = cellSelection?.cells.length > 1 ? cellSelection : null;
  const merged = multi
    ? multi.cells.filter(isMerged)
    : [focusedMergedCell()].filter(Boolean);
  const anchorCell = multi ? multi.cells[0] : merged[0];

  if (!anchorCell || cellDrag?.active) {
    cellBar.hidden = true;
    return;
  }

  cellBar.querySelector(".cell-bar-status").textContent = multi
    ? `Đã chọn ${multi.cells.length} ô`
    : "Ô đã gộp";
  cellBar.querySelector('[data-action="cells-merge"]').hidden = !multi;
  cellBar.querySelector('[data-action="cells-split"]').hidden = !merged.length;
  cellBar.querySelector('[data-action="cells-clear"]').hidden = !multi;
  cellBar.hidden = false;

  // Phía trên ô đầu vùng chọn, không tràn ra ngoài mép phải màn hình
  const rect = anchorCell.getBoundingClientRect();
  const top = rect.top + window.scrollY - cellBar.offsetHeight - 6;
  const maxLeft = document.documentElement.clientWidth - cellBar.offsetWidth - 8;
  cellBar.style.top = `${Math.max(top, window.scrollY + 4)}px`;
  cellBar.style.left = `${Math.max(4, Math.min(rect.left, maxLeft)) + window.scrollX}px`;
}

function appendTextLines(cell, text) {
  text.split("\n").forEach((line, index) => {
    if (index) cell.append(h("br"));
    cell.append(line);
  });
}

function mergeSelectedCells() {
  if (!cellSelection || cellSelection.cells.length < 2) return;

  const { table, anchor, focus } = cellSelection;
  clearCellSelection();
  // Bỏ chỗ sang trang trước: các dòng gộp phải liền nhau
  clearPagination(table.closest(".page"));

  const area = selectionArea(table, anchor, focus);
  if (!area || area.cells.length < 2) return;

  const [target, ...others] = area.cells;
  // Gộp chữ của các ô: bỏ ô trống và chữ trùng nhau (vd. cùng "Hỏng, không sử dụng được")
  const texts = [];
  area.cells.forEach((cell) => {
    const text = cellText(cell);
    if (text && !texts.includes(text)) texts.push(text);
  });

  others.forEach((cell) => cell.remove());
  setSpan(target, "rowspan", area.r2 - area.r1 + 1);
  setSpan(target, "colspan", area.c2 - area.c1 + 1);

  // Ô giữ nguyên nếu chỉ còn đúng chữ của chính nó
  if (!(texts.length === 1 && texts[0] === cellText(target))) {
    target.replaceChildren();
    texts.forEach((text, index) => {
      if (index) target.append(h("br"));
      appendTextLines(target, text);
    });
  }

  // Ô đã gộp là chỉnh sửa riêng: không bị tự điền đè, dòng không bị tự xoá
  if (["recovered", "broken"].includes(table.dataset.table)) {
    target.dataset.touched = "1";
    unmarkLinked(target);
  }
  area.rows.slice(area.r1, area.r2 + 1).forEach((row) => {
    row.dataset.manualRow = "1";
  });

  onTablesChanged();
  layoutAll();
  target.focus();
  updateCellBar();
  showToast(
    `Đã gộp ${area.cells.length} ô. Muốn trả lại như cũ: bấm vào ô rồi chọn “Tách ô”.`,
    "success",
  );
}

function splitCells(cells) {
  const merged = cells.filter(isMerged);
  if (!merged.length) return;

  const table = merged[0].closest("table");
  const template = rowTemplates.get(table.dataset.table);
  clearCellSelection();
  clearPagination(table.closest(".page"));

  merged.forEach((cell) => {
    const { rows, pos } = buildGrid(table);
    const p = pos.get(cell);
    if (!p) return;

    setSpan(cell, "rowspan", 1);
    setSpan(cell, "colspan", 1);
    // Ô tách ra lấy theo dòng mẫu (giữ chữ mặc định như "Hỏng, không sử dụng được")
    for (let r = p.r; r < p.r + p.rs; r += 1) {
      for (let c = p.c; c < p.c + p.cs; c += 1) {
        if (r === p.r && c === p.c) continue;
        const fresh = template.cells[c].cloneNode(true);
        insertCellAt(rows[r], fresh, c, pos);
        pos.set(fresh, { r, c, rs: 1, cs: 1 });
      }
    }
  });

  onTablesChanged();
  layoutAll();
  merged[0].focus();
  updateCellBar();
  showToast("Đã tách ô.", "success");
}

function handleCellMouseDown(event) {
  if (event.button !== 0 || cellBar?.contains(event.target)) return;

  const cell = event.target.closest?.("td");
  if (!isSelectableCell(cell) || event.target.closest(".row-tools")) {
    if (cellSelection) clearCellSelection();
    return;
  }

  const table = cell.closest("table");
  if (event.shiftKey) {
    const from =
      cellSelection?.table === table
        ? cellSelection.anchor
        : document.activeElement?.closest?.("td");
    if (isSelectableCell(from) && from.closest("table") === table && from !== cell) {
      event.preventDefault();
      setCellSelection(table, from, cell);
      updateCellBar();
      return;
    }
  }

  if (cellSelection) clearCellSelection();
  cellDrag = { table, anchor: cell, active: false };
}

function handleCellMouseOver(event) {
  if (!cellDrag) return;
  if (!(event.buttons & 1)) {
    endCellDrag();
    return;
  }

  const cell = event.target.closest?.("td");
  if (!isSelectableCell(cell) || cell.closest("table") !== cellDrag.table) return;
  if (!cellDrag.active) {
    if (cell === cellDrag.anchor) return;
    cellDrag.active = true;
    cellDrag.table.classList.add("is-selecting-cells");
    hideTemplateBar();
  }

  window.getSelection()?.removeAllRanges();
  setCellSelection(cellDrag.table, cellDrag.anchor, cell);
}

function endCellDrag() {
  if (!cellDrag) return;
  const { active, table } = cellDrag;
  cellDrag = null;
  if (active) {
    table.classList.remove("is-selecting-cells");
    window.getSelection()?.removeAllRanges();
  }
  updateCellBar();
}

/* =========================
   VỪA MỘT TRANG / SANG TRANG
   - Văn bản dài hơn một trang: thu gọn dần khoảng cách, chỗ ký, ô bảng rồi cỡ chữ
     (data-fit 1…6, xem A4.css) cho tới khi vừa một trang.
   - Thu gọn hết mức vẫn không vừa: giữ trình bày bình thường, chia thành từng tờ A4
     ngay trên màn hình (tờ sau có lề như tờ đầu, bảng lặp lại dòng tiêu đề) và đánh dấu
     chỗ sang trang (.pg-break) để bản in sang trang đúng chỗ đó.
   ========================= */

const SHEET_HEIGHT_PX = (297 * 96) / 25.4;
const FIT_LEVELS = 6; // số mức data-fit trong A4.css
// Chừa vài px vì khi in trình duyệt có thể đo chữ lệch rất ít so với màn hình
const FIT_SAFETY_PX = 4;
// Khối không tách đôi khi sang trang
const ATOMIC_BLOCKS =
  "p, li, .flex-between, .header-page-buy, .asset-info, .footer-page, .footer-page-buy, .noi-nhan";
const SIGNATURE_BLOCKS = ".footer-page, .footer-page-buy";

let layoutTimer = 0;

function scheduleLayout(delay = 150) {
  clearTimeout(layoutTimer);
  layoutTimer = setTimeout(layoutAll, delay);
}

function layoutAll() {
  clearTimeout(layoutTimer);
  // Chỉ đo trên màn hình; đang dựng bản in thì giữ nguyên kết quả đã tính
  if (window.matchMedia?.("print").matches) return;
  getPages().forEach(layoutPage);
  positionTemplateBar();
  if (cellBar && !cellBar.hidden) updateCellBar();
}

// Toạ độ tính từ mép trên trang (px); tờ thứ `sheet` bắt đầu từ 0
function pageGeometry(page) {
  const style = getComputedStyle(page);
  const gap = parseFloat(style.getPropertyValue("--sheet-gap")) || 20;
  const padTop = parseFloat(style.paddingTop) || 0;
  const padBottom = parseFloat(style.paddingBottom) || 0;
  const stride = SHEET_HEIGHT_PX + gap;

  return {
    top: () => page.getBoundingClientRect().top,
    start: (sheet) => sheet * stride + padTop,
    end: (sheet) => sheet * stride + SHEET_HEIGHT_PX - padBottom,
    gapTop: (sheet) => sheet * stride + SHEET_HEIGHT_PX,
  };
}

function inFlowChildren(element) {
  return Array.from(element.children).filter((child) => {
    if (child.hasAttribute("data-editor-ui")) return false;
    const style = getComputedStyle(child);
    return (
      style.display !== "none" &&
      style.position !== "absolute" &&
      style.position !== "fixed"
    );
  });
}

function contentBottom(page, geo) {
  const top = geo.top();
  return Math.max(
    0,
    ...inFlowChildren(page).map(
      (child) => child.getBoundingClientRect().bottom - top,
    ),
  );
}

function setFitLevel(page, level) {
  if (level > 0) page.dataset.fit = String(level);
  else delete page.dataset.fit;
}

function clearPagination(page) {
  if (!page) return;
  page
    .querySelectorAll(".pg-spacer, .pg-gap, .pg-head, .sheet-gap")
    .forEach((element) => element.remove());
  page
    .querySelectorAll(".pg-break")
    .forEach((element) => element.classList.remove("pg-break"));
  page.style.removeProperty("--sheets");
}

function layoutPage(page) {
  clearPagination(page);
  const geo = pageGeometry(page);
  const fits = () => contentBottom(page, geo) <= geo.end(0) - FIT_SAFETY_PX;

  let level = 0;
  setFitLevel(page, 0);
  if (!fits() && state.autoFit !== false) {
    for (level = 1; level <= FIT_LEVELS; level += 1) {
      setFitLevel(page, level);
      if (fits()) break;
    }
    // Thu gọn hết mức vẫn không vừa: sang trang với trình bày bình thường
    if (level > FIT_LEVELS) {
      level = 0;
      setFitLevel(page, 0);
    }
  }

  const sheets = fits() ? 1 : paginate(page, geo);
  renderFitStatus(page, level, sheets);
}

// Các khối theo thứ tự trên trang; chỉ sang trang ở giữa hai khối
function collectAtoms(page) {
  const atoms = [];

  const walk = (container) => {
    inFlowChildren(container).forEach((element) => {
      if (element.tagName === "TABLE") {
        collectTableAtoms(element, atoms);
      } else if (
        element.matches(ATOMIC_BLOCKS) ||
        element.isContentEditable ||
        !element.querySelector("p, div, li, table")
      ) {
        atoms.push({ el: element, kind: "block" });
      } else {
        walk(element);
      }
    });
  };
  walk(page);

  // Không để tiêu đề, câu dẫn trước bảng, dòng cuối trước chữ ký… nằm lẻ loi cuối trang
  atoms.forEach((atom, index) => {
    const next = atoms[index + 1];
    atom.keep =
      atom.keep ||
      atom.el.matches(".title-main-page") ||
      Boolean(next?.head) ||
      Boolean(next?.el.matches(SIGNATURE_BLOCKS)) ||
      (atom.el.matches(SIGNATURE_BLOCKS) && Boolean(next?.el.matches(".noi-nhan")));
  });
  return atoms;
}

// Tiêu đề bảng đi cùng dòng đầu; các dòng có ô gộp dọc là một khối
function collectTableAtoms(table, atoms) {
  if (table.tHead) {
    atoms.push({ el: table, last: table.tHead, kind: "block", head: true, keep: true });
  }

  const { rows, pos } = buildGrid(table);
  let groupStart = 0;
  let groupEnd = 0;
  rows.forEach((row, r) => {
    if (r === groupStart) groupEnd = r;
    Array.from(row.cells).forEach((cell) => {
      const p = pos.get(cell);
      if (p) groupEnd = Math.max(groupEnd, p.r + p.rs - 1);
    });
    if (r === groupEnd) {
      atoms.push({ el: rows[groupStart], last: row, kind: "row" });
      groupStart = r + 1;
    }
  });
}

function atomBottom(atom, geo) {
  return (atom.last || atom.el).getBoundingClientRect().bottom - geo.top();
}

function paginate(page, geo) {
  const atoms = collectAtoms(page);
  let sheet = 0;
  let start = 0; // khối đầu tiên của tờ đang xét

  for (let i = 0; i < atoms.length; i += 1) {
    if (atomBottom(atoms[i], geo) <= geo.end(sheet) - FIT_SAFETY_PX) continue;

    let j = i;
    while (j > start && atoms[j - 1].keep) j -= 1;
    if (j === start) j = i;

    if (j === start) {
      // Một khối dài hơn cả trang: để nó tràn, xét tiếp từ tờ chứa đáy của nó
      while (atomBottom(atoms[i], geo) > geo.end(sheet)) sheet += 1;
      start = i + 1;
      continue;
    }

    sheet += 1;
    insertBreak(atoms[j], geo.start(sheet), geo);
    start = j;
    i = j - 1;
  }

  let sheets = sheet + 1;
  while (contentBottom(page, geo) > geo.end(sheets - 1) + 1 && sheets < 50) {
    sheets += 1;
  }

  page.style.setProperty("--sheets", String(sheets));
  for (let k = 0; k < sheets - 1; k += 1) {
    page.append(
      h(
        "div",
        {
          class: "sheet-gap",
          "data-editor-ui": "",
          "aria-hidden": "true",
          style: `top: ${geo.gapTop(k)}px`,
        },
        `Trang ${k + 2} / ${sheets}`,
      ),
    );
  }
  return sheets;
}

// Đẩy khối xuống đầu tờ mới: thêm chỗ trống phía trước (chỉ trên màn hình) và
// đánh dấu .pg-break để khi in trình duyệt sang trang đúng tại đây
function insertBreak(atom, target, geo) {
  if (atom.kind === "row") {
    const row = atom.el;
    const table = row.closest("table");
    const columns =
      rowTemplates.get(table.dataset.table)?.cells.length || row.cells.length;
    const filler = h("td", { colspan: columns });
    const gapRow = h(
      "tr",
      { class: "pg-gap", "data-editor-ui": "", "aria-hidden": "true" },
      filler,
    );
    // Khi in, trình duyệt tự lặp lại dòng tiêu đề bảng ở trang sau; trên màn hình vẽ bản sao
    const heads = Array.from(table.tHead?.rows || []).map((headRow) => {
      const clone = headRow.cloneNode(true);
      clone.classList.add("pg-head");
      clone.setAttribute("data-editor-ui", "");
      clone.setAttribute("aria-hidden", "true");
      clone.title = "Tiêu đề bảng tự lặp lại ở trang sau";
      return clone;
    });

    row.before(gapRow, ...heads);
    row.classList.add("pg-break");
    const anchor = heads[0] || row;
    fitSpacer(filler, () => anchor.getBoundingClientRect().top - geo.top(), target);
    return;
  }

  const element = atom.el;
  const spacer = h(element.tagName === "LI" ? "li" : "div", {
    class: "pg-spacer",
    "data-editor-ui": "",
    "aria-hidden": "true",
  });
  element.before(spacer);
  element.classList.add("pg-break");
  // Khi in, lề trên của khối đứng ngay sau chỗ sang trang vẫn được giữ
  const marginTop = parseFloat(getComputedStyle(element).marginTop) || 0;
  fitSpacer(
    spacer,
    () => element.getBoundingClientRect().top - marginTop - geo.top(),
    target,
  );
}

// Chỉnh chiều cao chỗ trống tới khi khối đứng đúng đầu vùng chữ của tờ mới
function fitSpacer(spacer, measure, target) {
  let height = 0;
  for (let attempt = 0; attempt < 3; attempt += 1) {
    const diff = target - measure();
    if (Math.abs(diff) < 0.5) break;
    height = Math.max(0, height + diff);
    spacer.style.height = `${height}px`;
  }
}

function renderFitStatus(page, level, sheets) {
  const label = document.querySelector(
    `[data-fit-status="${page.dataset.doc}"]`,
  );
  if (!label) return;

  let text = "";
  let tone = "";
  let hint = "";
  if (sheets > 1) {
    text = `${sheets} trang`;
    tone = "is-multi";
    hint =
      state.autoFit === false
        ? "Nội dung dài hơn 1 trang. Bật “Tự thu gọn…” ở mục Tuỳ chọn trình bày để thử dồn vào 1 trang."
        : "Đã thử thu gọn hết mức vẫn không vừa 1 trang nên chia trang; trang sau có lề như trang đầu, bảng lặp lại dòng tiêu đề.";
  } else if (level > 0) {
    text = "Đã thu gọn cho vừa 1 trang";
    tone = "is-fit";
    hint = `Mức ${level}/${FIT_LEVELS}: giảm khoảng cách, chỗ ký, lề ô bảng${
      level >= 3 ? ", cỡ chữ bảng" : ""
    }${level >= 4 ? ", cỡ chữ 13" : ""}. Tắt ở mục Tuỳ chọn trình bày.`;
  }

  label.textContent = text;
  label.className = `page-fit-status ${tone}`.trim();
  label.title = hint;
}

/* =========================
   MẪU CÂU CHỮ (data-persist)
   ========================= */

const TEMPLATE_TAGS = new Set([
  "p",
  "div",
  "br",
  "b",
  "strong",
  "i",
  "em",
  "u",
]);
const FIELD_ATTRIBUTES = ["data-field", "data-format", "data-blank"];

// Chỉ giữ chữ, xuống dòng, định dạng cơ bản và chỗ tự điền (để trống)
function sanitizeTemplate(html) {
  const template = document.createElement("template");
  template.innerHTML = html;
  cleanTemplateNode(template.content);
  return template.innerHTML.replace(/\s+/g, " ").trim();
}

function cleanTemplateNode(parent) {
  Array.from(parent.childNodes).forEach((node) => {
    if (node.nodeType === Node.TEXT_NODE) return;
    if (node.nodeType !== Node.ELEMENT_NODE) {
      node.remove();
      return;
    }

    const tag = node.tagName.toLowerCase();

    if (tag === "span" && node.hasAttribute("data-field")) {
      Array.from(node.attributes).forEach(({ name }) => {
        if (!FIELD_ATTRIBUTES.includes(name)) node.removeAttribute(name);
      });
      node.textContent = "";
      return;
    }

    cleanTemplateNode(node);

    if (TEMPLATE_TAGS.has(tag)) {
      Array.from(node.attributes).forEach(({ name }) =>
        node.removeAttribute(name),
      );
    } else {
      node.replaceWith(...node.childNodes);
    }
  });
}

// Mẫu đã lưu từ trước khi có viết tắt phòng tự động: đổi "Lưu: VP" thành chỗ tự điền
const TEMPLATE_UPGRADES = {
  "toTrinh.recipients": (html) =>
    html.includes('data-field="deptCode"')
      ? html
      : html.replace(/(Lưu:\s*)VP\b/, '$1<span data-field="deptCode"></span>'),
};

function initTemplates() {
  document.querySelectorAll(".page [data-persist]").forEach((block) => {
    const key = block.dataset.persist;
    factoryTemplates.set(key, sanitizeTemplate(block.innerHTML));

    let saved = settings.templates[key];
    if (typeof saved !== "string") return;

    if (TEMPLATE_UPGRADES[key]) {
      saved = sanitizeTemplate(TEMPLATE_UPGRADES[key](saved));
      settings.templates[key] = saved;
    }
    block.innerHTML = saved;
  });
}

function buildTemplateBar() {
  templateBar = h(
    "div",
    { class: "template-bar", "data-editor-ui": "", hidden: true },
    h("span", { class: "template-status" }),
    h(
      "button",
      {
        type: "button",
        class: "btn btn-small",
        "data-action": "template-save",
        title: "Các hồ sơ mở sau sẽ dùng nội dung này",
      },
      "Lưu làm mẫu",
    ),
    h(
      "button",
      {
        type: "button",
        class: "btn btn-small",
        "data-action": "template-reset",
        title: "Đưa đoạn này về nội dung ban đầu",
      },
      "Về mẫu gốc",
    ),
  );

  // Giữ con trỏ trong đoạn đang sửa khi bấm nút trên thanh
  templateBar.addEventListener("mousedown", (event) => event.preventDefault());
  document.body.append(templateBar);
}

function showTemplateBar(block) {
  activeTemplateBlock = block;
  templateBar.hidden = false;
  updateTemplateBar();
}

function hideTemplateBar() {
  activeTemplateBlock = null;
  if (templateBar) templateBar.hidden = true;
}

function updateTemplateBar() {
  if (!activeTemplateBlock) return;

  const key = activeTemplateBlock.dataset.persist;
  const current = sanitizeTemplate(activeTemplateBlock.innerHTML);
  const factory = factoryTemplates.get(key);
  const saved = settings.templates[key];
  const baseline = saved ?? factory;

  let status = saved === undefined ? "Mẫu gốc" : "Đang dùng mẫu đã lưu";
  if (current !== baseline) status = "Đã sửa – chỉ áp dụng hồ sơ này";

  templateBar.querySelector(".template-status").textContent = status;
  templateBar.querySelector('[data-action="template-save"]').disabled =
    current === baseline;
  templateBar.querySelector('[data-action="template-reset"]').disabled =
    current === factory && saved === undefined;

  positionTemplateBar();
}

function positionTemplateBar() {
  if (!activeTemplateBlock || templateBar.hidden) return;

  const rect = activeTemplateBlock.getBoundingClientRect();
  const top = rect.top + window.scrollY - templateBar.offsetHeight - 8;
  templateBar.style.top = `${Math.max(top, window.scrollY + 4)}px`;
  templateBar.style.left = `${rect.left + window.scrollX}px`;
}

function saveTemplate() {
  if (!activeTemplateBlock) return;

  const key = activeTemplateBlock.dataset.persist;
  settings.templates[key] = sanitizeTemplate(activeTemplateBlock.innerHTML);
  saveSettings();
  updateTemplateBar();
  showToast(
    "Đã lưu làm mẫu. Các hồ sơ mở sau sẽ dùng nội dung này.",
    "success",
  );
}

function resetTemplate() {
  const block = activeTemplateBlock;
  if (!block) return;

  const key = block.dataset.persist;
  block.innerHTML = factoryTemplates.get(key);
  delete settings.templates[key];
  saveSettings();

  prepareFieldElements(block);
  markDirty();
  render();
  updateTemplateBar();
  showToast("Đã đưa đoạn này về nội dung gốc.", "success");
}

/* =========================
   BẢNG ĐIỀU KHIỂN
   ========================= */

function buildPanel() {
  panel = h(
    "aside",
    {
      class: "editor-panel",
      "data-editor-ui": "",
      "aria-label": "Bảng điều khiển soạn hồ sơ",
    },
    h(
      "div",
      { class: "panel-header" },
      h(
        "div",
        {},
        h("div", { class: "panel-title", text: "Soạn hồ sơ" }),
        h("div", { class: "panel-subtitle", "data-panel-subtitle": "" }),
      ),
      h(
        "button",
        {
          type: "button",
          class: "icon-btn",
          "data-action": "collapse-panel",
          title: "Thu gọn bảng điều khiển",
          "aria-label": "Thu gọn",
        },
        "«",
      ),
    ),
    h("div", { class: "panel-issues", "data-issues": "", role: "status" }),
    PANEL_GROUPS.map(buildGroup),
    h(
      "div",
      { class: "shortcut-help" },
      h(
        "div",
        {},
        h("kbd", { text: "Ctrl" }),
        " + ",
        h("kbd", { text: "P" }),
        " In hồ sơ",
      ),
      h(
        "div",
        {},
        h("kbd", { text: "Ctrl" }),
        " + ",
        h("kbd", { text: "Enter" }),
        " Thêm dòng trong bảng",
      ),
      h("div", { text: "Bấm vào chữ tô xanh trên trang để sửa nhanh." }),
      h("div", { text: "Ô viền nét đứt: gõ trực tiếp trên trang." }),
      h("div", {
        text: "Gộp ô như Word: kéo chuột qua các ô (hoặc Shift + bấm) rồi bấm “Gộp ô”.",
      }),
      h("div", {
        text: "Văn bản dài tự thu gọn cho vừa 1 trang; không vừa thì chia trang, trang sau giữ lề như trang đầu.",
      }),
    ),
    buildPeopleList(),
  );

  document.body.prepend(panel);
  document.body.append(
    h(
      "button",
      {
        type: "button",
        class: "panel-reopen",
        "data-editor-ui": "",
        "data-action": "expand-panel",
      },
      "☰ Soạn hồ sơ",
    ),
  );
}

function buildGroup(group) {
  return h(
    "details",
    { class: "panel-group", "data-group": group.id, open: Boolean(group.open) },
    h("summary", {}, group.title),
    h(
      "div",
      { class: "group-body" },
      group.hint ? h("p", { class: "group-hint", text: group.hint }) : null,
      (group.fields || []).map(buildField),
      (group.toggles || []).map(buildToggle),
      group.build ? group.build() : null,
      group.actions
        ? h(
            "div",
            { class: "group-actions" },
            group.actions.map(buildActionButton),
          )
        : null,
    ),
  );
}

function buildField(field) {
  const id = `field-${field.key}`;
  const control =
    field.multiline || field.textarea
      ? h("textarea", {
          id,
          rows: field.rows || (field.textarea ? 3 : 2),
          "data-model": field.key,
        })
      : h("input", {
          id,
          type: "text",
          autocomplete: "off",
          list: field.people ? "peopleList" : null,
          placeholder: field.placeholder,
          "data-model": field.key,
        });

  return h(
    "div",
    { class: "field" },
    h(
      "label",
      { for: id },
      field.label,
      field.required ? h("span", { class: "req", text: " *" }) : null,
    ),
    field.position
      ? h(
          "div",
          { class: "field-pair" },
          control,
          h("input", {
            type: "text",
            autocomplete: "off",
            placeholder: "Chức vụ",
            "aria-label": `${field.label} – chức vụ`,
            "data-model": field.position,
          }),
        )
      : control,
    field.toggle ? buildToggle(field.toggle) : null,
  );
}

function buildToggle({ key, label }) {
  return h(
    "label",
    { class: "toggle" },
    h("input", { type: "checkbox", "data-model": key }),
    h("span", { text: label }),
    key in AUTO_TOGGLES
      ? h("span", {
          class: "auto-badge",
          "data-auto-badge": key,
          title: "Đang theo quy tắc tự động",
          text: "tự động",
        })
      : null,
  );
}

function buildActionButton({ action, label, primary }) {
  return h(
    "button",
    {
      type: "button",
      class: primary ? "btn btn-primary" : "btn",
      "data-action": action,
    },
    label,
  );
}

function buildDatesGroup() {
  const smallField = (key, label) =>
    h(
      "div",
      { class: "field" },
      h("label", { for: `field-${key}`, text: label }),
      h("input", {
        id: `field-${key}`,
        type: "text",
        autocomplete: "off",
        "data-model": key,
      }),
    );

  const dateInput = (key, label) =>
    h("input", {
      type: "text",
      inputmode: "numeric",
      maxlength: 2,
      autocomplete: "off",
      "aria-label": label,
      "data-model": key,
    });

  return [
    h(
      "div",
      { class: "field-grid field-grid-2" },
      smallField("docNumber", "Số tờ trình"),
      smallField("year", "Năm"),
      smallField("docSymbol", "Ký hiệu"),
      smallField("deptCodeOverride", "Viết tắt phòng"),
    ),
    h("p", {
      class: "group-hint",
      text: "Viết tắt phòng tự lấy theo tên phòng ban, dùng sau “TTr-” và ở dòng “Lưu:” của tờ trình; danh sách sửa ở mục Quy tắc tự động.",
    }),
    h(
      "table",
      { class: "date-table" },
      h(
        "thead",
        {},
        h(
          "tr",
          {},
          h("th", { text: "Văn bản" }),
          h("th", { text: "Ngày" }),
          h("th", { text: "Tháng" }),
          h("th"),
        ),
      ),
      h(
        "tbody",
        {},
        DATE_ROWS.map((row, index) =>
          h(
            "tr",
            {},
            h("td", { text: row.label }),
            h("td", {}, dateInput(row.day, `${row.label}: ngày`)),
            h("td", {}, dateInput(row.month, `${row.label}: tháng`)),
            h(
              "td",
              {},
              h(
                "button",
                {
                  type: "button",
                  class: "link-btn",
                  "data-action": "date-today",
                  "data-row": index,
                  title: "Điền ngày hôm nay",
                },
                "Hôm nay",
              ),
            ),
          ),
        ),
      ),
    ),
    h("p", {
      class: "group-hint",
      text: "Để trống để chừa chỗ viết tay. Ký hiệu tờ trình được lưu bằng nút “Lưu làm mặc định” ở mục Người ký.",
    }),
    h(
      "div",
      { class: "group-actions" },
      buildActionButton({
        action: "date-all-today",
        label: "Hôm nay cho tất cả",
      }),
      buildActionButton({ action: "date-clear", label: "Để trống tất cả" }),
    ),
  ];
}

function buildPagesGroup() {
  return h(
    "ul",
    { class: "doc-list" },
    getPages().map((page, index) =>
      h(
        "li",
        {},
        h(
          "label",
          { class: "toggle" },
          h("input", { type: "checkbox", "data-doc-toggle": page.dataset.doc }),
          h("span", { text: `${index + 1}. ${page.dataset.title}` }),
        ),
        h(
          "button",
          {
            type: "button",
            class: "link-btn",
            "data-action": "goto-page",
            "data-doc": page.dataset.doc,
          },
          "Xem",
        ),
      ),
    ),
  );
}

function buildPageLabels() {
  getPages().forEach((page, index) => {
    page.before(
      h(
        "div",
        { class: "page-label", "data-editor-ui": "" },
        h("span", {
          class: "page-label-title",
          text: `${index + 1}. ${page.dataset.title}`,
        }),
        h("span", {
          class: "page-fit-status",
          "data-fit-status": page.dataset.doc,
        }),
        h(
          "label",
          { class: "toggle" },
          h("input", { type: "checkbox", "data-doc-toggle": page.dataset.doc }),
          h("span", { text: "In trang này" }),
        ),
      ),
    );
  });
}

// Gợi ý tên khi gõ: lấy từ danh sách Excel và người ký cố định
function buildPeopleList() {
  const names = new Set();
  const add = (value) => {
    const name = toText(value).trim();
    if (name) names.add(name);
  };

  (loadJson(STORAGE_KEYS.printerData, []) || []).forEach((row) => {
    ["requester", "officer", "representative", "representativeStaff"].forEach(
      (key) => add(row?.[key]),
    );
  });
  PEOPLE_FIELDS.forEach((key) => add(state[key]));

  return h(
    "datalist",
    { id: "peopleList" },
    [...names]
      .sort((a, b) => a.localeCompare(b, "vi"))
      .map((name) => h("option", { value: name })),
  );
}

// Ghi giá trị state vào ô nhập (bỏ qua ô đang gõ để không nhảy con trỏ)
function refreshPanelInputs() {
  panel.querySelectorAll("[data-model]").forEach((input) => {
    if (input.type === "checkbox" || input === document.activeElement) return;

    const value = toText(state[input.dataset.model]);
    if (input.value !== value) input.value = value;
  });
}

function getBaseline(key) {
  if (EXCEL_FIELDS.includes(key)) return toText(sourceRow[key]);
  if (key in FACTORY_DEFAULTS) return toText(settings.defaults[key]);
  if (key in FACTORY_RULES) return toText(settings.rules[key]);
  return undefined;
}

function renderPanelState(view) {
  panel.querySelectorAll("[data-model]").forEach((input) => {
    const key = input.dataset.model;

    if (input.type === "checkbox") {
      input.checked = Boolean(view[key]);
      return;
    }

    const baseline = getBaseline(key);
    input.classList.toggle(
      "is-modified",
      baseline !== undefined && toText(state[key]) !== baseline,
    );
  });

  panel.querySelectorAll("[data-auto-badge]").forEach((badge) => {
    badge.hidden = manualToggles.has(badge.dataset.autoBadge);
  });

  const giverInput = panel.querySelector('[data-model="giverOverride"]');
  if (giverInput)
    giverInput.placeholder = `Tự động: ${getAutoGiver() || "(trống)"}`;

  const deptCodeInput = panel.querySelector('[data-model="deptCodeOverride"]');
  if (deptCodeInput) {
    const autoCode = getAutoDeptCode();
    deptCodeInput.placeholder = autoCode
      ? `Tự động: ${autoCode}`
      : "Chưa có – nhập tay";
  }

  panel.querySelector("[data-panel-subtitle]").textContent =
    toText(state.department) || "Chưa chọn đơn vị";
}

function focusPanelField(fieldKey) {
  const key = FIELD_INPUT_ALIAS[fieldKey]?.() || fieldKey;
  const input = panel.querySelector(`[data-model="${key}"]`);
  if (!input) return;

  setPanelCollapsed(false);
  const group = input.closest("details");
  if (group && !group.open) group.open = true;

  input.scrollIntoView({ block: "center", behavior: "smooth" });
  input.focus({ preventScroll: true });
  if (input.type !== "checkbox") input.select?.();
  flash(input);
}

function setPanelCollapsed(collapsed) {
  if (document.body.classList.contains("panel-collapsed") === collapsed) return;

  document.body.classList.toggle("panel-collapsed", collapsed);
  hideTemplateBar();
  saveUiPrefs();
}

function applyUiPrefs() {
  const prefs = loadJson(STORAGE_KEYS.ui, {}) || {};
  const collapsed =
    typeof prefs.collapsed === "boolean"
      ? prefs.collapsed
      : window.innerWidth < 1100;
  document.body.classList.toggle("panel-collapsed", collapsed);

  if (Array.isArray(prefs.openGroups)) {
    panel.querySelectorAll("details[data-group]").forEach((details) => {
      details.open = prefs.openGroups.includes(details.dataset.group);
    });
  }
}

function saveUiPrefs() {
  saveJson(STORAGE_KEYS.ui, {
    collapsed: document.body.classList.contains("panel-collapsed"),
    openGroups: Array.from(panel.querySelectorAll("details[open]")).map(
      (details) => details.dataset.group,
    ),
  });
}

/* =========================
   THAO TÁC
   ========================= */

function saveToList() {
  const index = sourceRow._index;
  const rows = loadJson(STORAGE_KEYS.printerData, []) || [];

  if (!Number.isInteger(index) || !rows[index]) {
    showToast("Không tìm thấy dòng tương ứng trong danh sách.", "error");
    return;
  }

  EXCEL_FIELDS.forEach((key) => {
    rows[index][key] = toText(state[key]).trim();
  });

  if (!saveJson(STORAGE_KEYS.printerData, rows)) {
    showToast("Không lưu được danh sách.", "error");
    return;
  }

  sourceRow = { ...rows[index], _index: index };
  saveJson(STORAGE_KEYS.selectedPrinter, sourceRow);
  notifyParent("list-updated");
  render();
  showToast(
    "Đã lưu vào danh sách. Lưu ý: nhập lại file Excel sẽ thay thế thay đổi này.",
    "success",
  );
}

function saveDefaults() {
  Object.keys(FACTORY_DEFAULTS).forEach((key) => {
    settings.defaults[key] = state[key];
  });
  Object.keys(FACTORY_RULES).forEach((key) => {
    settings.rules[key] = toText(state[key]);
  });

  saveSettings();
  render();
  showToast("Đã lưu làm mặc định cho các hồ sơ sau.", "success");
}

function resetDefaults() {
  if (
    !confirm(
      "Khôi phục người ký, ký hiệu văn bản và quy tắc tự động về giá trị gốc ban đầu?",
    )
  ) {
    return;
  }

  settings.defaults = { ...FACTORY_DEFAULTS };
  settings.rules = { ...FACTORY_RULES };
  saveSettings();
  manualToggles.clear();
  setFields({ ...FACTORY_DEFAULTS, ...FACTORY_RULES });
  showToast("Đã khôi phục giá trị gốc.", "success");
}

function fillToday(rows) {
  const today = todayParts();
  const patch = { year: today.year };

  rows.forEach(({ day, month }) => {
    patch[day] = today.day;
    patch[month] = today.month;
  });

  setFields(patch);
}

function clearDates() {
  const patch = {};
  DATE_ROWS.forEach(({ day, month }) => {
    patch[day] = "";
    patch[month] = "";
  });
  setFields(patch);
}

function setDocIncluded(doc, included) {
  if (included) excludedDocs.delete(doc);
  else excludedDocs.add(doc);

  settings.excludedDocs = [...excludedDocs];
  saveSettings();
  render();
}

function scrollToDoc(doc) {
  const page = document.querySelector(`.page[data-doc="${doc}"]`);
  (page?.previousElementSibling || page)?.scrollIntoView({
    behavior: "smooth",
    block: "start",
  });
}

function notifyParent(type) {
  if (isEmbedded) window.parent.postMessage({ source: "a4-editor", type }, "*");
}

// In qua trang cha để hồ sơ được lưu vào lịch sử
function requestPrint() {
  if (isEmbedded) notifyParent("print");
  else window.print();
}

const ACTIONS = {
  "collapse-panel": () => setPanelCollapsed(true),
  "expand-panel": () => setPanelCollapsed(false),
  "save-to-list": saveToList,
  "save-defaults": saveDefaults,
  "reset-defaults": resetDefaults,
  "relink-recovered": relinkRecovered,
  "date-today": (button) => fillToday([DATE_ROWS[Number(button.dataset.row)]]),
  "date-all-today": () => fillToday(DATE_ROWS),
  "date-clear": clearDates,
  "goto-page": (button) => scrollToDoc(button.dataset.doc),
  "focus-issue": (button) =>
    focusIssue(currentIssues[Number(button.dataset.index)]),
  "row-add": (button) => {
    const row = button.closest("tr");
    addRowAfter(row.closest("table"), row);
    onTablesChanged();
    layoutAll();
  },
  "row-delete": (button) => removeRow(button.closest("tr")),
  "row-append": (button) => {
    const table = getTable(button.dataset.tableId);
    addRowAfter(table, getDataRows(table).at(-1));
    onTablesChanged();
    layoutAll();
  },
  "template-save": saveTemplate,
  "template-reset": resetTemplate,
  "cells-merge": mergeSelectedCells,
  "cells-split": () => {
    const cells =
      cellSelection?.cells.length > 1
        ? cellSelection.cells
        : [focusedMergedCell()].filter(Boolean);
    splitCells(cells);
  },
  "cells-clear": clearCellSelection,
};

/* =========================
   SỰ KIỆN
   ========================= */

function handleInput(event) {
  const target = event.target;

  if (target.dataset?.docToggle) {
    setDocIncluded(target.dataset.docToggle, target.checked);
    return;
  }

  if (target.dataset?.model) {
    setField(
      target.dataset.model,
      target.type === "checkbox" ? target.checked : target.value,
    );
    return;
  }

  // Gõ trực tiếp trên trang
  markDirty();
  const cell = target.closest?.(".page table[data-table] td");
  if (cell) handleCellInput(cell);
  if (activeTemplateBlock) updateTemplateBar();
  scheduleLayout();
}

function handleClick(event) {
  const actionElement = event.target.closest("[data-action]");
  if (actionElement) {
    ACTIONS[actionElement.dataset.action]?.(actionElement, event);
    return;
  }

  const fieldElement = event.target.closest(".page [data-field]");
  if (fieldElement) {
    focusPanelField(fieldElement.dataset.field);
  }
}

function handleKeydown(event) {
  const withCtrl = event.ctrlKey || event.metaKey;

  if (cellSelection) {
    if (event.key === "Escape") {
      event.preventDefault();
      clearCellSelection();
      return;
    }
    // Gõ phím khác thì bỏ vùng chọn ô, chữ vào ô đang có con trỏ như bình thường
    if (!["Shift", "Control", "Alt", "Meta"].includes(event.key)) {
      clearCellSelection();
    }
  }

  if (withCtrl && event.key.toLowerCase() === "p") {
    event.preventDefault();
    requestPrint();
    return;
  }

  if (withCtrl && event.key === "Enter") {
    const row = event.target.closest?.(".page table[data-table] tbody tr");
    if (row) {
      event.preventDefault();
      addRowAfter(row.closest("table"), row);
      onTablesChanged();
      layoutAll();
    }
    return;
  }

  if (event.key === "Enter" && event.target.closest?.("[data-single-line]")) {
    event.preventDefault();
  }
}

function pastePlainText(event) {
  const editable = event.target.closest?.('[contenteditable="true"]');
  if (!editable) return;

  event.preventDefault();
  const text = (event.clipboardData || window.clipboardData).getData(
    "text/plain",
  );

  // insertText giữ được Ctrl+Z và tự phát sự kiện input
  if (!document.execCommand("insertText", false, text)) {
    insertTextAtCursor(editable, text);
    editable.dispatchEvent(new Event("input", { bubbles: true }));
  }
}

function insertTextAtCursor(editable, text) {
  const selection = window.getSelection();
  if (!selection?.rangeCount) {
    editable.append(text);
    return;
  }

  const range = selection.getRangeAt(0);
  range.deleteContents();
  range.insertNode(document.createTextNode(text));
  range.collapse(false);
  selection.removeAllRanges();
  selection.addRange(range);
}

function bindEvents() {
  document.addEventListener("input", handleInput);
  document.addEventListener("click", handleClick);
  document.addEventListener("keydown", handleKeydown);
  document.addEventListener("paste", pastePlainText);

  // Chọn nhiều ô bằng cách kéo chuột / Shift + bấm
  document.addEventListener("mousedown", handleCellMouseDown);
  document.addEventListener("mouseover", handleCellMouseOver);
  document.addEventListener("mouseup", endCellDrag);

  // In thẳng từ trang này (không qua trang danh sách): tính lại chỗ sang trang trước
  window.addEventListener("beforeprint", layoutAll);

  document.addEventListener("focusin", (event) => {
    const block = event.target.closest?.("[data-persist]");
    if (block) showTemplateBar(block);
    else if (!templateBar.contains(event.target)) hideTemplateBar();
    if (!cellSelection) updateCellBar();
  });

  document.addEventListener("focusout", (event) => {
    if (!cellSelection) setTimeout(updateCellBar, 0);
    if (!activeTemplateBlock) return;
    const next = event.relatedTarget;
    if (
      next &&
      (activeTemplateBlock.contains(next) || templateBar.contains(next))
    ) {
      return;
    }
    hideTemplateBar();
  });

  window.addEventListener("resize", positionTemplateBar);

  panel.querySelectorAll("details[data-group]").forEach((details) => {
    details.addEventListener("toggle", saveUiPrefs);
  });
}

/* =========================
   MỞ LẠI HỒ SƠ ĐÃ IN ĐỂ SỬA
   - Trang danh sách đặt window.pendingA4Restore = { html, createdAt } rồi mở A4.html.
   - Lấy lại: thông tin trên bảng điều khiển (lưu kèm bản chụp ở data-a4-state; hồ sơ cũ
     chưa có thì đọc từ chữ trên trang), bảng (cả ô gộp), đoạn soạn sẵn đã sửa, ô gõ tay,
     văn bản nào đã chọn in.
   ========================= */

function takeRestorePayload() {
  try {
    const payload = isEmbedded ? window.parent.pendingA4Restore : null;
    if (payload) window.parent.pendingA4Restore = null;
    return payload?.html ? payload : null;
  } catch {
    return null; // trang cha khác nguồn: không mở lại được
  }
}

// Dữ liệu bảng điều khiển lưu kèm bản chụp (xem index.js createSnapshotHTML)
function getSavedState() {
  return {
    version: 1,
    state: { ...state },
    manualToggles: [...manualToggles],
  };
}

function parseSavedState(text) {
  try {
    const saved = text ? JSON.parse(text) : null;
    return saved?.state && typeof saved.state === "object" ? saved : null;
  } catch {
    return null;
  }
}

// Chữ trong phần tử, <br> thành xuống dòng
function nodeText(node) {
  return Array.from(node.childNodes)
    .map((child) => {
      if (child.nodeType === Node.TEXT_NODE) return child.data;
      if (child.nodeName === "BR") return "\n";
      return child.nodeType === Node.ELEMENT_NODE ? nodeText(child) : "";
    })
    .join("");
}

// Hồ sơ lưu trước khi có data-a4-state: đọc lại giá trị từ các chỗ tự điền trên trang
function deriveStateFromSnapshot(saved) {
  const values = {};
  saved.querySelectorAll(".page [data-field]").forEach((element) => {
    const key = element.dataset.field;
    let text = nodeText(element);
    if (element.dataset.format === "trung-tam") text = text.replace(/\s*\n\s*/g, " ");
    text = text.trim();
    if (text === (element.dataset.blank || "").trim()) text = "";
    if (!values[key]) values[key] = text;
  });

  const directKeys = new Set([
    ...EXCEL_FIELDS,
    ...Object.keys(FACTORY_DEFAULTS),
    ...DATE_ROWS.flatMap(({ day, month }) => [day, month]),
    "equipmentName",
    "serialNumber",
    "docNumber",
    "year",
  ]);
  directKeys.forEach((key) => {
    if (key in values) state[key] = values[key];
  });

  // Các chỗ tự tính: chỉ ghi đè khi bản đã in khác với giá trị tự tính
  if ("giver" in values && values.giver !== getAutoGiver()) {
    state.giverOverride = values.giver;
  }
  if ("deptCode" in values && values.deptCode !== getAutoDeptCode()) {
    state.deptCodeOverride = values.deptCode;
  }
  if ("unitSignBefore" in values) {
    if (isTechDepartment(state.department)) state.techUnitBefore = values.unitSignBefore;
    else if (!("representative" in values)) state.representative = values.unitSignBefore;
  }

  // Tuỳ chọn ẩn tên / cột ký đơn vị: giữ đúng như bản đã in
  const restoreToggle = (key, selector, isOn) => {
    const elements = Array.from(saved.querySelectorAll(selector));
    if (!elements.length) return;
    state[key] = elements.some(isOn);
    if (key in AUTO_TOGGLES) manualToggles.add(key);
  };
  restoreToggle("hideOfficer", '.page [data-hidden-by="hideOfficer"]', (el) =>
    el.classList.contains("is-name-hidden"),
  );
  restoreToggle("planOfficeHidden", '.page [data-hidden-by="planOfficeHidden"]', (el) =>
    el.classList.contains("is-name-hidden"),
  );
  restoreToggle("showUnitColumn", '.page [data-shown-by="showUnitColumn"]', (el) =>
    !el.classList.contains("is-hidden"),
  );
}

function restoreTables(page, savedPage) {
  page.querySelectorAll("table[data-table]").forEach((table) => {
    const savedBody = savedPage.querySelector(
      `table[data-table="${table.dataset.table}"]`,
    )?.tBodies[0];
    const savedRows = Array.from(savedBody?.rows || []).filter(
      (row) => !row.hasAttribute("data-editor-ui"),
    );
    if (!savedRows.length) return;

    const rows = savedRows.map((savedRow) => {
      const row = document.importNode(savedRow, true);
      row.classList.remove("pg-break");
      Array.from(row.cells).forEach((cell) => {
        cell.classList.remove("is-cell-selected");
        if (!cell.classList.contains("col-stt")) cell.contentEditable = "true";
      });
      decorateRow(row);
      return row;
    });

    table.tBodies[0].replaceChildren(...rows);
    renumber(table);
  });
}

function restoreSnapshot({ html }) {
  const saved = new DOMParser().parseFromString(html, "text/html");

  getPages().forEach((page) => {
    const doc = page.dataset.doc;
    const savedPage = saved.querySelector(`.page[data-doc="${doc}"]`);
    // Văn bản không có trong bản đã in = lúc đó không chọn in (chỉ áp dụng cho lần sửa này)
    if (!savedPage) {
      excludedDocs.add(doc);
      return;
    }
    excludedDocs.delete(doc);

    page.querySelectorAll("[data-persist]").forEach((block) => {
      const savedBlock = savedPage.querySelector(
        `[data-persist="${block.dataset.persist}"]`,
      );
      if (savedBlock) block.innerHTML = sanitizeTemplate(savedBlock.innerHTML);
    });

    const savedLines = savedPage.querySelectorAll("[data-single-line]");
    page.querySelectorAll("[data-single-line]").forEach((element, index) => {
      if (savedLines[index]) element.textContent = savedLines[index].textContent;
    });

    restoreTables(page, savedPage);
  });

  const savedState = parseSavedState(
    saved.documentElement.getAttribute("data-a4-state"),
  );
  if (savedState) {
    Object.assign(state, savedState.state);
    manualToggles.clear();
    (savedState.manualToggles || []).forEach((key) => manualToggles.add(key));
  } else {
    deriveStateFromSnapshot(saved);
  }
}

function formatSavedTime(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return "";
  const pad = (value) => String(value).padStart(2, "0");
  return `${pad(date.getDate())}/${pad(date.getMonth() + 1)}/${date.getFullYear()} ${pad(date.getHours())}:${pad(date.getMinutes())}`;
}

/* =========================
   KHỞI TẠO
   ========================= */

function init() {
  settings = loadSettings();
  const restore = takeRestorePayload();
  sourceRow = loadJson(STORAGE_KEYS.selectedPrinter, {}) || {};
  state = createInitialState(sourceRow);
  excludedDocs = new Set(settings.excludedDocs);

  document.body.classList.add("is-editing");
  initTemplates();
  initTables();
  if (restore) {
    try {
      restoreSnapshot(restore);
    } catch (error) {
      console.error("Không mở lại được hồ sơ đã lưu", error);
    }
  }
  prepareFieldElements();
  buildPageLabels();
  buildPanel();
  buildTemplateBar();
  buildCellBar();
  applyUiPrefs();
  refreshPanelInputs();
  bindEvents();
  render();
  layoutAll();
  // Phông chữ tải xong thì chữ đổi kích thước: tính lại chỗ vừa trang / sang trang
  document.fonts?.ready.then(layoutAll);

  // Dùng bởi index.html khi in và lưu lịch sử
  window.A4Editor = {
    // Tính lại thu gọn / sang trang ngay (trước khi chụp hồ sơ để in, xuất Word)
    layout: layoutAll,
    getMeta: () =>
      Object.fromEntries(
        EXCEL_FIELDS.map((key) => [key, toText(state[key]).trim()]),
      ),
    getIssues: () => collectIssues(buildView()).map((issue) => issue.label),
    // Lưu kèm bản chụp để sau này mở lại hồ sơ đã in mà sửa tiếp được
    getSavedState,
    isRestored: () => Boolean(restore),
    isDirty: () => dirty,
    markSaved: () => {
      dirty = false;
    },
  };

  if (restore) {
    const when = formatSavedTime(restore.createdAt);
    showToast(
      `Đã mở lại hồ sơ${when ? ` in lúc ${when}` : ""}. Sửa xong bấm “In hồ sơ” hoặc “Lưu thay đổi”.`,
      "success",
    );
  } else if (!sourceRow.department) {
    showToast(
      "Chưa có dữ liệu đơn vị – hãy mở hồ sơ từ danh sách hoặc nhập ở bảng bên trái.",
      "warning",
    );
  }
}

onReady(init);
