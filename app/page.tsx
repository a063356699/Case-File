"use client";

import { ChangeEvent, Dispatch, Fragment, SetStateAction, useEffect, useMemo, useRef, useState } from "react";
import { uniqueMeetingRecords, isMeetingChange } from "./meetingMerge";
import PptxGenJS from "pptxgenjs";
import JSZip from "jszip";
import jsQR from "./jsQR.cjs";
import { colorWorkbookQrPayload, createColorWorkbookQr, placeColorWorkbookQr, pngDataUrlBytes } from "./colorWorkbookQr";
import { coordinatesFromInput, createColorWorkbookMap, placeColorWorkbookMap } from "./colorWorkbookMap";
import { colorWorkbookLayoutMatches, colorWorkbookPhotoMatches, matchColorWorkbookLayout, matchColorWorkbookPhoto, placeColorWorkbookImage } from "./colorWorkbookImages";
import colorWorkbookTemplateUrl from "./assets/彩色表範本.xlsm?url";
import { sourceBalconyFixes } from "./source-balcony-fixes";

type RecordItem = Record<string, string> & { id: string; photos: string[]; archived?: string };
type AdvancedFilter = Record<string, string>;
type Person = { id: string; sequence?: string; name: string; nationalId: string; phone?: string; lineUrl?: string; role?: "業務" | "秘書"; status: "在職" | "離職" };
type InventoryGroupMember = { personId: string; role: "組長" | "組員" | "全部組別" };
type InventoryGroup = { id: "A" | "B" | "C" | "D"; name: string; members: InventoryGroupMember[] };
type WindowShowcaseHistory = { id: string; action: "新增" | "刪除"; slot: number; recordId: string; propertyNo: string; caseName: string; at: string };
type Settings = { personnel: Person[]; inventoryGroups?: InventoryGroup[]; windowShowcaseSlots?: string[]; windowShowcaseHistory?: WindowShowcaseHistory[]; windowShowcasePendingSlots?: number[]; windowShowcaseNeedsSync?: boolean; staffName?: string; staffId?: string; supabaseUrl: string; supabaseKey: string; supabaseTable: string; supabaseRecord: string; expiry591?: string; expiry5168?: string; brokerExpiry?: string; bookReviewCurrentDate?: string; bookReviewNextDate?: string };
type CloudSession = { accessToken: string; refreshToken?: string; email?: string };
type IntakeData = { id: string; values: Record<string, string>; propertyKind: "房屋" | "純土地"; createdAt: string; modifiedAt?: string; raw?: string; linkedRecordId?: string; enteredAt?: string; groupViewDate?: string; printedForSalesAt?: string };
type TourItem = { id: string; recordId?: string; sequence: string; temporary?: boolean; data: RecordItem };
type TourHistory = { id: string; date: string; title: string; items: TourItem[]; completedAt: string };
type LedDraft = { text: string; color: string };

const STORAGE_KEY = "property-desk-v1";
const SETTINGS_KEY = "property-desk-settings-v1";
const INTAKE_KEY = "property-desk-intake-draft-v1";
const PHOTO_INTAKE_CLEANUP_KEY = "property-desk-photo-intake-cleanup-v2";
const TOUR_KEY = "property-desk-tour-plan-v1";
const PPT_WEEK_SELECTIONS_KEY = "property-desk-ppt-week-selections-v1";
const PPT_ORDER_RULE_VERSION = "linked-developer-v2";
const DAILY_HIDDEN_KEY = "property-desk-daily-hidden-v1";
const MISSING_REMINDER_DATE_KEY = "property-desk-missing-reminder-date-v1";
const CLOUD_SESSION_KEY = "property-desk-supabase-session-v1";
const CLOUD_LAST_UPLOAD_KEY = "property-desk-supabase-last-upload-v1";
const CLOUD_LOCAL_PENDING_KEY = "property-desk-supabase-local-pending-v1";
const CLOUD_UPLOAD_LEASE_KEY = "property-desk-supabase-upload-lease-v1";
const COLOR_PHOTO_PATH_KEY = "property-desk-color-photo-path-v1";
const COLOR_LAYOUT_PATH_KEY = "property-desk-color-layout-path-v1";
const DEFAULT_COLOR_PHOTO_PATH = "\\\\Nas\\物件照片-原檔";
const DEFAULT_COLOR_LAYOUT_PATH = "\\\\nas\\★☆助理電腦☆★\\畫格局圖可用小圖\\物件格局圖AI";
const COLOR_FOLDER_DB = "property-desk-color-folders-v1";
type RememberedDirectoryHandle = {
  kind: "directory";
  name: string;
  values: () => AsyncIterableIterator<RememberedDirectoryHandle | RememberedFileHandle>;
  queryPermission: (options: { mode: "read" }) => Promise<PermissionState>;
  requestPermission: (options: { mode: "read" }) => Promise<PermissionState>;
};
type RememberedFileHandle = { kind: "file"; name: string; getFile: () => Promise<File> };
type WorkbookSaveHandle = { createWritable: () => Promise<{ write: (data: Blob) => Promise<void>; close: () => Promise<void> }> };
const chooseColorWorkbookSaveFile = async (record: RecordItem) => {
  const downloadFileName = `單機 ${intakeDraftEditorTitle(recordToIntake(record))}.xlsx`;
  const picker = (window as Window & { showSaveFilePicker?: (options: { suggestedName: string; types: { description: string; accept: Record<string, string[]> }[] }) => Promise<WorkbookSaveHandle> }).showSaveFilePicker;
  if (!picker) return undefined;
  return picker({ suggestedName: downloadFileName, types: [{ description: "Excel 活頁簿", accept: { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet": [".xlsx"] } }] });
};
const colorFolderStore = () => new Promise<IDBDatabase>((resolve, reject) => {
  const request = indexedDB.open(COLOR_FOLDER_DB, 1);
  request.onupgradeneeded = () => request.result.createObjectStore("folders");
  request.onsuccess = () => resolve(request.result);
  request.onerror = () => reject(request.error);
});
const saveColorFolderHandle = async (key: string, handle: RememberedDirectoryHandle) => {
  const db = await colorFolderStore();
  await new Promise<void>((resolve, reject) => { const request = db.transaction("folders", "readwrite").objectStore("folders").put(handle, key); request.onsuccess = () => resolve(); request.onerror = () => reject(request.error); });
  db.close();
};
const loadColorFolderHandle = async (key: string) => {
  const db = await colorFolderStore();
  const handle = await new Promise<RememberedDirectoryHandle | undefined>((resolve, reject) => { const request = db.transaction("folders").objectStore("folders").get(key); request.onsuccess = () => resolve(request.result); request.onerror = () => reject(request.error); });
  db.close();
  return handle;
};
const filesFromColorFolder = async (root: RememberedDirectoryHandle, record: RecordItem, kind: "photo" | "layout") => {
  const files: File[] = [];
  const compactPath = (value: unknown) => String(value || "").normalize("NFKC").toLowerCase().replace(/[\s　_－—–\-｜|·・,，、。.．\/\\()（）\[\]【】]/g, "");
  const needles = [record.caseName, record.address].map(compactPath).filter(Boolean);
  const matches = (path: string) => needles.some(needle => compactPath(path).includes(needle));
  const visit = async (folder: RememberedDirectoryHandle, prefix: string, matchedParent = false, depth = 0) => {
    for await (const entry of folder.values()) {
      const relativePath = `${prefix}${entry.name}`;
      const matched = matchedParent || matches(relativePath);
      if (entry.kind === "directory") {
        // 第一層是行政區歸檔資料夾；先進入第一層，再用完整案名或地址鎖定案件資料夾。
        // 回收筒及任何層級中以 PO 開頭的資料夾都不參與比對，避免抓到已發布用的 1.jpg。
        const recycled = depth === 0 && /^#?recycle$/i.test(entry.name.trim());
        const published = /^po/i.test(entry.name.trim());
        if (!recycled && !published && (matched || depth === 0)) await visit(entry as RememberedDirectoryHandle, `${relativePath}/`, matched, depth + 1);
      } else if (matched && /\.(?:jpe?g|png)$/i.test(entry.name) && (kind === "layout" || /^1\.(?:jpe?g|png)$/i.test(entry.name))) {
        const file = await (entry as RememberedFileHandle).getFile();
        Object.defineProperty(file, "webkitRelativePath", { configurable: true, value: `${root.name}/${relativePath}` });
        files.push(file);
      }
    }
  };
  await visit(root, "");
  return files;
};
const CASE_FILE_SUPABASE_URL = "https://oiywtmjbasoonfuxemtr.supabase.co";
const CASE_FILE_SUPABASE_TABLE = "case_file_state";
// This is Supabase's browser-safe publishable key. Access is protected by the
// signed-in user and the table's row-level security policy, never by this key.
const CASE_FILE_SUPABASE_PUBLISHABLE_KEY = "sb_publishable_dhr81918k0zRtar14yepIA_ZWmTKT10";
const newId = () => globalThis.crypto?.randomUUID?.() || `id-${Date.now()}-${Math.random().toString(36).slice(2)}`;
const jsonExportFileName = (date = new Date()) => {
  const rocYear = date.getFullYear() - 1911;
  const period = date.getHours() < 12 ? "早上" : "下午";
  const hour = date.getHours() % 12 || 12;
  return `總表${rocYear}年${date.getMonth() + 1}月${date.getDate()}日${period}${hour}點${date.getMinutes()}分${String(date.getSeconds()).padStart(2, "0")}秒.json`;
};

const fields = [
  ["propertyNo", "物件編號"], ["type", "種類"], ["contractType", "契種"], ["status", "物件狀態"],
  ["area", "地區"], ["caseName", "案名"], ["caseNameNote", "案名後方備註"], ["showingFollowUpDueDate", "暫停帶看追蹤日期"], ["address", "地址"], ["price", "開價（萬）"], ["reducedPrice", "降價/調價(萬)"],
  ["direction", "朝向"], ["builtYear", "完工年份（民國／西元）"], ["floor", "樓層"], ["layout", "格局"],
  ["indoorPing", "室內坪"], ["buildingPing", "建坪"], ["landPing", "地坪"], ["parking", "車位"],
  ["managementFee", "管理費（／月）"], ["key", "鑰匙"], ["currentState", "現況"], ["road", "臨路（米）"],
  ["frontage", "面寬（米）"], ["depth", "深度（米）"], ["zoning", "使用分區"], ["coverage", "建蔽率（%）"],
  ["far", "容積率（%）"], ["developer", "開發業務"], ["entrustStart", "委託開始"], ["entrustEnd", "委託結束"],
  ["reportDate", "進案報件日期"], ["updateDate", "更新日期"], ["groupViewDate", "團看日期"], ["bookLocationType", "物件本"],
  ["bookLocationReason", "旁5原因"], ["bookLocationDate", "物件本日期"], ["bookLocationNo", "旁放編號"], ["salesBook", "銷售本"], ["salesBookDate", "銷售本日期"], ["notes", "備註欄"], ["photoInfo", "照片"],
  ["areaPaste", "面積資料貼串"], ["completionDate", "建築完成日期"], ["registryBuildingPing", "總建物坪數"], ["registryIndoorPing", "室內坪數"],
  ["mainBuildingPing", "主建物坪數"], ["auxiliaryBuildingPing", "附屬建物坪數"], ["commonAreaPing", "共同使用坪數"], ["buildingOtherPing", "建物其他坪數"], ["basementPing", "地下室坪數"], ["landSharePing", "土地坪數"],
  ["buildingName", "大樓名稱"], ["unitsPerFloor", "每層戶數"], ["elevatorCount", "電梯數"], ["managementMethod", "管理方式"], ["titleFloor", "權狀樓層"], ["currentFloor", "現況樓別"],
  ["parkingOwnership", "車位產權"], ["parkingType", "車位型態"], ["parkingMethod", "停車方式"], ["parkingNo", "車位編號"],
  ["market", "市場"], ["park", "公園"], ["elementarySchool", "國小"], ["juniorHighSchool", "國中"], ["seniorHighSchool", "高中"], ["collegeSchool", "大專"], ["school", "學校彙整"], ["generalLandValueTax", "一般增值稅"], ["selfUseLandValueTax", "自用增值稅"], ["deedTax", "契稅"],
  ["feature1", "特色說明1"], ["feature2", "特色說明2"], ["feature3", "特色說明3"], ["feature4", "特色說明4"],
  ["additionNotes", "增建說明"], ["attentionNotes", "注意事項"], ["middleman", "中人"],
  ["coverBottomPrice", "底價（萬）"], ["coverBottomSource", "底價依據"], ["coverBottomPercent", "底價％數"], ["coverPercentSource", "％數依據"],
  ["coverChangeNo", "進案契變編號"], ["coverChangeDate", "契變日期"], ["coverNoChange", "契變狀態"], ["coverChangePurpose", "用途"], ["coverOriginalType", "原稿／草稿"],
  ["landTitleCount", "土地權狀（張）"], ["buildingTitleCount", "建物權狀（張）"], ["titleUndertaking", "切結"],
  ["zoningDocumentStatus", "使用分區文件"], ["zoningApplicationDate", "使用分區申請日期"], ["zoningCertificateCount", "已附分區證明（張）"],
  ["authorizationStatus", "授權書狀態"], ["authorizationCopyType", "授權書本別"], ["authorizationCopyCount", "影本（張）"], ["authorizationOriginalCount", "正本（張）"],
  ["platform591", "591"], ["platform591Expiry", "591到期日期"], ["yes319", "YES319"], ["houseinfor", "HOUSEINFOR"], ["windowAd", "櫥窗廣告（只上專簽）"],
  ["led", "LED（只上專簽）"], ["homeWeb", "我家網"], ["price5168", "5168實價網"], ["price5168Expiry", "5168到期日期"], ["goldExposure", "黃金曝光"], ["goldExposureExpiry", "黃金曝光到期日期"],
] as const;

const recordEditOrder = [
  "propertyNo", "type", "contractType", "status", "currentState", "key",
  "entrustStart", "entrustEnd", "contractChangeNo", "reportDate", "updateDate", "groupViewDate",
  "area", "caseName", "caseNameNote", "showingFollowUpDueDate", "address",
  "developer", "price", "completionDate", "direction",
  "buildingPing", "indoorPing", "landPing", "road", "frontage", "depth", "zoning", "coverage",
  "titleFloor", "currentFloor", "layout", "managementMethod", "managementFee",
  "photoInfo", "bookLocationType", "bookLocationReason", "bookLocationDate", "salesBook",
  "notes",
  "colorSheetHeader", "areaPaste",
  "landSharePing", "registryBuildingPing", "registryIndoorPing", "buildingOtherPing", "mainBuildingPing",
  "auxiliaryBuildingPing", "commonAreaPing", "basementPing",
  "buildingName", "unitsPerFloor", "elevatorCount", "generalLandValueTax", "selfUseLandValueTax",
  "parkingOwnership", "parkingMethod", "parkingNo",
  "market", "park", "elementarySchool", "juniorHighSchool", "seniorHighSchool", "collegeSchool", "feature1", "feature2", "feature3", "feature4", "attentionNotes",
  "coverHeader", "coverBottomPrice", "coverBottomSource", "coverBottomPercent", "coverPercentSource", "coverChangeNo", "coverChangeDate", "coverNoChange", "coverChangePurpose",
  "landTitleCount", "buildingTitleCount", "titleUndertaking", "zoningDocumentStatus", "zoningApplicationDate", "zoningCertificateCount", "authorizationStatus", "authorizationCopyCount", "authorizationOriginalCount",
  "websiteHeader",
  "yes319", "houseinfor", "homeWeb", "platform591", "price5168", "windowAd", "led", "goldExposure",
] as const;
const recordEditLabels: Record<string, string> = { price: "開價（萬）", contractChangeNo: "契變編號", direction: "朝向", builtYear: "完工年份（民國／西元）", managementFee: "管理費（/月）", coverage: "建蔽率%/容積率%", parkingMethod: "車位型態", notes: "內部備註欄", areaPaste: "房管面積資料貼串", attentionNotes: "彩色表注意事項", windowAd: "櫥窗（專）", led: "LED（專）", price5168: "5168網（專）", colorSheetHeader: "彩色表補充資料", coverHeader: "新進資料封面", websiteHeader: "網站編號" };
const recordEditClass = (key: string) => `edit-cell edit-${key}`;

const dateKeys = new Set(["entrustStart", "entrustEnd", "reportDate", "updateDate", "groupViewDate", "showingFollowUpDueDate", "bookLocationDate", "salesBookDate", "coverChangeDate", "zoningApplicationDate", "platform591Expiry", "price5168Expiry", "goldExposureExpiry", "archived"]);
const selectOptions: Record<string, string[]> = {
  status: ["委託中", "售出下架", "租出下架", "成交下架", "下架洽開發"],
  type: ["公寓：5樓含以下（無電梯）", "華廈：10樓含以下（有電梯）", "大樓：11樓含以上（有電梯）", "透天", "廠房", "土地"],
  currentState: ["空屋", "自住", "出租中"],
};

const activeColumns = ["displaySequence", "type", "propertyNo", "entrustStart", "entrustEnd", "area", "caseName", "address", "price", "direction", "age", "floor", "layout", "indoorPing", "buildingPing", "landPing", "parking", "managementFee", "key", "currentState", "road", "frontage", "depth", "zoning", "coverageFar", "developer", "notes", "reportDate", "updateDate", "groupViewDate", "bookLocation", "salesBook", "photoInfo", "platform591", "yes319", "houseinfor", "windowAd", "led", "homeWeb", "price5168", "goldExposure"];
const archiveColumns = ["propertyNo", "entrustPeriod", "caseName", "address", "price", "developer", "key", "housingRemoval", "bookLocation", "salesBook", "photoInfo", "platform591", "yes319", "houseinfor", "windowAd", "led", "homeWeb", "price5168", "goldExposure"];
const publicColumns = ["propertyNo", "area", "caseName", "address", "price", "direction", "age", "floor", "layout", "indoorPing", "buildingPing", "landPing", "parking", "managementFee", "key", "currentState", "road", "frontage", "depth", "zoning", "coverageFar", "developer", "notes", "reportDate", "updateDate", "groupViewDate", "photoInfo"];
const dailyColumns = publicColumns.filter(column => !["propertyNo", "photoInfo", "contractType", "status"].includes(column));
const labels: Record<string, string> = Object.fromEntries(fields);
Object.assign(labels, { age: "屋齡", bookLocation: "物件本位置", housingRemoval: "房管下架", entrustPeriod: "委託期間", archived: "封存日期", coverageFar: "建蔽率／容積率" });
labels.displaySequence = "序";

const archiveWebsiteTasks = [
  ["platform591", "591"], ["price5168", "5168"], ["goldExposure", "黃金曝光"], ["windowAd", "櫥窗（專）"],
  ["led", "LED（專）"], ["homeWeb", "我家網"], ["houseinfor", "HOUSE INFOR"], ["yes319", "YES319"],
] as const;
const archiveCleanupTaskIsDone = (record: RecordItem, key: string) => {
  if (String(record[key] || "").trim()) return true;
  const websiteField = key.replace(/DownDate$/, "");
  return archiveWebsiteTasks.some(([field]) => field === websiteField) && /下架/.test(String(record[websiteField] || ""));
};
const archiveCleanupTasks = (record: RecordItem) => [
  { key: "housingDownDate", label: "房管下架" },
  { key: "bookDownDate", label: `${record.bookLocationType === "旁5" ? "旁5" : "物件本"}下架` },
  { key: "salesBookDownDate", label: "銷售本下架" },
  ...archiveWebsiteTasks.filter(([field]) => record.bookLocationType !== "旁5" && record[`${field}None`] !== "1" && String(record[field] || "").trim() && record[field] !== "旁5").map(([field, label]) => ({ key: `${field}DownDate`, label: `${label}下架` })),
];
const archiveCleanupTaskLabel = (record: RecordItem, key: string) => archiveCleanupTasks(record).find(task => task.key === key)?.label || "下架動作";
const blankRecord = (): RecordItem => ({ ...Object.fromEntries(fields.map(([k]) => [k, ""])), id: newId(), photos: [], status: "委託中", bookLocationType: "架上", salesBook: "製作" });
const blankAdvancedFilter = (): AdvancedFilter => ({ ...Object.fromEntries(["propertyNo", "entrustStartFrom", "entrustStartTo", "entrustEndFrom", "entrustEndTo", "caseName", "address", "type", "priceFrom", "priceTo", "direction", "ageFrom", "ageTo", "floor", "rooms", "halls", "baths", "indoorFrom", "indoorTo", "landFrom", "landTo", "buildingFrom", "buildingTo", "parking", "key", "currentState", "roadFrom", "roadTo", "frontageFrom", "frontageTo", "depthFrom", "depthTo", "zoning", "developer", "reportFrom", "reportTo", "updateFrom", "updateTo", "groupFrom", "groupTo", "bookFrom", "bookTo", "salesBook", "salesFrom", "salesTo", "photoInfo", "platform591", "yes319", "houseinfor", "windowAd", "led", "homeWeb", "price5168", "goldExposure", "sourceActive", "sourceArchive"].map(key => [key, ""])), sourceActive: "1" });
const filterNumber = (value: unknown, last = false) => { const values = String(value ?? "").replace(/,/g, "").match(/-?\d+(?:\.\d+)?/g) || []; const text = last ? values.at(-1) : values[0]; return text === undefined ? NaN : Number(text); };
const pingFieldKeys = ["indoorPing", "buildingPing", "landPing", "registryBuildingPing", "registryIndoorPing", "mainBuildingPing", "auxiliaryBuildingPing", "commonAreaPing", "buildingOtherPing", "basementPing", "landSharePing"] as const;
const formatPingValue = (value: unknown) => {
  const text = String(value ?? "").trim();
  if (!text) return "";
  const matched = text.match(/^(-?\d+(?:\.\d+)?)\s*(?:坪)?$/);
  if (!matched) return text;
  const number = Number(matched[1]);
  return Number.isFinite(number) ? String(Math.round((number + Number.EPSILON) * 1000) / 1000) : text;
};
const normalizeRecordPings = (record: RecordItem): RecordItem => ({
  ...record,
  ...Object.fromEntries(pingFieldKeys.map(key => [key, formatPingValue(record[key])])),
});
const monthlyReportsOf = (value: unknown): Record<string, any> => {
  if (value && typeof value === "object" && !Array.isArray(value)) return value as Record<string, any>;
  try { const parsed = JSON.parse(String(value || "{}")); return parsed && typeof parsed === "object" && !Array.isArray(parsed) ? parsed : {}; } catch { return {}; }
};
const filterInRange = (value: unknown, from = "", to = "", last = false) => { const number = filterNumber(value, last); return (!from || (Number.isFinite(number) && number >= Number(from))) && (!to || (Number.isFinite(number) && number <= Number(to))); };
const filterDateInRange = (value: unknown, from = "", to = "") => { const date = normalizeDateInput(String(value || "")); const start = normalizeDateInput(from) || from; const end = normalizeDateInput(to) || to; return (!start || (date && date >= start)) && (!end || (date && date <= end)); };
const today = () => { const value = new Date(); return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`; };
const BOOK_REVIEW_START = "2026-07-30";
const bookReviewCycleKey = () => { const elapsed = Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${BOOK_REVIEW_START}T00:00:00`)) / 86400000); return elapsed < 0 ? "" : `global-${Math.floor(elapsed / 60)}`; };
const bookReviewCycleStart = () => { const elapsed = Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${BOOK_REVIEW_START}T00:00:00`)) / 86400000); if (elapsed < 0) return ""; const date = new Date(`${BOOK_REVIEW_START}T00:00:00`); date.setDate(date.getDate() + Math.floor(elapsed / 60) * 60); return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`; };
const addDaysIso = (iso: string, days: number) => { if (!iso) return ""; const date = new Date(`${iso}T00:00:00`); date.setDate(date.getDate() + days); return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`; };
const sortPeopleBySequence = (people: Person[]) => people.slice().sort((a, b) => Number(a.sequence || 9999) - Number(b.sequence || 9999) || String(a.sequence || "").localeCompare(String(b.sequence || ""), "zh-TW", { numeric: true }) || a.name.localeCompare(b.name, "zh-TW"));
const inventoryGroupDefaults: Record<InventoryGroup["id"], { name: string; leader: string; members: string[] }> = {
  A: { name: "A組", leader: "楊巧甄", members: ["黃文成", "賈淑玲", "林顯昌", "田庭宇", "陳珮菁", "柯育婷", "阮氏金水"] },
  B: { name: "B組", leader: "謝馨儀", members: ["宋喜輝", "陳信良", "陳帝元", "王俞云", "林俊嘉", "張小曼", "林志銘"] },
  C: { name: "C組", leader: "李享嶧", members: ["劉勝仁", "吳佩玲", "林姿岑", "郭建佑", "余沛臻", "葉羽縺"] },
  D: { name: "D組", leader: "蔡宇育", members: ["林玉環", "王啟山", "王好宸", "王若芸"] },
};
const defaultInventoryGroups = (people: Person[]): InventoryGroup[] => (["A", "B", "C", "D"] as InventoryGroup["id"][]).map(id => {
  const preset = inventoryGroupDefaults[id];
  const member = (name: string, role: InventoryGroupMember["role"]) => { const person = people.find(item => item.name === name && item.status === "在職"); return person ? { personId: person.id, role } : null; };
  return { id, name: preset.name, members: [member(preset.leader, "組長"), ...preset.members.map(name => member(name, "組員"))].filter(Boolean) as InventoryGroupMember[] };
});
const displayPhone = (value = "") => { const digits = value.replace(/\D/g, ""); return digits.length === 10 ? `${digits.slice(0, 4)}-${digits.slice(4, 7)}-${digits.slice(7)}` : value; };
const parseAreaPaste = (raw: string, record: RecordItem): RecordItem => {
  const text = String(raw || "").replace(/\r/g, "");
  const numberAfter = (label: string) => text.match(new RegExp(`${label}\\s*([\\d,.]+)\\s*坪`))?.[1]?.replace(/,/g, "") || "";
  const nextLine = (label: string) => text.match(new RegExp(`${label}\\s*\\n\\s*([^\\n]+)`))?.[1]?.trim() || "";
  const main = numberAfter("主建物"), auxiliary = numberAfter("附屬建物"), common = numberAfter("共同使用"), basement = numberAfter("地下室");
  const completion = text.match(/建築完成日\s*(?:民國\s*)?(\d{2,3})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日/) || [];
  const completionDate = completion[1] ? `${completion[1].padStart(3, "0")}.${completion[2].padStart(2, "0")}.${completion[3].padStart(2, "0")}` : record.completionDate || "";
  const landShare = numberAfter("土地持分面積");
  // 室內坪數只計主建物和附屬建物，地下室與共同使用另列。
  const indoor = Number(main) + Number(auxiliary);
  return {
    ...record, areaPaste: raw,
    registryBuildingPing: numberAfter("建物總面積") || record.registryBuildingPing || "",
    mainBuildingPing: main || record.mainBuildingPing || "", auxiliaryBuildingPing: auxiliary || record.auxiliaryBuildingPing || "",
    commonAreaPing: common || record.commonAreaPing || "", basementPing: basement || record.basementPing || "",
    buildingOtherPing: basement || record.buildingOtherPing || "", registryIndoorPing: (main || auxiliary) && Number.isFinite(indoor) ? String(Math.round(indoor * 1000) / 1000) : record.registryIndoorPing || "",
    completionDate, builtYear: completion[1] ? String(Number(completion[1])) : record.builtYear || "",
    // 房管「土地持分面積」僅供比對，不可覆蓋業務貼串原始的正式地坪。
    landSharePing: landShare || record.landSharePing || ""
  };
};
const integerPing = (value: unknown) => {
  const number = filterNumber(value);
  return Number.isFinite(number) ? Math.trunc(number) : null;
};
const areaPasteDifferences = (raw: string, parsed: RecordItem, original: RecordItem) => {
  const text = String(raw || "");
  const rows = [
    { label: "總建坪", present: /建物總面積\s*[\d,.]+\s*坪/.test(text), before: original.buildingPing, after: parsed.registryBuildingPing },
    { label: "室內坪", present: /(?:主建物|附屬建物)\s*[\d,.]+\s*坪/.test(text), before: original.indoorPing, after: parsed.registryIndoorPing },
    { label: "地坪", present: /土地持分面積\s*[\d,.]+\s*坪/.test(text), before: original.landPing, after: parsed.landSharePing },
  ];
  return rows.flatMap(row => {
    const before = integerPing(row.before), after = integerPing(row.after);
    return row.present && before !== null && after !== null && before !== after
      ? [{ ...row, before, after }]
      : [];
  });
};
// 保護既有人員資料：雲端／舊版若只回傳姓名，不可把身分證字號與手機覆蓋成空白。
const suppliedPersonnel: Array<Pick<Person, "sequence" | "name" | "nationalId" | "phone">> = [
  { sequence: "1", name: "王啟山", nationalId: "D120138769", phone: "0986-468-538" },
  { sequence: "2", name: "王若芸", nationalId: "D222966898", phone: "0973-681-209" },
  { sequence: "3", name: "王俞云", nationalId: "R223617813", phone: "0955-415-510" },
  { sequence: "4", name: "王妤宸", nationalId: "D222532507", phone: "0979-011-247" },
  { sequence: "5", name: "林玉環", nationalId: "S220375257", phone: "0986-978-729" },
  { sequence: "6", name: "林顯昌", nationalId: "S121487352", phone: "0939-705-899" },
  { sequence: "7", name: "林姿岑", nationalId: "D223106083", phone: "0903-121-622" },
  { sequence: "8", name: "林俊嘉", nationalId: "R123982019", phone: "0937-850-185" },
  { sequence: "9", name: "陳帝元", nationalId: "R121992375", phone: "0905-355-903" },
  { sequence: "10", name: "陳珮菁", nationalId: "L222587311", phone: "0921-402-358" },
  { sequence: "11", name: "陳信良", nationalId: "T122785116", phone: "0918-706-123" },
  { sequence: "12", name: "郭建佑", nationalId: "R123701201", phone: "0981-917-964" },
  { sequence: "13", name: "謝馨儀", nationalId: "R223978857", phone: "0978-665-852" },
  { sequence: "14", name: "蔡宇育", nationalId: "E124539503", phone: "0989-644-329" },
  { sequence: "15", name: "田庭宇", nationalId: "R124280167", phone: "0987-688-653" },
  { sequence: "16", name: "吳佩玲", nationalId: "R223324582", phone: "0987-980-616" },
  { sequence: "17", name: "黃文成", nationalId: "D120428580", phone: "0926-777-923" },
  { sequence: "18", name: "買淑玲", nationalId: "R221959578", phone: "0978-737-011" },
  { sequence: "19", name: "劉勝仁", nationalId: "R121093760", phone: "0911-715-799" },
  { sequence: "20", name: "張小曼", nationalId: "D290082318", phone: "0976-828-826" },
  { sequence: "21", name: "李享嶧", nationalId: "R122697002", phone: "0976-213-019" },
  { sequence: "22", name: "阮氏金水", nationalId: "D260011981", phone: "0919-632-122" },
  { sequence: "23", name: "宋喜輝", nationalId: "T120451804", phone: "0931-925-450" },
  { sequence: "24", name: "柯育婷", nationalId: "I200062630", phone: "0972-798-530" },
  { sequence: "25", name: "李麗卉", nationalId: "S224031185", phone: "0982-508-091" },
  { sequence: "27", name: "余沛臻", nationalId: "R220963452", phone: "0931-913-915" },
  { sequence: "28", name: "葉翊緁", nationalId: "R223676812", phone: "0938-067-561" },
  { sequence: "29", name: "楊巧甄", nationalId: "V221068389", phone: "0967-286-668" },
];
const contactDirectoryOrder = [
  "王啟山", "王若芸", "王俞云", "王妤宸", "林玉環", "林顯昌", "林姿岑", "林俊嘉", "陳帝元", "陳珮菁", "陳信良",
  "郭建佑", "謝馨儀", "蔡宇育", "田庭宇", "張小曼", "李享嶧", "楊巧甄", "阮氏金水", "柯育婷", "余沛臻", "葉翊緁",
  "宋喜輝", "吳佩玲", "黃文成", "買淑玲", "劉勝仁", "李麗卉", "林志銘",
];
const contactDirectoryPhoneOverrides: Record<string, string> = { 郭建佑: "0938-839-308" };
const removedPersonnelNames = new Set(["施紹薇"]);
const enforcePersonnelOrder = (people: Person[]) => {
  const active = sortPeopleBySequence(people.filter(person => person.status !== "離職"));
  const former = sortPeopleBySequence(people.filter(person => person.status === "離職"));
  const linIndex = active.findIndex(person => String(person.name || "").trim() === "林志銘");
  if (linIndex >= 0) {
    const [lin] = active.splice(linIndex, 1);
    active.splice(Math.min(8, active.length), 0, lin);
  }
  return [...active, ...former].map((person, index) => ({ ...person, sequence: String(index + 1) }));
};
const mergeSuppliedPersonnel = (people: Person[]) => {
  const remaining = people.filter(person => !removedPersonnelNames.has(String(person.name || "").trim()));
  const supplied = suppliedPersonnel.filter(entry => !removedPersonnelNames.has(entry.name)).map(entry => {
    const index = remaining.findIndex(person => person.nationalId.toUpperCase() === entry.nationalId || person.name.trim() === entry.name);
    const existing = index >= 0 ? remaining.splice(index, 1)[0] : undefined;
    return { ...entry, ...(existing || {}), id: existing?.id || `staff-${entry.nationalId}`, sequence: existing?.sequence || entry.sequence, nationalId: existing?.nationalId || entry.nationalId, phone: existing?.phone || entry.phone, role: ["李麗卉", "施紹薇"].includes(entry.name) ? "秘書" as const : existing?.role || "業務" as const, status: existing?.status || "在職" as const };
  });
  return enforcePersonnelOrder([...supplied, ...remaining].map(person => ({
    ...person,
    phone: contactDirectoryPhoneOverrides[person.name.trim()] || person.phone,
  })));
};
const recordUpdateHistory = (record: RecordItem): Record<string, string[]> => { try { return JSON.parse(record._updateHistory || "{}"); } catch { return {}; } };
const editedFieldKeys = (record: RecordItem): string[] => { try { const value = JSON.parse(record._editedFields || "[]"); return Array.isArray(value) ? value.map(String) : []; } catch { return []; } };
const trackedValue = (value: unknown) => {
  const text = String(value ?? "").trim().replace(/\s+/g, "");
  return /^(?:nan|null|undefined)$/i.test(text) ? "" : text;
};
const changedCharacterIndexes = (previousValue: unknown, currentValue: unknown) => {
  const previous = [...String(previousValue || "")];
  const current = [...String(currentValue || "")];
  const table = Array.from({ length: previous.length + 1 }, () => Array(current.length + 1).fill(0));
  for (let left = previous.length - 1; left >= 0; left -= 1) for (let right = current.length - 1; right >= 0; right -= 1) table[left][right] = previous[left] === current[right] ? table[left + 1][right + 1] + 1 : Math.max(table[left + 1][right], table[left][right + 1]);
  const unchanged = new Set<number>();
  let left = 0; let right = 0;
  while (left < previous.length && right < current.length) {
    if (previous[left] === current[right]) { unchanged.add(right); left += 1; right += 1; }
    else if (table[left + 1][right] >= table[left][right + 1]) left += 1;
    else right += 1;
  }
  return new Set(current.map((_, index) => index).filter(index => !unchanged.has(index)));
};
const websiteTrackingKeys = new Set(["platform591", "platform591Expiry", "platform591None", "price5168", "price5168Expiry", "price5168None", "goldExposure", "goldExposureExpiry", "goldExposureNone", "yes319", "yes319None", "houseinfor", "houseinforNone", "homeWeb", "homeWebNone", "windowAd", "windowAdNone", "led", "ledNone"]);
const dailyActivityUpdateKeys = new Set([
  "area", "caseName", "caseNameNote", "address", "price", "reducedPrice", "direction", "completionDate", "builtYear",
  "floor", "titleFloor", "currentFloor", "layout", "indoorPing", "registryIndoorPing", "buildingPing", "registryBuildingPing",
  "landPing", "landSharePing", "parking", "parkingOwnership", "parkingType", "parkingMethod", "parkingNo", "managementFee", "key",
  "currentState", "road", "frontage", "depth", "zoning", "coverage", "far", "developer", "notes"
]);
const correctedWebsiteOnlyUpdate = (record: RecordItem, date: string) => date === "2026-08-07" && [
  "東區德昌路優質建地", "興達港全新大地坪大面寬電梯雙車豪墅", "高雄九如商圈高投報整新四套房1樓公寓"
].some(name => String(record.caseName || "").includes(name)) || date === "2026-08-07" && ["自由路27", "大智路53", "大昌一路43"].some(address => String(record.address || "").includes(address));
const dailyUpdateFields = (record: RecordItem, date: string) => {
  if (correctedWebsiteOnlyUpdate(record, date)) return [];
  const restoredToday = String(record._restoredAt || "").slice(0, 10) === date && String(record.caseNameNote || "").includes("重新上架");
  const restoredAt = Date.parse(String(record.caseNameNoteModifiedAt || ""));
  const laterEdited = Number.isFinite(restoredAt) && Date.parse(String(record.lastModifiedAt || "")) > restoredAt;
  // 舊的重新上架資料可能仍保有舊欄位歷程；畫面不採用，但絕不改寫資料本身。
  // 重新上架視窗只有在本次改價時才會同步寫入這兩個時間。
  const repricedOnRestore = restoredToday && Number.isFinite(restoredAt) && Date.parse(String(record.reducedPriceModifiedAt || "")) === restoredAt;
  if (restoredToday && !laterEdited) return repricedOnRestore ? ["reducedPrice"] : [];
  const fields = (recordUpdateHistory(record)[date] || []).filter(key => dailyActivityUpdateKeys.has(key)).filter(key => {
    if (restoredToday && key === "reducedPrice" && Date.parse(String(record.reducedPriceModifiedAt || "")) < restoredAt) return false;
    // 舊資料的土地完工年／無車位組合由系統轉換產生，並不是這次人工修改。
    if (key === "builtYear" && /^(土地|建地|nan)?$/i.test(trackedValue(record.completionDate || record.builtYear))) return false;
    if (key === "parking" && trackedValue(record.parking) === trackedValue(record.parkingOwnership) && !trackedValue(record.parkingType) && !trackedValue(record.parkingMethod) && !trackedValue(record.parkingNo)) return false;
    return true;
  });
  const reducedPriceEditedToday = String(record.reducedPriceModifiedAt || "").slice(0, 10) === date;
  const originalPriceEditedToday = String(record.priceModifiedAt || "").slice(0, 10) === date;
  const correctedFields = reducedPriceEditedToday && !originalPriceEditedToday && fields.includes("price") && !fields.includes("reducedPrice") ? [...fields.filter(key => key !== "price"), "reducedPrice"] : fields;
  const displayColumn: Record<string, string> = { caseNameNote: "caseName", completionDate: "age", builtYear: "age", titleFloor: "floor", currentFloor: "floor", registryIndoorPing: "indoorPing", registryBuildingPing: "buildingPing", landSharePing: "landPing", parkingOwnership: "parking", parkingType: "parking", parkingMethod: "parking", parkingNo: "parking", coverage: "coverageFar", far: "coverageFar" };
  if (repricedOnRestore) correctedFields.push("reducedPrice");
  return [...new Set(correctedFields.map(key => displayColumn[key] || key))];
};
const dailyChangedLabels = (keys: string[]) => [...new Set(keys.map(key => ({
  area: "地區", caseName: "案名", caseNameNote: "案名後方備註文字", address: "地址", price: "總價", reducedPrice: "總價", direction: "朝向",
  completionDate: "屋齡", builtYear: "屋齡", floor: "樓層", titleFloor: "樓層", currentFloor: "樓層", layout: "格局",
  indoorPing: "室內坪", registryIndoorPing: "室內坪", buildingPing: "建坪", registryBuildingPing: "建坪", landPing: "地坪", landSharePing: "地坪",
  parking: "車位", parkingOwnership: "車位", parkingType: "車位", parkingMethod: "車位", parkingNo: "車位", managementFee: "管理費", key: "鑰匙",
  currentState: "現況", road: "臨路", frontage: "面寬", depth: "深度", zoning: "使用分區", coverage: "建蔽率", far: "容積率", developer: "開發業務", notes: "備註欄"
} as Record<string, string>)[key] || labels[key] || key))];
const displayModifiedAt = (value = "") => { if (!value) return ""; const date = new Date(value); if (Number.isNaN(date.getTime())) return value; return `${date.getFullYear() - 1911}/${date.getMonth() + 1}/${date.getDate()} ${String(date.getHours()).padStart(2, "0")}:${String(date.getMinutes()).padStart(2, "0")}`; };
const displayHomeModifiedAt = (value = "") => { if (!value) return ""; const date = new Date(value); if (Number.isNaN(date.getTime())) return value; const weekdays = ["日", "一", "二", "三", "四", "五", "六"]; return `${date.getFullYear() - 1911}年${date.getMonth() + 1}月${date.getDate()}日 星期${weekdays[date.getDay()]} ${String(date.getHours()).padStart(2, "0")}點${String(date.getMinutes()).padStart(2, "0")}分${String(date.getSeconds()).padStart(2, "0")}秒`; };
const withTrackedUpdate = (previous: RecordItem, next: RecordItem, date = today(), onlyFields?: string[]) => {
  const ignored = new Set(["id", "updateDate", "lastModifiedAt", "priceModifiedAt", "reducedPriceModifiedAt", "groupViewDate", "_updateHistory", "_activityLog", "_dailyAnnotation", "_dailyHighlight"]);
  const candidates = onlyFields?.length ? onlyFields : Object.keys(next);
  const changed = candidates.filter(key => !ignored.has(key) && !websiteTrackingKeys.has(key) && trackedValue(previous[key]) !== trackedValue(next[key]));
  if (!changed.length) return next;
  const history = recordUpdateHistory(previous);
  // 每日物件動態只顯示本次儲存實際修改的欄位，不累加同一天較早的修改。
  history[date] = [...new Set(changed)];
  return logDailyUpdate(previous, Object.assign({}, next, { updateDate: date, lastModifiedAt: new Date().toISOString(), _updateHistory: JSON.stringify(history) }), date, changed);
};
const isoLocalDate = (date: Date) => `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
const pptWeekOf = (anchor = today()) => { const parsed = /^\d{4}-\d{2}-\d{2}$/.test(anchor) ? new Date(`${anchor}T00:00:00`) : new Date(); parsed.setHours(0, 0, 0, 0); const start = new Date(parsed); start.setDate(parsed.getDate() - ((parsed.getDay() + 1) % 7)); const end = new Date(start); end.setDate(start.getDate() + 6); const meeting = new Date(end); meeting.setDate(end.getDate() + 3); return { start: isoLocalDate(start), end: isoLocalDate(end), meeting: isoLocalDate(meeting) }; };
const currentPptWeek = () => pptWeekOf(today());
const displayPptWeekDate = (iso = "") => { const date = new Date(`${iso}T00:00:00`); if (!iso || Number.isNaN(date.getTime())) return "—"; return `${date.getFullYear() - 1911}/${date.getMonth() + 1}/${date.getDate()}(${["日", "一", "二", "三", "四", "五", "六"][date.getDay()]})`; };
const displayPptWeekLabel = (week: ReturnType<typeof pptWeekOf>) => `${displayPptWeekDate(week.start)} ~ ${displayPptWeekDate(week.end)}於 ${displayPptWeekDate(week.meeting)} 報告`;
const pptMeetingDateLabel = (week = currentPptWeek()) => { const [year, month, day] = week.meeting.split("-").map(Number); return `${year - 1911}年${month}月${day}日`; };
const isPptWeek = (value = "", week = currentPptWeek()) => {
  const date = normalizeDateInput(String(value || ""));
  const start = normalizeDateInput(String(week.start || ""));
  const end = normalizeDateInput(String(week.end || ""));
  return !!date && !!start && !!end && date >= start && date <= end;
};
const pptStoredList = (value = "") => { try { const parsed = JSON.parse(value || "[]"); return Array.isArray(parsed) ? parsed : []; } catch { return []; } };
const pptStoredChoices = (value = "") => { try { const parsed = JSON.parse(value || "{}"); return parsed && typeof parsed === "object" ? parsed : {}; } catch { return {}; } };
const nextPptWeekStart = (start: string) => addDaysIso(start, 7);
const belongsToPptWeek = (record: RecordItem, week: ReturnType<typeof pptWeekOf>) => {
  if (isPptWeek(record.reportDate, week)) return true;
  // 舊版會把曾手動加入週報的案件永久寫進 _pptExtraWeeks，造成已報告案件於後續週期重複出現。
  // 只有上一週明確按過「下次報告」的案件，才允許延後到這一週一次。
  const previousWeekStart = addDaysIso(week.start, -7);
  return pptStoredList(record._pptExtraWeeks).includes(week.start) && pptStoredChoices(record._pptWeekChoices)[previousWeekStart] === "next";
};
const excludedFromPptWeek = (record: RecordItem, weekStart: string) => pptStoredList(record._pptExcludedWeeks).includes(weekStart);
const isCurrentPptWeek = (value = "") => isPptWeek(value, currentPptWeek());
const pptIncluded = (record: RecordItem) => record.pptSelected === "1" || (record.pptSelected !== "0" && isCurrentPptWeek(record.reportDate));
const pptCategory = (record: RecordItem) => record.pptCategory || (isCurrentPptWeek(record.reportDate) ? "本週進案" : "臨時新增");
const validDate = (v = "") => !v || /^\d{4}-\d{2}-\d{2}$/.test(v) && !Number.isNaN(Date.parse(v));
const displayRocDate = (v = "") => {
  const text = String(v || "").trim();
  const iso = text.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (iso) return `${Number(iso[1]) - 1911}/${Number(iso[2])}/${Number(iso[3])}`;
  const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
  return roc ? `${Number(roc[1])}/${Number(roc[2])}/${Number(roc[3])}` : text;
};
const displayRocDotDate = (v = "") => {
  const text = String(v || "").trim();
  const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (iso) return `${String(Number(iso[1]) - 1911).padStart(3, "0")}.${String(Number(iso[2])).padStart(2, "0")}.${String(Number(iso[3])).padStart(2, "0")}`;
  const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
  return roc ? `${roc[1].padStart(3, "0")}.${roc[2].padStart(2, "0")}.${roc[3].padStart(2, "0")}` : text;
};
const shortRocMonthDay = (v = "") => {
  const parts = displayRocDate(v).split("/");
  return parts.length === 3 ? `${parts[1]}/${parts[2]}` : displayRocDate(v);
};
const dailyNoteWithRocYear = (value = "", date = today()) => {
  const year = displayRocDate(date).split("/")[0];
  if (!/^\d{2,3}$/.test(year)) return String(value || "");
  return String(value || "").replace(/(^|[^\d/])(\d{1,2})\/(\d{1,2})(?=(?:重新上架|到期下架|售出下架|租出下架|成交下架|下架洽開發|暫停帶看))/g, `$1${year}/$2/$3`);
};
const compactRestoredNote = (value = "") => String(value || "").replace(/(\d{1,3})\/(\d{1,2})\/(\d{1,2})重新上架/g, "$2/$3").replace(/(\d{1,2}\/\d{1,2})重新上架/g, "$1");
const normalizeDateInput = (v = "") => {
  let text = v.trim(); if (!text) return "";
  const embeddedDate = text.match(/\d{2,4}[.\/-]\d{1,2}[.\/-]\d{1,2}/)?.[0];
  if (embeddedDate) text = embeddedDate;
  if (/^\d{4}-\d{2}-\d{2}$/.test(text)) return validDate(text) ? text : text;
  const parts = text.replace(/[.\-]/g, "/").split("/").map(Number);
  let year: number, month: number, day: number;
  if (parts.length === 2) [year, month, day] = [new Date().getFullYear(), parts[0], parts[1]];
  else if (parts.length === 3) [year, month, day] = [parts[0] < 1911 ? parts[0] + 1911 : parts[0], parts[1], parts[2]];
  else return text;
  const iso = `${year.toString().padStart(4, "0")}-${month.toString().padStart(2, "0")}-${day.toString().padStart(2, "0")}`;
  const d = new Date(`${iso}T00:00:00`); return d.getFullYear() === year && d.getMonth() + 1 === month && d.getDate() === day ? iso : text;
};
const parseIntakeReportDate = (input: string) => {
  const text = input.trim();
  const match = text.match(/^(?:(\d{1,4})([\/.-]))?(\d{1,2})([\/.-])(\d{1,2})$/);
  if (!match || (match[1] && (!Number(match[1]) || match[2] !== match[4] || (match[1].length === 4 && Number(match[1]) <= 1911)))) return "";
  const iso = normalizeDateInput(text);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return "";
  const date = new Date(iso + "T00:00:00Z");
  return Number.isFinite(date.getTime()) && date.toISOString().slice(0, 10) === iso ? iso : "";
};
const websiteEffectiveDate = (value = "") => {
  const text = String(value || "");
  const matched = text.match(/有效期\s*[:：]?\s*(\d{3,4}[.\/-]\d{1,2}[.\/-]\d{1,2})/) || text.match(/(\d{3,4}[.\/-]\d{1,2}[.\/-]\d{1,2})\s*刊登到期/);
  return matched ? normalizeDateInput(matched[1]) : "";
};
const isExpired = (r: RecordItem) => validDate(r.entrustEnd) && !!r.entrustEnd && r.entrustEnd < today();
// 已封存的案件即使舊雲端資料仍殘留「委託中」，也不能再被當作委託中。
const isCommissioned = (r: RecordItem) => !String(r.archived || "").trim() && (r.status || "委託中") === "委託中";
const isActiveCommission = (r: RecordItem) => isCommissioned(r) && !r.archived && !isExpired(r);
const archiveStatusOf = (r: RecordItem) => {
  // _archiveStatus 是執行封存時保存的真正原因，優先於可能殘留的舊 status／archiveReason。
  const currentStatus = String(r.status || "").trim();
  const savedStatus = String(r._archiveStatus || "").trim();
  if (savedStatus && savedStatus !== "委託中") return savedStatus;
  if (currentStatus && currentStatus !== "委託中") return currentStatus;
  if (String(r.archived || "").trim() && String(r.archiveReason || "").trim()) return "下架洽開發";
  // 舊資料可能只寫入封存日，仍留著「委託中」；僅在日期吻合且沒有其他原因時補判。
  if (r.archived && isExpired(r) && r.archived === addDaysIso(r.entrustEnd, 1)) return "到期下架";
  if (savedStatus && !r.archived) return savedStatus;
  return String(r.archived || "").trim() ? "下架" : (currentStatus || "委託中");
};
const escapeArchiveTableHtml = (value = "") => String(value || "").replace(/[&<>"']/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character] || character));
const displayStatus = (r: RecordItem) => isExpired(r) && !r.archived && isCommissioned(r) ? "到期下架" : archiveStatusOf(r);
const ageOf = (r: RecordItem) => {
  // 建築完成日期是編輯畫面的來源；舊 builtYear 僅作為沒有日期時的備用。
  const completionYear = String(r.completionDate || "").match(/\d{2,4}/)?.[0] || "";
  const raw = Number(completionYear || r.builtYear); if (!raw) return "";
  const year = raw < 1911 ? raw + 1911 : raw;
  const age = new Date().getFullYear() - year;
  const rocYear = year - 1911;
  return age >= 0 ? `${rocYear}年建（${age}年屋）` : "年份有誤";
};
const locationOf = (r: RecordItem) => `${r.bookLocationDate ? r.bookLocationDate.slice(5).replace("-", "/") : ""}${r.bookLocationType || "架上"}`;
const contractFromNo = (value: string) => ({ EG: "房屋一般約", EA: "房屋專約", LG: "土地一般約", LA: "土地專約", EB: "租賃一般約", EC: "租賃專約", RG: "預售一般約", RA: "預售專約" }[value.trim().toUpperCase().slice(0, 2)] || "");
const typeShort = (value = "") => value.includes("廠房") || value.includes("廠辦") ? "廠房" : value.includes("透天") ? "透天" : value.includes("公寓") ? "公寓" : value.includes("華廈") || value.includes("華厦") || value.includes("華夏") ? "華廈" : value.includes("大樓") ? "大樓" : value.includes("土地") ? "土地" : value;
const splitPptCaseName = (value = "") => {
  const chars = Array.from(String(value || "").trim());
  if (chars.length <= 18) return [chars.join("")];
  const middle = Math.ceil(chars.length / 2);
  let splitAt = middle;
  for (let distance = 0; distance <= 8; distance += 1) {
    const choices = [middle - distance, middle + distance].filter(index => index > 0 && index < chars.length);
    const matched = choices.find(index => /[，,、｜|／/]/.test(chars[index - 1] || ""));
    if (matched) { splitAt = matched; break; }
  }
  return [chars.slice(0, splitAt).join(""), chars.slice(splitAt).join("")];
};
const parkingShort = (value = "") => { if (!value) return ""; if (value.includes("無車位") || value.includes("無產權")) return "無"; if (value.includes("獨立車庫")) return "車庫"; const mechanical = value.match(/昇降[／/]機械\s*(.*)$/); if (mechanical) { const suffix = mechanical[1].replace(/[（(]\s*上層\s*[）)]/g, "上").replace(/[（(]\s*下層\s*[）)]/g, "下").replace(/號$/g, "").replace(/^[、，,：:\s]+/, ""); return `昇機${suffix}`; } const horizontalOrRampMechanical = value.match(/(平移|坡道)[／/]機械\s*(.*)$/); if (horizontalOrRampMechanical) { const suffix = horizontalOrRampMechanical[2].replace(/號$/g, "").replace(/^[、，,：:\s]+/, ""); return `${horizontalOrRampMechanical[1] === "平移" ? "平機" : "坡機"}${suffix}`; } const parts = value.split(/[／/]/).map(part => part.trim()).filter(Boolean); const number = (parts[parts.length - 1] || "").replace(/號$/, ""); if (value.includes("昇降") && value.includes("平面")) return `昇平${number}`; if (value.includes("坡道") && value.includes("平面")) return `坡平${number}`; return value; };
const floorShort = (value = "") => {
  if (!value) return "";
  const normalized = value
    .replace(/[０-９]/g, digit => String(digit.charCodeAt(0) - 0xfee0))
    .replace(/[一壹]/g, "1").replace(/[二貳]/g, "2").replace(/[三參]/g, "3")
    .replace(/[四肆]/g, "4").replace(/[五伍]/g, "5").replace(/[六陸]/g, "6")
    .replace(/[七柒]/g, "7").replace(/[八捌]/g, "8").replace(/[九玖]/g, "9")
    .replace(/[～〜－–—]/g, "~");
  const parts = normalized.split(/[／/]/).map(part => part.trim()).filter(Boolean);
  const totalPart = parts.find(part => /^共/.test(part)) || parts[0] || "";
  const currentPart = parts.find(part => /(?:現況)?在/.test(part)) || parts[1] || "";
  const rangeOf = (text: string) => text.match(/B?\d+(?:\s*~\s*\d+)?/i)?.[0]?.replace(/\s/g, "") || "";
  const total = rangeOf(totalPart);
  const current = rangeOf(currentPart);
  if (!current) return total || normalized;
  if (/現況在/.test(currentPart) && total && current.toUpperCase() === total.toUpperCase()) {
    return current.toUpperCase().startsWith("B") ? `${current}T` : `${current.split("~").pop()}T`;
  }
  const totalTop = total.split("~").pop() || total;
  return totalTop ? `${current}/${totalTop}` : current;
};
const floorShortFixed = (value = "") => {
  if (!value) return "";
  const digits: Record<string, string> = { "一": "1", "壹": "1", "二": "2", "貳": "2", "兩": "2", "三": "3", "參": "3", "四": "4", "肆": "4", "五": "5", "伍": "5", "六": "6", "陸": "6", "七": "7", "柒": "7", "八": "8", "捌": "8", "九": "9", "玖": "9" };
  const normalized = Array.from(value).map(char => { const code = char.charCodeAt(0); return code >= 0xff10 && code <= 0xff19 ? String(code - 0xff10) : (digits[char] || char); }).join("").replace(/[～〜－—–]/g, "~");
  const pieces = normalized.split(/[／/\n]/).map(part => part.trim()).filter(Boolean);
  const totalText = pieces.find(part => part.includes("共")) || pieces[0] || "";
  const currentText = pieces.find(part => part.includes("現況") || part.includes("在")) || pieces[1] || "";
  const range = (text: string) => text.match(/B?\d+(?:\s*~\s*\d+)?/i)?.[0]?.replace(/\s/g, "") || "";
  const total = range(totalText), current = range(currentText);
  if (!current) return total || normalized;
  if (total && current.toUpperCase() === total.toUpperCase()) return current.toUpperCase().startsWith("B") ? `${current}T` : `${current.split("~").pop()}T`;
  const totalRange = total.match(/^(\d+)~(\d+)$/), currentRange = current.match(/^(\d+)~(\d+)$/);
  const legalBottom = totalRange ? Number(totalRange[1]) : (/^\d+$/.test(total) ? Number(total) : Number.NaN);
  const legalTop = totalRange ? Number(totalRange[2]) : legalBottom;
  if (currentRange && currentRange[1] === String(legalBottom) && Number(currentRange[2]) > legalTop) {
    const currentTop = Number(currentRange[2]);
    const additions = Array.from({ length: currentTop - legalTop }, (_, index) => legalTop + index + 1).join(".");
    return `${legalTop}T/${additions}樓增建`;
  }
  const totalTop = total.split("~").pop() || total;
  return totalTop ? `${current}/${totalTop}` : current;
};
const floorPptDisplay = (value = "") => {
  if (!value) return "";
  const digits: Record<string, string> = { "一": "1", "壹": "1", "二": "2", "貳": "2", "兩": "2", "三": "3", "參": "3", "四": "4", "肆": "4", "五": "5", "伍": "5", "六": "6", "陸": "6", "七": "7", "柒": "7", "八": "8", "捌": "8", "九": "9", "玖": "9" };
  const normalized = Array.from(value).map(char => { const code = char.charCodeAt(0); return code >= 0xff10 && code <= 0xff19 ? String(code - 0xff10) : (digits[char] || char); }).join("").replace(/[～〜－—–]/g, "~");
  const pieces = normalized.split(/[／/\n]/).map(part => part.trim()).filter(Boolean);
  const totalText = pieces.find(part => part.includes("共")) || pieces[0] || "";
  const currentText = pieces.find(part => part.includes("現況") || part.includes("在")) || pieces[1] || "";
  const range = (text: string) => text.match(/B?\d+(?:\s*~\s*\d+)?/i)?.[0]?.replace(/\s/g, "") || "";
  const total = range(totalText), current = range(currentText);
  if (!current) return total ? `共${total.split("~").pop()}樓` : value;
  if (total && current.toUpperCase() === total.toUpperCase() && current.toUpperCase().startsWith("B")) return value;
  const totalTop = total.split("~").pop() || total;
  return totalTop ? `在${current}樓/共${totalTop}樓` : `在${current}樓`;
};
// PPT 的樓層欄保留權狀與現況兩個來源，讓圖面可各自標示。
const floorPptParts = (floor = "", titleFloor = "", currentFloor = "") => {
  const digits: Record<string, string> = { "一": "1", "壹": "1", "二": "2", "貳": "2", "兩": "2", "三": "3", "參": "3", "四": "4", "肆": "4", "五": "5", "伍": "5", "六": "6", "陸": "6", "七": "7", "柒": "7", "八": "8", "捌": "8", "九": "9", "玖": "9" };
  const normalize = (value = "") => Array.from(String(value || "")).map(char => {
    const code = char.charCodeAt(0);
    return code >= 0xff10 && code <= 0xff19 ? String(code - 0xff10) : (digits[char] || char);
  }).join("").replace(/[～〜－—–]/g, "~").replace(/\s+/g, "").trim();
  const source = normalize(floor);
  const pieces = source.split(/[／/\n]/).filter(Boolean);
  const titleSource = normalize(titleFloor) || pieces.find(part => part.includes("共")) || "";
  const currentSource = normalize(currentFloor) || pieces.find(part => part.includes("現況") || part.includes("在")) || "";
  const range = (text: string) => text.match(/B?\d+(?:~\d+)?/i)?.[0] || "";
  const titleRange = range(titleSource);
  const currentRange = range(currentSource);
  return { title: titleRange ? `共${titleRange}樓` : (titleSource || "—"), current: currentRange ? `在${currentRange}樓` : (currentSource || "—") };
};
const contractShort = (value = "") => value.includes("一般") ? "一般約" : value.includes("專") ? "專約" : value;
const layoutFull = (value = "", type = "") => {
  const raw = String(value || "").trim();
  if (!raw) return "";
  if (typeShort(type) === "土地" || /^(?:土地\s*)+$/.test(raw)) return "土地";
  const numberOf = (pattern: RegExp) => raw.match(pattern)?.[1] || "";
  let room = numberOf(/(\d+)\s*房/);
  let hall = numberOf(/(\d+)\s*廳/);
  let bath = numberOf(/(\d+)\s*衛(?:浴)?/);
  let balcony = numberOf(/(\d+)\s*陽台/);
  let showBalcony = Boolean(balcony || /陽台/.test(raw));
  if (!room && !hall && !bath && !balcony) {
    const parts = raw.match(/\d+/g) || [];
    [room, hall, bath, balcony] = [parts[0] || "", parts[1] || "", parts[2] || "", parts[3] || ""];
    showBalcony = parts.length >= 4;
  }
  if (!room && !hall && !bath && !balcony) return raw;
  return `${room || "0"}房${hall || "0"}廳${bath || "0"}衛${showBalcony ? `${balcony || "0"}陽台` : ""}`;
};
const layoutForHouseWorkbook = (value = "", type = "") => {
  const full = layoutFull(value, type);
  return full.replace(/0陽台$/, "");
};
const layoutShort = (value = "", type = "") => {
  const full = layoutFull(value, type);
  if (full === "土地") return "土地";
  const room = full.match(/(\d+)\s*房/)?.[1];
  const hall = full.match(/(\d+)\s*廳/)?.[1];
  const bath = full.match(/(\d+)\s*衛/)?.[1];
  return [room, hall, bath].every(Boolean) ? [room, hall, bath].join(".") : full;
};
const nameMatches = (developer = "", person = "") => { const a = developer.replace(/\s/g, ""); const b = person.replace(/\s/g, ""); return !!a && !!b && (a.includes(b) || b.includes(a)); };
const isImportedDashPlaceholder = (value: unknown) => /^[\s－—-]*$/.test(String(value ?? ""));
const clearImportedContractChangePlaceholders = (record: RecordItem): RecordItem => {
  const contractChangeKeys = ["contractChangeNo", "coverChangeNo", "coverChangeDate", "coverChangePurpose", "coverNoChange"];
  const cleared = Object.fromEntries(contractChangeKeys.filter(key => isImportedDashPlaceholder(record[key])).map(key => [key, ""]));
  return Object.keys(cleared).length ? { ...record, ...cleared } : record;
};
const normalizeCompleteDateInput = (value = "") => /^\d{2,4}[.\/-]\d{1,2}[.\/-]\d{2}$/.test(value.trim()) ? normalizeDateInput(value) : value;
const clearImportedLandLabels = (record: RecordItem): RecordItem => {
  const landOnly = (value: unknown) => /^(?:土地|建地)+$/.test(String(value ?? "").replace(/[\s／/]/g, ""));
  const cleared = Object.fromEntries(["titleFloor", "currentFloor", "floor", "layout"].filter(key => landOnly(record[key])).map(key => [key, ""]));
  return Object.keys(cleared).length ? { ...record, ...cleared } : record;
};
const moveRestoredTextToCaseNote = (record: RecordItem): RecordItem => {
  const caseName = String(record.caseName || "");
  const restoredTexts = [...caseName.matchAll(/(?:\d{2,4}[.\/-]\d{1,2}[.\/-]\d{1,2}\s*)?重新上架/g)].map(match => match[0].trim());
  if (!restoredTexts.length) return record;
  const cleanCaseName = caseName.replace(/(?:\d{2,4}[.\/-]\d{1,2}[.\/-]\d{1,2}\s*)?重新上架/g, "").replace(/[　\s｜|·・—-]+$/g, "").trim();
  const existingNote = String(record.caseNameNote || "").trim();
  const additions = restoredTexts.filter(text => !existingNote.includes(text));
  const caseNameNote = [existingNote, ...additions].filter(Boolean).join("　");
  return { ...record, caseName: cleanCaseName, caseNameNote, caseNameNoteModifiedAt: record.caseNameNoteModifiedAt || new Date().toISOString() };
};
const districtFromAddress = (value = "") => {
  const address = String(value || "").replace(/臺/g, "台").trim();
  const tainan = address.match(/^台南市(.{1,4}?區)/)?.[1];
  if (tainan) return tainan;
  const outside = address.match(/^(.{2,3}?)(?:市|縣)(.{1,4}?)(?:區|鄉|鎮|市)/);
  return outside ? `${outside[1]}${outside[2]}` : "";
};
const salesBookDateCorrections = new Set(["EG0522899", "EG0522916", "LG0132934", "EG0522910", "EG0522911", "EG0522912", "EG0522915", "EG0522908"]);
// 舊匯入的 LG0123328 誤植民國 117 年。更正這筆舊值，不覆蓋之後另行編輯的日期。
function correctedReportDate(record: RecordItem) {
  const date = normalizeDateInput(String(record.reportDate || ""));
  return record.propertyNo?.trim().toUpperCase() === "LG0123328" && date === "2028-07-23" ? "2025-07-23" : date;
}
const applySourceLayoutFixes = (records: RecordItem[]) => records.map(record => {
  record = moveRestoredTextToCaseNote(clearImportedLandLabels(clearImportedContractChangePlaceholders(record)));
  // 舊同步資料可能已封存，但 status 仍殘留「委託中」。
  // 優先採用封存當下保存的 _archiveStatus；只有真的有下架原因時才判定為「下架洽開發」。
  if (String(record.archived || "").trim()) {
    const correctedArchiveStatus = archiveStatusOf(record);
    if (correctedArchiveStatus !== record.status || !String(record._archiveStatus || "").trim()) {
      record = { ...record, status: correctedArchiveStatus, _archiveStatus: correctedArchiveStatus };
    }
  }
  // EA0163401 曾把每日動態的系統提示誤存入「案名後方備註」。
  // 這個欄位應保留重新上架文字，不能顯示「更新：案名」。
  if (String(record.propertyNo || "").trim().toUpperCase() === "EA0163401" && /^更新\s*[:：]\s*案名$/.test(String(record.caseNameNote || "").trim())) {
    const restoredDate = dateOnly(record._restoredAt || record.updateDate || today());
    const history = recordUpdateHistory(record);
    if (history[restoredDate]) history[restoredDate] = history[restoredDate].filter(key => key !== "caseName" && key !== "caseNameNote" && key !== "caseNameNoteModifiedAt");
    record = {
      ...record,
      caseNameNote: `${displayRocDate(restoredDate)}重新上架`,
      caseNameNoteModifiedAt: record.caseNameNoteModifiedAt || new Date().toISOString(),
      _updateHistory: JSON.stringify(history),
      _dailyHighlight: "",
      _dailyHideKey: "",
    };
  }
  // 已到期下架的案件若委託結束已被改到今天或未來，自動恢復委託中；重新上架不是每日「更新物件」。
  if (record.archived && record.status === "到期下架" && validDate(record.entrustEnd) && !isExpired(record)) {
    const history = recordUpdateHistory(record);
    delete history[today()];
    const reopenNote = `${displayRocDate(today())}重新上架`;
    const existingNote = String(record.caseNameNote || "").trim();
    const normalizedNote = dailyNoteWithRocYear(existingNote, today());
    record = logDailyRestore(record, Object.assign({}, record, {
      status: "委託中",
      archived: "",
      _restoredAt: today(),
      caseNameNote: normalizedNote.includes(reopenNote) ? normalizedNote : [normalizedNote, reopenNote].filter(Boolean).join("　"),
      caseNameNoteModifiedAt: new Date().toISOString(),
      _updateHistory: JSON.stringify(history),
    }));
  }
  // V73 前的新市真祥家當日歷程被累加；依實際操作保留本次「總價」更新。
  if (String(record.caseName || "").includes("新市真祥家3輕齡四套房車墅")) {
    const history = recordUpdateHistory(record);
    if (history[today()] && record._dailyUpdateNormalizedV75 !== "1") {
      record = { ...record, _updateHistory: JSON.stringify({ ...history, [today()]: ["price"] }), _dailyUpdateNormalizedV75: "1" };
    }
  }
  const normalizedReportDate = correctedReportDate(record);
  const normalizedUpdateDate = normalizeDateInput(String(record.updateDate || ""));
  record = { ...record, ...(!String(record.area || "").trim() && districtFromAddress(record.address) ? { area: districtFromAddress(record.address) } : {}), ...(salesBookDateCorrections.has(String(record.propertyNo || "").trim()) && !record.salesBookDate ? { salesBookDate: "2026-07-31", salesBook: "製作" } : {}), ...(validDate(normalizedReportDate) ? { reportDate: normalizedReportDate } : {}), ...(validDate(normalizedUpdateDate) ? { updateDate: normalizedUpdateDate } : {}) };
  if (String(record.propertyNo || "").trim().toUpperCase() === "LG0107941" && String(record.depth || "").replace(/\s/g, "") !== "45.8") record = { ...record, depth: "45.8" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "LG0113338" && String(record.depth || "").replace(/\s/g, "") !== "33.5") record = { ...record, depth: "33.5" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "LG0118365" && String(record.depth || "").trim()) record = { ...record, depth: "" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "EG0464136") record = { ...record, road: "6", frontage: "32", depth: "80" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "LA0063144") record = { ...record, zoning: "商業區", coverage: "60/80", far: "360/320", coverageCombined: "60/360、80/320" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "LA0064339") record = { ...record, depth: "61.5/66.8" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "EG0390636") record = { ...record, parkingOwnership: "固定車位", parkingMethod: "坡道/平面", parkingNo: "B1 7號", parking: "坡道/平面B1 7號" };
  if (String(record.propertyNo || "").trim().toUpperCase() === "EG0438672") record = { ...record, parkingOwnership: "無車位", parkingMethod: "", parkingType: "", parkingNo: "", parking: "無車位" };
  const sourceBalcony = sourceBalconyFixes[String(record.propertyNo || "").trim().toUpperCase()];
  if (!sourceBalcony || typeShort(record.type) === "土地" || /^(?:LG|LA)/i.test(record.propertyNo || "")) return record;
  const balcony = sourceBalcony.match(/(\d+)\s*陽台/)?.[1];
  const current = String(record.layout || "").trim();
  const normalized = layoutFull(current, record.type);
  if (!balcony || !normalized || normalized === "土地") return record;
  const corrected = normalized.replace(/\d+陽台$/, `${balcony}陽台`);
  return corrected === normalized ? record : { ...record, layout: corrected };
});
const REQUIRED_CASE_IMPORT_LA0046219 = "2026-09-24-v2";
const ensureRequiredCaseImports = (records: RecordItem[]) => {
  const propertyNo = "LA0046219";
  const index = records.findIndex(record => String(record.propertyNo || "").trim().toUpperCase() === propertyNo);
  const modifiedAt = new Date().toISOString();
  const archivedPatch: Partial<RecordItem> = {
    propertyNo,
    type: "土地",
    contractType: "專約",
    status: "到期下架",
    area: "高雄市楠梓區",
    caseName: "楠梓後勁台積電臨路持分建地",
    address: "高雄市楠梓區後勁段二小段456、456-2地號",
    price: "1600",
    landPing: "53.467",
    parking: "無",
    managementFee: "0",
    key: "土地 (無鑰匙)",
    currentState: "土地",
    road: "8",
    zoning: "第三種住宅區",
    coverage: "50",
    far: "240",
    developer: "佩玲",
    entrustStart: "2024-06-01",
    entrustEnd: "2026-03-30",
    reportDate: "2024-05-31",
    notes: "道路用地：3.17坪",
    photoInfo: "外縣市",
    archived: "2026-03-30",
    _archiveStatus: "到期下架",
    _archiveActionDate: "2026-03-30",
    archiveReason: "",
    _restoredAt: "",
    caseNameNote: "",
    caseNameNoteModifiedAt: "",
    updateDate: "",
    lastModifiedAt: modifiedAt,
    _requiredCaseImport: REQUIRED_CASE_IMPORT_LA0046219,
  };
  if (index >= 0) {
    const existing = records[index];
    // 匯入只做一次；使用者之後自行改期限或重新上架時，不可再被來源舊日期覆蓋。
    if (existing._requiredCaseImport === REQUIRED_CASE_IMPORT_LA0046219) return records;
    return records.map((record, recordIndex) => recordIndex === index ? normalizeRecordPings({ ...record, ...archivedPatch }) : record);
  }
  return [normalizeRecordPings({ ...blankRecord(), ...archivedPatch, id: "import-la0046219-20260924", photos: [] }), ...records];
};
const daysUntil = (date = "") => validDate(date) && date ? Math.ceil((Date.parse(`${date}T00:00:00`) - Date.parse(`${today()}T00:00:00`)) / 86400000) : 99999;
const nextDate = (date = "") => { const normalized = normalizeDateInput(date); if (!validDate(normalized)) return today(); const value = new Date(`${normalized}T00:00:00`); value.setDate(value.getDate() + 1); return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`; };
const intakeEntrustPeriod = (startValue = "", endValue = "") => {
  const start = normalizeDateInput(String(startValue || "")); const end = normalizeDateInput(String(endValue || ""));
  if (!validDate(start) || !validDate(end)) return null;
  const [startYear, startMonth, startDay] = start.split("-").map(Number); const [endYear, endMonth, endDay] = end.split("-").map(Number);
  const months = Math.max(1, (endYear - startYear) * 12 + endMonth - startMonth + (endDay >= startDay ? 1 : 0));
  return { start: displayRocDate(start), end: displayRocDate(end), months };
};
const activeGroupKey = (record: RecordItem) => {
  const address = String(record.address || "").replace(/臺/g, "台").trim();
  const area = String(record.area || "").replace(/臺/g, "台").trim();
  const addressParts = address.match(/^(.{2,3}?[市縣])(.{1,4}?[區鄉鎮市])/);
  const city = addressParts?.[1] || (/^(台南市|高雄市|嘉義市|嘉義縣|屏東縣|台北市|新北市|桃園市|台中市|彰化縣|雲林縣)/.exec(area)?.[1] || "");
  const district = addressParts?.[2] || area.replace(city, "") || "未填地區";
  const outside = city && city !== "台南市";
  const typeOrder: Record<string, string> = { "透天": "1", "華廈": "2", "大樓": "3", "公寓": "4", "廠房": "5", "土地": "6" };
  const kind = typeShort(record.type);
  return `${outside ? "1外縣市" : "0台南市"}|${outside ? city : ""}|${district}|${typeOrder[kind] || "9"}${kind}`;
};
const areaCategory = (record: RecordItem) => {
  const address = String(record.address || "").replace(/臺/g, "台").trim();
  if (!address.includes("台南市")) return "外縣市";
  const district = districtFromAddress(address);
  return ["北區", "東區", "中西區", "南區", "永康區", "安平區", "仁德區", "安南區"].includes(district) ? district : "其他區";
};
const activeGroupKeyFixed = (record: RecordItem) => {
  const areaOrder: Record<string, string> = { "北區": "01", "東區": "02", "中西區": "03", "南區": "04", "永康區": "05", "安平區": "06", "仁德區": "07", "安南區": "08", "其他區": "09", "外縣市": "10" };
  const typeOrder: Record<string, string> = { "透天": "1", "華廈": "2", "大樓": "3", "公寓": "4", "廠房": "5", "土地": "6" };
  const area = areaCategory(record), kind = typeShort(record.type);
  return `${areaOrder[area] || "99"}|${typeOrder[kind] || "9"}${kind}`;
};
const isRentalRecord = (record: RecordItem) => /^(EB|EC)/i.test(String(record.propertyNo || "").trim()) || String(record.contractType || "").includes("租賃");
const sortActiveRecords = (items: RecordItem[]) => items.map((record, index) => ({ record, index })).sort((a, b) => {
  const rentalOrderA = isRentalRecord(a.record) ? "0" : "1";
  const rentalOrderB = isRentalRecord(b.record) ? "0" : "1";
  const group = `${rentalOrderA}|${activeGroupKeyFixed(a.record)}`.localeCompare(`${rentalOrderB}|${activeGroupKeyFixed(b.record)}`, "zh-TW", { numeric: true });
  if (group) return group;
  const date = String(a.record.reportDate || "9999-12-31").localeCompare(String(b.record.reportDate || "9999-12-31"), "zh-TW", { numeric: true });
  return date || a.index - b.index;
}).map(item => item.record);
// 封存依實際封存日（到期自動下架則以委託結束日）由新到舊排列。
const sortArchivedRecords = (items: RecordItem[]) => items.map((record, index) => ({ record, index })).sort((a, b) => {
  const dateOf = (item: RecordItem) => String(item.archived || item._archiveActionDate || item.entrustEnd || "");
  const date = dateOf(b.record).localeCompare(dateOf(a.record), "zh-TW", { numeric: true });
  return date || b.index - a.index;
}).map(item => item.record);
const chunkText = (value = "", size = 16) => { const actualSize = size === 20 ? 25 : size === 15 || size === 10 ? 12 : size; const chars = Array.from(value); return Array.from({ length: Math.ceil(chars.length / actualSize) }, (_, index) => chars.slice(index * actualSize, index * actualSize + actualSize).join("")); };
let developerPersonnelForDisplay: Person[] = [];
const knownDeveloperFullNames = ["王啟山", "王若芸", "王俞云", "王妤宸", "林玉環", "林顯昌", "林姿岑", "林俊嘉", "陳帝元", "陳珮菁", "陳信良", "郭建佑", "謝馨儀", "蔡宇育", "田庭宇", "吳佩玲", "黃文成", "買淑玲", "劉勝仁", "張小曼", "李享嶧", "阮氏金水", "宋喜輝", "柯育婷", "李麗卉", "施紹薇", "余沛臻", "葉翊緁", "楊巧甄"];
const developerNameLines = (value = "", personnel: Person[] = []) => {
  const rawConfiguredPeople = personnel.length ? personnel : developerPersonnelForDisplay;
  const knownAliases = new Set(knownDeveloperFullNames.map(name => Array.from(name).slice(-2).join("")));
  const configuredPeople = rawConfiguredPeople.filter(person => { const name = String(person.name || "").trim(); return Array.from(name).length >= 3 || !knownAliases.has(name); });
  const configuredNames = new Set(configuredPeople.map(person => String(person.name || "").trim()).filter(Boolean));
  const fallbackPeople = knownDeveloperFullNames.filter(name => !configuredNames.has(name)).map((name, index) => ({ id: `known-developer-${index}`, name, status: "在職" } as Person));
  const people = [...configuredPeople, ...fallbackPeople];
  const aliases = people.flatMap(person => { const full = String(person.name || "").trim(); const chars = Array.from(full); return full ? [{ token: full, full }, ...(chars.length >= 3 ? [{ token: chars.slice(-2).join(""), full }] : [])] : []; });
  const expand = (segment: string) => {
    if (segment === "王總") return ["王啟山"];
    const chars = Array.from(segment); const names: string[] = []; let index = 0;
    while (index < chars.length) {
      const remaining = chars.slice(index).join("");
      const candidates = aliases.filter(item => remaining.startsWith(item.token)).sort((a, b) => Array.from(b.token).length - Array.from(a.token).length);
      if (candidates.length) {
        const longest = Array.from(candidates[0].token).length;
        const sameToken = candidates.filter(item => Array.from(item.token).length === longest && item.token === candidates[0].token);
        const fullNames = [...new Set(sameToken.map(item => item.full))];
        names.push(fullNames.length === 1 ? fullNames[0] : candidates[0].token);
        index += longest;
      } else {
        names.push(chars.slice(index, index + 2).join(""));
        index += Math.min(2, chars.length - index);
      }
    }
    return names;
  };
  return String(value || "").split(/[\/／,，、。]+/).map(name => name.trim()).filter(Boolean).flatMap(segment => {
    // 例如「阮金水」是名冊「阮氏金水」的常用寫法，保留使用者輸入，不拆成「阮金、水」。
    const compactName = Array.from(segment).join("");
    if (people.some(person => String(person.name || "").trim().replace(/氏/g, "") === compactName)) return [segment];
    return expand(segment);
  });
};
const developerFullNameText = (value = "", personnel: Person[] = []) => developerNameLines(value, personnel).join("、");
// 開發業務可手動輸入姓名；儲存時不得再把未列入名冊的姓名拆成多段。
const developerStoredText = (value = "") => String(value || "").trim();
const stripRestoredDisplay = (value = "") => String(value || "").replace(/(?:\d{2,4}[.\/-]\d{1,2}[.\/-]\d{1,2}\s*)?重新上架/g, "").replace(/[　\s｜|·・—-]+$/g, "").trim();
const archiveDisplayRecord = (record: RecordItem): RecordItem => ({ ...record, caseName: stripRestoredDisplay(record.caseName), caseNameNote: stripRestoredDisplay(record.caseNameNote) });
const showingFollowUpDisplayRecord = (record: RecordItem): RecordItem => record;
const sortPptRecords = (items: RecordItem[]) => {
  const entries = items.map((record, index) => ({ record, index, names: developerNameLines(record.developer) }));
  const parent = entries.map((_, index) => index);
  const rootOf = (index: number): number => parent[index] === index ? index : (parent[index] = rootOf(parent[index]));
  const connect = (left: number, right: number) => { const a = rootOf(left), b = rootOf(right); if (a !== b) parent[b] = a; };
  entries.forEach((entry, left) => entries.slice(left + 1).forEach((other, offset) => {
    if (entry.names.some(name => other.names.includes(name))) connect(left, left + offset + 1);
  }));
  const groupInfo = new Map<number, { names: Set<string>; oldestDate: string; firstIndex: number }>();
  entries.forEach(entry => {
    const root = rootOf(entry.index);
    const info = groupInfo.get(root) || { names: new Set<string>(), oldestDate: "9999-12-31", firstIndex: entry.index };
    entry.names.forEach(name => info.names.add(name));
    const date = String(entry.record.reportDate || "9999-12-31");
    if (date < info.oldestDate) info.oldestDate = date;
    info.firstIndex = Math.min(info.firstIndex, entry.index);
    groupInfo.set(root, info);
  });
  const fixedPriority = (root: number) => {
    const names = groupInfo.get(root)?.names;
    return names?.has("王啟山") ? 0 : names?.has("蔡宇育") ? 1 : 2;
  };
  return entries.map(entry => ({ ...entry, group: rootOf(entry.index) })).sort((a, b) => {
    const priorityDiff = fixedPriority(a.group) - fixedPriority(b.group); if (priorityDiff) return priorityDiff;
    if (a.group !== b.group) {
      const aInfo = groupInfo.get(a.group)!, bInfo = groupInfo.get(b.group)!;
      const groupDateDiff = aInfo.oldestDate.localeCompare(bInfo.oldestDate, "zh-TW", { numeric: true });
      if (groupDateDiff) return groupDateDiff;
      return aInfo.firstIndex - bInfo.firstIndex;
    }
    const dateDiff = String(a.record.reportDate || "9999-12-31").localeCompare(String(b.record.reportDate || "9999-12-31"), "zh-TW", { numeric: true });
    return dateDiff || a.index - b.index;
  }).map(item => item.record);
};

function parseTsv(text: string) {
  const rows: string[][] = []; let row: string[] = []; let cell = ""; let quoted = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '"') { if (quoted && text[i + 1] === '"') { cell += '"'; i++; } else quoted = !quoted; }
    else if (ch === "\t" && !quoted) { row.push(cell.trim()); cell = ""; }
    else if ((ch === "\n" || ch === "\r") && !quoted) { if (ch === "\r" && text[i + 1] === "\n") i++; row.push(cell.trim()); if (row.some(Boolean)) rows.push(row); row = []; cell = ""; }
    else cell += ch;
  }
  row.push(cell.trim()); if (row.some(Boolean)) rows.push(row);
  return rows;
}

const defaultIntakeHeaders = [
  "時間戳記", "表單填寫人", "開發１/開發２", "委託主約編號:", "委託開始 日期", "委託結束 日期", "案名", "物件(完整)地址", "(物件)現況", "鑰匙位置", "物件型態", "契約開價 (萬)", "總建坪", "室內坪=(主建物+附屬建物)", "地坪", "增建說明/坪數說明", "臨路 (米)", "面寬 (透天*、土地*)必填", "深度 (土地*)必填", "使用分區 (土地*)必填", "建蔽率/容積率 (土地*必填)(透天選填)", "建築完成日期 (房屋*必填) 格式: 082.7.17", "格局 (房)", "格局 (廳)", "格局 (衛浴)", "格局 (陽台)", "有無電梯", "權狀層數＿例如：共１～３樓", "透天請寫『現況在１～３樓』 大樓請寫『在６樓』", "大樓名稱:", "電梯數", "每層戶數", "朝向 [土地朝]", "朝向 [房屋朝]", "朝向 [大門朝]", "警衛管理", "管理費 (月/元)", "車位", "車位型態", "車位型態", "車位型態", "車位型態", "車位型態", "車位編號 (如有上下層/地下B請標記)", "特色說明1. (簡單明瞭，請勿冗長)", "特色說明2. (簡單明瞭，請勿冗長)", "特色說明3. (簡單明瞭，請勿冗長)", "特色說明4. (簡單明瞭，請勿冗長)", "鄰近國小:", "鄰近國中:", "鄰近高中:", "鄰近大專:", "市場/購物:", "公園綠地:", "注意事項", "當下進案文件 [物件相片]", "進案文件 [格局圖]", "進案文件 [現詢調]", "進案文件 [主約 契約拍照 上傳系統]", "進案文件 [契變 照片上傳系統]", "進案文件 [物件照片 上傳系統]", "中人(介紹費)"
];

function parseIntakes(text: string): IntakeData[] {
  const rows = parseTsv(text).filter(row => row.some(cell => cell.trim()));
  if (!rows.length) return [];
  const hasHeaders = rows[0].some(cell => cell.includes("時間戳記") || cell.includes("表單填寫人") || cell.includes("填寫人") || cell.includes("委託主約編號"));
  const headers = hasHeaders ? rows[0] : defaultIntakeHeaders;
  const dataRows = hasHeaders ? rows.slice(1) : rows;
  return dataRows.filter(data => data.some(cell => cell.trim())).map(data => {
    const values: Record<string, string> = {};
    headers.forEach((header, i) => { if (!header) return; const key = values[header] === undefined ? header : `${header}#${i}`; values[key] = data[i] || ""; });
    const type = intakeValue(values, "物件型態");
    const createdAt = new Date().toISOString();
    return { id: newId(), values, propertyKind: type.includes("土地") ? "純土地" : "房屋", createdAt, modifiedAt: createdAt };
  });
}

const normalizeIntakeHeader = (value = "") => String(value || "")
  .normalize("NFKC")
  .replace(/[（(【\[]/g, "")
  .replace(/[）)】\]]/g, "")
  .replace(/[：:]/g, "")
  .replace(/[／\\]/g, "/")
  .replace(/[＿_~～*＊\s]+/g, "")
  .replace(/[，,。.]/g, "")
  .toLowerCase();

function intakeValue(values: Record<string, string>, ...needles: string[]) {
  for (const needle of needles) {
    const normalizedNeedle = normalizeIntakeHeader(needle);
    const entries = Object.entries(values).filter(([, value]) => value);
    const found = entries.find(([key]) => normalizeIntakeHeader(key) === normalizedNeedle)
      || entries.find(([key]) => normalizeIntakeHeader(key).includes(normalizedNeedle));
    if (found) return found[1];
  }
  return "";
}

const parseIntakeTimestamp = (value = "") => {
  const text = String(value || "").trim();
  const local = text.match(/^(\d{4})[\/.-](\d{1,2})[\/.-](\d{1,2})(?:\s*星期[日一二三四五六])?\s*(上午|下午)\s*(\d{1,2}):(\d{1,2})(?::\d{1,2})?$/);
  if (local) {
    let hour = Number(local[5]);
    if (local[4] === "下午" && hour < 12) hour += 12;
    if (local[4] === "上午" && hour === 12) hour = 0;
    return new Date(`${local[1]}-${local[2].padStart(2, "0")}-${local[3].padStart(2, "0")}T${String(hour).padStart(2, "0")}:${local[6].padStart(2, "0")}:00+08:00`);
  }
  return new Date(text);
};
const formatIntakeTimestamp = (value = "") => {
  const parsed = parseIntakeTimestamp(value);
  if (Number.isNaN(parsed.getTime())) return String(value || "").trim();
  const parts = new Intl.DateTimeFormat("zh-TW", { timeZone: "Asia/Taipei", year: "numeric", month: "numeric", day: "numeric", weekday: "long", hour: "numeric", minute: "2-digit", hour12: true }).formatToParts(parsed);
  const part = (type: string) => parts.find(item => item.type === type)?.value || "";
  return `${part("year")}/${part("month")}/${part("day")} ${part("weekday")} ${part("dayPeriod")}${part("hour")}:${part("minute")}`;
};
const ensureIntakeTimestamp = (draft: IntakeData): IntakeData => {
  const existingTimestamp = intakeValue(draft.values || {}, "時間戳記").trim();
  const source = existingTimestamp || draft.createdAt || draft.modifiedAt || new Date().toISOString();
  const parsed = parseIntakeTimestamp(source);
  const timestamp = formatIntakeTimestamp(source) || source;
  const values = { ...(draft.values || {}) };
  const key = Object.keys(values).find(name => normalizeIntakeHeader(name) === normalizeIntakeHeader("時間戳記")) || "時間戳記";
  values[key] = timestamp;
  return { ...draft, values, createdAt: draft.createdAt || (Number.isNaN(parsed.getTime()) ? new Date().toISOString() : parsed.toISOString()), modifiedAt: draft.modifiedAt || draft.createdAt || new Date().toISOString() };
};

// Google 表單欄名曾出現全形數字、半形數字及「開發業務／人員資料」等版本。
// 進案時統一從這些欄名找人員，避免案件其他資料已進來但開發人員空白。
const intakeDeveloperValue = (values: Record<string, string>) => intakeValue(values, "開發１/開發２", "開發1/開發2", "開發業務", "人員資料");

function intakeAll(values: Record<string, string>, needle: string) { const normalizedNeedle = normalizeIntakeHeader(needle); return Object.entries(values).filter(([key, value]) => normalizeIntakeHeader(key).includes(normalizedNeedle) && value).map(([, value]) => value); }

const directionFacing = (value = "") => {
  const text = String(value || "").trim();
  const match = text.match(/朝\s*([東南西北]{1,2})/) || text.match(/([東南西北]{1,2})$/);
  return match?.[1] || text;
};

const directionShort = (value = "") => {
  const parts = String(value || "").split(/[／/、,，]+/).map(part => part.trim()).filter(Boolean);
  if (!parts.length) return "";
  const parsed = parts.map(part => ({
    label: /房屋/.test(part) ? "房屋" : /大門/.test(part) ? "大門" : /土地/.test(part) ? "土地" : "",
    facing: directionFacing(part),
  }));
  if (parsed.length === 1) return parsed[0].facing;
  if (new Set(parsed.map(part => part.facing)).size === 1) return parsed[0].facing;
  return parsed.map(part => `${part.label || "朝向"}朝${part.facing}`).join("／");
};

const displayNoteSegments = (value = "") => String(value || "").split(/[；;\n]+/).flatMap(part => {
  const middlemanAndNote = part.trim().match(/^((?:中人|介紹費|開發\s*%)[^/／]*)[/／](.+)$/);
  return middlemanAndNote ? [middlemanAndNote[1], middlemanAndNote[2]] : [part];
}).map(part => part.trim()).filter(part => {
  const normalized = part.replace(/\s+/g, "");
  return normalized && !/^(?:0|無|-|中人[:：]?(?:無|0|-)?$)/.test(normalized);
}).map(part => part.includes("開發%") && !/^中人\s*[:：]/.test(part) ? `中人:${part}` : part);
const websiteCellDisplay = (record: RecordItem, key: string) => {
  const raw = String(record[key] || "").trim();
  const down = record[`${key}DownDate`] ? `${displayRocDate(record[`${key}DownDate`])}下架` : "";
  const price5168Listed = key === "price5168" ? raw.match(/^(\d{3,4}[.\/-]\d{1,2}[.\/-]\d{1,2})\s*(上)$/) : null;
  if (price5168Listed) return { value: price5168Listed[1], notes: [price5168Listed[2], down].filter(Boolean) };
  const expiryKey = key === "platform591" ? "platform591Expiry" : key === "price5168" ? "price5168Expiry" : key === "goldExposure" ? "goldExposureExpiry" : "";
  const detectedExpiry = expiryKey ? websiteEffectiveDate(raw) : "";
  const expiryDate = expiryKey ? (record[expiryKey] || detectedExpiry) : "";
  const expiry = expiryDate ? `${displayRocDate(expiryDate)}到期` : "";
  const visibleRaw = raw.replace(/有效期\s*[:：]?\s*\d{3,4}[.\/-]\d{1,2}[.\/-]\d{1,2}/g, "").replace(/\d{3,4}[.\/-]\d{1,2}[.\/-]\d{1,2}\s*刊登到期/g, "").replace(/[\s,，;；]+$/g, "").trim();
  if (!visibleRaw || /^(?:無|旁5)$/i.test(visibleRaw)) return expiryDate ? { value: displayRocDate(expiryDate), notes: ["到期", down].filter(Boolean) } : { value: visibleRaw || "—", notes: [down].filter(Boolean) };
  const lines = visibleRaw.split(/\r?\n/).map(value => value.trim()).filter(Boolean);
  const compact = lines.join(" ");
  const leadingCode = compact.match(/^([0-9A-Za-zＡ-Ｚａ-ｚ][0-9A-Za-zＡ-Ｚａ-ｚ_－—\-]*)/);
  if (leadingCode) {
    const value = leadingCode[1];
    const note = compact.slice(value.length).replace(/^[\s／/、,，.:：#＃()（）\[\]【】－—\-]+/, "").trim();
    return { value, notes: [note, expiry, down].filter(Boolean) };
  }
  const parts = compact.split(/[－—\-\n]/).map(value => value.trim()).filter(Boolean);
  return { value: parts.shift() || "—", notes: [...parts, expiry, down].filter(Boolean) };
};
const colorSheetAttention = (value = "", additionNotes = "") => {
  // Excel 注意事項只使用委託中編輯的「彩色表注意事項」。
  const notes = displayNoteSegments(value).filter(part => !/(?:中人|介紹費|開發\s*%)/.test(part));
  return notes.join("；");
};
const schoolSummary = (record: RecordItem) => [record.elementarySchool, record.juniorHighSchool, record.seniorHighSchool, record.collegeSchool].map(value => String(value || "").trim()).filter(Boolean).join("／") || String(record.school || "").trim();

function intakeToRecord(intake: IntakeData, existing?: RecordItem): RecordItem {
  const v = intake.values; const no = intakeValue(v, "委託主約編號");
  const layout = [intakeValue(v, "格局 (房)"), intakeValue(v, "格局 (廳)"), intakeValue(v, "格局 (衛浴)"), intakeValue(v, "格局 (陽台)")].filter(Boolean).join("");
  const coverageFar = intakeValue(v, "建蔽率/容積率").split(/[／/]/);
  const completion = intakeValue(v, "建築完成日期");
  const middleman = intakeValue(v, "中人");
  const hasMiddleman = !/^(?:\s|無|0|-)*$/.test(middleman);
  const notes = [intakeValue(v, "增建說明"), hasMiddleman ? `中人:${middleman}` : "", intakeValue(v, "注意事項")].filter(Boolean).join("；");
  const parking = [intakeValue(v, "車位"), ...intakeAll(v, "車位型態"), intakeValue(v, "車位編號")].filter(Boolean).join("／");
  const parkingOwnership = /無車位/.test(parking) ? "無車位" : /停自有地|自有地/.test(parking) ? "停自有地" : /車位另租/.test(parking) ? "車位另租" : /抽籤/.test(parking) ? "抽籤決定" : /固定/.test(parking) ? "固定車位" : "";
  const parkingType = /先到先停/.test(parking) ? "先到先停" : /排隊/.test(parking) ? "排隊等候" : /停自有地|自有地/.test(parking) ? "停自有地" : /車位另租/.test(parking) ? "車位另租" : /抽籤/.test(parking) ? "抽籤決定" : /固定/.test(parking) ? "固定車位" : "";
  const parkingMethod = parking.match(/坡道[／/]平面|坡道[／/]機械|昇降[／/]平面|昇降[／/]機械|庭院|平移[／/]機械/)?.[0] || "";
  const elementarySchool = intakeValue(v, "鄰近國小", "國小"); const juniorHighSchool = intakeValue(v, "鄰近國中", "國中"); const seniorHighSchool = intakeValue(v, "鄰近高中", "高中"); const collegeSchool = intakeValue(v, "鄰近大專", "大專");
  const address = intakeValue(v, "物件(完整)地址", "物件完整地址");
  const currentFloor = intakeValue(v, "透天請寫", "現況樓層");
  return { ...blankRecord(), ...(existing || {}), propertyNo: no, contractType: contractFromNo(no), type: intakeValue(v, "物件型態"), status: existing?.status || "委託中", area: address.replace(/^.*?[市縣]/, "").slice(0, 3), caseName: intakeValue(v, "案名"), address, price: intakeValue(v, "契約開價"), direction: intakeValue(v, "朝向 [房屋朝]", "朝向 [大門朝]", "朝向 [土地朝]"), completionDate: completion, builtYear: completion ? String(Number(completion.split(/[./]/)[0])) : "", titleFloor: intakeValue(v, "權狀層數"), currentFloor, floor: [intakeValue(v, "權狀層數"), currentFloor].filter(Boolean).join("／"), layout, indoorPing: intakeValue(v, "室內坪"), buildingPing: intakeValue(v, "總建坪"), landPing: intakeValue(v, "地坪"), parking, parkingOwnership, parkingType, parkingMethod, parkingNo: intakeValue(v, "車位編號"), buildingName: intakeValue(v, "大樓名稱"), elevatorCount: intakeValue(v, "電梯數"), unitsPerFloor: intakeValue(v, "每層戶數"), managementMethod: intakeValue(v, "警衛管理"), market: intakeValue(v, "市場/購物", "市場"), park: intakeValue(v, "公園綠地", "公園"), elementarySchool, juniorHighSchool, seniorHighSchool, collegeSchool, school: [elementarySchool, juniorHighSchool, seniorHighSchool, collegeSchool].filter(Boolean).join("／") || existing?.school || "", feature1: intakeValue(v, "特色說明1"), feature2: intakeValue(v, "特色說明2"), feature3: intakeValue(v, "特色說明3"), feature4: intakeValue(v, "特色說明4"), attentionNotes: [intakeValue(v, "增建說明", "坪數說明"), intakeValue(v, "注意事項")].filter(Boolean).join("；"), managementFee: intakeValue(v, "管理費"), key: intakeValue(v, "鑰匙位置"), currentState: intakeValue(v, "(物件)現況", "現況"), road: intakeValue(v, "臨路"), frontage: intakeValue(v, "面寬"), depth: intakeValue(v, "深度"), zoning: intakeValue(v, "使用分區"), coverage: coverageFar[0] || "", far: coverageFar[1] || "", developer: intakeDeveloperValue(v), entrustStart: normalizeDateInput(intakeValue(v, "委託開始")), entrustEnd: normalizeDateInput(intakeValue(v, "委託結束")), reportDate: existing?.reportDate || today(), updateDate: today(), groupViewDate: existing?.groupViewDate || intake.groupViewDate || "", notes, photoInfo: existing?.photoInfo || "" };
}

function recordToIntake(record: RecordItem): IntakeData {
  const values: Record<string, string> = {
    "時間戳記": new Date().toLocaleString("zh-TW"), "表單填寫人": "", "開發１/開發２": developerStoredText(record.developer),
    "委託主約編號:": record.propertyNo, "委託開始 日期": displayRocDate(record.entrustStart), "委託結束 日期": displayRocDate(record.entrustEnd),
    "案名": record.caseName, "物件(完整)地址": record.address, "(物件)現況": record.currentState, "鑰匙位置": record.key,
    "物件型態": record.type, "契約開價 (萬)": record.price, "總建坪": record.buildingPing, "室內坪=(主建物+附屬建物)": record.indoorPing,
    "地坪": record.landPing, "增建說明/坪數說明": "", "臨路 (米)": record.road, "面寬 (透天*、土地*)必填": record.frontage,
    "深度 (土地*)必填": record.depth, "使用分區 (土地*)必填": record.zoning, "建蔽率/容積率 (土地*必填)(透天選填)": [record.coverage, record.far].filter(Boolean).join("/"),
    "建築完成日期 (房屋*必填) 格式: 082.7.17": record.completionDate || record.builtYear, "權狀層數＿例如：共１～３樓": record.titleFloor || record.floor, "透天請寫『現況在１～３樓』 大樓請寫『在６樓』": record.currentFloor,
    "大樓名稱:": record.buildingName, "電梯數": record.elevatorCount, "每層戶數": record.unitsPerFloor, "警衛管理": record.managementMethod,
    "管理費 (月/元)": record.managementFee, "車位": [record.parkingOwnership, record.parkingType, record.parkingMethod].filter(Boolean).join("／") || record.parking, "車位編號 (如有上下層/地下B請標記)": record.parkingNo,
    "特色說明1. (簡單明瞭，請勿冗長)": record.feature1, "特色說明2. (簡單明瞭，請勿冗長)": record.feature2, "特色說明3. (簡單明瞭，請勿冗長)": record.feature3, "特色說明4. (簡單明瞭，請勿冗長)": record.feature4, "注意事項": record.attentionNotes || record.notes,
  };
  return { id: newId(), values, propertyKind: record.type.includes("土地") ? "純土地" : "房屋", createdAt: new Date().toISOString(), groupViewDate: record.groupViewDate || "" };
}

function syncRecordToDraftValues(draft: IntakeData, record: RecordItem): Record<string, string> {
  const values = { ...draft.values };
  const setValue = (needle: string, value: string, fallback = needle) => { const key = Object.keys(values).find(name => name.includes(needle)) || fallback; values[key] = value || ""; };
  setValue("開發１/開發２", developerStoredText(record.developer), "開發１/開發２"); setValue("委託主約編號", record.propertyNo, "委託主約編號:");
  setValue("委託開始", displayRocDate(record.entrustStart), "委託開始 日期"); setValue("委託結束", displayRocDate(record.entrustEnd), "委託結束 日期");
  setValue("案名", record.caseName); setValue("物件(完整)地址", record.address); setValue("(物件)現況", record.currentState); setValue("鑰匙位置", record.key);
  setValue("物件型態", record.type); setValue("契約開價", record.price, "契約開價 (萬)"); setValue("朝向", record.direction, "朝向 [房屋朝]"); setValue("總建坪", record.buildingPing); setValue("室內坪", record.indoorPing);
  setValue("地坪", record.landPing); setValue("臨路", record.road, "臨路 (米)"); setValue("面寬", record.frontage); setValue("深度", record.depth); setValue("使用分區", record.zoning);
  setValue("建蔽率/容積率", [record.coverage, record.far].filter(Boolean).join("/")); setValue("建築完成日期", record.completionDate || record.builtYear); setValue("權狀層數", record.titleFloor || record.floor); setValue("透天請寫", record.currentFloor);
  setValue("格局 (房)", record.layout.match(/(\d+)\s*房/)?.[0] || ""); setValue("格局 (廳)", record.layout.match(/(\d+)\s*廳/)?.[0] || ""); setValue("格局 (衛浴)", record.layout.match(/(\d+)\s*衛(?:浴)?/)?.[0] || ""); setValue("格局 (陽台)", record.layout.match(/(\d+)\s*陽台/)?.[0] || "");
  setValue("大樓名稱", record.buildingName); setValue("電梯數", record.elevatorCount); setValue("每層戶數", record.unitsPerFloor); setValue("警衛管理", record.managementMethod);
  setValue("特色說明1", record.feature1); setValue("特色說明2", record.feature2); setValue("特色說明3", record.feature3); setValue("特色說明4", record.feature4);
  setValue("管理費", record.managementFee); setValue("車位", [record.parkingOwnership, record.parkingType, record.parkingMethod].filter(Boolean).join("／") || record.parking); setValue("車位編號", record.parkingNo); setValue("市場/購物", record.market); setValue("公園綠地", record.park); setValue("鄰近國小", record.elementarySchool); setValue("鄰近國中", record.juniorHighSchool); setValue("鄰近高中", record.seniorHighSchool); setValue("鄰近大專", record.collegeSchool); setValue("注意事項", record.attentionNotes || record.notes);
  return values;
}

const sample: RecordItem = {
  ...blankRecord(), propertyNo: "EA024", type: "華廈：10樓含以下（有電梯）", contractType: "房屋專約", status: "委託中", area: "北區",
  caseName: "晴光花園美宅", address: "中清路一段 168 號", price: "1,688", direction: "坐北朝南", builtYear: "103",
  floor: "1-3樓", layout: "4房2廳3衛", indoorPing: "32.6", buildingPing: "48.2", landPing: "26.4", parking: "門前停車",
  managementFee: "0", key: "公司鑰匙櫃 A3", currentState: "自住", road: "8米", frontage: "5.2米", depth: "16米",
  zoning: "住二", coverage: "60", far: "180", developer: "王小明", entrustStart: today(), entrustEnd: "2026-12-31",
  reportDate: today(), updateDate: today(), groupViewDate: "", bookLocationType: "架上", bookLocationDate: today(),
  salesBook: "已製作", notes: "屋況佳，帶看前請先聯絡。", photoInfo: "雲端相簿編號 P024", platform591: "591-246810", yes319: "", houseinfor: "H-13579",
  windowAd: "櫥窗 A2", led: "LED-07", homeWeb: "W-024", price5168: "5168-024", goldExposure: "", photos: [],
};

const LED_LINE_COLORS = ["#ffe500", "#2f6bff", "#24d8d1", "#ffffff", "#55e86a", "#ff45e6"];
const isLedProperty = (record: RecordItem) => /^(?:LA|EA)/i.test(String(record.propertyNo || "").trim());
const isLedNoNeed = (record: RecordItem) => record._ledNoNeed === "1" || String(record.bookLocationType || "").trim() === "旁5" || String(record.led || "").trim() === "旁5";
const isLedCurrentlyOn = (record: RecordItem) => isActiveCommission(record) && isLedProperty(record) && !isLedNoNeed(record) && Boolean(String(record.led || "").trim());
const ledLatestPrice = (record: RecordItem) => String(record.reducedPrice || record.price || "").replace(/\s*萬(?:元)?\s*/g, "").trim();
const ledDefaultText = (record: RecordItem) => {
  const price = ledLatestPrice(record);
  return `${stripRestoredDisplay(record.caseName) || record.propertyNo || "未命名案件"}${price ? `　${price}萬` : ""}`;
};
const ledNeedsUpdate = (record: RecordItem) => Boolean(record._ledSnapshotSavedAt) && (
  record._ledSnapshotCaseName !== stripRestoredDisplay(record.caseName || "") ||
  record._ledSnapshotPrice !== ledLatestPrice(record) ||
  record._ledSnapshotActive !== (isLedCurrentlyOn(record) ? "1" : "0")
);
const ledContentNeedsUpdate = (record: RecordItem) => Boolean(record._ledSnapshotSavedAt) && (record._ledSnapshotCaseName !== stripRestoredDisplay(record.caseName || "") || record._ledSnapshotPrice !== ledLatestPrice(record));

function LedLineEditor({ label, value, color, onChange }: { label: string; value: string; color: string; onChange: (value: string) => void }) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [tooWide, setTooWide] = useState(false);
  useEffect(() => {
    const measure = () => { const input = inputRef.current; if (input) setTooWide(input.scrollWidth > input.clientWidth + 1); };
    const frame = window.requestAnimationFrame(measure);
    document.fonts?.ready.then(measure).catch(() => undefined);
    return () => window.cancelAnimationFrame(frame);
  }, [value]);
  return <div className={`led-line-editor${tooWide ? " too-wide" : " fits"}`}>
    <div className="led-screen-preview"><input ref={inputRef} aria-label={label} value={value} onChange={event => onChange(event.target.value)} style={{ color }}/></div>
    <small>{tooWide ? "超出 LED 寬度，請自行刪字" : "可完整顯示（288 × 24）"}</small>
  </div>;
}

function LedManagerModal({ records, setRecords, close, notify, openRecord }: { records: RecordItem[]; setRecords: Dispatch<SetStateAction<RecordItem[]>>; close: () => void; notify: (text: string) => void; openRecord: (record: RecordItem) => void }) {
  const managed = useMemo(() => records.filter(record => isLedProperty(record) && isActiveCommission(record)), [records]);
  const onRecords = useMemo(() => managed.filter(isLedCurrentlyOn), [managed]);
  const missingRecords = useMemo(() => managed.filter(record => !isLedNoNeed(record) && !String(record.led || "").trim()), [managed]);
  const noNeedRecords = useMemo(() => managed.filter(isLedNoNeed), [managed]);
  const [tab, setTab] = useState<"on" | "missing" | "off">(() => noNeedRecords.some(ledNeedsUpdate) ? "off" : missingRecords.length ? "missing" : "on");
  const [drafts, setDrafts] = useState<Record<string, LedDraft>>(() => {
    const next: Record<string, LedDraft> = {};
    managed.forEach((record, index) => {
      next[record.id] = { text: record._ledText || ledDefaultText(record), color: record._ledColor || LED_LINE_COLORS[index % LED_LINE_COLORS.length] };
    });
    return next;
  });
  const visible = tab === "on" ? onRecords : tab === "missing" ? missingRecords : noNeedRecords;
  const updateDraft = (id: string, patch: Partial<LedDraft>) => setDrafts(previous => ({ ...previous, [id]: { ...(previous[id] || { text: "", color: LED_LINE_COLORS[0] }), ...patch } }));
  const ledPostedToday = () => { const [year, month, day] = today().split("-"); return `${Number(year) - 1911}.${month}.${day}上`; };
  const addToLed = (record: RecordItem) => {
    const stamp = new Date().toISOString();
    const draft = drafts[record.id] || { text: ledDefaultText(record), color: LED_LINE_COLORS[managed.findIndex(item => item.id === record.id) % LED_LINE_COLORS.length] || LED_LINE_COLORS[0] };
    setRecords(previous => previous.map(item => {
      if (item.id !== record.id) return item;
      const updated = { ...item, led: ledPostedToday(), _ledNoNeed: "", _ledText: draft.text.trim(), _ledColor: draft.color, lastModifiedAt: stamp };
      return { ...updated, _ledSnapshotCaseName: stripRestoredDisplay(updated.caseName || ""), _ledSnapshotPrice: ledLatestPrice(updated), _ledSnapshotActive: "1", _ledSnapshotSavedAt: stamp };
    }));
    notify(`${record.propertyNo} 已新增 LED，LED欄位為 ${ledPostedToday()}`);
  };
  const markLedNoNeed = (record: RecordItem) => {
    const content = window.prompt("請輸入不用上 LED 的內容", record.led || "旁5");
    if (content === null) return;
    const value = content.trim();
    const stamp = new Date().toISOString();
    setRecords(previous => previous.map(item => item.id === record.id ? { ...item, led: value, _ledNoNeed: "1", _ledSnapshotCaseName: stripRestoredDisplay(item.caseName || ""), _ledSnapshotPrice: ledLatestPrice(item), _ledSnapshotActive: "0", _ledSnapshotSavedAt: stamp, lastModifiedAt: stamp } : item));
    notify(`${record.propertyNo} 已設為不用上 LED${value ? `：${value}` : ""}`);
  };
  const removeFromLed = (record: RecordItem) => {
    const content = window.prompt("請輸入撤下 LED 的原因（可留空）", "");
    if (content === null) return;
    const value = content.trim();
    const stamp = new Date().toISOString();
    setRecords(previous => previous.map(item => item.id === record.id ? {
      ...item,
      led: value,
      _ledNoNeed: "1",
      _ledSnapshotCaseName: item._ledSnapshotSavedAt ? item._ledSnapshotCaseName : stripRestoredDisplay(item.caseName || ""),
      _ledSnapshotPrice: item._ledSnapshotSavedAt ? item._ledSnapshotPrice : ledLatestPrice(item),
      _ledSnapshotActive: item._ledSnapshotSavedAt ? item._ledSnapshotActive : "1",
      _ledSnapshotSavedAt: item._ledSnapshotSavedAt || stamp,
      lastModifiedAt: stamp
    } : item));
    notify(`${record.propertyNo} 已標記撤下 LED，請重新複製 LED 內容並更新 LED 軟體`);
  };
  const restoreDefaults = () => setDrafts(previous => {
    const next = { ...previous };
    managed.forEach((record, index) => { next[record.id] = { text: ledDefaultText(record), color: LED_LINE_COLORS[index % LED_LINE_COLORS.length] }; });
    return next;
  });
  const save = () => {
    const stamp = new Date().toISOString();
    setRecords(previous => previous.map(record => {
      if (!isLedProperty(record)) return record;
      const draft = drafts[record.id];
      return {
        ...record,
        ...(draft ? { _ledText: draft.text.trim(), _ledColor: draft.color } : {}),
        _ledSnapshotCaseName: stripRestoredDisplay(record.caseName || ""),
        _ledSnapshotPrice: ledLatestPrice(record),
        _ledSnapshotActive: isLedCurrentlyOn(record) ? "1" : "0",
        _ledSnapshotSavedAt: stamp,
        lastModifiedAt: stamp
      };
    }));
    notify("LED內容已儲存");
    close();
  };
  const copyLedContent = async () => {
    if (!onRecords.length) { notify("目前沒有可複製的 LED 物件"); return; }
    const lines = onRecords.map(record => ({ text: (drafts[record.id]?.text || ledDefaultText(record)).trim(), color: drafts[record.id]?.color || record._ledColor || "#ffffff" })).filter(line => line.text);
    const plain = lines.map(line => line.text).join("\n");
    const escaped = (value: string) => value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
    // 每筆 LED 文字由使用者自行刪減；複製時保留原文與顏色，不自動縮字距。
    const html = `<div style="font-family:'Microsoft JhengHei',sans-serif;font-size:12pt;line-height:1.25">${lines.map(line => `<div style="color:${line.color};white-space:pre">${escaped(line.text)}</div>`).join("")}</div>`;
    try {
      if (navigator.clipboard?.write && typeof ClipboardItem !== "undefined") {
        await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([plain], { type: "text/plain" }) })]);
      } else throw new Error("rich clipboard unavailable");
    } catch {
      const holder = document.createElement("div"); holder.contentEditable = "true"; holder.style.cssText = "position:fixed;left:-9999px;top:0"; holder.innerHTML = html; document.body.appendChild(holder);
      const range = document.createRange(); range.selectNodeContents(holder); const selection = window.getSelection(); selection?.removeAllRanges(); selection?.addRange(range); document.execCommand("copy"); selection?.removeAllRanges(); holder.remove();
    }
    notify(`已複製 ${lines.length} 筆 LED 內容（含顏色）`);
  };
  const tabButton = (key: "on" | "missing" | "off", label: string, count: number) => <button type="button" className={tab === key ? "selected" : ""} onClick={() => setTab(key)}>{label}<b>{count}</b></button>;
  return <div className="modal-backdrop led-manager-backdrop"><section className="modal led-manager-modal">
    <div className="modal-head led-manager-head"><div><span>LED 管理</span><h2>LED 顯示內容</h2></div><button className="close" onClick={close}>×</button></div>
    <div className="led-manager-tabs">{tabButton("on", "目前有上 LED", onRecords.length)}{tabButton("missing", "應該要上還沒上", missingRecords.length)}{tabButton("off", "不用上", noNeedRecords.length)}</div>
    <div className="led-manager-toolbar"><button type="button" onClick={restoreDefaults}>恢復預設</button><button type="button" className="primary led-copy-button" onClick={() => void copyLedContent()}>複製 LED 內容</button></div>
    <div className="led-editor-list">{visible.map(record => { const draft = drafts[record.id] || { text: ledDefaultText(record), color: "#ffffff" }; const latestPending = ledContentNeedsUpdate(record) && draft.text.trim() !== ledDefaultText(record); const needsAttention = ledNeedsUpdate(record) || tab === "missing"; const attentionText = record._ledSnapshotActive === "1" && !isLedCurrentlyOn(record) ? "待從 LED 撤下" : record._ledSnapshotActive !== "1" && isLedCurrentlyOn(record) ? "待新增至 LED" : ledContentNeedsUpdate(record) ? "案名／總價已變更" : tab === "missing" ? "尚未設定 LED" : ""; return <article className={`led-editor-row${needsAttention ? " needs-attention" : ""}`} key={record.id}>
      <div className="led-case-info"><b>{record.propertyNo}</b>{attentionText && <strong className="led-attention-reason">{attentionText}</strong>}<button type="button" className="led-case-link" onClick={() => openRecord(record)}>{stripRestoredDisplay(record.caseName) || "未命名案件"}</button><small>{record.address || "未填地址"}　最新總價：{ledLatestPrice(record) || "—"}{ledLatestPrice(record) ? "萬" : ""}</small>{tab === "off" && <small className="led-no-need-reason">不用上內容：{record.led || "未填"}</small>}</div>
      <LedLineEditor label={`${record.propertyNo} LED文字`} value={draft.text} color={draft.color} onChange={text => updateDraft(record.id, { text })}/>
      <div className="led-color-controls"><button type="button" className={latestPending ? "led-use-latest-button changed" : "led-use-latest-button"} onClick={() => updateDraft(record.id, { text: ledDefaultText(record) })}>{latestPending ? "案名／總價已變更，點此更新" : "更新為最新案名與總價"}</button>{tab === "on" && <button type="button" className="led-remove-button" title="撤下 LED" aria-label={`撤下 ${record.propertyNo} LED`} onClick={() => removeFromLed(record)}>×</button>}{tab === "missing" && <><button type="button" className="led-add-button" onClick={() => addToLed(record)}>新增 LED（{ledPostedToday()}）</button><button type="button" className="led-no-need-button" onClick={() => markLedNoNeed(record)}>不用上 LED</button></>}</div>
    </article>; })}{!visible.length && <div className="led-empty">這一類目前沒有物件</div>}</div>
    <div className="modal-foot led-manager-foot"><button type="button" onClick={close}>取消</button><button type="button" className="primary" onClick={save}>儲存 LED 設定</button></div>
  </section></div>;
}

function WindowShowcaseModal({ records, setRecords, settings, setSettings, close, notify, openRecord }: { records: RecordItem[]; setRecords: Dispatch<SetStateAction<RecordItem[]>>; settings: Settings; setSettings: Dispatch<SetStateAction<Settings>>; close: () => void; notify: (text: string) => void; openRecord: (record: RecordItem) => void }) {
  const stored = Array.isArray(settings.windowShowcaseSlots) ? settings.windowShowcaseSlots.slice(0, 15) : [];
  const slots = Array.from({ length: 15 }, (_, index) => stored[index] || records.find(record => String(record.windowAd || "").trim() === String(index + 1))?.id || "");
  const history = Array.isArray(settings.windowShowcaseHistory) ? settings.windowShowcaseHistory : [];
  const pendingSlots = new Set(Array.isArray(settings.windowShowcasePendingSlots) ? settings.windowShowcasePendingSlots : []);
  const [pickingSlot, setPickingSlot] = useState<number | null>(null);
  const [query, setQuery] = useState("");
  const occupied = new Set(slots.filter(Boolean));
  const normalizedQuery = query.trim().toLowerCase();
  const candidates = normalizedQuery ? records.filter(record => isActiveCommission(record) && !occupied.has(record.id) && [record.propertyNo, record.caseName, record.address].join(" ").toLowerCase().includes(normalizedQuery)).slice(0, 20) : [];
  const updateShowcase = (nextSlots: string[], entries: WindowShowcaseHistory[]) => setSettings(previous => ({ ...previous, windowShowcaseSlots: nextSlots, windowShowcaseHistory: [...entries, ...(previous.windowShowcaseHistory || [])].slice(0, 200), windowShowcasePendingSlots: [...new Set([...(previous.windowShowcasePendingSlots || []), ...entries.map(entry => entry.slot)])], windowShowcaseNeedsSync: true }));
  const staleCount = slots.filter(recordId => recordId && !records.some(record => record.id === recordId && isActiveCommission(record))).length;
  const needsSync = Boolean(settings.windowShowcaseNeedsSync) || staleCount > 0;
  const addRecord = (record: RecordItem) => {
    if (pickingSlot === null) return;
    const slot = pickingSlot + 1;
    const stamp = new Date().toISOString();
    const replacedId = slots[pickingSlot];
    const replaced = records.find(item => item.id === replacedId);
    const next = [...slots]; next[pickingSlot] = record.id;
    const entries: WindowShowcaseHistory[] = [
      { id: newId(), action: "新增", slot, recordId: record.id, propertyNo: record.propertyNo || "", caseName: stripRestoredDisplay(record.caseName) || "未命名案件", at: stamp },
      ...(replaced ? [{ id: newId(), action: "刪除" as const, slot, recordId: replaced.id, propertyNo: replaced.propertyNo || "", caseName: stripRestoredDisplay(replaced.caseName) || "未命名案件", at: stamp }] : [])
    ];
    updateShowcase(next, entries);
    setRecords(previous => previous.map(item => item.id === record.id ? { ...item, windowAd: String(slot), windowAdNone: "", lastModifiedAt: stamp } : replaced && item.id === replaced.id && String(item.windowAd || "").trim() === String(slot) ? { ...item, windowAd: "", lastModifiedAt: stamp } : item));
    setPickingSlot(null); setQuery(""); notify(`${record.propertyNo} 已加入櫥窗第 ${slot} 格`);
  };
  const removeRecord = (index: number, record: RecordItem) => {
    const slot = index + 1;
    if (!window.confirm(`確定移除第 ${slot} 格「${stripRestoredDisplay(record.caseName) || record.propertyNo}」？`)) return;
    const stamp = new Date().toISOString();
    const next = [...slots]; next[index] = "";
    updateShowcase(next, [{ id: newId(), action: "刪除", slot, recordId: record.id, propertyNo: record.propertyNo || "", caseName: stripRestoredDisplay(record.caseName) || "未命名案件", at: stamp }]);
    setRecords(previous => previous.map(item => item.id === record.id && String(item.windowAd || "").trim() === String(slot) ? { ...item, windowAd: "", lastModifiedAt: stamp } : item));
    notify(`${record.propertyNo} 已從櫥窗第 ${slot} 格移除`);
  };
  return <div className="modal-backdrop window-showcase-backdrop"><section className="modal window-showcase-modal">
    <div className="modal-head window-showcase-head"><div><span>櫥窗管理</span><h2>固定 15 格｜每排 5 格</h2></div><button className="close" onClick={close}>×</button></div>
    {pickingSlot !== null && <div className="window-showcase-picker"><div><b>更換第 {pickingSlot + 1} 格櫥窗物件</b><button type="button" onClick={() => { setPickingSlot(null); setQuery(""); }}>取消</button></div><input autoFocus value={query} onChange={event => setQuery(event.target.value)} placeholder="輸入案名、物件編號或地址"/>{normalizedQuery && <section>{candidates.map(record => <button type="button" key={record.id} onClick={() => addRecord(record)}><b>{record.propertyNo}</b><span>{stripRestoredDisplay(record.caseName) || "未命名案件"}</span><small>{record.address || "未填地址"}　委託到期：{displayRocDate(record.entrustEnd) || "未填"}</small></button>)}{!candidates.length && <p>找不到符合的委託中物件</p>}</section>}</div>}
    <div className="window-showcase-body"><div className="window-showcase-grid">{slots.map((recordId, index) => { const slot = index + 1; const record = records.find(item => item.id === recordId); const stale = Boolean(record && !isActiveCommission(record)); const pending = pendingSlots.has(slot); const pendingEntry = history.find(entry => entry.slot === slot); const staleStatus = record ? archiveStatusOf(record) || record.status || "下架" : ""; const staleReason = record && staleStatus === "下架洽開發" && record.archiveReason ? `：${record.archiveReason}` : ""; return <article className={`${record ? "occupied" : "empty"}${stale ? " stale" : ""}${pending ? " pending-change" : ""}`} key={index}><header><b>{slot}</b>{record && <div className="window-showcase-card-actions"><button type="button" className="window-showcase-replace-mini" title="更換物件" onClick={() => setPickingSlot(index)}>換</button><button type="button" className="window-showcase-remove" title="移除櫥窗物件" onClick={() => removeRecord(index, record)}>×</button></div>}</header>{record ? <><button type="button" className="window-showcase-case-link" onClick={() => openRecord(record)}>{stripRestoredDisplay(record.caseName) || "未命名案件"}</button>{stale ? <strong>{displayRocDate(record.archived || record._archiveActionDate || "")} {staleStatus}{staleReason}</strong> : pending && <strong>待換上櫥窗</strong>}<small>委託到期：{displayRocDate(record.entrustEnd) || "未填"}</small></> : <>{pending && pendingEntry?.action === "刪除" && <strong>待從櫥窗撤下<br/>{pendingEntry.caseName}</strong>}<button type="button" className="window-showcase-add" onClick={() => setPickingSlot(index)}>＋ 新增物件</button></>}</article>; })}</div>
      <aside className="window-showcase-history"><h3>歷史紀錄</h3><div>{history.map(entry => <article key={entry.id}><b className={entry.action === "新增" ? "added" : "removed"}>{entry.action}</b><span>第 {entry.slot} 格｜{entry.caseName}</span><small>{new Date(entry.at).toLocaleString("zh-TW", { hour12: false })}</small></article>)}{!history.length && <p>尚無新增或刪除紀錄</p>}</div></aside>
    </div><div className="modal-foot"><span>新增後會自動把格號寫入物件的「櫥窗（專）」欄位</span>{needsSync && <button type="button" className="primary" onClick={() => { setSettings(previous => ({ ...previous, windowShowcaseNeedsSync: false, windowShowcasePendingSlots: [] })); notify("櫥窗已確認更新；尚未更換的下架物件仍會保留提醒"); }}>確認櫥窗已更新</button>}<button type="button" onClick={close}>關閉</button></div>
  </section></div>;
}

export default function Home() {
  const [internalView] = useState(() => typeof window !== "undefined" && new URLSearchParams(window.location.search).get("view") === "internal");
  const [records, setRecords] = useState<RecordItem[]>([]);
  const [publicRecords, setPublicRecords] = useState<RecordItem[]>([]);
  const [settings, setSettings] = useState<Settings>({ personnel: [], supabaseUrl: CASE_FILE_SUPABASE_URL, supabaseKey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, supabaseTable: CASE_FILE_SUPABASE_TABLE, supabaseRecord: "main", bookReviewCurrentDate: "2026-07-30", bookReviewNextDate: "2026-09-30" });
  const [storageReady, setStorageReady] = useState(false);
  developerPersonnelForDisplay = settings.personnel;
  const [cloudSession, setCloudSession] = useState<CloudSession | null>(null);
  const [cloudLastUploadAt, setCloudLastUploadAt] = useState(() => typeof window !== "undefined" ? localStorage.getItem(CLOUD_LAST_UPLOAD_KEY) || "" : "");
  const [cloudRemoteUpdateAt, setCloudRemoteUpdateAt] = useState("");
  const [cloudUploadState, setCloudUploadState] = useState<"idle" | "uploading" | "complete" | "failed">("idle");
  const [cloudUploadError, setCloudUploadError] = useState("");
  const [tab, setTab] = useState<"active" | "archive" | "activity" | "inventory" | "tour" | "keys" | "public" | "settings" | "contacts" | "intake">("active");
  const [query, setQuery] = useState("");
  const [archiveQuery, setArchiveQuery] = useState("");
  const [missingDataReminderOpen, setMissingDataReminderOpen] = useState(false);
  const [websiteFilter, setWebsiteFilter] = useState("");
  const [showingFollowUpOnly, setShowingFollowUpOnly] = useState(false);
  const [showingFollowUpOpen, setShowingFollowUpOpen] = useState(false);
  const [showingFollowUpRecordId, setShowingFollowUpRecordId] = useState("");
  const [showingFollowUpStart, setShowingFollowUpStart] = useState(today());
  const [showingFollowUpDue, setShowingFollowUpDue] = useState("");
  const [advancedFilterOpen, setAdvancedFilterOpen] = useState(false);
  const [advancedFilter, setAdvancedFilter] = useState<AdvancedFilter>(() => blankAdvancedFilter());
  const [bookReviewOpenRequest, setBookReviewOpenRequest] = useState(0);
  const [monthlyProgressOpen, setMonthlyProgressOpen] = useState(false);
  const [ledManagerOpen, setLedManagerOpen] = useState(false);
  const [windowShowcaseOpen, setWindowShowcaseOpen] = useState(false);
  // The management confirmation panels must use the just-read cloud snapshot,
  // rather than waiting for React's normal records state update.
  const [cloudConfirmationRecords, setCloudConfirmationRecords] = useState<RecordItem[] | null>(null);
  const [frontLastLogins, setFrontLastLogins] = useState<Record<string, string>>({});
  const [editing, setEditing] = useState<RecordItem | null>(null);
  useEffect(() => {
    // 其他電腦或雲端更新 records 時，不可覆蓋正在輸入、尚未按暫存的編輯內容。
    setEditing(current => {
      if (!current) return current;
      const hasUnsavedInput = Boolean(editingInitialRef.current) && JSON.stringify(current) !== editingInitialRef.current;
      if (hasUnsavedInput) return current;
      return records.find(record => record.id === current.id) || current;
    });
  }, [records]);
  const [expiryDay, setExpiryDay] = useState(today);
  const [websitePoReminderOpen, setWebsitePoReminderOpen] = useState(false);
  const [archiveCleanupReminderOpen, setArchiveCleanupReminderOpen] = useState(false);
  const [archiveCleanupSort, setArchiveCleanupSort] = useState<{ key: string; direction: "asc" | "desc" }>({ key: "", direction: "asc" });
  const suppressArchiveCleanupReminderRef = useRef(false);
  const [printEditor, setPrintEditor] = useState<{ kind: "color"; data: RecordItem } | null>(null);
  const [colorWorkbookDownloading, setColorWorkbookDownloading] = useState(false);
  const [colorPhotoPath, setColorPhotoPath] = useState(() => typeof window === "undefined" ? DEFAULT_COLOR_PHOTO_PATH : localStorage.getItem(COLOR_PHOTO_PATH_KEY) || DEFAULT_COLOR_PHOTO_PATH);
  const [colorLayoutPath, setColorLayoutPath] = useState(() => typeof window === "undefined" ? DEFAULT_COLOR_LAYOUT_PATH : localStorage.getItem(COLOR_LAYOUT_PATH_KEY) || DEFAULT_COLOR_LAYOUT_PATH);
  const [colorPhotoFiles, setColorPhotoFiles] = useState<File[]>([]);
  const [colorLayoutFiles, setColorLayoutFiles] = useState<File[]>([]);
  const [colorPhotoFolderStatus, setColorPhotoFolderStatus] = useState("尚未選擇照片資料夾");
  const [colorLayoutFolderStatus, setColorLayoutFolderStatus] = useState("尚未選擇格局圖資料夾");
  const colorPhotoFolderRef = useRef<RememberedDirectoryHandle>();
  const colorLayoutFolderRef = useRef<RememberedDirectoryHandle>();
  const readRememberedColorFolder = async (handle: RememberedDirectoryHandle, record: RecordItem, kind: "photo" | "layout", setFiles: Dispatch<SetStateAction<File[]>>, setStatus: Dispatch<SetStateAction<string>>) => {
    setStatus(`正在比對 ${handle.name}…`);
    try { const files = await filesFromColorFolder(handle, record, kind); setFiles(files); setStatus(`已完成 ${handle.name}（找到 ${files.length} 張對應圖片）`); }
    catch (error) { console.error(error); setFiles([]); setStatus(`無法讀取 ${handle.name}，請重新授權或選擇資料夾`); }
  };
  const chooseRememberedColorFolder = async (key: "photo" | "layout", record: RecordItem, handleRef: { current: RememberedDirectoryHandle | undefined }, setFiles: Dispatch<SetStateAction<File[]>>, setStatus: Dispatch<SetStateAction<string>>) => {
    try {
      const picker = (window as Window & { showDirectoryPicker?: (options?: { mode?: "read" }) => Promise<RememberedDirectoryHandle> }).showDirectoryPicker;
      if (!picker) return alert("此版本的瀏覽器不支援記住資料夾，請使用最新版 Edge。 ");
      // 手動按鈕一定重新開啟選擇視窗；只有自動載入才沿用已記住的資料夾。
      const handle = await picker.call(window, { mode: "read" });
      handleRef.current = handle;
      await saveColorFolderHandle(key, handle);
      await readRememberedColorFolder(handle, record, key, setFiles, setStatus);
    } catch (error) {
      if (error instanceof DOMException && error.name === "AbortError") return;
      console.error(error); setStatus("資料夾授權失效，請重新選擇");
    }
  };
  useEffect(() => {
    const restore = async (key: string, handleRef: { current: RememberedDirectoryHandle | undefined }, setFiles: Dispatch<SetStateAction<File[]>>, setStatus: Dispatch<SetStateAction<string>>) => {
      try {
        const handle = await loadColorFolderHandle(key);
        if (!handle) return;
        handleRef.current = handle;
        if (await handle.queryPermission({ mode: "read" }) === "granted") setStatus(`已記住 ${handle.name}，開啟彩色表時自動比對`);
        else setStatus(`已記住 ${handle.name}，Edge 需要重新授權`);
      } catch (error) { console.error(error); }
    };
    void restore("photo", colorPhotoFolderRef, setColorPhotoFiles, setColorPhotoFolderStatus);
    void restore("layout", colorLayoutFolderRef, setColorLayoutFiles, setColorLayoutFolderStatus);
  }, []);
  useEffect(() => {
    if (!printEditor) return;
    const matchSavedFolder = async (kind: "photo" | "layout", handle: RememberedDirectoryHandle | undefined, setFiles: Dispatch<SetStateAction<File[]>>, setStatus: Dispatch<SetStateAction<string>>) => {
      if (!handle) return;
      if (await handle.queryPermission({ mode: "read" }) !== "granted") return setStatus(`已記住 ${handle.name}，Edge 需要重新授權`);
      await readRememberedColorFolder(handle, printEditor.data, kind, setFiles, setStatus);
    };
    void matchSavedFolder("photo", colorPhotoFolderRef.current, setColorPhotoFiles, setColorPhotoFolderStatus);
    void matchSavedFolder("layout", colorLayoutFolderRef.current, setColorLayoutFiles, setColorLayoutFolderStatus);
  }, [printEditor?.data.id, printEditor?.data.caseName, printEditor?.data.address]);
  useEffect(() => {
    const coordinateField = document.querySelector<HTMLElement>(".print-editor-locationMapInput");
    const coordinateInput = coordinateField?.querySelector<HTMLInputElement>("input");
    const coordinateLabel = coordinateField?.querySelector<HTMLElement>("span");
    const coordinateHelp = coordinateField?.querySelector<HTMLElement>("small");
    if (coordinateLabel) coordinateLabel.textContent = "位置座標（必填）";
    if (coordinateInput) coordinateInput.placeholder = "例如：22.97354854089914, 120.2238506558218";
    if (coordinateHelp) coordinateHelp.textContent = "請貼上「緯度, 經度」；沒有正確座標不能下載 Excel。座標會保存在此案件，下次開啟仍會顯示。";
    const requireValidCoordinatesBeforeDownload = (event: MouseEvent) => {
      const target = event.target instanceof Element ? event.target.closest(".print-editor-foot button.primary") : null;
      if (!target || !printEditor) return;
      const field = document.querySelector<HTMLElement>(".print-editor-locationMapInput");
      if (coordinatesFromInput(printEditor.data.locationMapInput)) {
        field?.classList.remove("missing-coordinate");
        field?.querySelector<HTMLInputElement>("input")?.removeAttribute("aria-invalid");
        return;
      }
      event.preventDefault();
      event.stopPropagation();
      field?.classList.add("missing-coordinate");
      const input = field?.querySelector<HTMLInputElement>("input");
      input?.setAttribute("aria-invalid", "true");
      input?.focus();
    };
    document.addEventListener("click", requireValidCoordinatesBeforeDownload, true);
    return () => document.removeEventListener("click", requireValidCoordinatesBeforeDownload, true);
  }, [printEditor]);
  const [restoreChoiceRecord, setRestoreChoiceRecord] = useState<RecordItem | null>(null);
  const [archiveChoice, setArchiveChoice] = useState<{ record: RecordItem; status: string; date: string; salesPerson: string; reason: string } | null>(null);
  const [publicUnlocked, setPublicUnlocked] = useState(false);
  const [publicAuthReady, setPublicAuthReady] = useState(() => !internalView);
  const publicLoginAttemptRef = useRef(0);
  const publicCloudVersionRef = useRef("");
  const publicVersionCheckAtRef = useRef(0);
  const publicVersionCheckBusyRef = useRef(false);
  const [publicPersonId, setPublicPersonId] = useState("");
  const [publicInventoryGroups, setPublicInventoryGroups] = useState<InventoryGroup[]>([]);
  const [publicLoginLeaderGroup, setPublicLoginLeaderGroup] = useState<InventoryGroup | null>(null);
  const [publicScope, setPublicScope] = useState<"activity" | "mine" | "all" | "archive" | "team" | "contacts">("mine");
  const [publicExpiryFilter, setPublicExpiryFilter] = useState<"all" | "15" | "30" | "archived">("all");
  const [publicQuery, setPublicQuery] = useState("");
  const selectMyFilter = (filter: typeof publicExpiryFilter) => {
    setPublicScope("mine");
    setPublicExpiryFilter(filter);
    setPublicQuery("");
  };
  const switchPublicScope = (scope: typeof publicScope) => {
    if (scope !== publicScope) setPublicQuery("");
    setPublicScope(scope);
  };
  const [publicZoom, setPublicZoom] = useState(() => typeof window !== "undefined" && window.innerWidth <= 1100 ? 50 : 100);
  const [password, setPassword] = useState("");
  const [pendingPublicRestoreId, setPendingPublicRestoreId] = useState("");
  const [publicReportHoldUntil, setPublicReportHoldUntil] = useState(0);
  const [notice, setNotice] = useState("");
  const [intakeRaw, setIntakeRaw] = useState("");
  const [intakeDrafts, setIntakeDrafts] = useState<IntakeData[]>([]);
  const [intakeDeletedIds, setIntakeDeletedIds] = useState<string[]>([]);
  const [selectedIntakeId, setSelectedIntakeId] = useState("");
  const [pptPickerOpen, setPptPickerOpen] = useState(false);
  const [pptExtraSearch, setPptExtraSearch] = useState("");
  const [pptAdHocOpen, setPptAdHocOpen] = useState(false);
  const [pptAdHocDraft, setPptAdHocDraft] = useState<RecordItem>(() => blankRecord());
  const [pptAdHocRecords, setPptAdHocRecords] = useState<RecordItem[]>([]);
  const [pptConfirmedSnapshots, setPptConfirmedSnapshots] = useState<Record<string, RecordItem>>({});
  const [pptPreviewRecord, setPptPreviewRecord] = useState<RecordItem | null>(null);
  const [pptPreviewWeekStart, setPptPreviewWeekStart] = useState("");
  const [pptShowExtras, setPptShowExtras] = useState(false);
  const [pptExtraIds, setPptExtraIds] = useState<string[]>([]);
  const [pptOrderIds, setPptOrderIds] = useState<string[]>([]);
  const [pptMergedWeeks, setPptMergedWeeks] = useState<string[]>([]);
  const [pptMergeChoice, setPptMergeChoice] = useState("");
  const [pptWeekStart, setPptWeekStart] = useState(currentPptWeek().start);
  const [pptWeekMenuOpen, setPptWeekMenuOpen] = useState(false);
  const [pptCustomStart, setPptCustomStart] = useState("");
  const [pptCustomEnd, setPptCustomEnd] = useState("");
  const [pptCustomMeeting, setPptCustomMeeting] = useState("");
  const [pptAssetPairs, setPptAssetPairs] = useState<{ key: string; label: string; gif?: File; layout?: File }[]>([]);
  const [pptDeferredOpen, setPptDeferredOpen] = useState(false);
  const pptWeekLoadedRef = useRef("");
  const pptWeekSkipSaveRef = useRef(true);
  // PPT 的「確認並鎖定」必須在同一週持久保存；不能因為重新整理或自動同步又變回未確認。
  const pptConfirmationStateKeyRef = useRef("");
  useEffect(() => { setPptCustomStart(""); setPptCustomEnd(""); setPptCustomMeeting(""); }, [pptWeekStart]);
  useEffect(() => { if (!pptPickerOpen) setPptDeferredOpen(false); }, [pptPickerOpen]);
  useEffect(() => { if (!pptPickerOpen) { setPptCustomStart(""); setPptCustomEnd(""); setPptCustomMeeting(""); setPptExtraSearch(""); setPptAdHocOpen(false); } }, [pptPickerOpen]);
  useEffect(() => {
    pptWeekSkipSaveRef.current = true;
    try {
      const all = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
      const saved = all[pptWeekStart] || {};
      if (saved.orderVersion !== PPT_ORDER_RULE_VERSION) {
        saved.orderIds = [];
        saved.orderVersion = PPT_ORDER_RULE_VERSION;
        all[pptWeekStart] = saved;
        localStorage.setItem(PPT_WEEK_SELECTIONS_KEY, JSON.stringify(all));
      }
      pptWeekLoadedRef.current = pptWeekStart;
      setPptMergedWeeks(Array.isArray(saved.mergedWeeks) ? saved.mergedWeeks : []);
      setPptExtraIds(Array.isArray(saved.extraIds) ? saved.extraIds : []);
      setPptOrderIds(Array.isArray(saved.orderIds) ? saved.orderIds : []);
      setPptAdHocRecords(Array.isArray(saved.adHocRecords) ? saved.adHocRecords : []);
      setPptConfirmedSnapshots(saved.confirmedSnapshots && typeof saved.confirmedSnapshots === "object" ? saved.confirmedSnapshots : {});
    } catch {
      pptWeekLoadedRef.current = pptWeekStart;
      setPptMergedWeeks([]); setPptExtraIds([]); setPptOrderIds([]); setPptAdHocRecords([]); setPptConfirmedSnapshots({});
    }
  }, [pptWeekStart]);
  useEffect(() => {
    if (internalView || tab === "public" || !storageReady || pptWeekLoadedRef.current !== pptWeekStart) return;
    if (pptWeekSkipSaveRef.current) { pptWeekSkipSaveRef.current = false; return; }
    try {
      const all = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
      all[pptWeekStart] = { ...all[pptWeekStart], mergedWeeks: pptMergedWeeks, extraIds: pptExtraIds, orderIds: pptOrderIds, orderVersion: PPT_ORDER_RULE_VERSION, adHocRecords: pptAdHocRecords, confirmedSnapshots: pptConfirmedSnapshots };
      localStorage.setItem(PPT_WEEK_SELECTIONS_KEY, JSON.stringify(all));
    } catch {}
  }, [storageReady, pptWeekStart, pptMergedWeeks, pptExtraIds, pptOrderIds, pptAdHocRecords, pptConfirmedSnapshots]);
  useEffect(() => {
    if (!storageReady || pptWeekStart !== "2026-08-08" || localStorage.getItem("property-desk-ppt-2026-08-17-recover-v2") === "1") return;
    const recoveredIds = records.filter(record => ["LA0060477", "LG0128613"].includes(String(record.propertyNo || "").trim())).map(record => record.id);
    if (!recoveredIds.length) return;
    try {
      const allWeeks = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
      const savedWeek = allWeeks[pptWeekStart] || {};
      const nextExtraIds = [...new Set([...(Array.isArray(savedWeek.extraIds) ? savedWeek.extraIds : []), ...recoveredIds])];
      allWeeks[pptWeekStart] = { ...savedWeek, extraIds: nextExtraIds };
      localStorage.setItem(PPT_WEEK_SELECTIONS_KEY, JSON.stringify(allWeeks));
      setPptExtraIds(previous => [...new Set([...previous, ...nextExtraIds])]);
      if (recoveredIds.length === 2) localStorage.setItem("property-desk-ppt-2026-08-17-recover-v2", "1");
    } catch {
      setPptExtraIds(previous => [...new Set([...previous, ...recoveredIds])]);
    }
  }, [storageReady, pptWeekStart, records]);
  useEffect(() => {
    if (!storageReady || pptWeekLoadedRef.current !== pptWeekStart || !pptExtraIds.length) return;
    // 手動加入的正式案件要寫進該週紀錄。這樣重新開啟後仍會出現在「本週進案」列表，可直接調整序號。
    const selected = new Set(pptExtraIds.filter(id => !id.startsWith("ppt-draft-")));
    if (!selected.size) return;
    setRecords(previous => {
      let changed = false;
      const next = previous.map(record => {
        if (!selected.has(record.id)) return record;
        const weeks = pptStoredList(record._pptExtraWeeks);
        const excludedWeeks = pptStoredList(record._pptExcludedWeeks);
        const excluded = excludedWeeks.filter((week: string) => week !== pptWeekStart);
        if (weeks.includes(pptWeekStart) && excluded.length === excludedWeeks.length) return record;
        changed = true;
        return { ...record, _pptExtraWeeks: JSON.stringify([...new Set([...weeks, pptWeekStart])]), _pptExcludedWeeks: JSON.stringify(excluded) };
      });
      return changed ? next : previous;
    });
  }, [storageReady, pptWeekStart, pptExtraIds]);
  useEffect(() => {
    if (!storageReady || pptWeekLoadedRef.current !== pptWeekStart) return;
    const stateKey = `${pptWeekStart}:${JSON.stringify(pptConfirmedSnapshots)}`;
    const previousKey = pptConfirmationStateKeyRef.current;
    // 每週第一次載入只建立基準，不可用空白狀態覆蓋雲端已鎖定的案件。
    if (!previousKey || !previousKey.startsWith(`${pptWeekStart}:`)) {
      pptConfirmationStateKeyRef.current = stateKey;
      return;
    }
    if (previousKey === stateKey) return;
    pptConfirmationStateKeyRef.current = stateKey;
    // 確認／解除確認都是明確操作：本機先寫入，再立即送雲端，不等待一般的 6 秒同步。
    cloudLocalPendingRef.current = true;
    const timer = window.setTimeout(() => { void supabasePush(true); }, 0);
    return () => window.clearTimeout(timer);
  }, [storageReady, pptWeekStart, pptConfirmedSnapshots, internalView, tab]);
  const [tourItems, setTourItems] = useState<TourItem[]>([]);
  const [tourDate, setTourDate] = useState(today());
  const [tourTitle, setTourTitle] = useState(`${displayRocDate(today()).replace(/\//g, ".")}團看`);
  const [tourModifiedAt, setTourModifiedAt] = useState("");
  const [tourHistory, setTourHistory] = useState<TourHistory[]>([]);
  const selectedIntakeRef = useRef("");
  const cloudSyncBaselineRef = useRef("");
  const cloudSyncTimerRef = useRef<number | null>(null);
  const cloudPushInFlightRef = useRef<Promise<boolean> | null>(null);
  const cloudAutoPullRef = useRef("");
  // 讀取雲端後 React 會分批套用多組 state；在合併完成前，不可把這些變化誤判成新的本機修改。
  const cloudPullGuardUntilRef = useRef(0);
  // 雲端資料合併後，僅更新本機基準，不可再把合併前的畫面回推覆蓋雲端。
  const cloudSkipNextPushRef = useRef(false);
  // 本機剛儲存、尚未寫入雲端時，不允許自動拉回舊雲端資料蓋掉內容。
  const cloudLocalPendingRef = useRef(false);
  const cloudFocusPullAtRef = useRef(0);
  const cloudRetryAfterRef = useRef(0);
  const cloudLastUploadedFingerprintRef = useRef("");
  const cloudTabIdRef = useRef(`tab-${Date.now()}-${Math.random().toString(36).slice(2)}`);
  const editingInitialRef = useRef("");
  const editingInitialIdRef = useRef("");
  useEffect(() => {
    if (!editing) {
      editingInitialRef.current = "";
      editingInitialIdRef.current = "";
      return;
    }
    const editingKey = `${editing.id}|${editing._intakeDraftId || ""}`;
    if (editingInitialIdRef.current !== editingKey) {
      editingInitialIdRef.current = editingKey;
      editingInitialRef.current = JSON.stringify(editing);
    }
  }, [editing?.id, editing?._intakeDraftId]);

  const requestCloseEditing = () => {
    if (!editing) return;
    if (editingInitialRef.current && JSON.stringify(editing) !== editingInitialRef.current) {
      temporarilySaveRecord(true);
      return;
    }
    setEditing(null);
  };

  const copyEditingFeatures = async () => {
    if (!editing) return;
    const text = [1, 2, 3, 4].map(number => `${number}.${String(editing[`feature${number}`] || "").trim()}`).join("\n");
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash("已複製特色說明1～4");
  };

  const copyLandDimensions = async () => {
    if (!editing || !/^(?:LG|LA)/i.test(String(editing.propertyNo || "").trim())) return;
    const measure = (label: string, value = "") => {
      const clean = String(value || "").trim().replace(new RegExp(`^${label}\\s*`), "").replace(/^約\s*/, "").replace(/\s*米\s*$/, "").trim();
      return clean ? `${label}約${clean}米` : label;
    };
    const text = [measure("臨路", editing.road), measure("面寬", editing.frontage), measure("深度", editing.depth)].join("/");
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash("已複製臨路面寬深度");
  };

  const copyDealData = async () => {
    if (!editing) return;
    const saved = records.find(record => record.id === editing.id);
    if (!saved) return;
    const text = [
      "【Case-File進案資料】",
      `委託書編號：${saved.propertyNo || ""}`,
      `案名：${saved.caseName || ""}`,
      `地址：${saved.address || ""}`,
      `開發業務：${saved.developer || ""}`,
    ].join("\n");
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash("已複製成交資料");
  };

  const copyEditingFileName = async () => {
    if (!editing) return;
    const text = intakeDraftEditorTitle(recordToIntake(editing));
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash("已複製檔名");
  };
  const copyMFolderRecord = async (record: RecordItem) => {
    const contractNo = (String(record.propertyNo || "").toUpperCase().match(/\b(?:EG|EA|LG|LA)[A-Z0-9-]*\b/) || [String(record.propertyNo || "").trim()])[0];
    const developer = developerFullNameText(record.developer);
    const latestPrice = String(record.reducedPrice || record.price || "").replace(/\s*萬(?:元)?\s*/g, "").trim();
    const text = ["【M夾新增物件】", `案名：${String(record.caseName || "").trim()}`, `地址：${String(record.address || "").trim()}`, `開發業務：${developer}`, `開發：${developer}`, `最新開價：${latestPrice}`, `主約編號：${contractNo}`].join("\n");
    try { await navigator.clipboard.writeText(text); }
    catch { return flash("複製失敗，請再按一次"); }
    flash("已複製M夾新增物件資料");
  };
  useEffect(() => {
    if (!editing || !records.some(record => record.id === editing.id)) return;
    const actions = document.querySelector(".record-edit-modal .modal-head-actions");
    const dealButton = actions?.querySelector("button");
    if (!actions || !dealButton) return;
    const button = document.createElement("button");
    button.type = "button";
    button.className = "record-print-button m-folder";
    button.textContent = "複製M夾";
    button.onclick = () => void copyMFolderRecord(editing);
    dealButton.insertAdjacentElement("afterend", button);
    return () => button.remove();
  }, [editing]);

  const copyEditingHeaderValue = async (value: string, label: string) => {
    const text = String(value || "");
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash(`已複製${label}`);
  };

  useEffect(() => {
    if (tab !== "active") {
      document.body.classList.remove("active-list-stuck");
      return;
    }
    let toolbarAnchor = 0;
    const updateStickyListOffsets = () => {
      const topbar = document.querySelector<HTMLElement>(".topbar");
      const nav = document.querySelector<HTMLElement>(".topbar > .nav, body > .nav");
      const toolbar = document.querySelector<HTMLElement>(".active-list-toolbar");
      const content = document.querySelector<HTMLElement>(".active-list-page");
      if (!toolbar) return;
      const headerBottom = Math.max(topbar?.getBoundingClientRect().bottom || 0, nav?.getBoundingClientRect().bottom || 0);
      const toolbarHeight = toolbar.getBoundingClientRect().height;
      if (!document.body.classList.contains("active-list-stuck")) toolbarAnchor = toolbar.getBoundingClientRect().top + window.scrollY;
      const alreadyStuck = document.body.classList.contains("active-list-stuck");
      const stickPoint = toolbarAnchor - headerBottom;
      const shouldStick = alreadyStuck ? window.scrollY > Math.max(0, stickPoint - 40) : window.scrollY >= stickPoint;
      document.documentElement.style.setProperty("--active-toolbar-top", `${Math.round(headerBottom)}px`);
      document.documentElement.style.setProperty("--active-table-top", `${Math.round(headerBottom + toolbarHeight)}px`);
      if (content) {
        const bounds = content.getBoundingClientRect();
        document.documentElement.style.setProperty("--active-list-left", `${Math.round(bounds.left)}px`);
        document.documentElement.style.setProperty("--active-list-width", `${Math.round(bounds.width)}px`);
      }
      document.body.classList.toggle("active-list-stuck", shouldStick);
      if (shouldStick) {
        const actualToolbarBottom = toolbar.getBoundingClientRect().bottom;
        document.documentElement.style.setProperty("--active-table-top", `${Math.ceil(actualToolbarBottom)}px`);
      }
    };
    const frame = requestAnimationFrame(updateStickyListOffsets);
    const observer = new ResizeObserver(updateStickyListOffsets);
    [document.querySelector(".topbar"), document.querySelector(".topbar > .nav, body > .nav"), document.querySelector(".active-list-toolbar")].forEach(element => element && observer.observe(element));
    window.addEventListener("resize", updateStickyListOffsets);
    window.addEventListener("scroll", updateStickyListOffsets, { passive: true });
    return () => { cancelAnimationFrame(frame); observer.disconnect(); window.removeEventListener("resize", updateStickyListOffsets); window.removeEventListener("scroll", updateStickyListOffsets); document.body.classList.remove("active-list-stuck"); };
  }, [tab]);

  useEffect(() => {
    const closeTopModalWithEscape = (event: KeyboardEvent) => {
      if (event.key !== "Escape") return;
      const pptPreview = document.querySelector<HTMLElement>(".ppt-slide-preview-backdrop");
      if (pptPreview?.getClientRects().length) {
        event.preventDefault();
        event.stopImmediatePropagation();
        pptPreview.querySelector<HTMLButtonElement>(".ppt-slide-preview-close")?.click();
        return;
      }
      const backdrops = [...document.querySelectorAll<HTMLElement>(".modal-backdrop, .qr-scanner-backdrop")].filter(element => {
        const style = window.getComputedStyle(element);
        return style.display !== "none" && style.visibility !== "hidden" && element.getClientRects().length > 0;
      });
      const topBackdrop = backdrops[backdrops.length - 1];
      if (!topBackdrop) return;
      event.preventDefault();
      event.stopPropagation();
      const closeButton = topBackdrop.querySelector<HTMLButtonElement>("button.close, .modal-head button[aria-label='關閉']");
      if (closeButton) closeButton.click();
      else topBackdrop.dispatchEvent(new MouseEvent("mousedown", { bubbles: true }));
    };
    window.addEventListener("keydown", closeTopModalWithEscape, true);
    return () => window.removeEventListener("keydown", closeTopModalWithEscape, true);
  }, []);

  useEffect(() => {
    if (!editing || editing._generalWebsiteDefaultsApplied === "1") return;
    const contract = contractFromNo(editing.propertyNo) || editing.contractType || "";
    if (!/一般/.test(contract)) return;
    const defaultNoneKeys = ["platform591", "price5168", "led", "goldExposure", "windowAd"];
    const defaults = Object.fromEntries(defaultNoneKeys.map(key => [`${key}None`, String(editing[key] || "").trim() ? editing[`${key}None`] || "" : "1"]));
    const nextEditing = { ...editing, ...defaults, _generalWebsiteDefaultsApplied: "1" };
    editingInitialRef.current = JSON.stringify(nextEditing);
    setEditing(nextEditing);
  }, [editing?.id, editing?.propertyNo, editing?._generalWebsiteDefaultsApplied]);

  useEffect(() => {
    try {
      const saved = localStorage.getItem(STORAGE_KEY);
      let loadedRecords: RecordItem[] = saved ? JSON.parse(saved) : [sample];
      const officialRecords = ((window as any).__PROPERTY_OFFICIAL_RECORDS__ || []) as RecordItem[]; const appRestoreMarker = "property-desk-app-restore-216-v3"; if (officialRecords.length && localStorage.getItem(appRestoreMarker) !== "1") { const keyOf = (record: RecordItem) => String(record.propertyNo || record.id || "").trim(); const merged = new Map(officialRecords.map(record => [keyOf(record), record])); loadedRecords.forEach(record => { const key = keyOf(record); if (!key) return; const base = merged.get(key) || {} as RecordItem; const next = { ...base, ...record }; if (!String(next.bookLocationDate || "").trim() && String(base.bookLocationDate || "").trim()) next.bookLocationDate = base.bookLocationDate; if (!String(next.bookLocationType || "").trim() && String(base.bookLocationType || "").trim()) next.bookLocationType = base.bookLocationType; merged.set(key, next); }); loadedRecords = [...merged.values()]; localStorage.setItem(STORAGE_KEY, JSON.stringify(loadedRecords)); localStorage.setItem(appRestoreMarker, "1"); }
      const beforeSourceFixes = JSON.stringify(loadedRecords);
      loadedRecords = ensureRequiredCaseImports(applySourceLayoutFixes(loadedRecords).map(record => normalizeRecordPings({ ...record, salesBook: record.salesBook || "製作" })));
      // 來源修正（含舊的「更新：案名」）要立即寫回，避免使用者重新進入編輯時又看到舊值。
      if (JSON.stringify(loadedRecords) !== beforeSourceFixes) localStorage.setItem(STORAGE_KEY, JSON.stringify(loadedRecords));
      const savedSettings = localStorage.getItem(SETTINGS_KEY); setSettings(s => { const old = savedSettings ? JSON.parse(savedSettings) : {}; const personnel = old.personnel || (old.staffName || old.staffId ? [{ id: newId(), name: old.staffName || "", nationalId: old.staffId || "", status: "在職" }] : []); return { ...s, ...old, supabaseUrl: old.supabaseUrl || CASE_FILE_SUPABASE_URL, supabaseKey: old.supabaseKey || CASE_FILE_SUPABASE_PUBLISHABLE_KEY, supabaseTable: old.supabaseTable === "property_app_state" || !old.supabaseTable ? CASE_FILE_SUPABASE_TABLE : old.supabaseTable, supabaseRecord: old.supabaseRecord || "main", personnel: mergeSuppliedPersonnel(personnel) }; });
      const savedCloudSession = localStorage.getItem(CLOUD_SESSION_KEY); if (savedCloudSession) setCloudSession(JSON.parse(savedCloudSession));
      const savedIntake = localStorage.getItem(INTAKE_KEY); if (savedIntake) { const saved = JSON.parse(savedIntake); const savedDrafts: IntakeData[] = saved.drafts || (saved.parsed ? [{ ...saved.parsed, raw: saved.raw || "" }] : []); const deletedIds = [...new Set([...(Array.isArray(saved.deletedIds) ? saved.deletedIds.map(String) : []), ...savedDrafts.filter(isLegacyTestIntakeDraft).map(draft => draft.id)])]; const drafts = reconcileIntakeDraftLinks(savedDrafts.filter(draft => !deletedIds.includes(draft.id)), loadedRecords); if (!localStorage.getItem(PHOTO_INTAKE_CLEANUP_KEY)) { const legacyPhotoValues = new Map(drafts.filter(draft => draft.linkedRecordId).map(draft => [draft.linkedRecordId!, new Set(Object.entries(draft.values).filter(([key, value]) => value && (key.includes("進案文件") || key.includes("當下進案文件"))).map(([, value]) => value.trim()))])); loadedRecords = loadedRecords.map(record => { const values = legacyPhotoValues.get(record.id); const current = String(record.photoInfo || "").split(/[／/]/).map(value => value.trim()).filter(Boolean); return values && current.length && current.every(value => values.has(value)) ? { ...record, photoInfo: "" } : record; }); localStorage.setItem(PHOTO_INTAKE_CLEANUP_KEY, "1"); } setIntakeDeletedIds(deletedIds); setIntakeDrafts(drafts); setSelectedIntakeId(saved.selectedId && !deletedIds.includes(saved.selectedId) ? saved.selectedId : drafts.find(draft => !draft.linkedRecordId)?.id || ""); setIntakeRaw(saved.raw || ""); }
      const savedTour = localStorage.getItem(TOUR_KEY); if (savedTour) { const tour = JSON.parse(savedTour); setTourItems(Array.isArray(tour.items) ? tour.items : []); setTourDate(tour.date || today()); setTourTitle(tour.title || `${displayRocDate(tour.date || today()).replace(/\//g, ".")}團看`); setTourModifiedAt(tour.modifiedAt || new Date().toISOString()); setTourHistory(Array.isArray(tour.history) ? tour.history : []); }
      setRecords(loadedRecords);
      setStorageReady(true);
    } catch { setRecords([sample]); }
  }, []);
  useEffect(() => { if (internalView) setTab("public"); }, [internalView]);
  useEffect(() => {
    if (!internalView || publicUnlocked) return;
    try {
      const saved = JSON.parse(localStorage.getItem("case-file-public-daily-login") || "{}");
      if (saved.date === today() && saved.personId) {
        const localPerson = settings.personnel.find(person => person.id === saved.personId);
        const nationalId = String(saved.nationalId || localPerson?.nationalId || "").trim();
        // A retained phone login still has to re-read the current cloud records.
        // Without this, a successful report remained hidden only on that phone.
        if (nationalId) setPendingPublicRestoreId(nationalId);
        else { localStorage.removeItem("case-file-public-daily-login"); setPublicAuthReady(true); }
      } else {
        localStorage.removeItem("case-file-public-daily-login");
        setPublicAuthReady(true);
      }
    } catch { localStorage.removeItem("case-file-public-daily-login"); setPublicAuthReady(true); }
  }, [internalView, publicUnlocked, settings.personnel]);
  useEffect(() => {
    if (!internalView || !publicUnlocked) return;
    const timer = window.setInterval(() => {
      try {
        const saved = JSON.parse(localStorage.getItem("case-file-public-daily-login") || "{}");
        if (saved.date !== today()) {
          localStorage.removeItem("case-file-public-daily-login");
          setPublicUnlocked(false);
          setPublicPersonId("");
        }
      } catch {
        setPublicUnlocked(false);
        setPublicPersonId("");
      }
    }, 60000);
    return () => window.clearInterval(timer);
  }, [internalView, publicUnlocked]);
  useEffect(() => {
    if (internalView) document.title = "連城內部總表 請勿外流";
  }, [internalView]);
  useEffect(() => {
    if (!records.length) return;
    const cleanupKey = "property-desk-cleanup-website-only-2026-08-07-v1";
    if (localStorage.getItem(cleanupKey) === "1") return;
    const websiteOnlyCases = ["東區德昌路優質建地", "興達港全新大地坪大面寬電梯雙車豪墅", "高雄九如商圈高投報整新四套房1樓公寓"];
    setRecords(previous => previous.map(record => {
      if (!websiteOnlyCases.some(name => String(record.caseName || "").includes(name))) return record;
      const history = recordUpdateHistory(record);
      if (!history["2026-08-07"]) return record;
      delete history["2026-08-07"];
      return { ...record, _updateHistory: JSON.stringify(history) };
    }));
    localStorage.setItem(cleanupKey, "1");
  }, [records.length]);
  useEffect(() => { if (!internalView && tab !== "public" && records.length) localStorage.setItem(STORAGE_KEY, JSON.stringify(records)); }, [records, internalView, tab]);
  // 修復舊版從團看草稿按暫存後誤塞入正式 records 的案件。
  // 具有草稿識別且仍是「尚未進案」者一律退回待處理草稿，並保留團看項目。
  useEffect(() => {
    if (!storageReady || !intakeDrafts.length) return;
    const targetedRepairKey = "property-desk-tour-draft-targeted-repair-v412";
    const targetedRepairPending = localStorage.getItem(targetedRepairKey) !== "1";
    const knownTourDraftGhosts = new Set(["EG0540838", "EG0540827"]);
    const knownGhostDrafts = targetedRepairPending ? intakeDrafts.filter(draft => knownTourDraftGhosts.has(intakeValue(draft.values, "委託主約編號").trim())) : [];
    const ghostRecords = records.filter(record => (targetedRepairPending && knownTourDraftGhosts.has(String(record.propertyNo || "").trim())) || (record._intakeDraftId && (record.status === "尚未進案" || record._notEntered === "1")));
    if (targetedRepairPending && knownGhostDrafts.length && !ghostRecords.length && !knownGhostDrafts.some(draft => draft.linkedRecordId || draft.enteredAt)) {
      // 兩筆已在待處理草稿，修復到此完成；之後使用者按「進案」不可再被退回。
      localStorage.setItem(targetedRepairKey, "1");
      return;
    }
    if (!ghostRecords.length && !knownGhostDrafts.some(draft => draft.linkedRecordId || draft.enteredAt)) return;
    const ghostIds = new Set(ghostRecords.map(record => record.id));
    const ghostDraftIds = new Set(ghostRecords.map(record => String(record._intakeDraftId || "")).filter(Boolean));
    const ghostPropertyNos = new Set([...knownTourDraftGhosts, ...ghostRecords.map(record => String(record.propertyNo || "").trim()).filter(Boolean)]);
    setRecords(previous => previous.filter(record => !ghostIds.has(record.id)));
    setIntakeDrafts(previous => {
      const repaired = previous.map(draft => ghostDraftIds.has(draft.id) || ghostPropertyNos.has(intakeValue(draft.values, "委託主約編號").trim()) || (draft.linkedRecordId && ghostIds.has(draft.linkedRecordId)) ? { ...draft, linkedRecordId: undefined, enteredAt: undefined } : draft);
      const existingNos = new Set(repaired.map(draft => intakeValue(draft.values, "委託主約編號").trim()));
      const missing = ghostRecords.filter(record => !existingNos.has(String(record.propertyNo || "").trim())).map(record => ({ ...recordToIntake(record), linkedRecordId: undefined, enteredAt: undefined }));
      return [...missing, ...repaired];
    });
    const allGhostDraftIds = new Set([...ghostDraftIds, ...knownGhostDrafts.map(draft => draft.id)]);
    setTourItems(previous => previous.map(item => allGhostDraftIds.has(String(item.data?._intakeDraftId || "")) || knownTourDraftGhosts.has(String(item.data?.propertyNo || "").trim()) ? { ...item, recordId: undefined, temporary: true, data: { ...item.data, reportDate: "", status: "尚未進案", _notEntered: "1" } } : item));
    if (targetedRepairPending && (knownGhostDrafts.length || ghostRecords.some(record => knownTourDraftGhosts.has(String(record.propertyNo || "").trim())))) localStorage.setItem(targetedRepairKey, "1");
  }, [storageReady, records, intakeDrafts]);
  // 正式進案日與業務交件日分開：進案統計沿用 reportDate，
  // 每日動態則顯示在助理實際按下正式進案的日期。
  useEffect(() => {
    if (!storageReady || !intakeDrafts.length) return;
    const enteredAtByRecord = new Map(intakeDrafts.filter(draft => draft.linkedRecordId && draft.enteredAt).map(draft => [draft.linkedRecordId!, draft.enteredAt!]));
    setRecords(previous => {
      let changed = false;
      const next = previous.map(record => {
        if (record._dailyAddedAt) return record;
        const enteredAt = enteredAtByRecord.get(record.id);
        if (!enteredAt) return record;
        changed = true;
        return { ...record, _dailyAddedAt: enteredAt };
      });
      return changed ? next : previous;
    });
  }, [storageReady, intakeDrafts]);
  useEffect(() => {
    const syncAcrossTabs = (event: StorageEvent) => {
      if (event.key === STORAGE_KEY && event.newValue) {
        try {
          const incoming = applySourceLayoutFixes(JSON.parse(event.newValue)).map(normalizeRecordPings);
          setRecords(incoming);
        } catch {}
      }
      if (event.key === SETTINGS_KEY && event.newValue) {
        try { const next = JSON.parse(event.newValue); setSettings(previous => ({ ...previous, ...next, personnel: mergeSuppliedPersonnel(next.personnel || previous.personnel) })); } catch {}
      }
    };
    window.addEventListener("storage", syncAcrossTabs);
    return () => window.removeEventListener("storage", syncAcrossTabs);
  }, []);
  // 先完成本機設定讀取，才允許寫回；避免匯入後被初始空白人員覆蓋。
  useEffect(() => { if (!internalView && tab !== "public" && storageReady) localStorage.setItem(SETTINGS_KEY, JSON.stringify(settings)); }, [settings, storageReady, internalView, tab]);
  // 等草稿讀取完成後才寫回，避免剛開新版本時用初始空白內容覆寫舊草稿。
  useEffect(() => { if (!internalView && tab !== "public" && storageReady) localStorage.setItem(INTAKE_KEY, JSON.stringify({ raw: intakeRaw, drafts: intakeDrafts, deletedIds: intakeDeletedIds, selectedId: selectedIntakeId })); }, [intakeRaw, intakeDrafts, intakeDeletedIds, selectedIntakeId, storageReady, internalView, tab]);
  useEffect(() => { if (!internalView && tab !== "public") localStorage.setItem(TOUR_KEY, JSON.stringify({ date: tourDate, title: tourTitle, items: tourItems, modifiedAt: tourModifiedAt, history: tourHistory })); }, [tourDate, tourTitle, tourItems, tourModifiedAt, tourHistory, internalView, tab]);
  // V181 起保留完成團看歷史；先把舊資料中已有團看日期、但當時尚未建立歷史的案件補成可查看列表。
  useEffect(() => {
    if (!storageReady) return;
    const byDate = new Map<string, TourItem[]>();
    records.filter(record => String(record.groupViewDate || "").trim()).forEach(record => {
      const date = normalizeDateInput(record.groupViewDate || ""); if (!date) return;
      const list = byDate.get(date) || []; list.push({ id: `history-${date}-${record.id}`, recordId: record.id, sequence: String(list.length + 1), data: { ...record } }); byDate.set(date, list);
    });
    if (!byDate.size) return;
    setTourHistory(previous => {
      const known = new Set(previous.map(item => item.date));
      const recovered = [...byDate.entries()].filter(([date]) => !known.has(date)).map(([date, items]) => ({ id: `recovered-${date}`, date, title: `${displayRocDate(date).replace(/\//g, ".")}團看`, items, completedAt: date }));
      return recovered.length ? [...recovered, ...previous].sort((a, b) => String(b.date).localeCompare(String(a.date))) : previous;
    });
  }, [storageReady, records]);
  // 115/8/12 已完成團看的五筆，補回當時路線快照。前兩筆雖已不在現有委託中，歷史仍須可重新列印。
  useEffect(() => {
    if (!storageReady) return;
    const date = "2026-08-12";
    const seeds = [
      { propertyNo: "", caseName: "【永康區】中正二街 地坪近百坪甲工廠房", address: "台南市永康區中正二街172號", developer: "陳帝元", price: "3188" },
      { propertyNo: "", caseName: "永康四維商圈｜低總價樓中樓四房", address: "台南市永康區四維街37號五樓之2", developer: "謝馨儀、張小曼", price: "588" },
      { propertyNo: "EG0507746", caseName: "東區復興學區整新四套房車墅", address: "台南市東區富農街一段188巷40號", developer: "陳珮菁", price: "1788" },
      { propertyNo: "EG0540823", caseName: "東區仁和新世界整新明亮通風三房", address: "台南市東區仁和路79號6樓之3", developer: "柯育婷、蔡宇育", price: "786" },
      { propertyNo: "EG0522899", caseName: "東門圓環一樓套房＋平車", address: "台南市東區東門路一段84號之13", developer: "張小曼", price: "298" },
    ];
    setTourHistory(previous => {
      const existing = previous.find(item => normalizeDateInput(item.date) === date);
      const items = seeds.map((seed, index) => {
        const current = records.find(record => (seed.propertyNo && String(record.propertyNo || "") === seed.propertyNo) || String(record.address || "") === seed.address || String(record.caseName || "") === seed.caseName);
        const prior = existing?.items.find(item => String(item.data.address || "") === seed.address || String(item.data.caseName || "") === seed.caseName);
        const activeSaved = tourItems.find(item => String(item.data.address || "") === seed.address || String(item.data.caseName || "") === seed.caseName);
        const intakeDraft = intakeDrafts.find(draft => String(intakeValue(draft.values, "物件(完整)地址") || "") === seed.address || String(intakeValue(draft.values, "案名") || "") === seed.caseName);
        const draftData = intakeDraft ? intakeToRecord(intakeDraft) : undefined;
        // 進案草稿是歷史團看的完整資料來源，必須覆蓋先前已存下來的空白歷史版本。
        const data = draftData || activeSaved?.data || current || prior?.data || ({ id: `history-1150812-${index + 1}`, status: "委託中", ...seed } as RecordItem);
        return { id: `history-${date}-${index + 1}`, recordId: current?.id || prior?.recordId || activeSaved?.recordId || intakeDraft?.linkedRecordId, sequence: String(index + 1), data: { ...seed, ...data, _tourHistorySnapshot: "1" } } as TourItem;
      });
      const entry: TourHistory = { id: existing?.id || "recovered-2026-08-12", date, title: "115.08.12團看", items, completedAt: existing?.completedAt || date };
      const unchanged = existing && existing.items.length === 5 && existing.items.every((item, index) => item.data.caseName === seeds[index]?.caseName && Object.keys(item.data || {}).length > 45);
      return unchanged ? previous : [entry, ...previous.filter(item => normalizeDateInput(item.date) !== date)].sort((a, b) => String(b.date).localeCompare(String(a.date)));
    });
  }, [storageReady, records, intakeDrafts, tourItems]);

  const recordsForView = (internalView || tab === "public") && publicUnlocked && publicRecords.length ? publicRecords : records;
  const archived = useMemo(() => sortArchivedRecords(recordsForView.filter(r => !isActiveCommission(r))), [recordsForView]);
  const active = useMemo(() => recordsForView.filter(isActiveCommission), [recordsForView]);
  const bookReviewCycleStart = normalizeDateInput(settings.bookReviewCurrentDate || "") || "2026-07-30";
  const bookReviewDueCount = today() >= bookReviewCycleStart ? active.filter(record => {
    const confirmedDate = normalizeDateInput(record._bookReviewAt || record.bookLocationDate || "");
    return !confirmedDate || confirmedDate < bookReviewCycleStart;
  }).length : 0;
  const latestRecordModifiedAt = records.reduce((latest, record) => {
    const candidate = String(record.lastModifiedAt || record.caseNameNoteModifiedAt || record.reducedPriceModifiedAt || "");
    if (!candidate || Number.isNaN(new Date(candidate).getTime())) return latest;
    return !latest || new Date(candidate).getTime() > new Date(latest).getTime() ? candidate : latest;
  }, "");
  const latestDraftModifiedAt = intakeDrafts.reduce((latest, draft) => {
    const candidate = String(draft.modifiedAt || draft.createdAt || "");
    if (!candidate || Number.isNaN(new Date(candidate).getTime())) return latest;
    return !latest || new Date(candidate).getTime() > new Date(latest).getTime() ? candidate : latest;
  }, "");
  const latestModifiedAt = [latestRecordModifiedAt, latestDraftModifiedAt, tourModifiedAt].filter(Boolean).reduce((latest, candidate) => !latest || new Date(candidate).getTime() > new Date(latest).getTime() ? candidate : latest, "");
  const localCloudChangesPending = Boolean(latestModifiedAt && (!cloudLastUploadAt || Date.parse(latestModifiedAt) > Date.parse(cloudLastUploadAt)));
  const cloudUpdateAvailable = Boolean(cloudRemoteUpdateAt && (!cloudLastUploadAt || Date.parse(cloudRemoteUpdateAt) > Date.parse(cloudLastUploadAt) + 500));
  const cloudUploadStatus = !cloudSession?.accessToken ? "未登入" : cloudUploadState === "failed" ? "上傳失敗" : cloudUploadState === "uploading" ? "上傳中" : cloudUploadState === "complete" ? "上傳完成" : localCloudChangesPending ? "待同步" : "上傳完成";
  const showingFollowUpRecords = active.filter(record => record.showingFollowUp === "暫停帶看／等待業務回覆");
  useEffect(() => {
    const dueToday = showingFollowUpRecords.filter(record => normalizeDateInput(record.showingFollowUpDueDate || "") === today());
    const reminderKey = `property-desk-showing-follow-up-${today()}`;
    if (!dueToday.length || localStorage.getItem(reminderKey) === "1") return;
    localStorage.setItem(reminderKey, "1");
    setTimeout(() => alert(`今日有 ${dueToday.length} 筆帶看追蹤到期：\n${dueToday.map(record => record.caseName || record.propertyNo).join("\n")}`), 100);
  }, [showingFollowUpRecords.map(record => `${record.id}:${record.showingFollowUpDueDate}`).join("|")]);
  const controlledKeyCount = new Set(records.map(record => String(record.key || "").match(/公司\s*[#＃]?\s*(\d+)/)?.[1]).filter(Boolean)).size;
  const pendingArchiveCleanup = archived.map(record => ({ record, tasks: archiveCleanupTasks(record).filter(task => !archiveCleanupTaskIsDone(record, task.key)) })).filter(item => item.record.archived && item.tasks.length > 0);
  const pendingArchiveBookGroups = () => {
    const pending = pendingArchiveCleanup.filter(item => item.tasks.some(task => task.key === "bookDownDate"));
    const groups = new Map<string, RecordItem[]>();
    pending.forEach(({ record }) => {
      const area = String(record.area || "未填地區").trim() || "未填地區";
      groups.set(area, [...(groups.get(area) || []), record]);
    });
    return { pending, groups: [...groups.entries()].sort(([a], [b]) => a.localeCompare(b, "zh-Hant")).map(([area, records]) => ({ area, records: records.sort((a, b) => String(a.archived || "").localeCompare(String(b.archived || "")) || String(a.caseName || "").localeCompare(String(b.caseName || ""), "zh-Hant")) })) };
  };
  const copyPendingArchiveBookList = async () => {
    const { pending, groups } = pendingArchiveBookGroups();
    if (!pending.length) return flash("目前沒有物件本／旁5尚未下架的案件");
    const rowOf = (record: RecordItem) => [
      `${displayRocDate(record.archived || record._archiveActionDate || "")} ${archiveStatusOf(record)}`.trim(),
      stripRestoredDisplay(record.caseName) || "未命名案件",
      record.address || "未填寫地址",
      `${displayRocDate(record.bookLocationDate || "")}${String(record.bookLocationType || "").trim()}` || "未填",
    ];
    const text = groups.map(group => [`【${group.area}】`, ...group.records.map(record => rowOf(record).join("\t"))].join("\n")).join("\n");
    const html = `<table style="border-collapse:collapse;table-layout:auto"><tbody>${groups.map(group => `<tr><td colspan="4" style="border:1px solid #222;padding:4px 8px;font-weight:700;white-space:nowrap">【${escapeArchiveTableHtml(group.area)}】</td></tr>${group.records.map(record => `<tr>${rowOf(record).map(value => `<td style="border:1px solid #222;padding:4px 8px;white-space:nowrap">${escapeArchiveTableHtml(value)}</td>`).join("")}</tr>`).join("")}`).join("")}</tbody></table>`;
    const host = document.createElement("div");
    host.contentEditable = "true";
    host.style.position = "fixed";
    host.style.left = "-10000px";
    host.style.top = "0";
    host.innerHTML = html;
    document.body.appendChild(host);
    const selection = window.getSelection();
    const range = document.createRange();
    range.selectNodeContents(host);
    selection?.removeAllRanges();
    selection?.addRange(range);
    let copied = false;
    try { copied = document.execCommand("copy"); } catch { copied = false; }
    selection?.removeAllRanges();
    host.remove();
    if (!copied) {
      try { await navigator.clipboard.writeText(text); copied = true; } catch { copied = false; }
    }
    flash(copied ? `已複製 ${pending.length} 筆表格，可直接貼到 Word` : "複製失敗，請再點一次");
  };
  const copyArchiveCaseName = async (record: RecordItem) => {
    const caseName = stripRestoredDisplay(record.caseName) || "未命名案件";
    try { await navigator.clipboard.writeText(caseName); }
    catch { const textarea = document.createElement("textarea"); textarea.value = caseName; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash("已複製案名");
  };
  const copyArchiveAddressDetail = async (record: RecordItem) => {
    const fullAddress = String(record.address || "").trim();
    let detail = fullAddress.replace(/^[^縣市]{2,3}[縣市]/, "");
    const area = String(record.area || "").trim();
    if (area && detail.startsWith(area)) detail = detail.slice(area.length);
    else detail = detail.replace(/^.{1,6}(?:區|鄉|鎮)/, "").replace(/^.{1,5}市/, "");
    detail = detail.trim() || fullAddress || "未填寫地址";
    try { await navigator.clipboard.writeText(detail); }
    catch { const textarea = document.createElement("textarea"); textarea.value = detail; textarea.style.position = "fixed"; textarea.style.opacity = "0"; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    flash(`已複製地址：${detail}`);
  };
  const toggleArchiveCleanupSort = (key: string) => setArchiveCleanupSort(previous => previous.key === key ? { key, direction: previous.direction === "asc" ? "desc" : "asc" } : { key, direction: "asc" });
  const sortedPendingArchiveCleanup = [...pendingArchiveCleanup].sort((a, b) => {
    if (!archiveCleanupSort.key) return 0;
    const key = archiveCleanupSort.key;
    if (key === "case") {
      const compared = String(a.record.caseName || a.record.propertyNo || "").localeCompare(String(b.record.caseName || b.record.propertyNo || ""), "zh-Hant");
      return archiveCleanupSort.direction === "asc" ? compared : -compared;
    }
    const taskRank = (record: RecordItem) => {
      const applicable = archiveCleanupTasks(record).some(task => task.key === key);
      if (!applicable) return 2; // 「—」不參與完成狀態排序，固定留在最後。
      return archiveCleanupTaskIsDone(record, key) ? 1 : 0;
    };
    const aRank = taskRank(a.record);
    const bRank = taskRank(b.record);
    if (aRank === 2 || bRank === 2) return aRank === bRank ? 0 : aRank === 2 ? 1 : -1;
    const compared = aRank - bRank;
    if (compared) return archiveCleanupSort.direction === "asc" ? compared : -compared;
    return String(a.record.caseName || a.record.propertyNo || "").localeCompare(String(b.record.caseName || b.record.propertyNo || ""), "zh-Hant");
  });
  const archiveCleanupHeader = (key: string, label: string) => key === "bookDownDate"
    ? <th className="archive-cleanup-sort-header archive-cleanup-copy-header" title="點一下依此欄排序" onClick={() => toggleArchiveCleanupSort(key)}><span>{label}<b>{archiveCleanupSort.key === key ? archiveCleanupSort.direction === "asc" ? " ↑" : " ↓" : " ↕"}</b></span><button type="button" className="archive-cleanup-copy-action" title="複製日期、下架原因、案名、地址表格" onClick={event => { event.stopPropagation(); void copyPendingArchiveBookList(); }}>複製表格 ⧉</button></th>
    : <th className={`archive-cleanup-sort-header${key === "houseinforDownDate" ? " archive-cleanup-houseinfor-header" : ""}`} onClick={() => toggleArchiveCleanupSort(key)}>{key === "houseinforDownDate" ? <><span>HOUSE</span><span>INFOR</span></> : label}<b>{archiveCleanupSort.key === key ? archiveCleanupSort.direction === "asc" ? " ↑" : " ↓" : " ↕"}</b></th>;
  useEffect(() => { if (suppressArchiveCleanupReminderRef.current) { suppressArchiveCleanupReminderRef.current = false; setArchiveCleanupReminderOpen(false); return; } if (pendingArchiveCleanup.length) setArchiveCleanupReminderOpen(true); else setArchiveCleanupReminderOpen(false); }, [pendingArchiveCleanup.map(item => `${item.record.id}:${item.tasks.map(task => task.key).join(",")}`).join("|")]);
  const missingDataOf = (record: RecordItem) => [!record.bookLocationDate ? "物件本日期" : "", (!record.salesBookDate || !record.salesBook) ? "銷售本" : "", (!record.photoInfo && !record.photos?.length) ? "照片" : ""].filter(Boolean);
  const missingDataRecords = active.filter(record => missingDataOf(record).length > 0);
  useEffect(() => { if (!missingDataRecords.length) return; const date = today(); if (localStorage.getItem(MISSING_REMINDER_DATE_KEY) !== date) { localStorage.setItem(MISSING_REMINDER_DATE_KEY, date); setMissingDataReminderOpen(true); } }, [missingDataRecords.map(record => `${record.id}:${missingDataOf(record).join(",")}`).join("|")]);
  const websiteFieldMap: Record<string, string> = { platform591: "591", price5168: "5168", led: "LED", goldExposure: "黃金曝光", windowAd: "櫥窗（專）", homeWeb: "我家網", houseinfor: "HOUSE INFOR", yes319: "YES319" };
  const isExclusiveRecord = (record: RecordItem) => /專/.test(contractFromNo(record.propertyNo) || record.contractType || "");
  const exclusiveWebsiteKeys = ["platform591", "price5168", "led", "goldExposure", "windowAd"];
  const generalWebsiteKeys = ["homeWeb", "houseinfor", "yes319"];
  const allWebsiteKeys = [...exclusiveWebsiteKeys, ...generalWebsiteKeys];
  const requiredWebsiteKeys = (record: RecordItem) => isExclusiveRecord(record) ? allWebsiteKeys : generalWebsiteKeys;
  const isWebsiteMissing = (record: RecordItem, key: string) => record.bookLocationType !== "旁5" && record[`${key}None`] !== "1" && (isExclusiveRecord(record) ? allWebsiteKeys.includes(key) : generalWebsiteKeys.includes(key)) && !String(record[key] || "").trim();
  const daysSinceReport = (record: RecordItem) => { const date = normalizeDateInput(record.reportDate || ""); if (!date) return 0; return Math.floor((new Date(`${today()}T00:00:00`).getTime() - new Date(`${date}T00:00:00`).getTime()) / 86400000); };
  const overduePoRecords = active.map(record => ({ record, missing: requiredWebsiteKeys(record).filter(key => isWebsiteMissing(record, key)) })).filter(item => daysSinceReport(item.record) > 14 && item.missing.length > 0);
  useEffect(() => { if (overduePoRecords.length) setWebsitePoReminderOpen(true); else setWebsitePoReminderOpen(false); }, [overduePoRecords.map(item => `${item.record.id}:${item.missing.join(",")}`).join("|")]);
  const websiteExpiryRecords = active.flatMap(record => record.bookLocationType === "旁5" ? [] : [
    ["591", "platform591", record.platform591Expiry], ["5168", "price5168", record.price5168Expiry], ["黃金曝光", "goldExposure", record.goldExposureExpiry],
  ].filter((entry): entry is [string, string, string] => record[`${entry[1]}None`] !== "1" && Boolean(entry[2]) && normalizeDateInput(entry[2]) < today()).map(([site, , date]) => ({ record, site, date })));
  const systemExpiryReminders = [
    { label: "591", date: normalizeDateInput(settings.expiry591 || ""), leadDays: 1 },
    { label: "5168", date: normalizeDateInput(settings.expiry5168 || ""), leadDays: 1 },
    { label: "經紀人", date: normalizeDateInput(settings.brokerExpiry || ""), leadDays: 30 },
  ].filter(item => validDate(item.date) && item.date <= addDaysIso(today(), item.leadDays));
  useEffect(() => {
    if (internalView || tab === "public") return;
    const refreshDay = () => setExpiryDay(today());
    refreshDay();
    const timer = window.setInterval(refreshDay, 30000);
    window.addEventListener("focus", refreshDay);
    return () => { window.clearInterval(timer); window.removeEventListener("focus", refreshDay); };
  }, [internalView, tab]);
  const expiredUnarchived = useMemo(() => records.filter(r => isCommissioned(r) && isExpired(r)), [records, expiryDay]);
  useEffect(() => {
    if (!storageReady || internalView || tab === "public" || !expiredUnarchived.length) return;
    const cleanupKeys = ["housingDownDate", "bookDownDate", "salesBookDownDate", ...archiveWebsiteTasks.map(([field]) => `${field}DownDate`)];
    const expiredIds = new Set(expiredUnarchived.map(record => record.id));
    const modifiedAt = new Date().toISOString();
    setRecords(previous => previous.map(record => {
      if (!expiredIds.has(record.id) || !isCommissioned(record) || !isExpired(record)) return record;
      const archiveDate = nextDate(record.entrustEnd);
      return logDailyArchive(Object.assign({}, record, {
        status: "到期下架",
        archived: archiveDate,
        archiveReason: "",
        _archiveActionDate: archiveDate,
        _archiveStatus: "到期下架",
        lastModifiedAt: modifiedAt,
        ...Object.fromEntries(cleanupKeys.map(key => [key, ""])),
      }));
    }));
    flash(`已自動到期下架 ${expiredUnarchived.length} 筆，並發布每日物件動態`);
  }, [storageReady, internalView, tab, expiryDay, expiredUnarchived.map(record => record.id).join("|")]);
  const matchesAdvancedFilter = (r: RecordItem) => {
    const f = advancedFilter;
    const includes = (key: string, value = r[key] || "") => !f[key] || String(value).toLowerCase().includes(f[key].toLowerCase());
    const layout = String(r.layout || "");
    const floor = String(r.currentFloor || r.floor || "").replace(/[～〜]/g, "~");
    const floorMatch = !f.floor || new RegExp(`(^|\\D)${f.floor.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}(?=\\D|$)`).test(floor);
    const parkingMatch = !f.parking || String(r.parking || [r.parkingType, r.parkingMethod, r.parkingOwnership].join("／")).includes(f.parking);
    const websiteMatch = Object.keys(websiteFieldMap).every(key => !f[key] || (f[key] === "filled" ? !!String(r[key] || "").trim() && !/^(無|旁5)$/i.test(String(r[key] || "").trim()) : !String(r[key] || "").trim() || /^(無|旁5)$/i.test(String(r[key] || "").trim())));
    const photoMatch = !f.photoInfo || (f.photoInfo === "filled" ? !!(String(r.photoInfo || "").trim() || r.photos?.length) : !(String(r.photoInfo || "").trim() || r.photos?.length));
    return includes("propertyNo") && includes("caseName") && includes("address") && (!f.type || typeShort(r.type) === f.type) && includes("direction") && includes("zoning") && includes("developer") && includes("key") && includes("currentState") && includes("salesBook") && (!f.rooms || new RegExp(`${f.rooms}\\s*房`).test(layout)) && (!f.halls || new RegExp(`${f.halls}\\s*廳`).test(layout)) && (!f.baths || new RegExp(`${f.baths}\\s*衛`).test(layout)) && floorMatch && parkingMatch && photoMatch && websiteMatch && filterDateInRange(r.entrustStart, f.entrustStartFrom, f.entrustStartTo) && filterDateInRange(r.entrustEnd, f.entrustEndFrom, f.entrustEndTo) && filterDateInRange(r.reportDate, f.reportFrom, f.reportTo) && filterDateInRange(r.updateDate, f.updateFrom, f.updateTo) && filterDateInRange(r.groupViewDate, f.groupFrom, f.groupTo) && filterDateInRange(r.bookLocationDate, f.bookFrom, f.bookTo) && filterDateInRange(r.salesBookDate, f.salesFrom, f.salesTo) && filterInRange(r.price, f.priceFrom, f.priceTo, true) && filterInRange(ageOf(r), f.ageFrom, f.ageTo) && filterInRange(r.indoorPing, f.indoorFrom, f.indoorTo) && filterInRange(r.landPing, f.landFrom, f.landTo) && filterInRange(r.buildingPing, f.buildingFrom, f.buildingTo) && filterInRange(r.road, f.roadFrom, f.roadTo) && filterInRange(r.frontage, f.frontageFrom, f.frontageTo) && filterInRange(r.depth, f.depthFrom, f.depthTo);
  };
  const currentListQuery = tab === "archive" ? archiveQuery : query;
  const currentListTerms = currentListQuery.trim().toLowerCase().split(/\s+/).filter(Boolean);
  const matchesCurrentListQuery = (record: RecordItem) => {
    const searchable = [record.propertyNo, record.area, record.caseName, record.address, record.developer, record.key].join(" ").toLowerCase();
    return currentListTerms.every(term => searchable.includes(term));
  };
  const advancedSourceRecords = advancedFilter.sourceArchive === "1"
    ? advancedFilter.sourceActive === "1" ? [...sortActiveRecords(active), ...archived] : archived
    : sortActiveRecords(active);
  const shown = (tab === "archive" ? archived : advancedSourceRecords).filter(r => (!showingFollowUpOnly || tab !== "active" || r.showingFollowUp === "暫停帶看／等待業務回覆") && (!websiteFilter || tab === "archive" || (websiteFilter === "missing_sales_book_date" ? !r.salesBookDate : websiteFilter === "missing_book_location_date" ? !r.bookLocationDate : websiteFilter === "missing_photo_info" ? (!r.photoInfo && !r.photos?.length) : websiteFilter === "all" ? requiredWebsiteKeys(r).some(key => isWebsiteMissing(r, key)) : isWebsiteMissing(r, websiteFilter))) && (tab !== "active" || matchesAdvancedFilter(r)) && matchesCurrentListQuery(r));
  const defaultSelectedPptWeek = pptWeekOf(pptWeekStart);
  const selectedPptWeek = {
    start: normalizeDateInput(pptCustomStart) || defaultSelectedPptWeek.start,
    end: normalizeDateInput(pptCustomEnd) || defaultSelectedPptWeek.end,
    meeting: normalizeDateInput(pptCustomMeeting) || defaultSelectedPptWeek.meeting,
  };
  // 當期週報標題維持完整的星期六至星期五；實際進案名單只抓到今天。
  const selectedPptIntakeWeek = {
    ...selectedPptWeek,
    end: selectedPptWeek.start <= today() && today() < selectedPptWeek.end ? today() : selectedPptWeek.end,
  };
  const resetPptCustomWeek = () => { setPptCustomStart(""); setPptCustomEnd(""); setPptCustomMeeting(""); };
  const pptCurrentStart = currentPptWeek().start;
  const standardPptWeeks = Array.from({ length: 24 }, (_, index) => addDaysIso(pptCurrentStart, index * -7));
  const pptWeekOptions = [...new Set([...standardPptWeeks, ...records.flatMap(record => [normalizeDateInput(record.reportDate || ""), ...pptStoredList(record._pptExtraWeeks)]).filter(date => /^\d{4}-\d{2}-\d{2}$/.test(date)).map(date => pptWeekOf(date).start).filter(start => start <= pptCurrentStart)])].sort((a, b) => b.localeCompare(a));
  const pptDraftRecords = intakeDrafts.filter(draft => !draft.linkedRecordId).map(draft => ({ ...intakeToRecord(draft), id: `ppt-draft-${draft.id}`, reportDate: "", status: "尚未進案", _intakeDraftId: draft.id, _notEntered: "1" }));
  const mergedWeekStarts = [...new Set(pptMergedWeeks)].filter(start => /^\d{4}-\d{2}-\d{2}$/.test(start) && start < selectedPptWeek.start);
  const mergedWeekData = (() => { try { return JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}"); } catch { return {}; } })();
  const mergedWeekRecords = mergedWeekStarts.flatMap(start => {
    const saved = mergedWeekData[start] || {};
    const extraIds: string[] = Array.isArray(saved.extraIds) ? saved.extraIds : [];
    return [
      ...records.filter(record => (belongsToPptWeek(record, pptWeekOf(start)) || extraIds.includes(record.id)) && (extraIds.includes(record.id) || !excludedFromPptWeek(record, start))),
      ...pptDraftRecords.filter(record => extraIds.includes(record.id)),
      ...(Array.isArray(saved.adHocRecords) ? saved.adHocRecords : []),
    ].filter(record => !excludedFromPptWeek(record, selectedPptWeek.start)).map(record => ({ ...record, _meetingMergedFrom: start }));
  }) as RecordItem[];
  const pptMeetingTitle = "開會進案報告順序 請同仁準備";
  const meetingSourceLabel = (record: RecordItem) => {
    if (!mergedWeekStarts.length) return "";
    if (isMeetingChange(record)) return "異動回報：" + (record.status || "已封存");
    const source = mergedWeekRecords.find(item => item.id === record.id || (!!record.propertyNo && item.propertyNo === record.propertyNo));
    return source ? displayRocDate(pptWeekOf(source._meetingMergedFrom).meeting) + " 延至本週" : "本週新增";
  };
  const isRequiredAug17PptRecord = (record: RecordItem) => selectedPptWeek.meeting === "2026-08-17" && (
    ["LA0060477", "LG0128613"].includes(String(record.propertyNo || "").trim()) ||
    /大內9甲臨路農地|柳營(?:十一|11)米大面寬乙種工業地/.test(String(record.caseName || ""))
  );
  // 紅框選案列表、產生圖片與下載 PPT 必須共用同一批案件。
  // 除了本週正式進案，也直接列出「＋加入物件」選到的進案草稿與「＋尚未填寫表單案件」。
  const weeklyPptRecords = sortPptRecords(uniqueMeetingRecords([
    ...records.filter(record => {
      const required = isRequiredAug17PptRecord(record);
      const manuallyAdded = pptExtraIds.includes(record.id);
      return (belongsToPptWeek(record, selectedPptIntakeWeek) || manuallyAdded || required) && (manuallyAdded || required || !excludedFromPptWeek(record, selectedPptWeek.start));
    }),
    ...pptDraftRecords.filter(record => pptExtraIds.includes(record.id) || isRequiredAug17PptRecord(record)),
    ...pptAdHocRecords,
    ...mergedWeekRecords,
  ])).sort((a, b) => mergedWeekStarts.length ? Number(isMeetingChange(a)) - Number(isMeetingChange(b)) : 0);
  const deferredPptRecords = sortPptRecords(records.filter(record => belongsToPptWeek(record, selectedPptIntakeWeek) && excludedFromPptWeek(record, selectedPptWeek.start) && !pptExtraIds.includes(record.id)));
  const pptExtraCandidates = [...records.filter(record => !belongsToPptWeek(record, selectedPptIntakeWeek)), ...pptDraftRecords].filter(record => [record.caseName, record.address].join(" ").toLowerCase().includes(pptExtraSearch.trim().toLowerCase()));
  const selectedPptBaseRecords = (() => {
    const standard = weeklyPptRecords;
    const position = new Map(pptOrderIds.map((id, index) => [id, index]));
    return standard.slice().sort((a, b) => (mergedWeekStarts.length ? Number(isMeetingChange(a)) - Number(isMeetingChange(b)) : 0) || (position.get(a.id) ?? Number.MAX_SAFE_INTEGER) - (position.get(b.id) ?? Number.MAX_SAFE_INTEGER));
  })();
  const selectedPptRecords = selectedPptBaseRecords.map(record => mergedWeekStarts.length ? { ...pptConfirmedSnapshots[record.id], ...record } : pptConfirmedSnapshots[record.id] || record);
  const pendingPptConfirmCount = selectedPptBaseRecords.filter(record => !pptConfirmedSnapshots[record.id]).length;
  const normalizePptAssetText = (value = "") => String(value || "").normalize("NFKC").toLowerCase().replace(/\.(?:gif|jpe?g)$/i, "").replace(/^ppt[\s_\-－]*/i, "").replace(/[^\p{L}\p{N}]/gu, "");
  const pptAssetPairForRecord = (record: RecordItem) => {
    const caseName = normalizePptAssetText(record.caseName);
    const propertyNo = normalizePptAssetText(record.propertyNo);
    const address = String(record.address || "").normalize("NFKC").replace(/臺/g, "台");
    const addressAfterDistrict = normalizePptAssetText(address.replace(/^.*[區鄉鎮市]/, ""));
    // 支援「地區-案名-地址-開發人員」檔名，但案名及地址門牌必須同時對應。
    // 物件編號可單獨作為明確識別；若同類圖有多個候選則留白，不任選一張。
    const matches = pptAssetPairs.filter(pair =>
      (caseName.length >= 4 && pair.key === caseName) ||
      (propertyNo.length >= 6 && pair.key === propertyNo) ||
      (caseName.length >= 4 && addressAfterDistrict.length >= 6 && pair.key.includes(caseName) && pair.key.includes(addressAfterDistrict))
    );
    const gifCandidates = matches.filter(pair => pair.gif);
    const layoutCandidates = matches.filter(pair => pair.layout);
    const gifMatch = gifCandidates.length === 1 ? gifCandidates[0] : undefined;
    const layoutMatch = layoutCandidates.length === 1 ? layoutCandidates[0] : undefined;
    if (!gifMatch && !layoutMatch) return undefined;
    return {
      key: gifMatch?.key || layoutMatch?.key || "",
      label: gifMatch?.label || layoutMatch?.label || "",
      gif: gifMatch?.gif,
      layout: layoutMatch?.layout,
    };
  };
  const loadPptAssetFolder = (event: ChangeEvent<HTMLInputElement>, kind: "gif" | "layout") => {
    const expectedExtension = kind === "gif" ? /\.gif$/i : /\.jpe?g$/i;
    const files = Array.from(event.target.files || []).filter(file => expectedExtension.test(file.name));
    const grouped = new Map<string, { key: string; label: string; gif?: File; layout?: File }>();
    files.forEach(file => {
      const rawStem = file.name.replace(/\.(?:gif|jpe?g)$/i, "");
      const label = rawStem.replace(/^ppt[\s_\-－]*/i, "");
      const key = normalizePptAssetText(rawStem);
      if (!key) return;
      const pair = grouped.get(key) || { key, label };
      pair[kind] = file;
      grouped.set(key, pair);
    });
    setPptAssetPairs(previous => {
      const merged = new Map(previous.map(pair => [pair.key, { ...pair, [kind]: undefined }]));
      grouped.forEach((pair, key) => merged.set(key, { ...(merged.get(key) || { key, label: pair.label }), ...pair }));
      return [...merged.values()].filter(pair => pair.gif || pair.layout);
    });
    event.target.value = "";
    flash(`已讀取 ${files.length} ${kind === "gif" ? "個 GIF" : "張 JPG"}；另一個資料夾的選擇會保留`);
  };
  const readPptImage = (file: File) => new Promise<{ data: string; width: number; height: number }>((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error || new Error("圖片讀取失敗"));
    reader.onload = () => {
      const data = String(reader.result || "");
      const image = new Image();
      image.onerror = () => reject(new Error(`無法讀取圖片尺寸：${file.name}`));
      image.onload = () => resolve({ data, width: image.naturalWidth || 1, height: image.naturalHeight || 1 });
      image.src = data;
    };
    reader.readAsDataURL(file);
  });
  const containPptImage = (image: { width: number; height: number }, x: number, y: number, w: number, h: number) => {
    const scale = Math.min(w / image.width, h / image.height);
    const width = image.width * scale, height = image.height * scale;
    return { x: x + (w - width) / 2, y: y + (h - height) / 2, w: width, h: height };
  };

  const flash = (text: string) => { setNotice(text); setTimeout(() => setNotice(""), 2600); };
  const movePptOrder = (id: string, direction: -1 | 1) => {
    const ids = selectedPptBaseRecords.map(record => record.id);
    const index = ids.indexOf(id), target = index + direction;
    if (index < 0 || target < 0 || target >= ids.length) return;
    [ids[index], ids[target]] = [ids[target], ids[index]];
    setPptOrderIds(ids);
  };
  const setPptSequence = (id: string, value: string) => {
    const ids = selectedPptBaseRecords.map(record => record.id);
    const from = ids.indexOf(id);
    const requested = Math.round(Number(value));
    if (from < 0 || !Number.isFinite(requested)) return;
    ids.splice(from, 1);
    ids.splice(Math.max(0, Math.min(ids.length, requested - 1)), 0, id);
    setPptOrderIds(ids);
  };
  useEffect(() => {
    if (!pptPickerOpen) return;
    const body = document.querySelector<HTMLElement>(".ppt-picker-body");
    const list = body?.querySelector<HTMLElement>(".ppt-case-list");
    if (!body || !list) return;
    const rows = Array.from(list.querySelectorAll<HTMLElement>(".ppt-case-row.auto"));
    const rowById = new Map<string, HTMLElement>();
    rows.forEach((row, index) => {
      const record = selectedPptBaseRecords.find(item => item.id === row.dataset.pptRecordId) || selectedPptBaseRecords[index];
      if (!record) return;
      row.dataset.pptRecordId = record.id;
      rowById.set(record.id, row);
      const order = Math.max(0, selectedPptBaseRecords.findIndex(item => item.id === record.id)) + 1;
      const marker = row.querySelector<HTMLElement>("strong");
      if (marker) {
        marker.textContent = "";
        const input = document.createElement("input");
        input.className = "ppt-sequence-input";
        input.type = "number";
        input.min = "1";
        input.max = String(selectedPptBaseRecords.length);
        input.value = String(order);
        input.title = "修改順序";
        input.addEventListener("change", () => setPptSequence(record.id, input.value));
        marker.append(input);
      }
      const actions = row.querySelector<HTMLElement>(".ppt-inline-confirm");
      actions?.querySelectorAll(".ppt-preview-button").forEach(button => button.remove());
      if (actions) {
        const preview = document.createElement("button");
        preview.type = "button";
        preview.className = "ppt-preview-button";
        preview.textContent = "圖";
        preview.title = "查看 PPT 預覽";
        preview.addEventListener("click", () => setPptPreviewRecord(pptConfirmedSnapshots[record.id] || record));
        actions.append(preview);
      }
    });
    selectedPptBaseRecords.forEach(record => {
      const row = rowById.get(record.id);
      if (row) list.append(row);
    });
  }, [pptPickerOpen, pptOrderIds, pptExtraIds, pptAdHocRecords, pptConfirmedSnapshots, selectedPptBaseRecords.map(record => record.id).join("|")]);
  useEffect(() => {
    if (!pptPreviewRecord) return;
    const record = pptPreviewRecord;
    const land = typeShort(record.type) === "土地" || /^(LG|LA)/i.test(record.propertyNo || "");
    const clean = (value = "") => /^(?:0|無|0；無|0;無)$/.test(String(value).trim()) ? "" : String(value || "").trim();
    const num = (value = "") => String(value || "").replace(/,/g, "").match(/-?\d+(?:\.\d+)?/)?.[0] || "";
    const price = clean(record.reducedPrice || record.price).replace(/萬/g, "");
    const landPing = num(record.landPing);
    const unitPrice = price && landPing ? `$${Math.round(Number(price) * 10000 / Number(landPing)).toLocaleString("en-US")}` : "";
    const previewManagementFee = (value = "") => {
      const raw = String(value || "").trim();
      const noMonthlySuffix = raw.replace(/\s*[\/／]\s*月\s*$/, "").trim();
      if (!noMonthlySuffix || /^\$?0(?:\.0+)?(?:\s*[\/／]\s*月)?$/.test(raw) || /^無(?:\s*[\/／]\s*月)?$/.test(raw)) return "無$0";
      return raw;
    };
    const linkedDraft = intakeDrafts.find(draft => draft.id === record._intakeDraftId || draft.linkedRecordId === record.id);
    const draftValue = (...keys: string[]) => linkedDraft ? intakeValue(linkedDraft.values, ...keys) : "";
    const previewCompletionDate = (value = "") => {
      const text = String(value || "").trim();
      const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if (iso) return `${String(Number(iso[1]) - 1911).padStart(3, "0")}.${String(Number(iso[2])).padStart(2, "0")}.${String(Number(iso[3])).padStart(2, "0")}`;
      const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
      return roc ? `${roc[1].padStart(3, "0")}.${roc[2].padStart(2, "0")}.${roc[3].padStart(2, "0")}` : text;
    };
    const overlay = document.createElement("div"); overlay.className = "ppt-slide-preview-backdrop";
    const close = document.createElement("button"); close.type = "button"; close.className = "ppt-slide-preview-close"; close.textContent = "×"; close.title = "關閉預覽"; close.addEventListener("click", () => setPptPreviewRecord(null));
    const slide = document.createElement("canvas"); slide.className = "ppt-slide-preview ppt-slide-preview-canvas"; slide.width = 1000; slide.height = 750;
    const context = slide.getContext("2d"); if (!context) return;
    const px = (inch: number) => inch * 100;
    const fontPx = (pt: number) => pt * 100 / 72;
    const font = '"DFKai-SB","標楷體",serif';
    const line = (x: number, y: number, w: number) => { context.beginPath(); context.moveTo(px(x), px(y)); context.lineTo(px(x + w), px(y)); context.strokeStyle = "#555"; context.lineWidth = 1; context.stroke(); };
    const draw = (value: string, x: number, y: number, w: number, h: number, pt: number, options: { color?: string; bold?: boolean; align?: CanvasTextAlign; wrap?: boolean } = {}) => {
      const text = String(value || ""); let size = pt; const maxWidth = px(w) - 4;
      const setFont = () => { context.font = `${options.bold ? "bold " : ""}${fontPx(size)}px ${font}`; };
      setFont(); while (size > 8 && !options.wrap && context.measureText(text).width > maxWidth) { size -= .5; setFont(); }
      context.fillStyle = options.color || "#000"; context.textAlign = options.align || "center"; context.textBaseline = "middle";
      const anchorX = options.align === "left" ? px(x) + 2 : options.align === "right" ? px(x + w) - 2 : px(x + w / 2);
      if (!options.wrap) { context.fillText(text, anchorX, px(y + h / 2), maxWidth); return; }
      const rows: string[] = []; let row = "";
      Array.from(text).forEach(char => { const next = row + char; if (row && context.measureText(next).width > maxWidth) { rows.push(row); row = char; } else row = next; }); if (row) rows.push(row);
      while (size > 8 && rows.length * fontPx(size) * 1.08 > px(h)) { size -= .5; setFont(); }
      rows.slice(0, 3).forEach((item, index) => context.fillText(item, anchorX, px(y + h / 2) + (index - (rows.length - 1) / 2) * fontPx(size) * 1.08, maxWidth));
    };
    const alignedLabel = (label: string, x: number, y: number, pt = 15) => { const chars = Array.from(label); chars.forEach((char, index) => draw(char, x + (chars.length === 1 ? .34 : index * (.68 / (chars.length - 1))), y, .22, .4, pt)); };
    const field = (label: string, value: string, x: number, y: number, w: number, valuePt = 19, labelPt = 15, lineOffset = .39) => { alignedLabel(label, x, y, labelPt); draw("：", x + .88, y, .2, .36, 15); draw(value, x + 1.08, y - .04, w - 1.08, .44, valuePt); line(x + 1.08, y + lineOffset, w - 1.13); };
    const floorField = (x: number, y: number, w: number) => { const floors = floorPptParts(record.floor, record.titleFloor, record.currentFloor); alignedLabel("樓層", x, y, 15); draw("：", x + .88, y, .2, .36, 15); const valueX = x + 1.08, valueW = w - 1.08, colW = valueW / 2; draw("權狀", valueX, y - .10, colW, .18, 8.5); draw(floors.title, valueX, y + .09, colW, .24, 15); draw("現況", valueX + colW, y - .10, colW, .18, 8.5); draw(floors.current, valueX + colW, y + .09, colW, .24, 15); line(valueX, y + .39, valueW - .05); };
    context.fillStyle = "#fff"; context.fillRect(0, 0, 1000, 750);
    draw("案名", .05, .16, .72, .55, 14);
    const previewCaseNameLines = splitPptCaseName(record.caseName || "");
    previewCaseNameLines.forEach((lineText, index) => draw(lineText, .78, previewCaseNameLines.length > 1 ? .03 + index * .36 : .08, 5.23, previewCaseNameLines.length > 1 ? .36 : .72, land ? 29 : 27));
    draw("地址", 6.08, .16, .68, .55, 14); draw(record.address || "", 6.78, .08, 3.12, .72, 17, { wrap: true }); line(0, .84, 10);
    context.fillStyle = "#fce9d9"; context.fillRect(0, px(.87), px(2.756), px(land ? .94 : .787));
    draw("開發", .06, land ? 1.14 : 1.07, .58, .35, 13, { bold: true }); draw(developerFullNameText(record.developer) || "", .66, land ? 1.08 : 1, 2.09, .52, 17, { bold: true, color: "#0000ff" });
    draw(land ? "開價" : "委託總價", 2.76, land ? 1.15 : 1.08, 1.12, .38, 16, { align: "right" }); draw("：", 3.9, land ? 1.15 : 1.08, .2, .38, 16); draw(price, 4.1, .89, 1.48, .72, 35, { bold: true, color: "#e00000" }); draw("萬", 5.55, 1.24, .3, .3, 14); line(0, land ? 1.82 : 1.68, 6.05);
    if (land) {
      field("總地坪", landPing ? `${landPing}坪` : "", .08, 2.12, 2.85, 23, 18, .58); field("每坪單價", unitPrice, 3.02, 2.12, 2.82, 23, 18, .58);
      field("臨路", num(record.road) ? `${num(record.road)}米` : clean(record.road), .08, 3.19, 2.85, 23, 18, .58); field("座向", record.direction, 3.02, 3.19, 2.82, 23, 18, .58);
      field("面寬", num(record.frontage) ? `${num(record.frontage)}米` : clean(record.frontage), .08, 4.26, 2.85, 23, 18, .58); field("深度", num(record.depth) ? `${num(record.depth)}米` : clean(record.depth), 3.02, 4.26, 2.82, 23, 18, .58);
      field("建蔽容積", [record.coverage, record.far].filter(Boolean).join("／"), .08, 5.33, 2.85, 18, 12, .58); field("使用分區", record.zoning, 3.02, 5.33, 2.82, 20, 18, .58);
    } else {
      const entries: [string,string,string,string,number][] = [["總地坪",landPing ? `${landPing}坪` : "","總建坪",num(record.buildingPing) ? `${num(record.buildingPing)}坪` : "",1.8],["室內坪",num(record.indoorPing) ? `${num(record.indoorPing)}坪` : "","格局",record.layout || "",2.36],["面寬",num(record.frontage) ? `${num(record.frontage)}米` : clean(record.frontage),"深度",num(record.depth) ? `${num(record.depth)}米` : clean(record.depth),2.92],["臨路",num(record.road) ? `${num(record.road)}米` : clean(record.road),"", "",3.48],["朝向",record.direction || "","車位",parkingShort(record.parking),4.04],["管理費",previewManagementFee(record.managementFee),"社區名稱",draftValue("大樓名稱") || record.communityName || "",4.6],["建築完成日期",previewCompletionDate(draftValue("建築完成日期") || record.completionDate || record.builtYear || ""),"屋齡",ageOf(record),5.16],["現況",record.currentState || "","鑰匙",record.key || "",5.72]];
      entries.forEach(([leftLabel,leftValue,rightLabel,rightValue,y]) => { field(leftLabel,leftValue,.08,y,2.85); if (y === 3.48) floorField(3.02, y, 2.82); else field(rightLabel,rightValue,3.02,y,2.82,rightLabel === "車位" ? 15.5 : rightLabel === "社區名稱" || rightLabel === "建築完成日期" ? 16 : 19); });
    }
    const notesY = land ? 6.4 : 6.28; alignedLabel("備註", .08, notesY); draw("：", .96, notesY, .2, .36, 15); draw(displayNoteSegments(record.notes).join("；"), 1.16, notesY, 4.61, .72, 14, { align: "left", wrap: true });
    line(0, 7.18, 6.05); draw(`進案報件日期：${displayRocDate(record.reportDate) || ""}`, .05, 7.22, 2.8, .24, 9, { align: "left" }); draw(`物件編號：${record.propertyNo || ""}`, 3.1, 7.22, 2.9, .24, 9);
    const actions = document.createElement("div"); actions.className = "ppt-slide-preview-actions";
    const previewWeek = pptPreviewWeekStart || pptWeekStart;
    // 預覽是從案件編輯開啟時，不能使用剛切換週期前的舊畫面狀態；直接讀該週保存的紀錄。
    let locked = Boolean(pptConfirmedSnapshots[record.id]);
    try {
      const weeks = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
      locked = Boolean(weeks?.[previewWeek]?.confirmedSnapshots?.[record.id]);
    } catch {}
    const lock = document.createElement("button"); lock.type = "button"; lock.className = locked ? "confirmed" : "primary";
    lock.textContent = locked ? "已確認／解除" : "確認並鎖定";
    lock.title = locked ? "點選可解除本週 PPT 鎖定" : "確認後會同步到產生 POWERPOINT 的本週確認狀態";
    lock.addEventListener("click", () => {
      updatePptPreviewConfirmation(record, previewWeek, !locked);
    });
    const openPicker = document.createElement("button"); openPicker.type = "button"; openPicker.className = "outline"; openPicker.textContent = "開啟產生 PPT";
    openPicker.addEventListener("click", () => { setPptPreviewRecord(null); setPptPickerOpen(true); });
    actions.append(lock, openPicker);
    overlay.append(close, actions, slide); overlay.addEventListener("mousedown", event => { if (event.target === overlay) setPptPreviewRecord(null); }); document.body.append(overlay);
    return () => overlay.remove();
  }, [pptPreviewRecord, pptConfirmedSnapshots, pptWeekStart, pptPreviewWeekStart]);
  const removeFromPptWeek = (record: RecordItem) => {
    if (pptAdHocRecords.some(item => item.id === record.id)) {
      setPptAdHocRecords(previous => previous.filter(item => item.id !== record.id));
      setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; });
      return;
    }
    if (record._intakeDraftId || record.id.startsWith("ppt-draft-")) {
      setPptExtraIds(previous => previous.filter(id => id !== record.id));
      setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; });
      return;
    }
    setPptExtraIds(previous => previous.filter(id => id !== record.id));
    setRecords(previous => previous.map(item => {
    if (item.id !== record.id) return item;
    const excluded = [...new Set([...pptStoredList(item._pptExcludedWeeks), selectedPptWeek.start])];
    const choices = { ...pptStoredChoices(item._pptWeekChoices) }; delete choices[selectedPptWeek.start];
    return { ...item, _pptExcludedWeeks: JSON.stringify(excluded), _pptWeekChoices: JSON.stringify(choices), lastModifiedAt: new Date().toISOString() };
    }));
  };
  const decideRemovedPpt = (record: RecordItem, choice: "next" | "skip") => setRecords(previous => previous.map(item => {
    if (item.id !== record.id) return item;
    const nextWeek = nextPptWeekStart(selectedPptWeek.start);
    const extras = pptStoredList(item._pptExtraWeeks).filter((week: string) => choice === "next" || week !== nextWeek);
    if (choice === "next" && !extras.includes(nextWeek)) extras.push(nextWeek);
    const choices = { ...pptStoredChoices(item._pptWeekChoices), [selectedPptWeek.start]: choice };
    return { ...item, _pptExtraWeeks: JSON.stringify(extras), _pptWeekChoices: JSON.stringify(choices), lastModifiedAt: new Date().toISOString() };
  }));
  const addShowingFollowUp = () => {
    if (!showingFollowUpRecordId) return flash("請先選擇委託中案件");
    if (!normalizeDateInput(showingFollowUpStart)) return flash("請填寫暫停日期");
    if (!normalizeDateInput(showingFollowUpDue)) return flash("請填寫追蹤日期");
    setRecords(previous => previous.map(record => record.id === showingFollowUpRecordId ? { ...record, showingFollowUp: "暫停帶看／等待業務回覆", showingFollowUpDate: normalizeDateInput(showingFollowUpStart), showingFollowUpDueDate: normalizeDateInput(showingFollowUpDue), lastModifiedAt: new Date().toISOString() } : record));
    setShowingFollowUpRecordId(""); setShowingFollowUpStart(today()); setShowingFollowUpDue(""); flash("已加入帶看追蹤");
  };
  const clearShowingFollowUp = (record: RecordItem) => {
    setRecords(previous => previous.map(item => item.id === record.id ? { ...item, showingFollowUp: "", showingFollowUpDate: "", showingFollowUpDueDate: "", lastModifiedAt: new Date().toISOString() } : item));
    flash("已解除帶看追蹤，案件仍保留委託中");
  };
  const updateEditingRecord = (next: RecordItem) => setEditing(previous => {
    if (!previous) return next;
    const ignored = new Set(["id", "lastModifiedAt", "priceModifiedAt", "reducedPriceModifiedAt", "groupViewDate", "_updateHistory", "_activityLog", "_dailyAnnotation", "_dailyHighlight", "_latestNoteSegments"]);
    const changed = Object.keys(next).filter(key => !ignored.has(key) && !websiteTrackingKeys.has(key) && trackedValue(previous[key]) !== trackedValue(next[key]));
    if (!changed.length) return next;
    const edited = new Set([...editedFieldKeys(previous), ...changed]);
    const caseNameBeforeEdit = changed.includes("caseName") ? previous._caseNameBeforeEdit || previous.caseName : previous._caseNameBeforeEdit;
    return { ...next, ...(caseNameBeforeEdit ? { _caseNameBeforeEdit: caseNameBeforeEdit } : {}), _materialEditAt: "1", _editedFields: JSON.stringify([...edited]), lastModifiedAt: new Date().toISOString() };
  });
  const beginDailyPublish = () => {
    if (!editing) return;
    const existing = records.find(record => record.id === editing.id);
    if (!existing) { saveRecord(true); return; }
    const ignored = new Set(["id", "lastModifiedAt", "priceModifiedAt", "reducedPriceModifiedAt", "groupViewDate", "_updateHistory", "_activityLog", "_dailyAnnotation", "_dailyHighlight", "_latestNoteSegments"]);
    const fields = [...new Set([
      ...editedFieldKeys(editing),
      ...Object.keys(editing).filter(key => !ignored.has(key) && !websiteTrackingKeys.has(key) && trackedValue(existing[key]) !== trackedValue(editing[key])),
    ])].filter(key => dailyActivityUpdateKeys.has(key));
    const autoReopen = Boolean(existing.archived) && existing.status === "到期下架" && trackedValue(existing.entrustEnd) !== trackedValue(editing.entrustEnd) && validDate(normalizeDateInput(editing.entrustEnd)) && !isExpired({ ...editing, entrustEnd: normalizeDateInput(editing.entrustEnd) });
    // 延長到期日重新上架不是一般「更新欄位」；直接走重新上架流程，
    // 每日動態只顯示標準紅字「月/日重新上架」。
    if (!fields.length && autoReopen) { saveRecord(true, [], true); return; }
    if (!fields.length) return flash("這次沒有可發布的欄位；請先修改資料或按暫存");
    const overlay = document.createElement("div");
    overlay.className = "daily-publish-picker";
    const panel = document.createElement("div");
    panel.className = "daily-publish-picker-panel";
    const title = document.createElement("h2"); title.textContent = "選擇本次要發布的更新欄位";
    const hint = document.createElement("p"); hint.textContent = "未勾選欄位仍會儲存，但不會列入每日物件動態。";
    const checks = document.createElement("div"); checks.className = "daily-publish-picker-checks";
    const selected = new Set(fields);
    fields.forEach(field => {
      const label = document.createElement("label");
      const checkbox = document.createElement("input"); checkbox.type = "checkbox"; checkbox.checked = true;
      checkbox.addEventListener("change", () => checkbox.checked ? selected.add(field) : selected.delete(field));
      const text = document.createElement("span"); text.textContent = dailyChangedLabels([field])[0] || labels[field] || field;
      label.append(checkbox, text); checks.append(label);
    });
    const foot = document.createElement("div"); foot.className = "daily-publish-picker-foot";
    const cancel = document.createElement("button"); cancel.type = "button"; cancel.textContent = "取消";
    const confirmButton = document.createElement("button"); confirmButton.type = "button"; confirmButton.className = "primary"; confirmButton.textContent = "儲存並發布";
    const close = () => overlay.remove();
    cancel.onclick = close;
    overlay.addEventListener("click", event => { if (event.target === overlay) close(); });
    confirmButton.onclick = () => { if (!selected.size) return flash("請至少勾選一個要發布的欄位"); const chosen = [...selected]; close(); saveRecord(true, chosen, true); };
    foot.append(cancel, confirmButton); panel.append(title, hint, checks, foot); overlay.append(panel); document.body.append(overlay);
  };
  const saveRecord = (publishDaily = false, publishedFields?: string[], skipConfirm = false) => {
    if (!editing) return;
    if (editing.zoningDocumentStatus === "需申請" && !normalizeDateInput(editing.zoningApplicationDate || "")) return flash("請填寫使用分區申請日期後再儲存");
    // 按「儲存並發布每日動態」先選擇欄位；真正確認後才帶入 publishedFields 儲存。
    if (publishDaily && !publishedFields && records.some(record => record.id === editing.id)) { beginDailyPublish(); return; }
    if (editing.bookLocationType === "旁5" && !String(editing.bookLocationReason || "").trim()) return flash("請填寫旁5原因後再儲存");
    const normalizedEditing = normalizeRecordPings(clearImportedLandLabels({
      ...editing,
      developer: developerStoredText(editing.developer),
      ...Object.fromEntries([...dateKeys].map(key => [key, key === "coverChangeDate" && String(editing[key] || "").trim() === "空白" ? "空白" : normalizeDateInput(editing[key] || "")])),
      completionDate: normalizeDateInput(editing.completionDate || ""),
    }));
    const keyNumber = String(editing.key || "").match(/公司\s*[#＃]?\s*(\d+)/)?.[1];
    const allowedKeyNumbers = new Set([1, 2, 3, 5, 6, 7, 8, 17, 18, 19, 20, 21, 22, 23, 24, 33, 34, 35, 36, 37, 38, 39, 49, 50, 51, 52, 53, 55, 56, 65, 66, 67, 68, 69, 70, 71, 72, 81, 82, 83, 85, 86, 87, 88]);
    if (keyNumber && !allowedKeyNumbers.has(Number(keyNumber))) { alert(`鑰匙編號公司#${keyNumber}不在鑰匙總表的有效標號內，請重新輸入。`); return; }
    // 同一把鑰匙可同時對應售件、租件或同址多筆案件；僅以物件 id／編號辨識案件，不阻擋儲存。
    if (normalizedEditing._intakeDraftId) {
      setIntakeDrafts(previous => previous.map(draft => draft.id === normalizedEditing._intakeDraftId ? { ...draft, values: syncRecordToDraftValues(draft, normalizedEditing), propertyKind: normalizedEditing.type.includes("土地") ? "純土地" : "房屋" } : draft));
      setTourItems(previous => previous.map(item => item.data._intakeDraftId === normalizedEditing._intakeDraftId ? { ...item, data: { ...item.data, ...normalizedEditing, reportDate: "", status: "尚未進案", _notEntered: "1" } } : item));
      setEditing(null); flash("草稿與團看資料已同步更新"); return;
    }
    if (!normalizedEditing.propertyNo || !normalizedEditing.caseName) return flash("請填寫物件編號與案名");
    const invalid = [...dateKeys].find(k => k !== "groupViewDate" && !(k === "coverChangeDate" && normalizedEditing[k] === "空白") && !validDate(normalizedEditing[k])); if (invalid) return flash(`${labels[invalid]}日期格式錯誤`);
    const existing = records.find(record => record.id === normalizedEditing.id);
    const combinedFloor = [normalizedEditing.titleFloor, normalizedEditing.currentFloor].filter(Boolean).join("／");
    const combinedParking = [normalizedEditing.parkingOwnership, normalizedEditing.parkingType, normalizedEditing.parkingMethod, normalizedEditing.parkingNo].filter(Boolean).join("／");
    const preparedWithMarker = { ...normalizedEditing, school: schoolSummary(normalizedEditing), builtYear: normalizedEditing.completionDate ? String(Number(normalizedEditing.completionDate.split(/[./]/)[0])) : normalizedEditing.builtYear, floor: combinedFloor || normalizedEditing.floor, parking: combinedParking || normalizedEditing.parking, contractType: contractFromNo(normalizedEditing.propertyNo) || normalizedEditing.contractType, status: normalizedEditing.status || "委託中", updateDate: normalizedEditing.updateDate || existing?.updateDate || today(), lastModifiedAt: normalizedEditing.lastModifiedAt || existing?.lastModifiedAt || "" };
    const { _materialEditAt, _editedFields, _caseNameBeforeEdit, ...prepared } = preparedWithMarker;
    // 到期下架案件只要把委託結束改為今天或之後，即視為重新上架。
    const autoReopen = Boolean(existing?.archived) && existing?.status === "到期下架" && validDate(prepared.entrustEnd) && !isExpired(prepared);
    const reopenNote = `${displayRocDate(today())}重新上架`;
    const existingReopenNote = dailyNoteWithRocYear(String(prepared.caseNameNote || ""), today());
    const preparedForSave = autoReopen ? {
      ...prepared,
      status: "委託中",
      archived: "",
      _restoredAt: today(),
      caseNameNote: existingReopenNote.includes(reopenNote) ? existingReopenNote : [existingReopenNote, reopenNote].filter(Boolean).join("　"),
      caseNameNoteModifiedAt: new Date().toISOString(),
    } : prepared;
    const actualChangedFields = existing ? editedFieldKeys(preparedWithMarker).filter(key => trackedValue(existing[key]) !== trackedValue(preparedForSave[key])) : [];
    const changedFields = publishDaily && publishedFields ? publishedFields.filter(key => dailyActivityUpdateKeys.has(key)) : actualChangedFields;
    if (existing && actualChangedFields.length && !skipConfirm) {
      const changedLabels = changedFields.map(key => labels[key] || recordEditLabels[key] || key).join("、");
      const action = publishDaily ? "儲存並發布到每日物件動態" : "僅儲存，不發布到每日物件動態";
      if (!confirm(`本次修改欄位：\n${changedLabels}\n\n確定要${action}嗎？`)) return;
    }
    let next = existing
      ? (autoReopen
        ? withTrackedUpdate(existing, preparedForSave, today())
        : _materialEditAt
          ? (publishDaily
            ? withTrackedUpdate(existing, preparedForSave, today(), changedFields)
            : { ...preparedForSave, updateDate: existing.updateDate, lastModifiedAt: new Date().toISOString(), _updateHistory: existing._updateHistory })
          : { ...preparedForSave, updateDate: existing.updateDate, lastModifiedAt: existing.lastModifiedAt, _updateHistory: existing._updateHistory })
      : { ...preparedForSave };
    // 暫存後再發布時，欄位值已先寫入案件；因此在此直接保留使用者勾選的發布項目。
    if (existing && publishDaily && changedFields.length) {
      const history = recordUpdateHistory(next);
      history[today()] = [...new Set(changedFields)];
      next = { ...next, updateDate: today(), lastModifiedAt: new Date().toISOString(), _updateHistory: JSON.stringify(history) };
      if (changedFields.includes("caseName")) next = { ...next, _previousCaseName: _caseNameBeforeEdit || existing.caseName || "", _caseNameChangedAt: today() };
    }
    // 重新上架本身在每日動態只顯示「月/日重新上架」，不另列為「更新：案名」。
    if (autoReopen) {
      const history = recordUpdateHistory(next);
      if (history[today()]) history[today()] = history[today()].filter(key => key !== "caseNameNote" && key !== "caseNameNoteModifiedAt");
      next = { ...next, _updateHistory: JSON.stringify(history) };
    }
    if (existing && publishDaily && changedFields.includes("notes") && trackedValue(existing.notes) !== trackedValue(preparedForSave.notes)) {
      const previousSegments = displayNoteSegments(existing.notes || "");
      const latestSegments = displayNoteSegments(preparedForSave.notes || "").filter(segment => !previousSegments.includes(segment));
      const previousNotes = String(existing.notes || "");
      const currentNotes = String(preparedForSave.notes || "");
      const previousPosition = previousNotes ? currentNotes.indexOf(previousNotes) : -1;
      const latestFragments = previousPosition >= 0
        ? [currentNotes.slice(0, previousPosition), currentNotes.slice(previousPosition + previousNotes.length)].filter(fragment => fragment.trim())
        : latestSegments;
      next = { ...next, _latestNoteSegments: JSON.stringify(latestSegments), _latestNoteFragments: JSON.stringify(latestFragments), _latestNoteSegmentsPublishedAt: new Date().toISOString() };
    }
    let savedRecord = Object.assign({} as RecordItem, next);
    if (existing && autoReopen) savedRecord = logDailyRestore(existing, savedRecord, changedFields);
    else if (existing && publishDaily && changedFields.length) savedRecord = logDailyUpdate(existing, savedRecord, today(), changedFields);
    else if (existing && !publishDaily) savedRecord = correctLatestActivity(existing, savedRecord);
    else if (!existing && savedRecord.reportDate && !activityEntries(savedRecord).length) {
      const date = correctedReportDate(savedRecord);
      if (date && validDate(date)) savedRecord = appendActivity(savedRecord, { date, type: "新增", detail: "新增物件", at: new Date().toISOString() });
    }
    setRecords(prev => prev.some(r => r.id === savedRecord.id) ? prev.map(r => r.id === savedRecord.id ? savedRecord : r) : [savedRecord, ...prev]);
    setIntakeDrafts(previous => previous.map(draft => draft.linkedRecordId === savedRecord.id ? { ...draft, values: syncRecordToDraftValues(draft, savedRecord) } : draft));
    setEditing(null);
    flash(autoReopen ? "已重新上架，並記錄在案名後方備註" : "物件已儲存");
  };
  const temporarilySaveRecord = (closeAfter = false) => {
    if (!editing) return;
    if (editing.zoningDocumentStatus === "需申請" && !normalizeDateInput(editing.zoningApplicationDate || "")) return flash("請填寫使用分區申請日期後再暫存");
    if (editing.bookLocationType === "旁5" && !String(editing.bookLocationReason || "").trim()) return flash("請填寫旁5原因後再暫存");
    const savedAt = new Date().toISOString();
    const next = normalizeRecordPings(clearImportedLandLabels({
      ...editing,
      developer: developerStoredText(editing.developer),
      ...Object.fromEntries([...dateKeys].map(key => [key, normalizeDateInput(editing[key] || "")])),
      completionDate: normalizeDateInput(editing.completionDate || ""),
      lastModifiedAt: savedAt,
    }));
    // 團看中的進案草稿按「暫存」只能回寫草稿與團看快照；
    // 未按「文件已收，正式進案」前，絕不可加入 records 或每日新增。
    if (next._intakeDraftId) {
      const savedDrafts = intakeDrafts.map(draft => draft.id === next._intakeDraftId ? { ...draft, linkedRecordId: undefined, enteredAt: undefined, values: syncRecordToDraftValues(draft, next), propertyKind: next.type.includes("土地") ? "土地" : "房屋" } : draft);
      localStorage.setItem(INTAKE_KEY, JSON.stringify({ raw: intakeRaw, drafts: savedDrafts, deletedIds: intakeDeletedIds, selectedId: selectedIntakeId }));
      setIntakeDrafts(savedDrafts);
      setTourItems(previous => previous.map(item => item.data._intakeDraftId === next._intakeDraftId ? { ...item, recordId: undefined, temporary: true, data: { ...item.data, ...next, reportDate: "", status: "尚未進案", _notEntered: "1" } } : item));
      editingInitialRef.current = JSON.stringify(next);
      setEditing(closeAfter ? null : next);
      flash(closeAfter ? "已自動暫存並關閉" : "草稿已暫存，尚未正式進案");
      return;
    }
    // 暫存一律先寫回正式案件資料。過去有連結進案草稿的案件只更新草稿，
    // 畫面切換後便可能重新讀到舊的案件副本而看起來像資料遺失。
    const savedRecords = records.some(record => record.id === next.id)
      ? records.map(record => record.id === next.id ? Object.assign({}, record, next, { _activityLog: JSON.stringify(priorActivities(record)) }) : record)
      : [next, ...records];
    localStorage.setItem(STORAGE_KEY, JSON.stringify(savedRecords));
    setRecords(savedRecords);

    // 暫存就是立即寫入本機，不必再按「僅儲存」，即使隨後關閉編輯畫面也保留。
    setIntakeDrafts(previous => previous.map(draft => draft.linkedRecordId === next.id ? { ...draft, values: syncRecordToDraftValues(draft, next) } : draft));
    editingInitialRef.current = JSON.stringify(next);
    setEditing(closeAfter ? null : next);
    flash(closeAfter ? "已自動暫存並關閉" : "已儲存，可繼續填寫");
  };

  const saveColorSheetIssue = (data: RecordItem) => {
    const existing = records.find(record => record.id === data.id);
    if (!existing) return flash("此案件尚未正式進案，無法儲存缺件紀錄");
    const colorSheetIssue = String(data.colorSheetIssue || "").trim();
    const next = withTrackedUpdate(existing, { ...existing, colorSheetIssue });
    setRecords(previous => previous.map(record => record.id === next.id ? next : record));
    setEditing(previous => previous?.id === next.id ? { ...previous, colorSheetIssue: next.colorSheetIssue } : previous);
    flash(colorSheetIssue ? "已儲存彩色表缺件紀錄" : "已清除彩色表缺件紀錄");
  };
  const saveColorWorkbookLocation = (data: RecordItem) => {
    const existing = records.find(record => record.id === data.id);
    if (!existing) return;
    const locationMapInput = String(data.locationMapInput || "").trim();
    if (String(existing.locationMapInput || "").trim() === locationMapInput) return;
    const savedAt = new Date().toISOString();
    setRecords(previous => previous.map(record => record.id === data.id ? { ...record, locationMapInput, lastModifiedAt: savedAt } : record));
    setEditing(previous => previous?.id === data.id ? { ...previous, locationMapInput, lastModifiedAt: savedAt } : previous);
  };
  const archiveRecord = (r: RecordItem, status = "下架洽開發", archiveDate = today(), salesPerson = r.salesPerson || "", reason = r.archiveReason || "") => {
    const cleanupKeys = ["housingDownDate", "bookDownDate", "salesBookDownDate", ...archiveWebsiteTasks.map(([field]) => `${field}DownDate`)];
    const handledAt = new Date().toISOString();
    const archiveAndResolveReports = (item: RecordItem) => {
      const reports = monthlyReportsOf(item._monthlyReports);
      Object.keys(reports).forEach(key => { if (reports[key]?.status && !reports[key].adminHandledAt) reports[key] = { ...reports[key], adminHandledAt: handledAt }; });
      return logDailyArchive(Object.assign({}, item, { status, archived: normalizeDateInput(archiveDate) || today(), salesPerson: salesPerson.trim(), archiveReason: status === "下架洽開發" ? reason.trim() : "", _archiveActionDate: today(), _archiveStatus: status, _monthlyReports: JSON.stringify(reports), lastModifiedAt: handledAt, ...Object.fromEntries(cleanupKeys.map(key => [key, ""])) }));
    };
    setRecords(prev => prev.map(x => x.id === r.id ? archiveAndResolveReports(x) : x));
    setCloudConfirmationRecords(previous => previous ? previous.map(item => item.id === r.id ? archiveAndResolveReports(item) : item) : previous);
    setArchiveChoice(null); flash("已移至封存，並建立下架待辦");
  };
  const completeArchiveCleanup = (record: RecordItem, key: string) => {
    const value = record[key] ? "" : today();
    setRecords(previous => previous.map(item => item.id === record.id ? { ...item, [key]: value } : item));
    setEditing(current => current?.id === record.id ? { ...current, [key]: value } : current);
  };
  const completeArchiveCleanupAndRefresh = (record: RecordItem, key: string) => {
    const value = record[key] ? "" : today();
    suppressArchiveCleanupReminderRef.current = true;
    setArchiveCleanupReminderOpen(false);
    completeArchiveCleanup(record, key);
    setEditing(current => current?.id === record.id ? { ...current, [key]: value } : current);
  };
  const requestArchive = (record: RecordItem, status: string) => setArchiveChoice({ record, status, date: status === "到期下架" ? nextDate(record.entrustEnd) : today(), salesPerson: record.salesPerson || "", reason: record.archiveReason || "" });
  const restoreRecord = (r: RecordItem, reopened = true) => {
    const cleanupKeys = ["housingDownDate", "bookDownDate", "salesBookDownDate", ...archiveWebsiteTasks.map(([field]) => `${field}DownDate`)];
    const restorePrice = String(r._restorePrice || "").replace(/\s*萬(?:元)?\s*/g, "").trim();
    const changedPrice = reopened && restorePrice && restorePrice !== String(r.reducedPrice || "").trim();
    const restoreReason = String(r._restoreReason || "").trim();
    const modifiedAt = new Date().toISOString();
    setRecords(prev => prev.map(x => x.id === r.id ? logDailyRestore(x, Object.assign({}, x, {
      status: "委託中",
      archived: "",
      _archiveStatus: "",
      _archiveActionDate: "",
      archiveReason: "",
      entrustEnd: x.entrustEnd < today() ? "" : x.entrustEnd,
      ...(reopened ? {
        _lastArchivedAt: x.archived || x._archiveActionDate || "",
        _lastArchiveReason: String(x.archiveReason || "").trim() || String(x._archiveStatus || x.status || "下架").trim(),
        _restoredAt: today(),
        _restoredReason: restoreReason,
        caseNameNote: `${displayRocDate(today())}重新上架`,
        caseNameNoteModifiedAt: modifiedAt,
        updateDate: today(),
        lastModifiedAt: modifiedAt,
        ...(changedPrice ? { reducedPrice: restorePrice, reducedPriceModifiedAt: modifiedAt } : {}),
      } : Object.fromEntries(cleanupKeys.map(key => [key, ""])))
    }), changedPrice ? ["reducedPrice"] : [], reopened) : x)); setRestoreChoiceRecord(null); flash(reopened ? changedPrice ? `已重新上架並調整為 ${restorePrice} 萬` : "已重新上架" : "已恢復委託中物件");
  };
  const removeRecord = (r: RecordItem) => { if (confirm(`確定永久刪除「${r.caseName}」？`)) { setRecords(prev => prev.filter(x => x.id !== r.id)); setIntakeDrafts(prev => prev.filter(draft => draft.linkedRecordId !== r.id)); setEditing(null); } };
  const returnToIntake = (r: RecordItem) => {
    if (!confirm(`確定將「${r.caseName}」退出委託中，退回進案草稿等待？`)) return;
    const linkedDraft = intakeDrafts.find(draft => draft.linkedRecordId === r.id);
    setIntakeDrafts(prev => linkedDraft ? prev.map(draft => draft.id === linkedDraft.id ? { ...draft, linkedRecordId: undefined, enteredAt: undefined } : draft) : [recordToIntake(r), ...prev]);
    setRecords(prev => prev.filter(item => item.id !== r.id)); setEditing(null); setTab("intake"); flash("已退回進案草稿等待");
  };

  const download = (name: string, blob: Blob) => { const a = document.createElement("a"); const url = URL.createObjectURL(blob); a.href = url; a.download = name; a.style.display = "none"; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 3000); };
  const exportJson = () => download(jsonExportFileName(), new Blob([JSON.stringify({ version: 2, exportedAt: new Date().toISOString(), settings: { personnel: settings.personnel, windowShowcaseSlots: settings.windowShowcaseSlots, windowShowcaseHistory: settings.windowShowcaseHistory, windowShowcasePendingSlots: settings.windowShowcasePendingSlots, windowShowcaseNeedsSync: settings.windowShowcaseNeedsSync, bookReviewCurrentDate: settings.bookReviewCurrentDate, bookReviewNextDate: settings.bookReviewNextDate, expiry591: settings.expiry591, expiry5168: settings.expiry5168, brokerExpiry: settings.brokerExpiry }, records }, null, 2)], { type: "application/json" }));
  const importJson = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0]; if (!file) return;
    const reader = new FileReader(); reader.onload = () => { try {
      // Windows exports can contain a UTF-8 BOM; remove it before JSON parsing.
      const data = JSON.parse(String(reader.result).replace(/^\uFEFF/, "")); const list = Array.isArray(data) ? data : data.records; if (!Array.isArray(list)) throw new Error();
      const repairDuplicates = !Array.isArray(data) && data.importMode === "repair-duplicate-property-no";
      if (repairDuplicates) {
        if (!confirm("將依物件編號合併重複案件，保留原有資料並補上空白欄位，確定嗎？")) return;
        const grouped = new Map<string, RecordItem[]>();
        records.forEach(record => { const key = String(record.propertyNo || record.id || "").trim(); grouped.set(key, [...(grouped.get(key) || []), record]); });
        let removed = 0;
        const nextRecords = [...grouped.values()].map(group => {
          if (group.length === 1) return group[0]; removed += group.length - 1;
          const ordered = group.slice().sort((a, b) => Number(String(b.id || "").startsWith("official-")) - Number(String(a.id || "").startsWith("official-")) || Object.values(b).filter(Boolean).length - Object.values(a).filter(Boolean).length);
          return ordered.slice(1).reduce((merged, candidate) => {
            const additions = Object.fromEntries(Object.entries(candidate).filter(([key, value]) => key !== "id" && key !== "photos" && String(value ?? "").trim() && !String(merged[key] || "").trim()));
            return { ...merged, ...additions, photos: merged.photos?.length ? merged.photos : (candidate.photos || []) };
          }, ordered[0]);
        });
        localStorage.setItem(STORAGE_KEY, JSON.stringify(nextRecords)); alert(`已修復 ${removed} 筆重複案件，目前共 ${nextRecords.length} 件。`); location.reload(); return;
      }
      const supplement = !Array.isArray(data) && data.importMode === "active-sales-form-supplement";
      if (supplement) {
        if (!confirm(`將依物件編號補入 ${list.length} 件售屋資料表欄位；已填寫的欄位不會被覆蓋，確定嗎？`)) return;
        const patches = new Map(list.map((item: RecordItem) => [String(item.propertyNo || "").trim(), item]));
        let changed = 0;
        const nextRecords = records.map(record => {
          const patch = patches.get(String(record.propertyNo || "").trim()); if (!patch) return record;
          const additions = Object.fromEntries(Object.entries(patch).filter(([key, value]) => key !== "propertyNo" && key !== "id" && key !== "photos" && String(value ?? "").trim() && !String(record[key] || "").trim()));
          if (Object.keys(additions).length) changed += 1;
          return { ...record, ...additions };
        });
        localStorage.setItem(STORAGE_KEY, JSON.stringify(nextRecords)); alert(`售屋資料表補齊完成：${changed} 件有新增欄位，原本已填資料均已保留。`); location.reload(); return;
      }
      const fullBackup = !Array.isArray(data) && Number(data.version || 0) >= 2 && Array.isArray(data.records); const replaceExisting = fullBackup || (!Array.isArray(data) && data.replaceExisting === true); const message = replaceExisting ? `將以備份中的 ${list.length} 筆資料取代 Edge 目前物件，確定嗎？` : `將匯入 ${list.length} 筆資料，並與現有資料合併，確定嗎？`; if (confirm(message)) { const normalized = applySourceLayoutFixes(list.map((r: RecordItem) => ({ ...blankRecord(), ...r, id: r.id || newId(), photos: Array.isArray(r.photos) ? r.photos : [] }))); let nextRecords = normalized; if (!replaceExisting) { const map = new Map(records.map(r => [r.id, r])); normalized.forEach((r: RecordItem) => map.set(r.id, r)); nextRecords = [...map.values()]; } localStorage.setItem(STORAGE_KEY, JSON.stringify(nextRecords)); if (!Array.isArray(data) && data.settings) { let savedSettings: any = {}; try { savedSettings = JSON.parse(localStorage.getItem(SETTINGS_KEY) || "{}"); } catch {} localStorage.setItem(SETTINGS_KEY, JSON.stringify({ ...savedSettings, ...(Array.isArray(data.settings.personnel) ? { personnel: mergeSuppliedPersonnel(data.settings.personnel) } : {}), ...(Array.isArray(data.settings.windowShowcaseSlots) ? { windowShowcaseSlots: data.settings.windowShowcaseSlots } : {}), ...(Array.isArray(data.settings.windowShowcaseHistory) ? { windowShowcaseHistory: data.settings.windowShowcaseHistory } : {}), ...(typeof data.settings.windowShowcaseNeedsSync === "boolean" ? { windowShowcaseNeedsSync: data.settings.windowShowcaseNeedsSync } : {}), ...(data.settings.bookReviewCurrentDate ? { bookReviewCurrentDate: data.settings.bookReviewCurrentDate } : {}), ...(data.settings.bookReviewNextDate ? { bookReviewNextDate: data.settings.bookReviewNextDate } : {}), ...(data.settings.expiry591 ? { expiry591: data.settings.expiry591 } : {}), ...(data.settings.expiry5168 ? { expiry5168: data.settings.expiry5168 } : {}), ...(data.settings.brokerExpiry ? { brokerExpiry: data.settings.brokerExpiry } : {}) })); } localStorage.setItem("property-desk-import-prefer-local-once", "1"); localStorage.setItem("property-desk-official-merge-2026-07-30-v6", "1"); localStorage.setItem("property-desk-app-restore-216-v3", "1"); alert(`JSON 匯入完成，共 ${nextRecords.length} 筆，現在重新載入。`); location.reload(); }
    } catch (error) {
      console.error("JSON import failed", error);
      const detail = error instanceof Error ? error.message : String(error || "");
      flash(detail ? `JSON 匯入失敗：${detail}` : "JSON 檔案格式錯誤");
    } e.target.value = ""; }; reader.readAsText(file);
  };
  const exportExcel = () => {
    const cols = activeColumns.filter(k => k !== "photos");
    const esc = (v: string) => String(v || "").replace(/&/g, "&amp;").replace(/</g, "&lt;");
    const rows = records.map(r => `<tr>${cols.map(k => `<td>${esc(cellValue(r, k))}</td>`).join("")}</tr>`).join("");
    const html = `<html><head><meta charset="UTF-8"></head><body><table border="1"><tr>${cols.map(k => `<th>${labels[k]}</th>`).join("")}</tr>${rows}</table></body></html>`;
    download(`物件總表_${today()}.xls`, new Blob(["\ufeff", html], { type: "application/vnd.ms-excel" }));
  };
  const exportPptOrderImage = () => {
    if (!selectedPptRecords.length) return flash("目前沒有選擇要產生圖片的物件");
    const chunkText = (value = "", size = 20) => { const chars = Array.from(value); return Array.from({ length: Math.ceil(chars.length / size) }, (_, index) => chars.slice(index * size, index * size + size).join("")); };
    const width = 1600; const margin = 0; const tableWidth = width; const headerHeight = 58;
    const rowHeights = selectedPptRecords.map(record => Math.max(64, chunkText(record.address || "—", 20).length * 34 + 18));
    const standards = [
      "(必)*三個優點三個缺點",
      "本件成交行情", "周邊成交行情", "周遭生活機能/設施", "本棟/本區在售物件簡述", "(專簽除外)如一般約幾間在賣",
      "開價/底價/趴數/注意事項(介紹人、產權、坪數增建說明)/鑰匙", "帶看時間/帶看須知", "本件適合客戶族群",
      "土地", "必要報告:是否臨路+幾米/面寬/深度/建蔽/容積", "建地:適合蓋甚麼/建築線", "農地:農用證明/容許"
    ];
    const tableTop = 160; const standardsTop = tableTop + headerHeight + rowHeights.reduce((sum, value) => sum + value, 0) + 58; const height = standardsTop + 70 + standards.length * 39;
    const canvas = document.createElement("canvas"); canvas.width = width; canvas.height = height; const context = canvas.getContext("2d"); if (!context) return flash("圖片產生失敗");
    const setFittedFont = (text: string, maxWidth: number, startSize: number, bold = false) => { let size = startSize; do { context.font = `${bold ? "bold " : ""}${size}px "Microsoft JhengHei", sans-serif`; size -= 1; } while (size >= 17 && context.measureText(text).width > maxWidth); };
    context.fillStyle = "#ffffff"; context.fillRect(0, 0, width, height); context.textBaseline = "middle"; context.font = 'bold 48px "Microsoft JhengHei", sans-serif'; context.fillStyle = "#c62828"; context.textAlign = "center"; setFittedFont(pptMeetingTitle, width - 40, 42, true);
    context.fillText(pptMeetingTitle, width / 2, 76);
    const columns = [margin, margin + 110, margin + 650, margin + 1320, width - margin];
    context.fillStyle = "#dcece6"; context.fillRect(margin, tableTop, tableWidth, headerHeight); context.strokeStyle = "#78988d"; context.lineWidth = 2; context.strokeRect(margin, tableTop, tableWidth, headerHeight);
    context.font = 'bold 30px "Microsoft JhengHei", sans-serif'; context.fillStyle = "#173f35"; ["序", "案名", "地址", "開發"].forEach((label, index) => context.fillText(label, (columns[index] + columns[index + 1]) / 2, tableTop + headerHeight / 2));
    let y = tableTop + headerHeight;
    selectedPptRecords.forEach((record, index) => { const rowHeight = rowHeights[index]; context.fillStyle = index % 2 ? "#f7faf8" : "#ffffff"; context.fillRect(margin, y, tableWidth, rowHeight); context.strokeStyle = "#a7bbb4"; context.strokeRect(margin, y, tableWidth, rowHeight); columns.slice(1, -1).forEach(x => { context.beginPath(); context.moveTo(x, y); context.lineTo(x, y + rowHeight); context.stroke(); }); context.fillStyle = "#1f2926"; setFittedFont(String(index + 1), columns[1] - columns[0] - 8, 30); context.fillText(String(index + 1), (columns[0] + columns[1]) / 2, y + rowHeight / 2); const caseName = record.caseName || "未命名案件"; setFittedFont(caseName, columns[2] - columns[1] - 8, 32, true); context.fillText(caseName, (columns[1] + columns[2]) / 2, y + rowHeight / 2); const addressLines = chunkText(record.address || "—", 20); addressLines.forEach((line, lineIndex) => { setFittedFont(line, columns[3] - columns[2] - 8, 30); context.fillText(line, (columns[2] + columns[3]) / 2, y + rowHeight / 2 + (lineIndex - (addressLines.length - 1) / 2) * 34); }); const developer = developerFullNameText(record.developer) || "—"; setFittedFont(developer, columns[4] - columns[3] - 8, 30); context.fillText(developer, (columns[3] + columns[4]) / 2, y + rowHeight / 2); y += rowHeight; });
    context.textAlign = "left"; let standardY = standardsTop;
    standards.forEach(line => { if (line === "土地") { standardY += 18; context.fillStyle = "#173f35"; context.font = 'bold 30px "Microsoft JhengHei", sans-serif'; } else if (line.startsWith("(必)")) { context.fillStyle = "#b32929"; context.font = 'bold 28px "Microsoft JhengHei", sans-serif'; } else { context.fillStyle = "#222222"; context.font = '25px "Microsoft JhengHei", sans-serif'; } context.fillText(line, 8, standardY); standardY += 39; });
    canvas.toBlob(blob => { if (!blob) return flash("圖片產生失敗"); download(`公告${pptMeetingDateLabel(selectedPptWeek)}開會PPT.png`, blob); flash(`已產生圖片，共 ${selectedPptRecords.length} 筆物件`); }, "image/png");
  };
  const exportPptLegacy = async () => {
    const selected = selectedPptRecords;
    if (!selected.length) return flash("目前沒有勾選要加入 PPT 的物件");
    flash(`正在產生 PPT，共 ${selected.length} 筆物件，請稍候…`);
    const pptx = new PptxGenJS(); pptx.layout = "LAYOUT_4x3"; pptx.author = "台慶不動產"; pptx.subject = "進案物件"; pptx.title = "進案物件"; pptx.lang = "zh-TW";
    const addLine = (slide: any, label: string, value: string, x: number, y: number, w = 4.15) => { slide.addText(label, { x, y, w: .98, h: .36, fontFace: "Microsoft JhengHei", fontSize: 14, bold: true, color: "245A4A", align: "right", margin: 0 }); slide.addText("：", { x: x + .98, y, w: .22, h: .36, fontFace: "Microsoft JhengHei", fontSize: 14, bold: true, color: "245A4A", margin: 0 }); slide.addText(value || "—", { x: x + 1.2, y, w: w - 1.2, h: .36, fontFace: "Microsoft JhengHei", fontSize: 15, color: "222222", margin: 0, fit: "shrink", breakLine: false }); };
    selected.forEach(record => {
      const slide = pptx.addSlide(); slide.background = { color: "FFFFFF" }; const noteText = displayNoteSegments(record.notes).join("；"); const land = typeShort(record.type) === "土地" || /^(LG|LA)/i.test(record.propertyNo || ""); const linkedDraft = intakeDrafts.find(draft => draft.id === record._intakeDraftId || draft.linkedRecordId === record.id); const draftValue = (...keys: string[]) => linkedDraft ? intakeValue(linkedDraft.values, ...keys) : ""; const numberOf = (value = "") => Number(String(value).replace(/,/g, "").match(/-?\d+(?:\.\d+)?/)?.[0] || 0); const unitPrice = numberOf(record.price) && numberOf(record.landPing) ? `$${Math.round(numberOf(record.price) * 10000 / numberOf(record.landPing)).toLocaleString("en-US")}` : "—";
      slide.addText("案名：", { x: .32, y: .16, w: 1.05, h: .45, fontFace: "Microsoft JhengHei", fontSize: 18, bold: true, color: "111111", margin: 0 });
      slide.addText(record.caseName || "未命名物件", { x: 1.32, y: .11, w: 8.35, h: .55, fontFace: "Microsoft JhengHei", fontSize: 25, bold: true, color: "111111", margin: 0, fit: "shrink" });
      slide.addShape(pptx.ShapeType.line, { x: 0, y: .7, w: 10, h: 0, line: { color: "555555", width: 1 } });
      slide.addText("地址：", { x: .32, y: .82, w: 1.05, h: .38, fontFace: "Microsoft JhengHei", fontSize: 17, bold: true, color: "111111", margin: 0 });
      slide.addText(record.address || "—", { x: 1.32, y: .75, w: 8.35, h: .52, fontFace: "Microsoft JhengHei", fontSize: 20, bold: true, color: "111111", margin: 0, fit: "shrink" });
      slide.addShape(pptx.ShapeType.line, { x: 0, y: 1.35, w: 10, h: 0, line: { color: "555555", width: 1 } });
      slide.addShape(pptx.ShapeType.roundRect, { x: .25, y: 1.5, w: 5.45, h: 3.85, rectRadius: .08, line: { color: "B7CCC4", width: 1.2 }, fill: { color: "FFFFFF" } });
      slide.addShape(pptx.ShapeType.rect, { x: 5.95, y: 1.55, w: 3.8, h: 2.55, line: { color: "4E5D58", width: 1.3 }, fill: { color: "FFFFFF" } });
      slide.addShape(pptx.ShapeType.rect, { x: 5.95, y: 4.35, w: 3.8, h: 2.55, line: { color: "4E5D58", width: 1.3 }, fill: { color: "FFFFFF" } });
      slide.addText("開發", { x: .42, y: 1.68, w: .75, h: .42, fontFace: "Microsoft JhengHei", fontSize: 16, bold: true, color: "111111", align: "right", margin: 0 });
      slide.addText("：", { x: 1.17, y: 1.68, w: .18, h: .42, fontFace: "Microsoft JhengHei", fontSize: 16, bold: true, color: "111111", margin: 0 });
      slide.addText(developerFullNameText(record.developer) || "—", { x: 1.35, y: 1.6, w: 1.55, h: .55, fontFace: "Microsoft JhengHei", fontSize: 21, bold: true, color: "1648D8", align: "center", margin: 0, fit: "shrink", fill: { color: "FCE9D9" }, line: { color: "D6A77B", width: .8 } });
      slide.addText(land ? "開價" : "委託總價", { x: 3.05, y: 1.68, w: 1, h: .42, fontFace: "Microsoft JhengHei", fontSize: 15, bold: true, color: "111111", align: "right", margin: 0, fit: "shrink" });
      slide.addText("：", { x: 4.05, y: 1.68, w: .2, h: .42, fontFace: "Microsoft JhengHei", fontSize: 15, bold: true, color: "111111", margin: 0 });
      slide.addText(`${record.reducedPrice || record.price || "—"}${record.reducedPrice && record.price ? `（原${record.price}）` : ""}`, { x: 4.25, y: 1.56, w: 1.12, h: .62, fontFace: "Microsoft JhengHei", fontSize: 27, bold: true, color: "E02020", align: "center", margin: 0, fit: "shrink" });
      if (land) {
        addLine(slide, "總地坪", record.landPing ? `${record.landPing.replace(/\s*坪\s*$/, "")} 坪` : "—", .42, 2.25, 2.55); addLine(slide, "每坪單價", unitPrice, 3.05, 2.25, 2.45);
        addLine(slide, "臨路", record.road, .42, 2.78, 2.55); addLine(slide, "座向", record.direction, 3.05, 2.78, 2.45);
        addLine(slide, "面寬", record.frontage, .42, 3.31, 2.55); addLine(slide, "深度", record.depth, 3.05, 3.31, 2.45);
        addLine(slide, "建蔽/容積率", [record.coverage, record.far].filter(Boolean).join("／"), .42, 3.84, 2.55); addLine(slide, "使用分區", record.zoning, 3.05, 3.84, 2.45);
        slide.addText("備註：", { x: .42, y: 4.48, w: 1.05, h: .38, fontFace: "Microsoft JhengHei", fontSize: 14, bold: true, color: "245A4A", margin: 0 });
        slide.addText(noteText, { x: 1.45, y: 4.43, w: 4.2, h: .72, fontFace: "Microsoft JhengHei", fontSize: 14, color: "222222", margin: 0, valign: "top", fit: "shrink" });
      } else {
        addLine(slide, "總地坪", record.landPing ? `${record.landPing.replace(/\s*坪\s*$/, "")} 坪` : "—", .42, 2.2, 2.55); addLine(slide, "總建坪", record.buildingPing ? `${record.buildingPing.replace(/\s*坪\s*$/, "")} 坪` : "—", 3.05, 2.2, 2.45);
        addLine(slide, "室內坪", record.indoorPing ? `${record.indoorPing.replace(/\s*坪\s*$/, "")} 坪` : "—", .42, 2.63, 2.55); addLine(slide, "格局", record.layout, 3.05, 2.63, 2.45);
        addLine(slide, "面寬", record.frontage, .42, 3.06, 2.55); addLine(slide, "深度", record.depth, 3.05, 3.06, 2.45);
        addLine(slide, "臨路", record.road, .42, 3.49, 2.55); addLine(slide, "樓層", floorPptDisplay(record.floor), 3.05, 3.49, 2.45);
        addLine(slide, "朝向", record.direction, .42, 3.92, 2.55); addLine(slide, "車位", parkingShort(record.parking), 3.05, 3.92, 2.45);
        addLine(slide, "管理費", !String(record.managementFee || "").trim() || /^\$?0(?:\.0+)?(?:\s*[\/／]\s*月)?$/.test(String(record.managementFee || "").trim()) || /^無(?:\s*[\/／]\s*月)?$/.test(String(record.managementFee || "").trim()) ? "無$0" : record.managementFee ? `${record.managementFee.replace(/\s*\/月\s*$/, "")}/月` : "無$0", .42, 4.35, 2.55); addLine(slide, "完工日&屋齡", `${draftValue("建築完成日期") || record.builtYear || "—"} ${ageOf(record)}`, 3.05, 4.35, 2.45);
        addLine(slide, "社區名稱", draftValue("大樓名稱") || record.communityName, .42, 4.78, 2.55); addLine(slide, "現況", record.currentState, 3.05, 4.78, 2.45);
        addLine(slide, "鑰匙", record.key, .42, 5.21, 2.55);
        slide.addText("備註：", { x: 3.05, y: 5.21, w: 1.05, h: .38, fontFace: "Microsoft JhengHei", fontSize: 14, bold: true, color: "245A4A", margin: 0 });
        slide.addText(noteText, { x: 4.08, y: 5.18, w: 1.55, h: .55, fontFace: "Microsoft JhengHei", fontSize: 13, color: "222222", margin: 0, valign: "top", fit: "shrink" });
      }
      slide.addText(`進案報件日期：${displayRocDate(record.reportDate) || "—"}`, { x: .32, y: 6.88, w: 3.4, h: .34, fontFace: "Microsoft JhengHei", fontSize: 12, bold: true, color: "333333", margin: 0 });
      slide.addText(`物件編號：${record.propertyNo || "—"}`, { x: 3.6, y: 6.88, w: 2.8, h: .34, fontFace: "Microsoft JhengHei", fontSize: 12, bold: true, color: "333333", align: "center", margin: 0 });
      if (typeShort(record.type) === "土地" || /^(LG|LA)/i.test(record.propertyNo || "")) { const blankOne = pptx.addSlide(); blankOne.background = { color: "FFFFFF" }; const blankTwo = pptx.addSlide(); blankTwo.background = { color: "FFFFFF" }; }
    });
    try { const fileName = `${pptMeetingDateLabel(selectedPptWeek)}開會PPT.pptx`; await pptx.writeFile({ fileName }); setPptPickerOpen(false); flash(`已下載 PPT，共 ${selected.length} 筆物件`); } catch (error) { console.error(error); flash("PPT 下載失敗，請重新整理後再試一次"); }
  };
  const exportPpt = async () => {
    const selected = selectedPptRecords;
    if (!selected.length) return flash("請先選擇要放入 PPT 的物件");
    flash(`正在產生 PPT，共 ${selected.length} 筆物件…`);
    const pptx = new PptxGenJS(); pptx.layout = "LAYOUT_4x3"; pptx.author = "台慶不動產"; pptx.lang = "zh-TW";
    const font = "標楷體";
    const clean = (value = "") => /^(?:0|無|0；無|0;無)$/.test(String(value).trim()) ? "" : String(value || "").trim();
    const num = (value = "") => String(value || "").replace(/,/g, "").match(/-?\d+(?:\.\d+)?/)?.[0] || "";
    const pptCompletionDate = (value = "") => {
      const text = String(value || "").trim();
      const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if (iso) return `${String(Number(iso[1]) - 1911).padStart(3, "0")}.${String(Number(iso[2])).padStart(2, "0")}.${String(Number(iso[3])).padStart(2, "0")}`;
      const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
      return roc ? `${roc[1].padStart(3, "0")}.${roc[2].padStart(2, "0")}.${roc[3].padStart(2, "0")}` : text;
    };
    const pptBuildingAge = (value = "") => {
      const text = String(value || "").trim();
      const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
      const year = iso ? Number(iso[1]) : roc ? Number(roc[1]) + 1911 : 0;
      const age = year ? new Date().getFullYear() - year : NaN;
      return Number.isFinite(age) && age >= 0 ? `約${age}` : "";
    };
    const pptManagementFeeRuns = (value = "") => {
      const raw = String(value || "").trim();
      const noMonthlySuffix = raw.replace(/\s*[\/／]\s*月\s*$/, "").trim();
      if (!noMonthlySuffix || /^\$?0(?:\.0+)?(?:\s*[\/／]\s*月)?$/.test(raw) || /^無(?:\s*[\/／]\s*月)?$/.test(raw)) return [{ text: "無$0", options: { fontFace: font, fontSize: 21 } }];
      if (/[\/／]\s*年\s*$/.test(raw)) return [{ text: raw, options: { fontFace: font, fontSize: 21 } }];
      return [{ text: noMonthlySuffix, options: { fontFace: font, fontSize: 21 } }, { text: "/月", options: { fontFace: font, fontSize: 12 } }];
    };
    const addAlignedLabel = (slide: any, label: string, x: number, y: number, labelSize = 17) => {
      const chars = Array.from(label);
      if (chars.length >= 2 && chars.length <= 4) chars.forEach((char, index) => slide.addText(char, { x: x + index * (.68 / (chars.length - 1)), y, w: .22, h: .4, fontFace: font, fontSize: labelSize, color: "000000", align: "center", margin: 0, breakLine: false }));
      else slide.addText(label, { x, y, w: .9, h: .4, fontFace: font, fontSize: labelSize > 17 ? 16 : 14, color: "000000", align: "center", margin: 0, breakLine: false, fit: "shrink" });
    };
    const addLabel = (slide: any, label: string, value: string, x: number, y: number, w: number, valueColor = "000000", valueSize = 21, labelSize = 17, lineOffset = .39) => {
      addAlignedLabel(slide, label, x, y, labelSize);
      slide.addText("：", { x: x + .88, y, w: .2, h: .36, fontFace: font, fontSize: 17, color: "000000", margin: 0 });
      slide.addText(value || "", { x: x + 1.08, y: y - .04, w: w - 1.08, h: .44, fontFace: font, fontSize: valueSize, color: valueColor, margin: 0, align: "center", fit: "shrink", breakLine: false });
      slide.addShape(pptx.ShapeType.line, { x: x + 1.08, y: y + lineOffset, w: w - 1.13, h: 0, line: { color: "555555", width: .7 } });
    };
    const addRichLabel = (slide: any, label: string, runs: any[], x: number, y: number, w: number) => {
      addAlignedLabel(slide, label, x, y);
      slide.addText("：", { x: x + .88, y, w: .2, h: .36, fontFace: font, fontSize: 17, color: "000000", margin: 0 });
      const safeRuns = runs.filter(run => String(run?.text || "").length > 0);
      slide.addText(safeRuns.length ? safeRuns : [{ text: " ", options: { fontFace: font, fontSize: 12 } }], { x: x + 1.08, y: y - .04, w: w - 1.08, h: .44, fontFace: font, fontSize: 21, color: "000000", margin: 0, align: "center", fit: "shrink", breakLine: false });
      slide.addShape(pptx.ShapeType.line, { x: x + 1.08, y: y + .39, w: w - 1.13, h: 0, line: { color: "555555", width: .7 } });
    };
    const addPptFloorLabel = (slide: any, record: RecordItem, x: number, y: number, w: number) => { const floors = floorPptParts(record.floor, record.titleFloor, record.currentFloor); addAlignedLabel(slide, "樓層", x, y); slide.addText("：", { x: x + .88, y, w: .2, h: .36, fontFace: font, fontSize: 17, color: "000000", margin: 0 }); const valueX = x + 1.08, valueW = w - 1.08, colW = valueW / 2; slide.addText("權狀", { x: valueX, y: y - .10, w: colW, h: .18, fontFace: font, fontSize: 9, color: "000000", align: "center", margin: 0, breakLine: false }); slide.addText(floors.title, { x: valueX, y: y + .09, w: colW, h: .24, fontFace: font, fontSize: 16, color: "000000", align: "center", margin: 0, fit: "shrink", breakLine: false }); slide.addText("現況", { x: valueX + colW, y: y - .10, w: colW, h: .18, fontFace: font, fontSize: 9, color: "000000", align: "center", margin: 0, breakLine: false }); slide.addText(floors.current, { x: valueX + colW, y: y + .09, w: colW, h: .24, fontFace: font, fontSize: 16, color: "000000", align: "center", margin: 0, fit: "shrink", breakLine: false }); slide.addShape(pptx.ShapeType.line, { x: valueX, y: y + .39, w: valueW - .05, h: 0, line: { color: "555555", width: .7 } }); };
    for (const record of selected) {
      const slide = pptx.addSlide(); slide.background = { color: "FFFFFF" };
      if (mergedWeekStarts.length && isMeetingChange(record)) {
        slide.addText(pptMeetingTitle, { x: .4, y: .3, w: 9.2, h: .7, fontFace: font, fontSize: 21 });
        slide.addText("異動回報", { x: .4, y: 1.4, w: 9.2, h: .8, fontFace: font, fontSize: 32, color: "8A581D" });
        slide.addText(record.caseName || "", { x: .4, y: 2.5, w: 9.2, h: 1, fontFace: font, fontSize: 28, fit: "shrink" });
        slide.addText([record.propertyNo, record.address, "目前狀態：" + (record.status || "已封存")].join("\n"), { x: .4, y: 4, w: 9.2, h: 2, fontFace: font, fontSize: 22 });
        continue;
      }
      if (mergedWeekStarts.length) slide.addNotes(pptMeetingTitle + "；" + meetingSourceLabel(record));
      const land = typeShort(record.type) === "土地" || /^(LG|LA)/i.test(record.propertyNo || "");
      const frameColor = "222222";
      const linkedDraft = intakeDrafts.find(draft => draft.id === record._intakeDraftId || draft.linkedRecordId === record.id);
      const draftValue = (...keys: string[]) => linkedDraft ? intakeValue(linkedDraft.values, ...keys) : "";
      const noteText = displayNoteSegments(record.notes).join("；");
      const price = num(record.reducedPrice || record.price);
      const landPing = num(record.landPing);
      const unitPrice = price && landPing ? `$${Math.round(Number(price) * 10000 / Number(landPing)).toLocaleString("en-US")}` : "";
      const pptAge = ageOf(record).match(/\d+年屋/)?.[0] || ageOf(record);
      const leftW = 6.05, rightX = 6.05;
      slide.addText("案名", { x: .05, y: .16, w: .72, h: .55, fontFace: font, fontSize: 16, color: "000000", align: "center", valign: "mid", margin: 0, breakLine: false });
      const pptCaseNameLines = splitPptCaseName(record.caseName || "");
      slide.addText(pptCaseNameLines.join("\n"), { x: .78, y: pptCaseNameLines.length > 1 ? .03 : .08, w: 5.23, h: pptCaseNameLines.length > 1 ? .80 : .72, fontFace: font, fontSize: land ? 31 : 29, color: "000000", align: "center", valign: "mid", margin: 0, fit: "shrink", breakLine: false });
      slide.addText("地址", { x: 6.08, y: .16, w: .68, h: .55, fontFace: font, fontSize: 16, color: "000000", align: "center", valign: "mid", margin: 0, breakLine: false });
      slide.addText(record.address || "", { x: 6.78, y: .08, w: 3.12, h: .72, fontFace: font, fontSize: 19, color: "000000", align: "center", valign: "mid", margin: 0, fit: "shrink", breakLine: false });
      slide.addShape(pptx.ShapeType.line, { x: 0, y: .84, w: 10, h: 0, line: { color: frameColor, width: 1 } });
      slide.addShape(pptx.ShapeType.rect, { x: 0, y: .87, w: 2.756, h: land ? .94 : .787, line: { color: "FCE9D9", transparency: 100 }, fill: { color: "FCE9D9" } });
      slide.addText("開發", { x: .06, y: land ? 1.14 : 1.07, w: .58, h: .35, fontFace: font, fontSize: 15, bold: true, color: "000000", align: "center", margin: 0, breakLine: false });
      slide.addText(developerFullNameText(record.developer) || "", { x: .66, y: land ? 1.08 : 1.0, w: 2.09, h: .52, fontFace: font, fontSize: 19, bold: true, color: "0000FF", align: "center", valign: "mid", margin: 0, fit: "shrink", breakLine: false });
      slide.addText(land ? "開價" : "委託總價", { x: 2.76, y: land ? 1.15 : 1.08, w: 1.12, h: .38, fontFace: font, fontSize: 18, color: "000000", align: "right", margin: 0, breakLine: false });
      slide.addText("：", { x: 3.9, y: land ? 1.15 : 1.08, w: .2, h: .38, fontFace: font, fontSize: 18, margin: 0 });
      slide.addText([{ text: price || "", options: { fontFace: font, fontSize: 37, bold: true, color: "E00000" } }, { text: "萬", options: { fontFace: font, fontSize: 16, color: "000000", breakLine: false } }], { x: 4.1, y: .89, w: 1.8, h: .72, fontFace: font, align: "center", valign: "mid", margin: 0, fit: "shrink", breakLine: false });
      slide.addShape(pptx.ShapeType.line, { x: 0, y: land ? 1.82 : 1.68, w: leftW, h: 0, line: { color: frameColor, width: 1 } });
      if (land) {
        addLabel(slide, "總地坪", landPing ? `${landPing}坪` : "", .08, 2.12, 2.85, "0000FF", 25, 20, .58); addLabel(slide, "每坪單價", unitPrice, 3.02, 2.12, 2.82, "000000", 25, 20, .58);
        addLabel(slide, "臨路", num(record.road) ? `${num(record.road)}米` : clean(record.road), .08, 3.19, 2.85, "000000", 25, 20, .58); addLabel(slide, "座向", record.direction, 3.02, 3.19, 2.82, "000000", 25, 20, .58);
        addLabel(slide, "面寬", num(record.frontage) ? `${num(record.frontage)}米` : clean(record.frontage), .08, 4.26, 2.85, "000000", 25, 20, .58); addLabel(slide, "深度", num(record.depth) ? `${num(record.depth)}米` : clean(record.depth), 3.02, 4.26, 2.82, "000000", 25, 20, .58);
        addAlignedLabel(slide, "建蔽率", .08, 5.08, 14);
        addAlignedLabel(slide, "容積率", .08, 5.48, 14);
        slide.addText("：", { x: .96, y: 5.28, w: .2, h: .36, fontFace: font, fontSize: 17, margin: 0 });
        slide.addText([record.coverage, record.far].filter(Boolean).join("／"), { x: 1.16, y: 5.27, w: 1.67, h: .44, fontFace: font, fontSize: 20, align: "center", margin: 0, fit: "shrink" });
        slide.addShape(pptx.ShapeType.line, { x: 1.16, y: 5.91, w: 1.67, h: 0, line: { color: "555555", width: .7 } });
        addLabel(slide, "使用分區", record.zoning, 3.02, 5.33, 2.82, "000000", 22, 20, .58);
      } else {
        addLabel(slide, "總地坪", landPing ? `${landPing}坪` : "", .08, 1.8, 2.85, "0000FF"); addLabel(slide, "總建坪", num(record.buildingPing) ? `${num(record.buildingPing)}坪` : "", 3.02, 1.8, 2.82, "0000FF");
        addLabel(slide, "室內坪", num(record.indoorPing) ? `${num(record.indoorPing)}坪` : "", .08, 2.36, 2.85, "0000FF"); addRichLabel(slide, "格局", Array.from(record.layout || "").map(char => ({ text: char, options: { fontFace: font, fontSize: /[房廳衛浴陽台]/.test(char) ? 13 : 21 } })), 3.02, 2.36, 2.82);
        addLabel(slide, "面寬", num(record.frontage) ? `${num(record.frontage)}米` : clean(record.frontage), .08, 2.92, 2.85); addLabel(slide, "深度", num(record.depth) ? `${num(record.depth)}米` : clean(record.depth), 3.02, 2.92, 2.82);
        addLabel(slide, "臨路", num(record.road) ? `${num(record.road)}米` : clean(record.road), .08, 3.48, 2.85); addPptFloorLabel(slide, record, 3.02, 3.48, 2.82);
        addLabel(slide, "朝向", record.direction, .08, 4.04, 2.85); addLabel(slide, "車位", parkingShort(record.parking), 3.02, 4.04, 2.82, "000000", 17.5);
        addRichLabel(slide, "管理費", pptManagementFeeRuns(record.managementFee), .08, 4.6, 2.85); addLabel(slide, "社區名稱", draftValue("大樓名稱") || record.communityName, 3.02, 4.6, 2.82, "000000", 18);
        const completionForPpt = draftValue("建築完成日期") || record.completionDate || record.builtYear;
        addLabel(slide, "建築完成日期", pptCompletionDate(completionForPpt), .08, 5.16, 2.85, "000000", 18); addRichLabel(slide, "屋齡", [{ text: pptBuildingAge(completionForPpt), options: { fontFace: font, fontSize: 21 } }, { text: pptBuildingAge(completionForPpt) ? "年屋" : "", options: { fontFace: font, fontSize: 12 } }], 3.02, 5.16, 2.82);
        addLabel(slide, "現況", record.currentState, .08, 5.72, 2.85); addLabel(slide, "鑰匙", record.key, 3.02, 5.72, 2.82);
      }
      const notesY = land ? 6.40 : 6.28;
      addAlignedLabel(slide, "備註", .08, notesY);
      slide.addText("：", { x: .96, y: notesY, w: .2, h: .36, fontFace: font, fontSize: 17, color: "000000", margin: 0 });
      slide.addText(noteText, { x: 1.16, y: notesY, w: 4.61, h: .72, fontFace: font, fontSize: 16, color: "000000", margin: 0, align: "left", valign: "top", fit: "shrink" });
      slide.addShape(pptx.ShapeType.line, { x: 0, y: 7.18, w: leftW, h: 0, line: { color: frameColor, width: 1 } });
      slide.addText(`進案報件日期：${displayRocDate(record.reportDate) || ""}`, { x: .05, y: 7.22, w: 2.8, h: .24, fontFace: font, fontSize: 11, color: "000000", margin: 0 });
      slide.addText(`物件編號：${record.propertyNo || ""}`, { x: 3.1, y: 7.22, w: 2.9, h: .24, fontFace: font, fontSize: 11, color: "000000", align: "center", margin: 0 });
      slide.addShape(pptx.ShapeType.rect, { x: rightX, y: 1.0, w: 3.94, h: 3.15, line: { color: "FFFFFF", transparency: 100 }, fill: { color: "FFFFFF", transparency: 100 } });
      slide.addShape(pptx.ShapeType.rect, { x: rightX, y: 4.15, w: 3.94, h: 3.15, line: { color: "FFFFFF", transparency: 100 }, fill: { color: "FFFFFF", transparency: 100 } });
      const assetPair = pptAssetPairForRecord(record);
      if (assetPair?.gif) {
        const gif = await readPptImage(assetPair.gif).catch(error => { console.error(error); return null; });
        if (gif) slide.addImage({ data: gif.data, ...containPptImage(gif, rightX, 1.0, 3.94, 3.15) });
      }
      if (assetPair?.layout) {
        const layoutImage = await readPptImage(assetPair.layout).catch(error => { console.error(error); return null; });
        if (layoutImage) slide.addImage({ data: layoutImage.data, ...containPptImage(layoutImage, rightX, 4.15, 3.94, 3.15) });
      }
      if (land) { const blankOne = pptx.addSlide(); blankOne.background = { color: "FFFFFF" }; const blankTwo = pptx.addSlide(); blankTwo.background = { color: "FFFFFF" }; }
    }
    try { const fileName = `${pptMeetingDateLabel(selectedPptWeek)}開會PPT.pptx`; await pptx.writeFile({ fileName }); setPptPickerOpen(false); flash(`已下載 PPT，共 ${selected.length} 筆物件`); } catch (error) { console.error(error); flash("PPT 下載失敗，請再試一次"); }
  };
  // Cloud backup intentionally excludes locally stored photo payloads.
  // Textual photo notes stay with the record, while real images remain on this computer.
  const cloudData = () => ({
    records: records.map(({ photos, ...record }) => record),
    settings: { personnel: settings.personnel, inventoryGroups: settings.inventoryGroups, windowShowcaseSlots: settings.windowShowcaseSlots, windowShowcaseHistory: settings.windowShowcaseHistory, windowShowcasePendingSlots: settings.windowShowcasePendingSlots, windowShowcaseNeedsSync: settings.windowShowcaseNeedsSync, bookReviewCurrentDate: settings.bookReviewCurrentDate, bookReviewNextDate: settings.bookReviewNextDate, expiry591: settings.expiry591, expiry5168: settings.expiry5168, brokerExpiry: settings.brokerExpiry },
    intake: { raw: intakeRaw, drafts: intakeDrafts, deletedIds: intakeDeletedIds },
    tour: { date: tourDate, title: tourTitle, items: tourItems, modifiedAt: tourModifiedAt, history: tourHistory },
    pptWeeks: (() => {
      try {
        const weeks = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
        return Object.fromEntries(Object.entries(weeks).map(([week, value]) => {
          const saved = value && typeof value === "object" ? value as { mergedWeeks?: string[]; extraIds?: string[]; orderIds?: string[]; adHocRecords?: RecordItem[]; confirmedSnapshots?: Record<string, RecordItem> } : {};
          return [week, {
            mergedWeeks: Array.isArray(saved.mergedWeeks) ? saved.mergedWeeks : [],
            extraIds: Array.isArray(saved.extraIds) ? saved.extraIds : [],
            orderIds: Array.isArray(saved.orderIds) ? saved.orderIds : [],
            adHocRecords: Array.isArray(saved.adHocRecords) ? saved.adHocRecords.map(({ photos, ...record }) => record) : [],
            confirmedSnapshots: Object.fromEntries(Object.entries(saved.confirmedSnapshots || {}).map(([id, snapshot]) => {
              const { photos, ...record } = snapshot;
              return [id, record];
            })),
          }];
        }));
      } catch { return {}; }
    })(),
  });
  const cloudPayloadFingerprint = (value: string) => {
    let hash = 2166136261;
    for (let index = 0; index < value.length; index += 1) {
      hash ^= value.charCodeAt(index);
      hash = Math.imul(hash, 16777619);
    }
    return `${value.length}:${(hash >>> 0).toString(16)}`;
  };
  const acquireCloudUploadLease = () => {
    const now = Date.now();
    try {
      const current = JSON.parse(localStorage.getItem(CLOUD_UPLOAD_LEASE_KEY) || "null") as { owner?: string; expiresAt?: number } | null;
      if (current?.owner && current.owner !== cloudTabIdRef.current && Number(current.expiresAt || 0) > now) return false;
      localStorage.setItem(CLOUD_UPLOAD_LEASE_KEY, JSON.stringify({ owner: cloudTabIdRef.current, expiresAt: now + 45000 }));
      const confirmed = JSON.parse(localStorage.getItem(CLOUD_UPLOAD_LEASE_KEY) || "null") as { owner?: string } | null;
      return confirmed?.owner === cloudTabIdRef.current;
    } catch { return true; }
  };
  const releaseCloudUploadLease = () => {
    try {
      const current = JSON.parse(localStorage.getItem(CLOUD_UPLOAD_LEASE_KEY) || "null") as { owner?: string } | null;
      if (current?.owner === cloudTabIdRef.current) localStorage.removeItem(CLOUD_UPLOAD_LEASE_KEY);
    } catch {}
  };
  const cloudFetchWithTimeout = async (input: RequestInfo | URL, init?: RequestInit, timeoutMs = 25000) => {
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), timeoutMs);
    try {
      return await fetch(input, { ...init, signal: controller.signal });
    } catch (error) {
      if (controller.signal.aborted) throw new Error("雲端連線逾時，請確認網路後按「立即重試上傳」");
      throw error;
    } finally {
      window.clearTimeout(timer);
    }
  };
  const cloudTokenExpiresSoon = (token = "") => {
    try {
      const encoded = token.split(".")[1] || "";
      const normalized = encoded.replace(/-/g, "+").replace(/_/g, "/").padEnd(Math.ceil(encoded.length / 4) * 4, "=");
      const payload = JSON.parse(atob(normalized));
      return !payload.exp || Number(payload.exp) * 1000 <= Date.now() + 60000;
    } catch { return true; }
  };
  const refreshCloudSession = async (force = false) => {
    const current = cloudSession;
    if (!current?.accessToken) return null;
    if (!force && !cloudTokenExpiresSoon(current.accessToken)) return current;
    if (!current.refreshToken || !settings.supabaseUrl || !settings.supabaseKey) return null;
    try {
      const res = await cloudFetchWithTimeout(`${settings.supabaseUrl.replace(/\/$/, "")}/auth/v1/token?grant_type=refresh_token`, { method: "POST", headers: { apikey: settings.supabaseKey, "Content-Type": "application/json" }, body: JSON.stringify({ refresh_token: current.refreshToken }) });
      const data = await res.json();
      if (!res.ok || !data.access_token) return null;
      const next = { accessToken: data.access_token, refreshToken: data.refresh_token || current.refreshToken, email: data.user?.email || current.email };
      setCloudSession(next);
      localStorage.setItem(CLOUD_SESSION_KEY, JSON.stringify(next));
      return next;
    } catch { return null; }
  };
  const cloudHeaders = (session = cloudSession) => ({ apikey: settings.supabaseKey, Authorization: `Bearer ${session?.accessToken || ""}`, "Content-Type": "application/json" });
  const supabasePush = async (quiet = false) => {
    if (!cloudSession?.accessToken) { if (!quiet) flash("請先登入雲端帳號"); return false; }
    if (!settings.supabaseUrl || !settings.supabaseKey) { if (!quiet) flash("請先填入 Supabase Publishable key"); return false; }
    // 雲端讀取前已排定的自動上傳可能稍後才執行；合併保護期間直接略過，避免成功後又顯示失敗。
    if (quiet && Date.now() < cloudPullGuardUntilRef.current) return true;
    if (quiet && Date.now() < cloudRetryAfterRef.current) {
      setCloudUploadState("failed");
      setCloudUploadError("雲端暫時忙碌，已停止自動重試；稍後會再同步");
      return false;
    }
    if (cloudPushInFlightRef.current) return cloudPushInFlightRef.current;
    if (!acquireCloudUploadLease()) {
      setCloudUploadState("idle");
      setCloudUploadError("另一個總表分頁正在同步；完成後會讀取最新資料");
      if (!quiet) flash("另一個總表分頁正在同步，請稍後再試");
      return false;
    }
    let pushTimedOut = false;
    let pushTimeout: number | null = null;
    const pushTask = (async () => {
      cloudLocalPendingRef.current = true;
      localStorage.setItem(CLOUD_LOCAL_PENDING_KEY, "1");
      setCloudUploadState("uploading");
      setCloudUploadError("");
      try {
        let session = await refreshCloudSession();
        if (!session) throw new Error("登入已過期，請到設定重新登入雲端帳號");
        const url = `${settings.supabaseUrl.replace(/\/$/, "")}/rest/v1/${settings.supabaseTable}`;
        // 上傳前確認雲端版本；舊分頁不可再用整包舊資料覆蓋較新的雲端內容。
        const knownUpdatedAt = localStorage.getItem(CLOUD_LAST_UPLOAD_KEY) || cloudLastUploadAt || "";
        const checkResponse = await cloudFetchWithTimeout(`${url}?id=eq.${encodeURIComponent(settings.supabaseRecord)}&select=updated_at`, { headers: cloudHeaders(session) });
        const checkRows = await checkResponse.json();
        if (!checkResponse.ok) throw new Error("無法確認雲端版本，已停止上傳以保護資料");
        const remoteUpdatedAt = String(checkRows[0]?.updated_at || "");
        if (remoteUpdatedAt && knownUpdatedAt && Date.parse(remoteUpdatedAt) > Date.parse(knownUpdatedAt) + 500) {
          setCloudRemoteUpdateAt(remoteUpdatedAt);
          throw new Error("雲端有較新資料，請先按「雲端有新資料－讀取」後再繼續修改");
        }
        const cloudContent = JSON.stringify(cloudData());
        const fingerprint = cloudPayloadFingerprint(cloudContent);
        if (fingerprint === cloudLastUploadedFingerprintRef.current) {
          cloudLocalPendingRef.current = false;
          localStorage.removeItem(CLOUD_LOCAL_PENDING_KEY);
          setCloudUploadState("complete");
          return true;
        }
        const uploadedAt = new Date().toISOString();
        const payload = `{"id":${JSON.stringify(settings.supabaseRecord)},"data":${cloudContent},"updated_at":${JSON.stringify(uploadedAt)}}`;
        let res = await cloudFetchWithTimeout(url, { method: "POST", headers: { ...cloudHeaders(session), Prefer: "resolution=merge-duplicates,return=minimal" }, body: payload });
        // Access token 剛失效時只重新整理一次後重送，避免資料停留在「上傳中」。
        if (res.status === 401) {
          session = await refreshCloudSession(true);
          if (!session) throw new Error("登入已過期，請到設定重新登入雲端帳號");
          res = await cloudFetchWithTimeout(url, { method: "POST", headers: { ...cloudHeaders(session), Prefer: "resolution=merge-duplicates,return=minimal" }, body: payload });
        }
        if (!res.ok) {
          const reason = (await res.text()).replace(/\s+/g, " ").slice(0, 180);
          throw new Error(reason || `雲端回應 ${res.status}`);
        }
        if (pushTimedOut) return false;
        cloudLocalPendingRef.current = false;
        localStorage.removeItem(CLOUD_LOCAL_PENDING_KEY);
        setCloudLastUploadAt(uploadedAt);
        setCloudRemoteUpdateAt("");
        localStorage.setItem(CLOUD_LAST_UPLOAD_KEY, uploadedAt);
        cloudLastUploadedFingerprintRef.current = fingerprint;
        cloudRetryAfterRef.current = 0;
        setCloudUploadState("complete");
        if (!quiet) flash("雲端同步完成");
        return true;
      } catch (error) {
        if (pushTimedOut) return false;
        const reason = error instanceof Error && error.message ? error.message : "網路或雲端設定異常";
        cloudRetryAfterRef.current = Date.now() + 60000;
        setCloudUploadState("failed");
        setCloudUploadError(reason);
        if (!quiet) flash(`雲端同步失敗：${reason}`);
        return false;
      }
    })();
    const timeoutTask = new Promise<boolean>(resolve => {
      pushTimeout = window.setTimeout(() => {
        pushTimedOut = true;
        cloudLocalPendingRef.current = false;
        localStorage.removeItem(CLOUD_LOCAL_PENDING_KEY);
        cloudRetryAfterRef.current = Date.now() + 60000;
        setCloudUploadState("failed");
        setCloudUploadError("雲端同步逾時，請確認網路後按「立即重試上傳」");
        if (!quiet) flash("雲端同步逾時，請重新上傳");
        resolve(false);
      }, 35000);
    });
    const guardedTask = Promise.race([pushTask, timeoutTask]);
    cloudPushInFlightRef.current = guardedTask;
    try { return await guardedTask; }
    finally {
      if (pushTimeout) window.clearTimeout(pushTimeout);
      if (cloudPushInFlightRef.current === guardedTask) cloudPushInFlightRef.current = null;
      releaseCloudUploadLease();
    }
  };
  const supabasePull = async (automatic = false, quiet = false) => {
    if (!cloudSession?.accessToken) return flash("請先登入雲端帳號");
    // 讀取前先取消尚未執行的 6 秒自動上傳，避免舊畫面在合併後回推雲端。
    if (cloudSyncTimerRef.current) {
      window.clearTimeout(cloudSyncTimerRef.current);
      cloudSyncTimerRef.current = null;
    }
    cloudPullGuardUntilRef.current = Date.now() + 1500;
    try {
      const session = await refreshCloudSession();
      if (!session) throw new Error("cloud session expired");
      const url = `${settings.supabaseUrl.replace(/\/$/, "")}/rest/v1/${settings.supabaseTable}?id=eq.${encodeURIComponent(settings.supabaseRecord)}&select=data,updated_at`;
      const res = await cloudFetchWithTimeout(url, { headers: cloudHeaders(session) }); const rows = await res.json(); const data = rows[0]?.data;
      if (!res.ok || !data?.records) throw new Error();
      // Google 表單的新進資料必須先進草稿。即使此刻本機剛好有尚待上傳的編輯，
      // 也只合併草稿（依草稿識別與時間保留較新內容），不覆蓋正式案件或設定。
      // 這也避免版本檢查與完整下載之間短暫產生 pending 時，把新表單整筆擋掉。
      if (automatic && data.intake) {
        const remoteDrafts = Array.isArray(data.intake.drafts) ? data.intake.drafts : [];
        const deletedIds = [...new Set([...intakeDeletedIds, ...(Array.isArray(data.intake.deletedIds) ? data.intake.deletedIds.map(String) : []), ...remoteDrafts.filter(isLegacyTestIntakeDraft).map((draft: IntakeData) => draft.id)])];
        setIntakeDeletedIds(deletedIds);
        setIntakeDrafts(previous => reconcileIntakeDraftLinks(mergeIntakeDrafts(previous, remoteDrafts, deletedIds), [...records, ...data.records]));
        setIntakeRaw(previous => previous || data.intake.raw || "");
        setSelectedIntakeId(previous => previous && !deletedIds.includes(previous) ? previous : "");
      }
      // 自動同步絕不覆蓋本機尚未成功上傳的內容，例如剛輸入的照片文字。
      if (automatic && cloudLocalPendingRef.current) return;
      const confirmationRecords = (data.records as RecordItem[]).map(record => normalizeRecordPings(applySourceLayoutFixes([record])[0])).filter(isActiveCommission);
      setCloudConfirmationRecords(confirmationRecords);
      if (rows[0]?.updated_at) { setCloudLastUploadAt(rows[0].updated_at); setCloudRemoteUpdateAt(""); localStorage.setItem(CLOUD_LAST_UPLOAD_KEY, rows[0].updated_at); }
      if (automatic || confirm("雲端資料將與本機資料合併，本機已修改但尚未同步的同一筆資料將以雲端版本為準。確定嗎？")) {
        const requiredCaseImportPending = !(data.records as RecordItem[]).some(record => String(record.propertyNo || "").trim().toUpperCase() === "LA0046219" && record._requiredCaseImport === REQUIRED_CASE_IMPORT_LA0046219);
        cloudSkipNextPushRef.current = !requiredCaseImportPending;
        cloudPullGuardUntilRef.current = requiredCaseImportPending ? 0 : Date.now() + 1500;
        setRecords(prev => {
          const map = new Map(prev.map(r => [r.id, r]));
          data.records.forEach((r: RecordItem) => {
            const normalized = normalizeRecordPings(applySourceLayoutFixes([r])[0]);
            const local = map.get(normalized.id);
            map.set(normalized.id, { ...local, ...normalized, photos: normalized.photos || local?.photos || [] } as RecordItem);
          });
          return ensureRequiredCaseImports([...map.values()]);
        });
        if (data.settings) setSettings(previous => ({ ...previous, ...(data.settings.bookReviewCurrentDate ? { bookReviewCurrentDate: data.settings.bookReviewCurrentDate } : {}), ...(data.settings.bookReviewNextDate ? { bookReviewNextDate: data.settings.bookReviewNextDate } : {}), ...(data.settings.expiry591 ? { expiry591: data.settings.expiry591 } : {}), ...(data.settings.expiry5168 ? { expiry5168: data.settings.expiry5168 } : {}), ...(data.settings.brokerExpiry ? { brokerExpiry: data.settings.brokerExpiry } : {}), ...(Array.isArray(data.settings.inventoryGroups) ? { inventoryGroups: data.settings.inventoryGroups } : {}), ...(Array.isArray(data.settings.windowShowcaseSlots) ? { windowShowcaseSlots: data.settings.windowShowcaseSlots } : {}), ...(Array.isArray(data.settings.windowShowcaseHistory) ? { windowShowcaseHistory: data.settings.windowShowcaseHistory } : {}), ...(Array.isArray(data.settings.windowShowcasePendingSlots) ? { windowShowcasePendingSlots: data.settings.windowShowcasePendingSlots } : {}), ...(typeof data.settings.windowShowcaseNeedsSync === "boolean" ? { windowShowcaseNeedsSync: data.settings.windowShowcaseNeedsSync } : {}), ...(Array.isArray(data.settings.personnel) && data.settings.personnel.length > 0 ? { personnel: mergeSuppliedPersonnel(data.settings.personnel) } : {}) }));
        if (data.intake) {
          const remoteDrafts = Array.isArray(data.intake.drafts) ? data.intake.drafts : [];
          const deletedIds = [...new Set([...intakeDeletedIds, ...(Array.isArray(data.intake.deletedIds) ? data.intake.deletedIds.map(String) : []), ...remoteDrafts.filter(isLegacyTestIntakeDraft).map((draft: IntakeData) => draft.id)])];
          setIntakeDeletedIds(deletedIds);
          setIntakeRaw(previous => previous || data.intake.raw || "");
          setIntakeDrafts(previous => reconcileIntakeDraftLinks(mergeIntakeDrafts(previous, remoteDrafts, deletedIds), [...records, ...data.records]));
          setSelectedIntakeId(previous => previous && !deletedIds.includes(previous) ? previous : data.intake.selectedId && !deletedIds.includes(data.intake.selectedId) ? data.intake.selectedId : "");
        }
        if (data.tour) {
          const remoteModifiedAt = String(data.tour.modifiedAt || "");
          const remoteStamp = Date.parse(remoteModifiedAt);
          const localStamp = Date.parse(tourModifiedAt || "");
          if (!tourModifiedAt || (Number.isFinite(remoteStamp) && remoteStamp > localStamp)) {
            setTourDate(data.tour.date || today());
            setTourTitle(data.tour.title || "");
            setTourItems(data.tour.items || []);
            setTourHistory(Array.isArray(data.tour.history) ? data.tour.history : []);
            setTourModifiedAt(remoteModifiedAt || new Date().toISOString());
          }
        }
        if (data.pptWeeks && typeof data.pptWeeks === "object") {
          try {
            const localWeeks = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
            const mergedWeeks = { ...localWeeks, ...data.pptWeeks };
            Object.entries(data.pptWeeks).forEach(([week, value]) => {
              const cloudWeek = value && typeof value === "object" ? value as { mergedWeeks?: string[]; extraIds?: string[]; orderVersion?: string; orderIds?: string[]; adHocRecords?: RecordItem[]; confirmedSnapshots?: Record<string, RecordItem> } : {};
              const localWeek = localWeeks[week] || {};
              const validOrderSource = cloudWeek.orderVersion === PPT_ORDER_RULE_VERSION ? cloudWeek : localWeek.orderVersion === PPT_ORDER_RULE_VERSION ? localWeek : null;
              const localSnapshots = localWeek.confirmedSnapshots || {};
              const localAdHoc = new Map<string, RecordItem>((localWeek.adHocRecords || []).map((record: RecordItem) => [record.id, record]));
              const requiredExtraIds = week === "2026-08-08"
                ? records.filter(record => ["LA0060477", "LG0128613"].includes(String(record.propertyNo || "").trim())).map(record => record.id)
                : [];
              mergedWeeks[week] = {
                ...localWeek,
                ...cloudWeek,
                // 手動加入週報的案件可能在不同電腦建立；雲端與本機必須取聯集，不能由較舊的一方覆蓋刪除。
                extraIds: [...new Set([...(Array.isArray(localWeek.extraIds) ? localWeek.extraIds : []), ...(Array.isArray(cloudWeek.extraIds) ? cloudWeek.extraIds : []), ...requiredExtraIds])],
                orderIds: validOrderSource && Array.isArray(validOrderSource.orderIds) ? validOrderSource.orderIds : [],
                orderVersion: PPT_ORDER_RULE_VERSION,
                adHocRecords: (cloudWeek.adHocRecords || []).map(record => ({ ...localAdHoc.get(record.id), ...record, photos: localAdHoc.get(record.id)?.photos || [] })),
                confirmedSnapshots: Object.fromEntries(Object.entries(cloudWeek.confirmedSnapshots || {}).map(([id, record]) => {
                  const local = localSnapshots[id] || records.find(item => item.id === id);
                  return [id, { ...local, ...record, photos: local?.photos || [] }];
                })),
              };
            });
            localStorage.setItem(PPT_WEEK_SELECTIONS_KEY, JSON.stringify(mergedWeeks));
            const current = mergedWeeks[pptWeekStart] || {};
            setPptMergedWeeks(Array.isArray(current.mergedWeeks) ? current.mergedWeeks : []);
            setPptExtraIds(Array.isArray(current.extraIds) ? current.extraIds : []);
            setPptOrderIds(current.orderVersion === PPT_ORDER_RULE_VERSION && Array.isArray(current.orderIds) ? current.orderIds : []);
            setPptAdHocRecords(Array.isArray(current.adHocRecords) ? current.adHocRecords : []);
            setPptConfirmedSnapshots(current.confirmedSnapshots && typeof current.confirmedSnapshots === "object" ? current.confirmedSnapshots : {});
          } catch {}
        } else {
          window.setTimeout(() => { void supabasePush(true); }, 0);
        }
        // 若此次雲端內容與本機完全相同，不會觸發 snapshot effect；短暫後解除標記，避免擋到下一次真正儲存。
        window.setTimeout(() => { cloudSkipNextPushRef.current = false; }, 1500);
        cloudLocalPendingRef.current = false;
        localStorage.removeItem(CLOUD_LOCAL_PENDING_KEY);
        setCloudUploadState("complete");
        setCloudUploadError("");
        if (!quiet) flash(automatic ? "已讀取雲端最新資料" : "雲端資料已合併到本機");
      }
    } catch (error) {
      const reason = error instanceof Error && error.message ? error.message : "雲端讀取失敗，請檢查登入與設定";
      setCloudUploadState("failed");
      setCloudUploadError(reason);
      if (!quiet) flash(automatic ? `自動同步失敗：${reason}` : `雲端讀取失敗：${reason}`);
    }
  };
  const supabasePullIfChanged = async () => {
    if (!cloudSession?.accessToken || !settings.supabaseUrl || !settings.supabaseKey || cloudLocalPendingRef.current) return;
    try {
      const session = await refreshCloudSession();
      if (!session) return;
      const url = `${settings.supabaseUrl.replace(/\/$/, "")}/rest/v1/${settings.supabaseTable}?id=eq.${encodeURIComponent(settings.supabaseRecord)}&select=updated_at`;
      const response = await cloudFetchWithTimeout(url, { headers: cloudHeaders(session) });
      const rows = await response.json();
      if (!response.ok || !rows[0]?.updated_at) return;
      const remoteUpdatedAt = String(rows[0].updated_at);
      const knownUpdatedAt = localStorage.getItem(CLOUD_LAST_UPLOAD_KEY) || cloudLastUploadAt || "";
      if (!knownUpdatedAt || Date.parse(remoteUpdatedAt) > Date.parse(knownUpdatedAt) + 500) {
        setCloudRemoteUpdateAt(remoteUpdatedAt);
        // 另一台電腦已完成上傳時，直接合併最新正式資料；不用等待手動按鈕。
        void supabasePull(true, true);
      } else setCloudRemoteUpdateAt("");
    } catch {}
  };
  const supabaseSignIn = async (email: string, password: string, signUp = false) => {
    if (!settings.supabaseKey) return flash("請先貼上 Supabase Publishable key");
    try {
      const endpoint = signUp ? "/auth/v1/signup" : "/auth/v1/token?grant_type=password";
      const res = await fetch(`${settings.supabaseUrl.replace(/\/$/, "")}${endpoint}`, { method: "POST", headers: { apikey: settings.supabaseKey, "Content-Type": "application/json" }, body: JSON.stringify({ email, password }) });
      const data = await res.json(); if (!res.ok) throw new Error(data?.message || data?.error_description || "");
      if (!data.access_token) { flash("註冊完成，請先到 Email 收信完成驗證後再登入"); return; }
      const session = { accessToken: data.access_token, refreshToken: data.refresh_token, email: data.user?.email || email };
      setCloudSession(session); localStorage.setItem(CLOUD_SESSION_KEY, JSON.stringify(session)); flash("雲端帳號登入完成");
    } catch { flash(signUp ? "註冊失敗，請檢查 Email 與密碼" : "登入失敗，請檢查 Email 與密碼"); }
  };
  const supabaseSignOut = () => { setCloudSession(null); localStorage.removeItem(CLOUD_SESSION_KEY); flash("已登出雲端帳號"); };
  const openMonthlyProgress = async () => {
    // 先讀取雲端回報，下一個畫面更新後才開啟進度；避免拿到更新前的 records。
    if (cloudSession?.accessToken) await supabasePull(true, true);
    setMonthlyProgressOpen(true);
    if (!cloudSession?.accessToken) return;
    try {
      const session = await refreshCloudSession();
      if (!session) return;
      const response = await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/case_file_front_access?select=person_id,last_entered_at`, { headers: cloudHeaders(session) });
      const rows = await response.json();
      if (response.ok && Array.isArray(rows)) setFrontLastLogins(Object.fromEntries(rows.map((row: { person_id: string; last_entered_at: string }) => [row.person_id, row.last_entered_at])));
    } catch {}
  };
  // 僅正式資料內容可觸發上傳；目前選到哪筆草稿、切到哪一週等畫面狀態不算資料修改。
  const cloudSnapshot = JSON.stringify({ records, personnel: settings.personnel, inventoryGroups: settings.inventoryGroups, bookReviewCurrentDate: settings.bookReviewCurrentDate, bookReviewNextDate: settings.bookReviewNextDate, expiry591: settings.expiry591, expiry5168: settings.expiry5168, brokerExpiry: settings.brokerExpiry, intakeRaw, intakeDrafts, intakeDeletedIds, tourDate, tourTitle, tourItems, tourModifiedAt, tourHistory, pptMergedWeeks, pptExtraIds, pptOrderIds, pptAdHocRecords, pptConfirmedSnapshots });
  useEffect(() => {
    if (internalView || tab === "public" || !storageReady) return;
    if (cloudSkipNextPushRef.current || Date.now() < cloudPullGuardUntilRef.current) {
      cloudSyncBaselineRef.current = cloudSnapshot;
      cloudLastUploadedFingerprintRef.current = cloudPayloadFingerprint(JSON.stringify(cloudData()));
      return;
    }
    if (!cloudSyncBaselineRef.current) {
      cloudSyncBaselineRef.current = cloudSnapshot;
      cloudLastUploadedFingerprintRef.current = cloudPayloadFingerprint(JSON.stringify(cloudData()));
      return;
    }
    if (cloudSyncBaselineRef.current === cloudSnapshot) return;
    cloudSyncBaselineRef.current = cloudSnapshot;
    if (!cloudSession?.accessToken || !settings.supabaseKey) return;
    if (Date.now() < cloudRetryAfterRef.current) {
      setCloudUploadState("failed");
      setCloudUploadError("雲端暫時忙碌，已停止自動重試；可稍後到設定手動重試");
      return;
    }
    cloudLocalPendingRef.current = true;
    localStorage.setItem(CLOUD_LOCAL_PENDING_KEY, "1");
    setCloudUploadState("idle");
    setCloudUploadError("");
    if (cloudSyncTimerRef.current) window.clearTimeout(cloudSyncTimerRef.current);
    cloudSyncTimerRef.current = window.setTimeout(() => { void supabasePush(true); }, 6000);
    return () => { if (cloudSyncTimerRef.current) window.clearTimeout(cloudSyncTimerRef.current); };
  }, [storageReady, cloudSnapshot, cloudSession?.accessToken, settings.supabaseKey, internalView, tab]);
  useEffect(() => {
    if (internalView || tab === "public" || !cloudSession?.accessToken || !settings.supabaseUrl || !settings.supabaseKey) return;
    const pullKey = `${settings.supabaseUrl}|${settings.supabaseTable}|${settings.supabaseRecord}|${cloudSession.email || "signed-in"}`;
    if (cloudAutoPullRef.current === pullKey) return;
    cloudAutoPullRef.current = pullKey;
    if (localStorage.getItem("property-desk-import-prefer-local-once") === "1") { localStorage.removeItem("property-desk-import-prefer-local-once"); return; }
    // 登入時以雲端正式資料為準；舊電腦留下的 pending 標記不可直接觸發整包上傳覆蓋雲端。
    cloudLocalPendingRef.current = false;
    localStorage.removeItem(CLOUD_LOCAL_PENDING_KEY);
    setCloudUploadState("idle");
    void supabasePull(true);
  }, [cloudSession?.accessToken, cloudSession?.email, settings.supabaseUrl, settings.supabaseKey, settings.supabaseTable, settings.supabaseRecord, localCloudChangesPending, internalView, tab]);
  // 管理模式開啟期間每 15 秒只檢查雲端時間戳；真的有新資料才下載完整內容。
  useEffect(() => {
    if (internalView || tab === "public" || !cloudSession?.accessToken || !settings.supabaseUrl || !settings.supabaseKey) return;
    void supabasePullIfChanged();
    const timer = window.setInterval(() => { void supabasePullIfChanged(); }, 15000);
    return () => window.clearInterval(timer);
  }, [cloudSession?.accessToken, settings.supabaseUrl, settings.supabaseKey, settings.supabaseTable, settings.supabaseRecord, cloudLastUploadAt, internalView, tab]);
  // 切回此分頁時立即檢查並自動合併較新的雲端資料。
  useEffect(() => {
    if (internalView || tab === "public" || !cloudSession?.accessToken || !settings.supabaseUrl || !settings.supabaseKey) return;
    const refreshWhenVisible = () => {
      if (document.visibilityState === "hidden") return;
      const now = Date.now();
      if (now - cloudFocusPullAtRef.current < 2500) return;
      cloudFocusPullAtRef.current = now;
      void supabasePullIfChanged();
    };
    window.addEventListener("focus", refreshWhenVisible);
    document.addEventListener("visibilitychange", refreshWhenVisible);
    return () => {
      window.removeEventListener("focus", refreshWhenVisible);
      document.removeEventListener("visibilitychange", refreshWhenVisible);
    };
  }, [cloudSession?.accessToken, settings.supabaseUrl, settings.supabaseKey, settings.supabaseTable, settings.supabaseRecord, internalView, tab]);

  const openPublic = () => { setTab("public"); setPublicUnlocked(false); setPublicPersonId(""); setPublicInventoryGroups([]); setPublicLoginLeaderGroup(null); setPublicScope("mine"); setPassword(""); };
  const logoutPublic = () => { if (Date.now() < publicReportHoldUntil) return flash(`回報正在保護送出，請等待 ${Math.max(1, Math.ceil((publicReportHoldUntil - Date.now()) / 1000))} 秒`); publicLoginAttemptRef.current += 1; localStorage.removeItem("case-file-public-daily-login"); setPendingPublicRestoreId(""); setPublicAuthReady(true); setPublicUnlocked(false); setPublicPersonId(""); setPublicInventoryGroups([]); setPublicLoginLeaderGroup(null); setPublicScope("mine"); setPublicExpiryFilter("all"); setPublicQuery(""); setPassword(""); flash("已登出業務帳號"); };
  const rememberPublicLogin = (personId: string, nationalId = "") => localStorage.setItem("case-file-public-daily-login", JSON.stringify({ date: today(), personId, nationalId }));
  const recordPublicEntry = async (nationalId: string) => {
    try { await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_touch`, { method: "POST", headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" }, body: JSON.stringify({ p_national_id: nationalId }) }); } catch {}
  };
  useEffect(() => {
    if (!(internalView || tab === "public") || !publicUnlocked) return;
    const header = document.querySelector<HTMLElement>(".public-head");
    if (!header || header.querySelector(".public-logout")) return;
    const button = document.createElement("button");
    button.type = "button";
    button.className = "public-logout";
    button.textContent = "登出";
    button.addEventListener("click", logoutPublic);
    header.firstElementChild?.append(button);
    return () => { button.removeEventListener("click", logoutPublic); button.remove(); };
  }, [internalView, tab, publicUnlocked]);
  const fetchPublicCloudVersion = async () => {
    const response = await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_version`, {
      method: "POST",
      headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" },
      body: "{}"
    });
    if (!response.ok) throw new Error("front version check failed");
    return String(await response.json() || "");
  };
  const unlock = async (requestedId?: unknown, options?: { preserveScope?: boolean; quiet?: boolean; cloudVersion?: string }) => {
    const attempt = ++publicLoginAttemptRef.current;
    const restoring = typeof requestedId === "string";
    const normalizeLoginId = (value: unknown = "") => String(value ?? "").trim().replace(/\s+/g, "").toUpperCase();
    const activePeople = settings.personnel.filter(p => (p.status || "在職") === "在職" && normalizeLoginId(p.nationalId));
    const loginId = normalizeLoginId(typeof requestedId === "string" ? requestedId : password);
    if (!loginId) { if (restoring) setPublicAuthReady(true); return flash("請輸入身分證字號"); }
    try {
      let loadingVersion = options?.cloudVersion || "";
      if (!loadingVersion) { try { loadingVersion = await fetchPublicCloudVersion(); } catch {} }
      const response = await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_login`, { method: "POST", headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" }, body: JSON.stringify({ p_national_id: loginId }) });
      const data = await response.json();
      if (attempt !== publicLoginAttemptRef.current) return;
      if (!response.ok || !data?.personId || !Array.isArray(data.records)) { setPublicAuthReady(true); return flash("身分證字號錯誤，或人員目前不是在職"); }
      const nextRecords = applySourceLayoutFixes(data.records).map((record: RecordItem) => normalizeRecordPings({ ...record, photos: [] }));
      const nextPeople = (Array.isArray(data.personnel) ? data.personnel : []).filter((entry: Partial<Person>) => !removedPersonnelNames.has(String(entry.name || "").trim())).map((entry: Partial<Person>) => {
        const local = settings.personnel.find(person => person.id === entry.id || (entry.name && person.name.trim() === String(entry.name).trim()));
        return { ...local, ...entry, id: entry.id || local?.id || newId(), name: entry.name || local?.name || "", nationalId: local?.nationalId || "", phone: entry.phone || local?.phone || "", status: entry.status || local?.status || "在職" } as Person;
      });
      setPublicRecords(nextRecords);
      const loginGroups = Array.isArray(data.inventoryGroups) ? data.inventoryGroups as InventoryGroup[] : [];
      setPublicInventoryGroups(loginGroups);
      setPublicLoginLeaderGroup(data.leaderGroup && typeof data.leaderGroup === "object" ? data.leaderGroup as InventoryGroup : loginGroups.find(group => group.members.some(member => member.personId === data.personId && member.role === "組長")) || null);
      setSettings(previous => ({ ...previous, personnel: mergeSuppliedPersonnel(nextPeople), ...(Array.isArray(data.inventoryGroups) ? { inventoryGroups: data.inventoryGroups } : {}) }));
      setPublicPersonId(data.personId);
      if (!options?.preserveScope) setPublicScope("mine");
      setPublicUnlocked(true);
      setPublicAuthReady(true);
      rememberPublicLogin(data.personId, loginId);
      setPassword("");
      if (loadingVersion) publicCloudVersionRef.current = loadingVersion;
    } catch { if (attempt !== publicLoginAttemptRef.current) return; setPublicAuthReady(true); if (!options?.quiet) flash("目前無法連接雲端，請確認網路後再試一次"); }
  };
  // 手機主畫面捷徑回到前台時，只讀一個雲端時間戳；時間有變才下載完整前台資料。
  useEffect(() => {
    if (!(internalView || tab === "public") || !publicUnlocked) return;
    const checkForPublicUpdate = async () => {
      if (document.visibilityState === "hidden" || publicVersionCheckBusyRef.current) return;
      const now = Date.now();
      if (now - publicVersionCheckAtRef.current < 15000) return;
      publicVersionCheckAtRef.current = now;
      publicVersionCheckBusyRef.current = true;
      try {
        const remoteVersion = await fetchPublicCloudVersion();
        const loadedVersion = publicCloudVersionRef.current;
        if (!loadedVersion) { publicCloudVersionRef.current = remoteVersion; return; }
        if (!remoteVersion || remoteVersion === loadedVersion) return;
        const remembered = JSON.parse(localStorage.getItem("case-file-public-daily-login") || "null") as { nationalId?: string } | null;
        if (!remembered?.nationalId) return;
        await unlock(remembered.nationalId, { preserveScope: true, quiet: true, cloudVersion: remoteVersion });
      } catch {
        // 版本檢查失敗時保留目前畫面，不登出也不重複下載完整資料。
      } finally {
        publicVersionCheckBusyRef.current = false;
      }
    };
    const checkWhenVisible = () => { if (document.visibilityState !== "hidden") void checkForPublicUpdate(); };
    window.addEventListener("focus", checkWhenVisible);
    window.addEventListener("pageshow", checkWhenVisible);
    document.addEventListener("visibilitychange", checkWhenVisible);
    return () => {
      window.removeEventListener("focus", checkWhenVisible);
      window.removeEventListener("pageshow", checkWhenVisible);
      document.removeEventListener("visibilitychange", checkWhenVisible);
    };
  }, [internalView, tab, publicUnlocked]);
  const publicPerson = settings.personnel.find(p => p.id === publicPersonId);
  const publicHasAllGroupAccess = publicInventoryGroups.some(group => group.members.some(member => member.personId === publicPersonId && member.role === "全部組別"));
  const publicLeaderGroup = publicHasAllGroupAccess
    ? { id: "D" as const, name: "全部組別", members: publicInventoryGroups.flatMap(group => group.members.map(member => ({ ...member, role: `${group.id}組 ${member.role}` as InventoryGroupMember["role"] }))) }
    : publicLoginLeaderGroup || publicInventoryGroups.find(group => group.members.some(member => member.personId === publicPersonId && member.role === "組長"));
  useEffect(() => {
    if (!publicLeaderGroup || !publicUnlocked) return;
    document.querySelectorAll<HTMLButtonElement>(".scope-tabs button").forEach(button => { if (button.textContent?.trim() === "我的組別") button.textContent = "組別"; });
    if (publicScope === "team") { const heading = document.querySelector<HTMLElement>(".public-head h2"); if (heading) heading.textContent = "組別"; }
  }, [publicLeaderGroup, publicUnlocked, publicScope]);
  const contactPeople = sortPeopleBySequence(settings.personnel.filter(person => person.status === "在職" && person.name.trim() && String(person.phone || "").trim()));
  // 前台通訊錄依店內固定排序顯示；不把秘書或未列入店內名冊的人員算入標籤。
  const publicContactCount = contactDirectoryOrder.filter(name => contactPeople.some(person => person.name.trim() === name)).length;
  const myProperties = active.filter(r => nameMatches(r.developer, publicPerson?.name || ""));
  const companyArchivedProperties = archived.filter(r => Boolean(String(r.archived || "").trim()));
  const myArchivedProperties = companyArchivedProperties.filter(r => nameMatches(r.developer, publicPerson?.name || ""));
  const expiryAlerts = myProperties.filter(r => daysUntil(r.entrustEnd) >= 0 && daysUntil(r.entrustEnd) <= 30);
  const publicBaseRecords = publicScope === "mine"
    ? (publicExpiryFilter === "archived" ? myArchivedProperties : myProperties).map(record => ({ ...record, _showEntrustEndInPropertyNo: "1" }))
    : publicScope === "archive" ? companyArchivedProperties : active;
  const publicExpiryRecords = publicScope !== "mine" || publicExpiryFilter === "all"
    ? publicBaseRecords
    : publicExpiryFilter === "archived"
      ? publicBaseRecords
    : publicBaseRecords.filter(record => {
        const remaining = daysUntil(record.entrustEnd);
        return remaining >= 0 && remaining <= Number(publicExpiryFilter);
      });
  const normalizedPublicQuery = publicQuery.trim().toLowerCase();
  const companySearch = publicScope === "all" || publicScope === "archive";
  const publicTerms = companySearch ? normalizedPublicQuery.split(/\s+/) : [normalizedPublicQuery];
  const publicTableRecords = !normalizedPublicQuery
    ? publicExpiryRecords
    : publicExpiryRecords.filter(record => {
        const fields = [record.propertyNo, record.area, record.caseName, record.address, developerFullNameText(record.developer)];
        if (companySearch) fields.push(record.developer);
        const values = fields.map(value => String(value || "").toLowerCase());
        return publicTerms.every(term => values.some(value => value.includes(term)));
      });
  const publicExpiry15Count = myProperties.filter(record => {
    const remaining = daysUntil(record.entrustEnd);
    return remaining >= 0 && remaining <= 15;
  }).length;
  const publicExpiry30Count = myProperties.filter(record => {
    const remaining = daysUntil(record.entrustEnd);
    return remaining >= 0 && remaining <= 30;
  }).length;
  const personalTabs = <>
    <button className={publicScope === "mine" && publicExpiryFilter === "15" ? "selected" : ""} onClick={() => selectMyFilter("15")}>15天內到期 {publicExpiry15Count}</button>
    <button className={publicScope === "mine" && publicExpiryFilter === "30" ? "selected" : ""} onClick={() => selectMyFilter("30")}>30天內到期 {publicExpiry30Count}</button>
    <button className={publicScope === "mine" && publicExpiryFilter === "archived" ? "selected" : ""} onClick={() => selectMyFilter("archived")}>個人下架列表</button>
  </>;
  const intakeDraft = intakeDrafts.find(d => d.id === selectedIntakeId) || null;
  const analyzeIntake = () => {
    const parsed = parseIntakes(intakeRaw); if (!parsed.length) return flash("無法辨識資料，請貼上業務回應的一列資料");
    const duplicateNames = parsed.flatMap(item => {
      const no = intakeValue(item.values, "委託主約編號").trim(); const caseName = intakeValue(item.values, "案名").trim(); const address = intakeValue(item.values, "物件(完整)地址").trim();
      const identity = intakeDraftIdentity(item);
      const sameDraft = intakeDrafts.some(draft => intakeDraftIdentity(draft) === identity || (no ? intakeValue(draft.values, "委託主約編號").trim() === no : !!caseName && !!address && intakeValue(draft.values, "案名").trim() === caseName && intakeValue(draft.values, "物件(完整)地址").trim() === address));
      const sameRecord = !!findMatchingIntakeRecord(item, records);
      return sameDraft || sameRecord ? [no || caseName || "未命名案件"] : [];
    });
    if (duplicateNames.length && !confirm(`發現相同案件：${duplicateNames.join("、")}\n資料已存在草稿或總表，仍要再次加入嗎？`)) return;
    const stamp = new Date().toISOString();
    const saved = parsed.map(item => ({ ...item, raw: intakeRaw, modifiedAt: stamp })); setIntakeDrafts(prev => [...saved.reverse(), ...prev]); setSelectedIntakeId(""); selectedIntakeRef.current = ""; setIntakeRaw(""); flash(`已新增 ${saved.length} 筆進案草稿`);
  };
  const addManualIntakeDraft = () => {
    const createdAt = new Date().toISOString();
    const draft: IntakeData = { id: newId(), values: {}, propertyKind: "房屋", createdAt, modifiedAt: createdAt, raw: "手動新增例外案件" };
    setIntakeDrafts(previous => [draft, ...previous]);
    selectedIntakeRef.current = draft.id;
    setSelectedIntakeId(draft.id);
    flash("已建立例外案件草稿，確認後再按正式進案");
  };
  const updateIntakeValue = (needle: string, value: string) => {
    const target = intakeDrafts.find(draft => draft.id === selectedIntakeId); if (!target) return;
    const values = { ...target.values }; const key = Object.keys(values).find(k => k.includes(needle)) || needle; values[key] = value;
    const updated: IntakeData = { ...target, values, modifiedAt: new Date().toISOString(), propertyKind: needle === "物件型態" ? (value.includes("土地") ? "純土地" : "房屋") : target.propertyKind };
    setIntakeDrafts(prev => prev.map(draft => draft.id === updated.id ? updated : draft));
    if (updated.linkedRecordId) setRecords(prev => prev.map(record => record.id === updated.linkedRecordId ? normalizeRecordPings(intakeToRecord(updated, record)) : record));
  };
  const selectIntakeDraft = (id: string) => { selectedIntakeRef.current = id; setSelectedIntakeId(id); };
  const openRecordIntakeDraft = (record: RecordItem) => {
    const linked = intakeDrafts.find(draft => draft.linkedRecordId === record.id);
    const baseDraft = recordToIntake(record);
    // 每次由委託中開啟草稿時，都用目前已暫存的案件資料同步草稿，避免讀取舊副本。
    const draft = linked
      ? { ...linked, values: syncRecordToDraftValues(linked, record), propertyKind: record.type.includes("土地") ? "純土地" : "房屋", modifiedAt: new Date().toISOString() }
      : { ...baseDraft, values: syncRecordToDraftValues(baseDraft, record), linkedRecordId: record.id, enteredAt: new Date().toISOString() };
    if (linked) {
      setIntakeDrafts(previous => previous.map(item => item.id === draft.id ? draft : item));
    } else {
      setIntakeDrafts(previous => [draft, ...previous]);
    }
    setEditing(null);
    setTab("intake");
    selectIntakeDraft(draft.id);
    flash(linked ? "已開啟原本的進案草稿；修改會同步總表" : "已建立連結進案草稿；修改會同步總表");
  };
  const updatePptPreviewConfirmation = (record: RecordItem, weekStart: string, confirmLock: boolean) => {
    try {
      const weeks = JSON.parse(localStorage.getItem(PPT_WEEK_SELECTIONS_KEY) || "{}");
      const saved = weeks[weekStart] || {};
      const extraIds = Array.isArray(saved.extraIds) ? [...saved.extraIds] : [];
      const confirmedSnapshots = saved.confirmedSnapshots && typeof saved.confirmedSnapshots === "object" ? { ...saved.confirmedSnapshots } : {};
      if (confirmLock) {
        if (!extraIds.includes(record.id)) extraIds.push(record.id);
        confirmedSnapshots[record.id] = { ...record, photos: [...(record.photos || [])] };
      } else {
        delete confirmedSnapshots[record.id];
      }
      weeks[weekStart] = { ...saved, extraIds, orderVersion: PPT_ORDER_RULE_VERSION, confirmedSnapshots };
      localStorage.setItem(PPT_WEEK_SELECTIONS_KEY, JSON.stringify(weeks));
      // 已在同一週時立即更新畫面並觸發雲端同步；若是切換週期，週期載入器會讀取上方剛保存的資料。
      if (pptWeekStart === weekStart) {
        setPptExtraIds(extraIds);
        setPptConfirmedSnapshots(confirmedSnapshots);
      } else {
        setPptWeekStart(weekStart);
      }
      setPptPreviewWeekStart(weekStart);
      setPptPreviewRecord({ ...record });
      flash(confirmLock ? "已確認並鎖定，已同步到產生 POWERPOINT" : "已解除本週 PPT 確認鎖定");
    } catch {
      flash("PPT 確認紀錄暫時無法保存，請再試一次");
    }
  };
  const openRecordPptPreview = (record: RecordItem) => {
    // 進案草稿內的 PPT 預覽，也要使用該案件進案所屬的同一週確認清單。
    // 如案件不是當週自動帶入，確認時會一併保留在該週的「本週進案」列表。
    const weekStart = pptWeekOf(normalizeDateInput(record.reportDate || "") || today()).start;
    setPptWeekStart(weekStart);
    setPptPreviewWeekStart(weekStart);
    setPptPreviewRecord(record);
  };
  const markIntakeDraftPrintedForSales = (id: string) => {
    const target = intakeDrafts.find(draft => draft.id === id);
    if (!target) return;
    const printedForSalesAt = target.printedForSalesAt ? undefined : new Date().toISOString();
    setIntakeDrafts(previous => previous.map(draft => draft.id === id ? { ...draft, printedForSalesAt, modifiedAt: new Date().toISOString() } : draft));
    flash(printedForSalesAt ? `已記錄「${intakeValue(target.values, "案名") || "未命名案件"}」列印草稿` : "已取消列印草稿紀錄");
  };
  const confirmIntake = (draftId?: string) => {
    const targetId = draftId || selectedIntakeRef.current;
    const target = targetId ? intakeDrafts.find(d => d.id === targetId) : intakeDraft;
    if (!target) return;
    const existing = target.linkedRecordId ? records.find(record => record.id === target.linkedRecordId) : findMatchingIntakeRecord(target, records);
    const baseRecord = intakeToRecord(target, existing);
    if (!baseRecord.propertyNo || !baseRecord.caseName) return flash("缺少物件編號或案名，請先確認表單內容");
    let selectedReportDate = "";
    let dateHint = "請輸入進案日期";
    let dateDefault = displayRocDate(today());
    while (!selectedReportDate) {
      const dateInput = window.prompt(dateHint, dateDefault);
      if (dateInput === null) return;
      selectedReportDate = parseIntakeReportDate(dateInput);
      dateDefault = dateInput;
      dateHint = "進案日期不可空白，請輸入有效日期，例如 " + displayRocDate(today());
    }
    const record = { ...baseRecord, reportDate: selectedReportDate };
    if (existing) {
      const tracked = withTrackedUpdate(existing, record);
      const enteredAt = target.enteredAt || new Date().toISOString();
      setRecords(prev => prev.map(item => item.id === existing.id ? tracked : item));
      setIntakeDrafts(prev => prev.map(draft => draft.id === target.id ? { ...draft, linkedRecordId: existing.id, enteredAt, modifiedAt: enteredAt } : draft));
      flash(target.enteredAt ? "已連結並同步更新原總表資料" : "已正式進案");
      return;
    }
    if (!confirm(`確定以 ${displayRocDate(selectedReportDate)} 將「${record.caseName}」正式加入總表？`)) return;
    const enteredAt = new Date().toISOString();
    const newlyEntered = appendActivity(Object.assign({}, record, { _latestNoteSegments: "[]", _dailyAddedAt: today() }), { date: today(), type: "新增", detail: "新增物件", at: enteredAt });
    setRecords(prev => [newlyEntered, ...prev]);
    setIntakeDrafts(prev => prev.map(draft => draft.id === target.id ? { ...draft, linkedRecordId: record.id, enteredAt, modifiedAt: enteredAt } : draft));
    flash(`已於 ${displayRocDate(selectedReportDate)} 正式進案`);
  };
  const removeIntakeDraft = (id: string) => { const target = intakeDrafts.find(d => d.id === id); if (!target || !confirm(`確定刪除「${intakeValue(target.values, "案名") || "未命名草稿"}」？`)) return; setIntakeDeletedIds(previous => previous.includes(id) ? previous : [...previous, id]); setIntakeDrafts(prev => prev.filter(d => d.id !== id)); if (selectedIntakeId === id) setSelectedIntakeId(""); };
  const updateIntakeDraftCaseName = (id: string, caseName: string) => setIntakeDrafts(previous => previous.map(draft => { if (draft.id !== id) return draft; const key = Object.keys(draft.values).find(name => name.includes("案名")) || "案名"; return { ...draft, values: { ...draft.values, [key]: caseName } }; }));
  useEffect(() => {
    if (!publicReportHoldUntil) return;
    const beforeUnload = (event: BeforeUnloadEvent) => { if (Date.now() < publicReportHoldUntil) { event.preventDefault(); event.returnValue = ""; } };
    window.addEventListener("beforeunload", beforeUnload);
    return () => window.removeEventListener("beforeunload", beforeUnload);
  }, [publicReportHoldUntil]);
  const submitMonthlyPropertyReport = async (record: RecordItem, status: string, reason: string): Promise<boolean> => {
    if (!publicPerson) return false;
    if (status === "下架洽開發" && !reason.trim()) { flash("下架洽開發必須填寫原因"); return false; }
    setPublicReportHoldUntil(Date.now() + 15000);
    const reportKey = `${today().slice(0, 7)}:${publicPerson.id}`; const reports = monthlyReportsOf(record._monthlyReports);
    const due = new Date(`${today()}T00:00:00`); due.setDate(due.getDate() + 7); const dueDate = `${due.getFullYear()}-${String(due.getMonth() + 1).padStart(2, "0")}-${String(due.getDate()).padStart(2, "0")}`;
    const reportedAt = new Date().toISOString();
    reports[reportKey] = { personId: publicPerson.id, personName: publicPerson.name, status, reason: reason.trim(), reportedAt, dueDate: status === "待確認" ? dueDate : "" };
    // A second developer's active confirmation completes the first developer's
    // request automatically, so management does not need to clear it manually.
    if (status === "委託中") Object.entries(reports).forEach(([key, report]: [string, any]) => {
      if (key !== reportKey && report?.status === "請跟開發業務2確認" && !report.adminHandledAt && report.personId !== publicPerson.id) {
        reports[key] = { ...report, adminHandledAt: reportedAt, autoResolvedAt: reportedAt, autoResolvedBy: publicPerson.name };
      }
    });
    const updatesDate = status === "委託中";
    // 業務前台不使用管理者帳號；回報時只寫入這一筆確認紀錄，讓手機與電腦讀到同一份資料。
    try {
      const response = await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_report`, {
      method: "POST",
      headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" },
      body: JSON.stringify({ p_person_id: publicPerson.id, p_record_id: record.id, p_status: status, p_reason: reason.trim() })
      });
      if (!response.ok) throw new Error("front report sync failed");
    } catch { flash("回報未送出雲端，請確認網路後再送出"); return false; }
    setPublicRecords(previous => previous.map(item => item.id === record.id ? { ...item, _monthlyReports: JSON.stringify(reports), ...(updatesDate ? { updateDate: today(), lastModifiedAt: new Date().toISOString() } : {}) } : item));
    flash(status === "待確認" ? `已設定 ${displayRocDate(dueDate)} 再次確認` : "物件回報完成");
    return true;
  };
  useEffect(() => {
    if (!internalView || !pendingPublicRestoreId || publicUnlocked) return;
    const restoreId = pendingPublicRestoreId;
    setPendingPublicRestoreId("");
    void unlock(restoreId);
  }, [internalView, pendingPublicRestoreId, publicUnlocked]);
  const submitMonthlyPropertyReports = async (entries: Array<{ record: RecordItem; status: string; reason: string }>): Promise<boolean> => {
    if (!publicPerson || !entries.length) return false;
    if (entries.some(entry => entry.status === "下架洽開發" && !entry.reason.trim())) { flash("下架洽開發必須填寫原因"); return false; }
    setPublicReportHoldUntil(Date.now() + 15000);
    try {
      const response = await fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_report_batch`, {
        method: "POST",
        headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" },
        body: JSON.stringify({ p_person_id: publicPerson.id, p_reports: entries.map(entry => ({ recordId: entry.record.id, status: entry.status, reason: entry.reason.trim(), cycleMode: "batch-v1" })) })
      });
      if (!response.ok) throw new Error("front report batch sync failed");
    } catch { flash("回報未送出雲端，請確認網路後再送出"); return false; }
    const reportKey = `${today().slice(0, 7)}:${publicPerson.id}`;
    const due = new Date(`${today()}T00:00:00`); due.setDate(due.getDate() + 7);
    const dueDate = `${due.getFullYear()}-${String(due.getMonth() + 1).padStart(2, "0")}-${String(due.getDate()).padStart(2, "0")}`;
    const sentAt = new Date().toISOString(); const byId = new Map(entries.map(entry => [entry.record.id, entry]));
    setPublicRecords(previous => previous.map(item => {
      const entry = byId.get(item.id); if (!entry) return item;
      const reports = monthlyReportsOf(item._monthlyReports);
      reports[reportKey] = { personId: publicPerson.id, personName: publicPerson.name, status: entry.status, reason: entry.reason.trim(), reportedAt: sentAt, dueDate: entry.status === "待確認" ? dueDate : "", cycleMode: "batch-v1" };
      if (entry.status === "委託中") Object.entries(reports).forEach(([key, report]: [string, any]) => {
        if (key !== reportKey && report?.status === "請跟開發業務2確認" && !report.adminHandledAt && report.personId !== publicPerson.id) reports[key] = { ...report, adminHandledAt: sentAt, autoResolvedAt: sentAt, autoResolvedBy: publicPerson.name };
      });
      return { ...item, _monthlyReports: JSON.stringify(reports), ...(entry.status === "委託中" ? { updateDate: today(), lastModifiedAt: sentAt } : {}) };
    }));
    flash(`已完成 ${entries.length} 筆物件回報`);
    return true;
  };
  const resolveMonthlyPropertyReport = async (record: RecordItem, reportKey: string, keepActive = false) => {
    const handledAt = new Date().toISOString();
    const sameRecord = (item: RecordItem, targetId = record.id) => item.id === targetId || (!!record.propertyNo && String(item.propertyNo || "").trim().toUpperCase() === String(record.propertyNo).trim().toUpperCase());
    const markHandled = (item: RecordItem) => {
      const reports = monthlyReportsOf(item._monthlyReports);
      if (!reports[reportKey]) return item;
      reports[reportKey] = { ...reports[reportKey], adminHandledAt: handledAt };
      return { ...item, _monthlyReports: JSON.stringify(reports), ...(keepActive ? { updateDate: today(), lastModifiedAt: handledAt } : {}) };
    };
    try {
      const resolveCloudRecord = (recordId: string, key = reportKey) => fetch(`${CASE_FILE_SUPABASE_URL}/rest/v1/rpc/case_file_front_report_resolve`, {
        method: "POST",
        headers: { apikey: CASE_FILE_SUPABASE_PUBLISHABLE_KEY, "Content-Type": "application/json" },
        body: JSON.stringify({ p_record_id: recordId, p_report_key: key })
      });
      let response = await resolveCloudRecord(record.id);
      // 案件曾恢復、重新匯入或重建時，待處理回報可能仍帶著舊 id。
      // 第一次找不到時，以物件編號到目前雲端總表找回正式 id 後再確認。
      if (!response.ok && record.propertyNo && cloudSession?.accessToken) {
        const session = await refreshCloudSession();
        if (session) {
          const stateUrl = `${settings.supabaseUrl.replace(/\/$/, "")}/rest/v1/${settings.supabaseTable}?id=eq.${encodeURIComponent(settings.supabaseRecord)}&select=data`;
          const stateResponse = await cloudFetchWithTimeout(stateUrl, { headers: cloudHeaders(session) });
          const rows = await stateResponse.json();
          const cloudRecord = stateResponse.ok && Array.isArray(rows?.[0]?.data?.records) ? (rows[0].data.records as RecordItem[]).find(item => sameRecord(item, "")) : undefined;
          if (cloudRecord?.id) {
            const sourceReport = monthlyReportsOf(record._monthlyReports)[reportKey];
            const cloudReports = monthlyReportsOf(cloudRecord._monthlyReports);
            const cloudReportKey = cloudReports[reportKey] ? reportKey : Object.keys(cloudReports).find(key => {
              const candidate = cloudReports[key];
              return candidate?.personId === sourceReport?.personId && candidate?.reportedAt === sourceReport?.reportedAt;
            });
            if (cloudReportKey) response = await resolveCloudRecord(cloudRecord.id, cloudReportKey);
          }
        }
      }
      if (!response.ok) {
        const detail = await response.json().catch(() => null);
        // 雲端已經沒有這筆回報時，代表它已被其他裝置處理或舊快照已失效。
        // 直接完成本機確認即可，避免同一筆永遠卡在待處理區。
        if (String(detail?.message || "").trim().toLowerCase() !== "report not found") throw new Error(String(detail?.message || "report resolve sync failed"));
      }
    } catch (error) { flash(`確認未能寫入雲端：${error instanceof Error && error.message !== "report resolve sync failed" ? error.message : "請檢查網路後再按一次"}`); return; }
    setRecords(previous => previous.map(item => {
      if (!sameRecord(item)) return item;
      return markHandled(item);
    }));
    // The inbox renders the just-read cloud snapshot. Mirror the handling flag
    // there immediately so the resolved report disappears without a refresh.
    setCloudConfirmationRecords(previous => previous ? previous.map(item => sameRecord(item) ? markHandled(item) : item) : previous);
    flash(keepActive ? "已確認完成，已從待處理列表移除" : "已標示處理完成");
  };
  const changeMonthlyPropertyReport = (record: RecordItem, reportKey: string, status: string, reason = "") => {
    const changedAt = new Date().toISOString();
    const updateReport = (item: RecordItem) => {
      const reports = monthlyReportsOf(item._monthlyReports);
      if (!reports[reportKey]) return item;
      reports[reportKey] = { ...reports[reportKey], status, reason: reason.trim(), dueDate: status === "待確認" ? reports[reportKey].dueDate || addDaysIso(today(), 7) : "", adminChangedAt: changedAt };
      return { ...item, _monthlyReports: JSON.stringify(reports), lastModifiedAt: changedAt, ...(status === "委託中" ? { updateDate: today() } : {}) };
    };
    setRecords(previous => previous.map(item => item.id === record.id ? updateReport(item) : item));
    setCloudConfirmationRecords(previous => previous ? previous.map(item => item.id === record.id ? updateReport(item) : item) : previous);
    flash(`已將回報狀況改為「${status}」`);
  };
  const submitBookReviews = (reviews: Array<{ record: RecordItem; status: string }>) => { const stamp = new Date().toISOString(), cycle = bookReviewCycleKey(); setRecords(previous => previous.map(item => reviews.some(value => value.record.id === item.id) ? { ...item, bookLocationDate: today(), _bookReviewAt: stamp, _bookReviewCycle: cycle, lastModifiedAt: stamp } : item)); flash(`已確認 ${reviews.length} 筆物件本，日期更新為今天`); };
  const updateTourDate = (date: string) => { setTourDate(date); setTourModifiedAt(new Date().toISOString()); };
  const updateTourTitle = (title: string) => { setTourTitle(title); setTourModifiedAt(new Date().toISOString()); };
  const updateTourItems = (items: TourItem[]) => { setTourItems(items); setTourModifiedAt(new Date().toISOString()); };

  const ledOnCount = records.filter(isLedCurrentlyOn).length;
  const ledUpdateCount = records.filter(ledNeedsUpdate).length;
  const ledMissingCount = records.filter(record => isActiveCommission(record) && isLedProperty(record) && !isLedNoNeed(record) && !String(record.led || "").trim()).length;
  const ledAttentionCount = records.filter(record => ledNeedsUpdate(record) || (isActiveCommission(record) && isLedProperty(record) && !isLedNoNeed(record) && !String(record.led || "").trim())).length;
  const storedWindowShowcaseSlots = Array.isArray(settings.windowShowcaseSlots) ? settings.windowShowcaseSlots.slice(0, 15) : [];
  const windowShowcaseSlots = Array.from({ length: 15 }, (_, index) => storedWindowShowcaseSlots[index] || records.find(record => String(record.windowAd || "").trim() === String(index + 1))?.id || "");
  const windowShowcaseCount = windowShowcaseSlots.filter(Boolean).length;
  const windowShowcaseStaleCount = windowShowcaseSlots.filter(recordId => recordId && !records.some(record => record.id === recordId && isActiveCommission(record))).length;
  const windowShowcasePendingCount = new Set([...(settings.windowShowcasePendingSlots || []), ...windowShowcaseSlots.map((recordId, index) => recordId && !records.some(record => record.id === recordId && isActiveCommission(record)) ? index + 1 : 0).filter(Boolean)]).size;
  const windowShowcaseNeedsSync = Boolean(settings.windowShowcaseNeedsSync) || windowShowcaseStaleCount > 0;
  const showingPublic = internalView || tab === "public";

  return <main lang="zh-Hant-TW" className={showingPublic ? `internal-public-app${publicAuthReady ? " public-auth-ready" : ""}` : ""}>
    {!internalView && <header className="topbar">
        <div className="topbar-row"><div className="brand"><h1>總表　管理模式 <small className="app-version">V631</small></h1></div>
      <div className="header-actions"><button className="action-monthly-progress" onClick={() => void openMonthlyProgress()}>45天確認進度</button>{pendingArchiveCleanup.length > 0 && <button className="archive-reminder-header-button" onClick={() => setArchiveCleanupReminderOpen(true)}>下架提醒 {pendingArchiveCleanup.length}</button>}{bookReviewDueCount > 0 && <button className="book-review-header-button action-book-review" onClick={() => { setTab("active"); setBookReviewOpenRequest(value => value + 1); }}>物件本確認 {bookReviewDueCount}</button>}<button className={`led-header-button${ledAttentionCount ? " needs-update" : ""}`} title={ledAttentionCount ? `待新增 ${ledMissingCount} 筆；內容有變動 ${ledUpdateCount} 筆` : `目前有上 LED ${ledOnCount} 筆`} onClick={() => setLedManagerOpen(true)}>{ledAttentionCount ? `LED需處理 ${ledAttentionCount}` : `LED ${ledOnCount}`}</button><button className={`window-showcase-header-button${windowShowcaseNeedsSync ? " needs-update" : ""}`} title={windowShowcaseStaleCount ? `${windowShowcaseStaleCount} 筆櫥窗物件已下架` : windowShowcaseNeedsSync ? "櫥窗內容待更新" : `目前使用 ${windowShowcaseCount}／15 格`} onClick={() => setWindowShowcaseOpen(true)}>{windowShowcaseNeedsSync ? `櫥窗需更新 ${windowShowcasePendingCount || 1}` : `櫥窗 ${windowShowcaseCount}/15`}</button><button className="ppt-export-button action-ppt" onClick={() => { setPptShowExtras(false); setPptPickerOpen(true); }}>產生 PPT</button><button className="action-excel" onClick={exportExcel}>匯出 Excel</button><label className="file-button action-import-json">匯入 JSON<input type="file" accept=".json,application/json" onChange={importJson}/></label><button className="action-export-json" onClick={exportJson}>匯出 JSON</button><button className="key-tag action-keys" onClick={() => setTab("keys")}>🔑 鑰匙總表 <b>{controlledKeyCount}</b></button></div></div>
      <nav className="nav">
      <button className={tab === "active" ? "active" : ""} onClick={() => setTab("active")}>委託中 <span>{active.length}</span></button>
      <button className={tab === "archive" ? "active" : ""} onClick={() => setTab("archive")}>封存{pendingArchiveCleanup.length > 0 && <small className="archive-pending-count">待下架 {pendingArchiveCleanup.length}</small>}</button>
      <button className={tab === "activity" ? "active" : ""} onClick={() => setTab("activity")}>每日物件動態</button>
      <button className={tab === "inventory" ? "active" : ""} onClick={() => setTab("inventory")}>物件庫存</button>
      <button className={tab === "tour" ? "active" : ""} onClick={() => setTab("tour")}>團看安排</button>
      <button className={tab === "intake" ? "active" : ""} onClick={() => { setTab("intake"); selectIntakeDraft(""); }}>進案草稿{intakeDrafts.filter(draft => !draft.enteredAt).length > 0 && <b className="intake-draft-nav-count">{intakeDrafts.filter(draft => !draft.enteredAt).length}</b>}</button>
      <button className={tab === "public" ? "active" : ""} onClick={openPublic}>前台總表</button>
      <button className={tab === "settings" ? "active" : ""} onClick={() => setTab("settings")}>設定</button>
      <button className={`contacts-nav-button${tab === "contacts" ? " active" : ""}`} onClick={() => setTab("contacts")}>通訊錄</button>
      <span className="home-last-modified home-sync-times"><span className="local-modified-line"><b>最後修改:</b><em>{latestModifiedAt ? displayHomeModifiedAt(latestModifiedAt) : "尚無紀錄"}</em></span>{cloudSession?.accessToken && <button type="button" className={`cloud-manual-pull${cloudUpdateAvailable ? " available" : ""}`} title={cloudUpdateAvailable ? `雲端更新時間：${displayHomeModifiedAt(cloudRemoteUpdateAt)}` : "只有按下後才下載完整雲端資料"} onClick={() => void supabasePull(false)}>{cloudUpdateAvailable ? "雲端有新資料－讀取" : "讀取雲端最新資料"}</button>}<span className="cloud-upload-line" title={cloudUploadError || undefined}><b>Supabase上傳:</b><em>{cloudLastUploadAt ? displayHomeModifiedAt(cloudLastUploadAt) : "尚無紀錄"}<i className={`cloud-upload-state ${cloudUploadStatus === "上傳完成" ? "complete" : cloudUploadStatus === "上傳中" ? "uploading" : cloudUploadStatus === "上傳失敗" ? "failed" : "signed-out"}`}>{cloudUploadStatus}</i></em></span></span>
      </nav>
    </header>}

    {!internalView && tab === "active" && systemExpiryReminders.length > 0 && <div className="system-expiry-reminder"><b>系統到期提醒</b>{systemExpiryReminders.map(item => <span key={item.label}>{item.label}：{displayRocDate(item.date)} 到期{item.date < today() ? "（已到期）" : item.leadDays === 30 ? "（30天內）" : "（明天到期）"}</span>)}</div>}
    {!internalView && <PropertyBookReview records={records} settings={settings} openRequest={bookReviewOpenRequest} submit={submitBookReviews} openRecord={setEditing} visible={tab === "active"}/>}
    {monthlyProgressOpen && <MonthlyConfirmationProgress records={cloudConfirmationRecords || active} people={settings.personnel} lastLogins={frontLastLogins} close={() => setMonthlyProgressOpen(false)}/>}
    {!internalView && tab === "active" && <BusinessReportInbox records={cloudConfirmationRecords || active} resolve={resolveMonthlyPropertyReport} changeReport={changeMonthlyPropertyReport} archive={(record, status, reason = "") => archiveRecord(record, status, today(), record.salesPerson || "", reason || record.archiveReason || "")}/>}
    {showingPublic && publicUnlocked && publicScope === "mine" && publicExpiryFilter !== "archived" && publicPerson && <MonthlyPropertyReport records={myProperties} person={publicPerson} submit={submitMonthlyPropertyReports} holdUntil={publicReportHoldUntil}/>}
    {pptPickerOpen && selectedPptBaseRecords.length > 0 && <aside className="ppt-order-float"><b>調整本次排序</b><small>此順序會保留在本週</small><ol>{selectedPptBaseRecords.map((record, index) => <li key={record.id}><span>{index + 1}. {record.caseName || "未命名案件"}</span><div><button type="button" disabled={index === 0} onClick={() => movePptOrder(record.id, -1)}>↑</button><button type="button" disabled={index === selectedPptBaseRecords.length - 1} onClick={() => movePptOrder(record.id, 1)}>↓</button></div></li>)}</ol></aside>}

    {tab === "contacts" ? <section className="content admin-contact-page"><ContactDirectory people={contactPeople} printable/></section> :
    tab === "settings" ? <SettingsPanel settings={settings} setSettings={setSettings} supabasePush={supabasePush} supabasePull={supabasePull} cloudSession={cloudSession} cloudUploadStatus={cloudUploadStatus} cloudUploadError={cloudUploadError} supabaseSignIn={supabaseSignIn} supabaseSignOut={supabaseSignOut} /> :
    tab === "intake" ? <IntakePanel raw={intakeRaw} setRaw={setIntakeRaw} drafts={intakeDrafts} draft={intakeDraft} selectDraft={selectIntakeDraft} deleteDraft={removeIntakeDraft} analyze={analyzeIntake} addManualDraft={addManualIntakeDraft} updateValue={updateIntakeValue} clear={() => setIntakeRaw("")} confirmIntake={confirmIntake} markPrintedForSales={markIntakeDraftPrintedForSales} /> :
    tab === "tour" ? <TourPlanner records={records} drafts={intakeDrafts} items={tourItems} setItems={updateTourItems} history={tourHistory} setHistory={setTourHistory} editRecord={setEditing} updateDraftCaseName={updateIntakeDraftCaseName} tourDate={tourDate} setTourDate={updateTourDate} tourTitle={tourTitle} setTourTitle={updateTourTitle} notify={flash} complete={(date, recordIds, draftIds) => { setRecords(previous => previous.map(record => recordIds.includes(record.id) ? withTrackedUpdate(record, { ...record, groupViewDate: date, updateDate: today() }) : record)); setIntakeDrafts(previous => previous.map(draft => draftIds.includes(draft.id) ? { ...draft, groupViewDate: date } : draft)); updateTourItems([]); flash("團看日期已同步到物件與草稿"); }} /> :
    tab === "activity" ? <DailyActivity records={records} onEdit={setEditing} /> :
    tab === "inventory" ? <BusinessInventory records={records} settings={settings} setSettings={setSettings} /> :
    tab === "keys" ? <KeySummary records={records}/> :
    showingPublic ? <section className="public-shell">{!publicUnlocked ? <div className="login-card"><h2>內部總表</h2><p>請輸入業務人員身分證字號進入</p><input type="password" value={password} onChange={e => setPassword(e.target.value)} onKeyDown={e => e.key === "Enter" && void unlock()} placeholder="請輸入密碼"/><button className="primary wide" onClick={() => void unlock()}>進入內部總表</button><small>連城不動產開發有限公司物件資料屬公司重要資訊，僅限內部使用；未經授權，禁止外傳、外流、轉載或提供他人使用。</small></div> : <><div className="public-head"><div><p className="logged-person">登錄人員：{publicPerson?.name || "業務人員"}</p><h2>{publicScope === "activity" ? "每日物件動態" : publicScope === "mine" ? "我的物件" : publicScope === "team" ? `${publicLeaderGroup?.name || "我的組別"}狀況` : publicScope === "contacts" ? `通訊錄 ${publicContactCount}` : publicScope === "archive" ? "下架列表" : "物件總表"}</h2><div className="scope-tabs"><button className={publicScope === "activity" ? "selected" : ""} onClick={() => switchPublicScope("activity")}>每日物件動態</button><button className={publicScope === "mine" && publicExpiryFilter === "all" ? "selected" : ""} onClick={() => selectMyFilter("all")}>我的物件 {myProperties.length}</button><button className={publicScope === "all" ? "selected" : ""} onClick={() => switchPublicScope("all")}>物件總表 {active.length}</button><button className={publicScope === "archive" ? "selected" : ""} onClick={() => switchPublicScope("archive")}>下架列表</button>{publicLeaderGroup && <button className={publicScope === "team" ? "selected" : ""} onClick={() => switchPublicScope("team")}>我的組別</button>}<button className={publicScope === "contacts" ? "selected" : ""} onClick={() => switchPublicScope("contacts")}>通訊錄 {publicContactCount}</button><div className="desktop-personal-tabs">{personalTabs}</div></div></div></div>{publicScope === "mine" && <div className="public-expiry-filters"><button className={publicExpiryFilter === "all" ? "selected" : ""} onClick={() => setPublicExpiryFilter("all")}>全部</button>{personalTabs}</div>}{(publicScope === "mine" || publicScope === "all" || publicScope === "archive") && <div className="public-search-tools"><label className="search">⌕<input value={publicQuery} onChange={event => setPublicQuery(event.target.value)} placeholder="搜尋編號、地區、案名、地址、開發…"/></label><button type="button" onClick={() => { setPublicQuery(""); if (publicScope === "mine" && publicExpiryFilter !== "archived") setPublicExpiryFilter("all"); }}>清除篩選</button><div className="public-zoom-tools"><button type="button" onClick={() => setPublicZoom(value => Math.max(25, value - 10))}>－縮小</button><b>{publicZoom}%</b><button type="button" onClick={() => setPublicZoom(value => Math.min(140, value + 10))}>＋放大</button></div></div>}{publicScope === "activity" ? <DailyActivity records={recordsForView} compact/> : publicScope === "contacts" ? <ContactDirectory people={contactPeople}/> : publicScope === "team" && publicLeaderGroup ? <LeaderTeamOverview records={recordsForView} settings={settings} group={publicLeaderGroup}/> : <>{publicScope === "mine" && publicExpiryFilter !== "archived" && expiryAlerts.length > 0 && <div className="expiry-alert"><b>委託到期提醒</b>{expiryAlerts.map(r => <span key={r.id}>{r.caseName}：還有 {daysUntil(r.entrustEnd)} 天到期{daysUntil(r.entrustEnd) <= 15 ? "（15天內）" : "（30天內）"}</span>)}</div>}<PropertyTable records={publicTableRecords} columns={publicColumns} publicMode zoom={publicZoom} expiryAnnotation={publicScope === "mine" && publicExpiryFilter !== "archived"} onEdit={() => {}} onArchive={() => {}} onRestore={() => {}} onRemove={() => {}}/></>}</>}</section> :
    <section className={`content ${tab === "archive" ? "archive-list-page" : "active-list-page"}`}>
      <div className="list-head active-list-toolbar"><div className="list-title-search"><SectionTitle title={tab === "archive" ? "封存物件" : "委託中物件"} subtitle={tab === "archive" ? "到期與已下架物件紀錄" : ""}/><label className="search">⌕<input value={currentListQuery} onChange={e => tab === "archive" ? setArchiveQuery(e.target.value) : setQuery(e.target.value)} placeholder="搜尋編號、地區、案名、地址、公司#…"/></label>{tab === "archive" && <button className="clear-filter-button" onClick={() => setArchiveQuery("")}>清除篩選</button>}</div><div className="tools">{tab === "active" && <><button className="showing-follow-up-filter" onClick={() => setShowingFollowUpOpen(true)}>暫停帶看 {showingFollowUpRecords.length}</button><button className={missingDataRecords.length ? "missing-data-button has-items" : "missing-data-button"} onClick={() => setMissingDataReminderOpen(true)}>待補資料 {missingDataRecords.length}</button><select className="website-filter" value={websiteFilter} onChange={event => setWebsiteFilter(event.target.value)}><option value="">全部物件</option><option value="missing_sales_book_date">銷售本缺日期</option><option value="missing_book_location_date">物件本位置缺日期</option><option value="missing_photo_info">照片缺填寫</option><option value="all">全部尚未 PO</option>{Object.entries(websiteFieldMap).map(([key, name]) => <option key={key} value={key}>{name} 尚未 PO</option>)}</select><button className="advanced-filter-button" onClick={() => setAdvancedFilterOpen(true)}>進階篩選</button><button className="clear-filter-button" onClick={() => { setShowingFollowUpOnly(false); setWebsiteFilter(""); setAdvancedFilter(blankAdvancedFilter()); setQuery(""); }}>清除篩選</button></>}</div></div>
      {tab === "active" && websiteExpiryRecords.length > 0 && <div className="website-expiry-reminder"><b>網站廣告到期提醒</b>{websiteExpiryRecords.map(({ record, site, date }) => <button key={`${record.id}-${site}`} onClick={() => setEditing(record)}>{record.caseName || record.propertyNo}：{site} 已於 {displayRocDate(date)} 到期</button>)}</div>}
      <PropertyTable records={tab === "archive" ? shown.map(archiveDisplayRecord) : shown.map(showingFollowUpDisplayRecord).map((record, index) => ({ ...record, displaySequence: String(index + 1) }))} columns={tab === "archive" ? archiveColumns : activeColumns} archiveMode={tab === "archive"} activeLead={tab === "active"} showAreaGroups={tab === "active"} onEdit={setEditing} onArchive={archiveRecord} onRestore={setRestoreChoiceRecord} onRemove={removeRecord}/>
      {advancedFilterOpen && <AdvancedFilterModal value={advancedFilter} setValue={setAdvancedFilter} onClose={() => setAdvancedFilterOpen(false)} onReset={() => setAdvancedFilter(blankAdvancedFilter())}/>}
      {!shown.length && <Empty text={query || tab === "active" && Object.values(advancedFilter).some(Boolean) ? "找不到符合的物件" : tab === "archive" ? "目前沒有封存物件" : "目前沒有委託中物件"}/>}
    </section>}

    {showingFollowUpOpen && tab === "active" && <div className="modal-backdrop"><div className="modal showing-follow-up-modal"><div className="modal-head"><div><span>委託中案件</span><h2>帶看追蹤 {showingFollowUpRecords.length}</h2></div><button className="close" onClick={() => setShowingFollowUpOpen(false)}>×</button></div><div className="showing-follow-up-table"><div className="showing-follow-up-heading"><b>案件</b><b>開發</b><b>追蹤日期</b><b>紀錄</b><b>操作</b></div>{sortActiveRecords(showingFollowUpRecords).map(record => <div className="showing-follow-up-row" key={record.id}><section><b>{record.caseName || record.propertyNo}</b><small>{record.propertyNo}　{record.address}</small></section><span className="showing-follow-up-developer">{developerFullNameText(record.developer) || "—"}</span><strong>{displayRocDate(record.showingFollowUpDueDate) || "—"}</strong><input className="showing-follow-up-note" type="text" value={record.showingFollowUpNote || ""} onChange={event => setRecords(previous => previous.map(item => item.id === record.id ? { ...item, showingFollowUpNote: event.target.value, lastModifiedAt: new Date().toISOString() } : item))} placeholder="輸入追蹤紀錄"/><div><button onClick={() => { setShowingFollowUpOpen(false); setEditing(record); }}>編輯</button><button onClick={() => clearShowingFollowUp(record)}>解除</button></div></div>)}{!showingFollowUpRecords.length && <p className="showing-follow-up-empty">目前沒有帶看追蹤案件</p>}</div><div className="modal-foot"><span>紀錄為帶看追蹤專用，不會帶入物件備註欄</span><button onClick={() => setShowingFollowUpOpen(false)}>完成</button></div></div></div>}

    {ledManagerOpen && <LedManagerModal records={records} setRecords={setRecords} close={() => setLedManagerOpen(false)} notify={flash} openRecord={record => { setLedManagerOpen(false); setEditing(record); }}/>} 
    {windowShowcaseOpen && <WindowShowcaseModal records={records} setRecords={setRecords} settings={settings} setSettings={setSettings} close={() => setWindowShowcaseOpen(false)} notify={flash} openRecord={record => { setWindowShowcaseOpen(false); setEditing(record); }}/>} 
    {missingDataReminderOpen && tab !== "public" && <div className="modal-backdrop missing-data-reminder-backdrop"><div className="modal expiry-reminder-modal missing-data-reminder-modal"><div className="modal-head"><div><span>每日待補資料提醒</span><h2>{missingDataRecords.length ? `有 ${missingDataRecords.length} 筆物件尚待補資料` : "目前沒有待補資料"}</h2></div><button className="close" onClick={() => setMissingDataReminderOpen(false)}>×</button></div><div className="missing-data-table-wrap">{missingDataRecords.length ? <table className="missing-data-table"><thead><tr><th>物件編號</th><th>案名</th><th>地址</th><th>缺</th></tr></thead><tbody>{missingDataRecords.map(record => <tr key={record.id}><td>{record.propertyNo || "—"}</td><td><button className="missing-data-case-link" onClick={() => { setMissingDataReminderOpen(false); setEditing(record); }}>{record.caseName || "未命名案件"}</button></td><td>{record.address || "未填寫地址"}</td><td>{missingDataOf(record).join("　")}</td></tr>)}</tbody></table> : <div className="contact-empty">所有委託中物件資料均已補齊。</div>}</div><div className="modal-foot"><span>點選案名可直接前往補資料；仍有待補資料時，每天第一次開啟會提醒一次</span><button onClick={() => setMissingDataReminderOpen(false)}>稍後處理</button></div></div></div>}
    {websitePoReminderOpen && tab !== "public" && overduePoRecords.length > 0 && !missingDataReminderOpen && <div className="modal-backdrop website-po-reminder-backdrop"><div className="modal archive-cleanup-modal website-po-reminder-modal"><div className="modal-head"><div><span>PO 網提醒</span><h2>進案超過 14 天，尚有 {overduePoRecords.length} 筆未完成</h2></div><button className="close" onClick={() => setWebsitePoReminderOpen(false)}>×</button></div><div className="archive-cleanup-table-wrap"><table className="archive-cleanup-table website-po-reminder-table"><thead><tr><th>案件</th><th>地址</th><th>開發</th><th>進案日期</th><th>尚未 PO</th><th>操作</th></tr></thead><tbody>{overduePoRecords.map(({ record, missing }) => <tr key={record.id}><td className="archive-cleanup-case-cell"><b>{record.caseName || "未命名案件"}</b><small>{record.propertyNo || "—"}</small></td><td className="website-po-address">{record.address || "—"}</td><td>{record.developer || "—"}</td><td>{displayRocDate(record.reportDate) || "—"}</td><td className="website-po-missing">{missing.map(key => websiteFieldMap[key]).join("、")}</td><td><button onClick={() => { setWebsitePoReminderOpen(false); setEditing(record); }}>前往填寫</button></td></tr>)}</tbody></table></div>
<div className="modal-foot"><span>填入網站編號、勾選「無」或設為旁5後，該項即停止提醒</span><button onClick={() => setWebsitePoReminderOpen(false)}>稍後處理</button></div></div></div>}

    {archiveCleanupReminderOpen && tab !== "public" && pendingArchiveCleanup.length > 0 && !websitePoReminderOpen && !missingDataReminderOpen && <div className="modal-backdrop archive-cleanup-backdrop"><div className="modal archive-cleanup-modal"><div className="modal-head"><div><span>封存下架提醒</span><h2>有 {pendingArchiveCleanup.length} 筆封存案件尚未完成下架</h2></div><button className="close" onClick={() => setArchiveCleanupReminderOpen(false)}>×</button></div><div className="archive-cleanup-table-wrap"><table className="archive-cleanup-table"><thead><tr>{archiveCleanupHeader("case", "案件")}<th className="archive-cleanup-price-header">總價</th>{archiveCleanupHeader("housingDownDate", "房管下架")}{archiveCleanupHeader("bookDownDate", "物件本／旁5下架")}{archiveCleanupHeader("salesBookDownDate", "銷售本下架")}{archiveWebsiteTasks.map(([field, label]) => <Fragment key={field}>{archiveCleanupHeader(`${field}DownDate`, label)}</Fragment>)}</tr></thead><tbody>{sortedPendingArchiveCleanup.map(({ record, tasks }) => { const allTasks = archiveCleanupTasks(record); const buttonFor = (key: string) => { const applicable = allTasks.find(item => item.key === key); if (!applicable) return <span className="archive-cleanup-na">—</span>; const pending = tasks.find(item => item.key === key); return pending ? <button onClick={() => completeArchiveCleanup(record, pending.key)}>完成下架</button> : <span className="archive-cleanup-done">已完成</span>; }; return <tr key={record.id}><td className="archive-cleanup-case-cell"><div className="archive-cleanup-case-title"><button type="button" className="archive-cleanup-case-link" onClick={() => { setArchiveCleanupReminderOpen(false); setEditing(record); }}>{stripRestoredDisplay(record.caseName) || "未命名案件"}</button><button type="button" className="archive-cleanup-copy-name" title="複製案名" onClick={() => void copyArchiveCaseName(record)}>複</button><button type="button" className="archive-cleanup-copy-name archive-cleanup-copy-address-detail" title="複製縣市、行政區後面的地址" onClick={() => void copyArchiveAddressDetail(record)}>地</button></div><small className="archive-cleanup-address">{record.address || "未填寫地址"}</small><small className="archive-cleanup-status">{record.propertyNo || "—"}　{displayRocDate(record.archived || "")}{archiveStatusOf(record)}</small></td><td className="archive-cleanup-price">{record.reducedPrice || record.price || "—"}{(record.reducedPrice || record.price) ? "萬" : ""}</td><td>{buttonFor("housingDownDate")}</td><td>{buttonFor("bookDownDate")}</td><td>{buttonFor("salesBookDownDate")}</td>{archiveWebsiteTasks.map(([field]) => <td key={field}>{buttonFor(`${field}DownDate`)}</td>)}</tr>; })}</tbody></table></div><div className="modal-foot"><span>未完成前，下次開啟系統仍會提醒</span><button onClick={() => setArchiveCleanupReminderOpen(false)}>稍後處理</button></div></div></div>}
    {archiveChoice && <div className="modal-backdrop"><div className="modal archive-choice-modal"><div className="modal-head"><div><span>確認封存資料</span><h2>{archiveChoice.record.caseName || "未命名案件"}</h2></div><button className="close" onClick={() => setArchiveChoice(null)}>×</button></div><div className="archive-choice-body"><label className="field"><span>封存原因</span><select value={archiveChoice.status} onChange={event => { const status = event.target.value; setArchiveChoice({ ...archiveChoice, status, date: status === "到期下架" ? nextDate(archiveChoice.record.entrustEnd) : today() }); }}><option>售出下架</option><option>租出下架</option><option>成交下架</option><option>下架洽開發</option><option>到期下架</option></select></label><label className="field"><span>案名後方顯示日期</span><input type="text" value={displayRocDate(archiveChoice.date)} onChange={event => setArchiveChoice({ ...archiveChoice, date: event.target.value })} onBlur={event => setArchiveChoice({ ...archiveChoice, date: normalizeDateInput(event.target.value) || today() })}/></label><div className="archive-party-fields"><span>開發：{developerFullNameText(archiveChoice.record.developer, settings.personnel) || "—"}</span>{archiveChoice.status === "成交下架" && <label className="field"><span>銷售</span><input type="text" value={archiveChoice.salesPerson} placeholder="填寫銷售人員" onChange={event => setArchiveChoice({ ...archiveChoice, salesPerson: event.target.value })}/></label>}</div>{archiveChoice.status === "下架洽開發" && <label className="field archive-reason-field"><span>下架原因（非必填）</span><input type="text" value={archiveChoice.reason} placeholder="例如：屋主已出租" onChange={event => setArchiveChoice({ ...archiveChoice, reason: event.target.value })}/></label>}<small>一般原因預設今天；到期下架預設委託結束隔天，可自行修改。每日物件動態仍依今天的實際操作日顯示。</small></div>
<div className="modal-foot"><button onClick={() => setArchiveChoice(null)}>取消</button><button className="primary" onClick={() => archiveRecord(archiveChoice.record, archiveChoice.status, archiveChoice.date, archiveChoice.salesPerson, archiveChoice.reason)}>確認封存</button></div></div></div>}
    {restoreChoiceRecord && <div className="modal-backdrop"><div className="modal restore-choice-modal"><div className="modal-head"><div><span>恢復封存物件</span><h2>{restoreChoiceRecord.caseName || "未命名案件"}</h2></div><button className="close" onClick={() => setRestoreChoiceRecord(null)}>×</button></div><div className="restore-choice-body"><p>請選擇這次恢復的原因：</p><label className="field restore-price-field"><span>重新上架價格（萬）</span><input inputMode="decimal" value={restoreChoiceRecord._restorePrice || ""} onChange={event => setRestoreChoiceRecord({ ...restoreChoiceRecord, _restorePrice: event.target.value })} placeholder={`目前 ${restoreChoiceRecord.reducedPrice || restoreChoiceRecord.price || "未填"} 萬；不改價可留空`}/><small>填入新價格後，會和重新上架一起發布至「更新物件」。</small></label><button className="primary" onClick={() => restoreRecord(restoreChoiceRecord, true)}><b>重新上架並發布每日動態</b><span>一次顯示今天重新上架；有填新價格時，同時顯示紅字降價／調價</span></button><button onClick={() => restoreRecord(restoreChoiceRecord, false)}><b>恢復委託中物件</b><span>只恢復到委託中，不標示重新上架，也不套用上方價格</span></button></div>
<div className="restore-reason-standalone"><label className="field restore-reason-field"><span>重新上架原因（非必填）</span><input value={restoreChoiceRecord._restoreReason || ""} onChange={event => setRestoreChoiceRecord({ ...restoreChoiceRecord, _restoreReason: event.target.value })} placeholder="例如：屋主恢復出售"/></label></div><div className="modal-foot"><button onClick={() => setRestoreChoiceRecord(null)}>取消</button></div></div></div>}
    {editing && <div className="modal-backdrop" onMouseDown={e => e.target === e.currentTarget && requestCloseEditing()}><div className="modal record-edit-modal"><div className="modal-head"><div className="record-modal-title"><span>{editing._intakeDraftId ? "編輯進案草稿" : records.some(r => r.id === editing.id) ? "編輯案件" : "建立新物件"}</span><h2><button type="button" className="record-header-copy" title="點一下複製物件編號" onClick={() => copyEditingHeaderValue(editing.propertyNo || "", "物件編號")}><b>{editing.propertyNo || "尚無編號"}</b></button><button type="button" className="record-header-copy" title="點一下複製案名" onClick={() => copyEditingHeaderValue(editing.caseName || "", "案名")}><em>{editing.caseName || "尚未命名"}</em></button></h2><button type="button" className="record-header-copy record-address-copy" title="點一下複製地址" onClick={() => copyEditingHeaderValue(editing.address || "", "地址")}>{editing.address || "尚未填寫地址"}</button><button type="button" className="record-intake-file-name" title="點一下複製檔名" onClick={copyEditingFileName}>檔名：{intakeDraftEditorTitle(recordToIntake(editing))}</button><div className="record-developer-history"><p>開發業務：{developerFullNameText(editing.developer) || "尚未填寫"}</p>{editing._lastArchivedAt && <small className="record-last-archive">原下架：{displayRocDate(editing._lastArchivedAt)}｜{editing._lastArchiveReason || "未填原因"}</small>}{editing._restoredAt && <small className="record-last-restore">重新上架：{displayRocDate(editing._restoredAt)}{editing._restoredReason ? `｜${editing._restoredReason}` : ""}</small>}</div>{editing.archived && <i className="record-archive-title-note">{displayRocDate(editing.archived)} {editing.status || "下架"}</i>}</div>
<div className="modal-head-actions">{records.some(record => record.id === editing.id) && <button className="record-print-button" type="button" onClick={copyDealData}>複製成交資料</button>}{records.some(record => record.id === editing.id) && <button className="record-print-button key-label" type="button" onClick={() => void printKeyLabel(editing)}>列印鑰匙</button>}{records.some(record => record.id === editing.id) && !editing.archived && (editing.status || "委託中") === "委託中" && <><button className="record-print-button" type="button" onClick={() => openRecordIntakeDraft(editing)}>進案草稿</button><button className="record-print-button ppt" type="button" onClick={() => openRecordPptPreview(editing)}>PPT</button></>}{records.some(record => record.id === editing.id) && <button className={`record-print-button color${editing.colorSheetIssue ? " has-issue" : ""}`} type="button" onClick={() => { const attention = colorSheetAttention(editing.attentionNotes || "", editing.additionNotes || ""); setPrintEditor({ kind: "color", data: { ...editing, notes: attention, attentionNotes: attention, photos: [...(editing.photos || [])] } }); }}>{editing.colorSheetIssue ? "彩色表 Excel ●" : "彩色表 Excel"}</button>}{records.some(record => record.id === editing.id) && !editing.archived && (editing.status || "委託中") === "委託中" && <button className="record-print-button cover" type="button" onClick={() => printRecordDocument(editing, "cover")}>列印新進封面</button>}<button className="close" type="button" onClick={requestCloseEditing}>×</button></div></div>
{editing.archived && <div className="record-archive-date-editor"><Field fieldKey="archived" label="下架日期" record={editing} records={records} setRecord={updateEditingRecord}/></div>}
<div className="form-grid record-edit-grid">{recordEditOrder.filter(key => key !== "area").map(key => {
  if (["feature2", "feature3", "feature4"].includes(key)) return null;
  if (key === "bookLocationReason" && editing.bookLocationType !== "旁5") return null;
  if (key === "feature1") return <div className="edit-cell edit-features" key="features">{["feature1", "feature2", "feature3", "feature4"].map((featureKey, index) => <div className="editing-feature-row" key={featureKey}><Field fieldKey={featureKey} label={labels[featureKey]} record={editing} records={records} setRecord={updateEditingRecord}/>{index === 0 && <div className="editing-feature-copy-actions"><button type="button" className="copy-features-button" onClick={copyEditingFeatures}>複製特色1～4</button>{/^(?:LG|LA)/i.test(String(editing.propertyNo || "").trim()) && <button type="button" className="copy-features-button copy-land-dimensions-button" onClick={copyLandDimensions}>複製臨路面寬深度</button>}</div>}</div>)}</div>;
  const label = recordEditLabels[key] || labels[key] || key;
  const isBookRow = ["photoInfo", "bookLocationType", "salesBook"].includes(key);
  return <div className={`${recordEditClass(key)}${editing.bookLocationType !== "旁5" && isBookRow ? " book-row-no-reason" : ""}`} key={key}><Field fieldKey={key} label={label} record={editing} records={records} setRecord={updateEditingRecord}/></div>;
})}</div>
<div className="modal-foot"><div className="archive-in-editor">{records.some(r => r.id === editing.id) && (editing.archived || isExpired(editing) || editing.status !== "委託中") ? <><button type="button" className="restore-in-editor" onClick={() => { setRestoreChoiceRecord(editing); setEditing(null); }}>恢復</button>{editing.archived && <div className="archive-task-pills">{archiveCleanupTasks(editing).map(task => <button type="button" key={task.key} className={editing[task.key] ? "done" : ""} onClick={() => completeArchiveCleanup(editing, task.key)}>{editing[task.key] ? <><span>{task.label.replace(/下架$/, "")}</span><small>已完成</small></> : task.label}</button>)}</div>}</> : records.some(r => r.id === editing.id) && <select defaultValue="" onChange={e => { if (e.target.value) { requestArchive(editing, e.target.value); setEditing(null); } }}><option value="">封存案件…</option><option>售出下架</option><option>租出下架</option><option>成交下架</option><option>下架洽開發</option><option>到期下架</option></select>}</div><div className="record-bottom-actions">{records.some(r => r.id === editing.id) && !editing.archived && editing.status === "委託中" && <><button type="button" onClick={() => returnToIntake(editing)}>退回進案草稿</button><button type="button" className="danger" onClick={() => removeRecord(editing)}>刪除</button></>}</div><div className="record-save-actions">{editing._intakeDraftId && <span className="draft-save-note">尚未進案～進案草稿中</span>}<button type="button" onClick={() => temporarilySaveRecord()}>暫存</button>{editing._intakeDraftId ? <button className="primary" onClick={() => saveRecord(false)}>同步更新草稿</button> : <><button type="button" className="daily-publish-secondary" onClick={() => saveRecord(true)}>儲存並發布每日動態</button><button className="primary save-only-primary" onClick={() => saveRecord(false)}>僅儲存</button></>}</div></div></div></div>}
    {printEditor && <div className="modal-backdrop print-editor-backdrop"><div className="modal print-editor-modal compact">
      <div className="modal-head print-editor-head"><div><span>彩色銷售資料表</span><h2>下載彩色表 Excel</h2></div><button className="close" type="button" onClick={() => setPrintEditor(null)}>×</button></div>
      <div className="print-editor-body compact-body">
        <section className="print-editor-section basic"><div className="print-editor-compact-grid">
          {[["developer", "開發人員"], ["price", "總價（萬）"], ["key", "KEY編號"], ["currentState", "現況"], ["caseName", "案名"], ["address", "地址"]].map(([key, label]) => <label className={`field print-editor-${key}`} key={key}><span>{label}</span><input type="text" value={printEditor.data[key] || ""} onChange={event => setPrintEditor({ ...printEditor, data: { ...printEditor.data, [key]: event.target.value } })}/></label>)}
          {([["generalLandValueTax", "一般增值稅"], ["selfUseLandValueTax", "自用增值稅"]] as [keyof RecordItem, string][]).map(([key, label]) => <label className={`field print-editor-${key}`} key={key}><span>{label}</span><input type="text" value={String(printEditor.data[key] || "")} onChange={event => { const value = event.target.value; setPrintEditor({ ...printEditor, data: { ...printEditor.data, [key]: value } }); setEditing(previous => previous?.id === printEditor.data.id ? { ...previous, [key]: value } : previous); }}/><small>輸入後同步到案件編輯欄位</small></label>)}
          <label className="field print-editor-locationMapInput"><span>{(typeShort(printEditor.data.type) === "土地" || /^(?:LG|LA)/i.test(printEditor.data.propertyNo || "")) ? "土地位置座標（選填）" : "位置圖定位（選填）"}</span><input type="text" value={printEditor.data.locationMapInput || ""} onChange={event => setPrintEditor({ ...printEditor, data: { ...printEditor.data, locationMapInput: event.target.value } })} onBlur={() => saveColorWorkbookLocation(printEditor.data)} placeholder={(typeShort(printEditor.data.type) === "土地" || /^(?:LG|LA)/i.test(printEditor.data.propertyNo || "")) ? "例如：22.97354854089914, 120.2238506558218" : "可貼完整地址，或 22.97354854089914, 120.2238506558218"}/><small>座標會保存在此案件，下次開啟仍會顯示。</small></label>
          <label className="field print-editor-notes"><span>重點說明與備註</span><textarea rows={5} value={printEditor.data.attentionNotes || ""} onChange={event => { const attention = colorSheetAttention(event.target.value, printEditor.data.additionNotes || ""); setPrintEditor({ ...printEditor, data: { ...printEditor.data, notes: attention, attentionNotes: attention } }); }}/></label>
          <label className="field print-editor-issue"><span>彩色表缺件／原因紀錄</span><textarea rows={4} value={printEditor.data.colorSheetIssue || ""} onChange={event => setPrintEditor({ ...printEditor, data: { ...printEditor.data, colorSheetIssue: event.target.value } })} placeholder="例如：缺房管坪數、照片尚未收到，暫時無法製作。"/></label>
        </div></section>
        <ColorWorkbookAssetPicker record={printEditor.data} photoPath={colorPhotoPath} setPhotoPath={setColorPhotoPath} layoutPath={colorLayoutPath} setLayoutPath={setColorLayoutPath} photoFiles={colorPhotoFiles} layoutFiles={colorLayoutFiles} photoFolderStatus={colorPhotoFolderStatus} layoutFolderStatus={colorLayoutFolderStatus} choosePhotoFolder={() => chooseRememberedColorFolder("photo", printEditor.data, colorPhotoFolderRef, setColorPhotoFiles, setColorPhotoFolderStatus)} chooseLayoutFolder={() => chooseRememberedColorFolder("layout", printEditor.data, colorLayoutFolderRef, setColorLayoutFiles, setColorLayoutFolderStatus)}/>
      </div>
      <div className="modal-foot print-editor-foot"><span className="print-editor-warning">重點說明與備註、位置圖定位只套用本次下載；缺件紀錄可另外儲存到案件。</span><button type="button" onClick={() => setPrintEditor(null)}>取消</button><button type="button" onClick={() => saveColorSheetIssue(printEditor.data)}>儲存缺件紀錄</button><button className="primary" type="button" disabled={colorWorkbookDownloading} onClick={async () => {
        const photoMatches = colorWorkbookPhotoMatches(colorPhotoFiles, printEditor.data);
        const layoutMatches = colorWorkbookLayoutMatches(colorLayoutFiles, printEditor.data);
        const conflicts = [photoMatches.length > 1 ? `物件照片找到 ${photoMatches.length} 筆對應` : "", layoutMatches.length > 1 ? `格局圖找到 ${layoutMatches.length} 筆對應` : ""].filter(Boolean);
        if (conflicts.length) alert(`案名或地址比對發生衝突：\n${conflicts.join("\n")}\n\n為避免套錯案件，衝突的圖片框會保持空白，不會任選檔案。`);
        let saveHandle: WorkbookSaveHandle | undefined;
        try { saveHandle = await chooseColorWorkbookSaveFile(printEditor.data); }
        catch (error) { if (error instanceof DOMException && error.name === "AbortError") { flash("已取消另存新檔，未下載 Excel"); return; } console.warn("無法開啟另存新檔，改用一般下載：", error); }
        const generalTax = String(printEditor.data.generalLandValueTax || "").trim(); const selfUseTax = String(printEditor.data.selfUseLandValueTax || "").trim(); const taxMessage = `請確認土增稅資料：\n一般增值稅：${generalTax || "未填寫"}\n自用增值稅：${selfUseTax || "未填寫"}\n\n是否確認並下載彩色表 Excel？`; if (!window.confirm(taxMessage)) return;
        saveColorWorkbookLocation(printEditor.data); setColorWorkbookDownloading(true); flash("正在建立彩色表 Excel…"); try { await downloadColorWorkbook(printEditor.data, settings.personnel, matchColorWorkbookPhoto(colorPhotoFiles, printEditor.data), matchColorWorkbookLayout(colorLayoutFiles, printEditor.data), saveHandle); setPrintEditor(null); flash("彩色表 Excel 已下載"); } catch (error) { console.error(error); const reason = error instanceof Error ? error.message : String(error || "未知錯誤"); alert(`彩色表 Excel 下載失敗：${reason}`); flash("彩色表 Excel 下載失敗"); } finally { setColorWorkbookDownloading(false); }
      }}>{colorWorkbookDownloading ? "建立中…" : "下載 Excel"}</button></div>
    </div></div>}
    {pptPickerOpen && <div className="modal-backdrop" onMouseDown={event => event.target === event.currentTarget && setPptPickerOpen(false)}><div className="modal ppt-picker-modal"><div className="modal-head"><div><span>產生 POWERPOINT</span><h2>選擇週報期別與進案物件</h2></div><button className="close" onClick={() => setPptPickerOpen(false)}>×</button></div><div className="ppt-picker-body"><div className="ppt-week-selector"><b>報告週期</b><div className="ppt-week-dropdown"><button type="button" className="ppt-week-current" onClick={() => setPptWeekMenuOpen(value => !value)}><span>{displayPptWeekLabel(selectedPptWeek)}</span><i>{pptWeekMenuOpen ? "▲" : "▼"}</i></button>{pptWeekMenuOpen && <div className="ppt-week-menu">{pptWeekOptions.map(start => { const week = pptWeekOf(start); return <button type="button" className={selectedPptWeek.start === week.start ? "selected" : ""} key={week.start} onClick={() => { setPptWeekStart(week.start); setPptExtraIds([]); setPptWeekMenuOpen(false); }}>{displayPptWeekLabel(week)}</button>; })}</div>}</div></div><section className="ppt-merge-weeks"><b>併入其他週次</b><select aria-label="併入其他週次" value={pptMergeChoice} onChange={event => setPptMergeChoice(event.target.value)}><option value="">請選擇未開會的報告日期</option>{pptWeekOptions.filter(start => start < selectedPptWeek.start && !mergedWeekStarts.includes(start)).map(start => <option key={start} value={start}>{displayPptWeekDate(pptWeekOf(start).meeting)} 報告</option>)}</select><button type="button" disabled={!pptMergeChoice} onClick={() => { setPptMergedWeeks(previous => [...new Set([...previous, pptMergeChoice])]); setPptMergeChoice(""); }}>＋併入</button>{mergedWeekStarts.map(start => <button type="button" key={start} onClick={() => setPptMergedWeeks(previous => previous.filter(item => item !== start))}>{displayRocDate(pptWeekOf(start).meeting)} 已併入 ×</button>)}<small>合併後自動去重、使用最新資料；售出／下架另列異動回報，原週次保留。</small></section><div className="ppt-week-range"><b>{mergedWeekStarts.length ? "合併報告清單" : "本週進案"}</b><span>{mergedWeekStarts.length ? pptMeetingTitle : displayPptWeekLabel(selectedPptWeek)}</span></div><div className="ppt-meeting-note">進案週期固定為星期六至星期五，下一個星期一報告；歷史週期會持續保留。</div><div className="ppt-case-list"><div className="ppt-case-heading"><span>序</span><span>案名</span><span>地址</span><span>開發</span><span>進案日期</span><span>確認／操作</span></div>{weeklyPptRecords.map((record, index) => <div className={`ppt-case-row auto ${mergedWeekStarts.length && isMeetingChange(record) ? "meeting-change" : ""}`} key={record.id}><strong>{index + 1}</strong><button type="button" className="ppt-case-name-edit" onClick={() => { setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; }); pptAdHocRecords.some(item => item.id === record.id) ? (setPptAdHocDraft({ ...record }), setPptAdHocOpen(true)) : setEditing(record); }}>{record.caseName || "未命名案件"}</button><span className="ppt-case-address">{chunkText(record.address || "—", 20).map((line, lineIndex) => <span key={`${line}-${lineIndex}`}>{line}</span>)}</span><span>{developerFullNameText(record.developer) || "—"}</span><small className="ppt-case-date">{meetingSourceLabel(record) && <b>{meetingSourceLabel(record)}</b>}{displayRocDate(record.reportDate) || "—"}{(() => { const assets = pptAssetPairForRecord(record); return <em className={assets?.gif && assets?.layout ? "complete" : assets?.gif || assets?.layout ? "partial" : "missing"}>GIF {assets?.gif ? "✓" : "－"}　JPG {assets?.layout ? "✓" : "－"}</em>; })()}</small><div className="ppt-inline-confirm">{pptConfirmedSnapshots[record.id] ? <button type="button" className="confirmed" onClick={() => setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; })}>已確認／解除</button> : <button type="button" className="primary" onClick={() => setPptConfirmedSnapshots(previous => ({ ...previous, [record.id]: { ...record, photos: [...(record.photos || [])] } }))}>確認並鎖定</button>}<button className="ppt-remove-pill" onClick={() => removeFromPptWeek(record)}>刪</button></div></div>)}{!weeklyPptRecords.length && <div className="ppt-empty">這個日期區間目前沒有進案物件</div>}</div>{deferredPptRecords.length > 0 && <div className="ppt-deferred-list"><button type="button" className="ppt-deferred-toggle" onClick={() => setPptDeferredOpen(value => !value)}><b>本週已移除／待決定</b><span>{deferredPptRecords.length} 筆　{pptDeferredOpen ? "▲ 收合" : "▼ 展開"}</span></button>{pptDeferredOpen && deferredPptRecords.map(record => { const choice = pptStoredChoices(record._pptWeekChoices)[selectedPptWeek.start] || ""; return <div className="ppt-deferred-row" key={record.id}><div><button type="button" className="ppt-case-name-edit" onClick={() => { setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; }); pptAdHocRecords.some(item => item.id === record.id) ? (setPptAdHocDraft({ ...record }), setPptAdHocOpen(true)) : setEditing(record); }}>{record.caseName || "未命名案件"}</button><small>{record.propertyNo}　原週期保留</small></div><button className={choice === "next" ? "selected next" : "next"} onClick={() => decideRemovedPpt(record, "next")}>下次報告</button><button className={choice === "skip" ? "selected skip" : "skip"} onClick={() => decideRemovedPpt(record, "skip")}>確定不上PPT</button></div>; })}</div>}{pptAdHocRecords.length > 0 && <div className="ppt-adhoc-added"><h3>本次新增案件</h3>{pptAdHocRecords.map(record => <div key={record.id}><button type="button" className="ppt-case-name-edit" onClick={() => { setPptAdHocDraft({ ...record }); setPptAdHocOpen(true); }}>{record.caseName || "未命名案件"}</button><span>{record.address || "—"}</span><div className="ppt-inline-confirm">{pptConfirmedSnapshots[record.id] ? <button type="button" className="confirmed" onClick={() => setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; })}>已確認／解除</button> : <button type="button" className="primary" onClick={() => setPptConfirmedSnapshots(previous => ({ ...previous, [record.id]: { ...record, photos: [...(record.photos || [])] } }))}>確認並鎖定</button>}<button type="button" onClick={() => setPptAdHocRecords(previous => previous.filter(item => item.id !== record.id))}>刪</button></div></div>)}</div>}<div className="ppt-add-actions"><label className="ppt-asset-folder-button">選擇動畫GIF<input type="file" accept=".gif,image/gif" multiple {...({ webkitdirectory: "", directory: "" } as any)} onChange={event => loadPptAssetFolder(event, "gif")}/></label><span className="ppt-asset-folder-summary">{pptAssetPairs.some(pair => pair.gif) ? `已讀取 ${pptAssetPairs.filter(pair => pair.gif).length} 個 GIF` : "尚未選擇 GIF 資料夾"}</span><label className="ppt-asset-folder-button">選擇格局圖<input type="file" accept=".jpg,.jpeg,image/jpeg" multiple {...({ webkitdirectory: "", directory: "" } as any)} onChange={event => loadPptAssetFolder(event, "layout")}/></label><span className="ppt-asset-folder-summary">{pptAssetPairs.some(pair => pair.layout) ? `已讀取 ${pptAssetPairs.filter(pair => pair.layout).length} 張 JPG` : "尚未選擇 JPG 資料夾"}</span><button type="button" className="ppt-extra-toggle" onClick={() => setPptShowExtras(value => !value)}>＋加入物件</button><button type="button" className="ppt-adhoc-toggle" onClick={() => { setPptAdHocDraft({ ...blankRecord(), id: newId(), status: "尚未進案" }); setPptAdHocOpen(true); }}>＋尚未填寫表單案件</button></div>{pptShowExtras && <><label className="ppt-extra-search">搜尋案名或地址<input type="search" value={pptExtraSearch} onChange={event => setPptExtraSearch(event.target.value)} placeholder="輸入案名或地址"/></label><div className="ppt-extra-list">{pptExtraCandidates.map(record => <label className="ppt-case-row extra" key={record.id}><input type="checkbox" checked={pptExtraIds.includes(record.id)} onChange={event => setPptExtraIds(previous => event.target.checked ? [...previous, record.id] : previous.filter(id => id !== record.id))}/><button type="button" className="ppt-case-name-edit" onClick={() => { setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; }); pptAdHocRecords.some(item => item.id === record.id) ? (setPptAdHocDraft({ ...record }), setPptAdHocOpen(true)) : setEditing(record); }}>{record.caseName || "未命名案件"}</button><span className="ppt-case-address">{chunkText(record.address || "—", 20).map((line, lineIndex) => <span key={`${line}-${lineIndex}`}>{line}</span>)}</span><span>{developerFullNameText(record.developer) || "—"}</span>{record._intakeDraftId ? <small className="ppt-source-status draft"><b>進案草稿中</b><em>尚未進案</em></small> : record.archived || isExpired(record) || record.status !== "委託中" ? <small className="ppt-source-status archived"><b>封存下架</b><em>{displayRocDate(record.archived || record.entrustEnd || "") || "—"}{record.archived ? (record.status || "下架") : isExpired(record) ? "到期下架" : (record.status || "下架")}</em></small> : <small className="ppt-source-status active">委託中</small>}<span className="ppt-inline-confirm">{pptExtraIds.includes(record.id) ? (pptConfirmedSnapshots[record.id] ? <button type="button" className="confirmed" onClick={event => { event.preventDefault(); setPptConfirmedSnapshots(previous => { const next = { ...previous }; delete next[record.id]; return next; }); }}>已確認／解除</button> : <button type="button" className="primary" onClick={event => { event.preventDefault(); setPptConfirmedSnapshots(previous => ({ ...previous, [record.id]: { ...record, photos: [...(record.photos || [])] } })); }}>確認並鎖定</button>) : null}</span></label>)}{!pptExtraCandidates.length && <div className="ppt-empty">沒有符合的委託中、封存或尚未進案草稿案件</div>}</div></>}</div><div className="modal-foot ppt-picker-foot"><span>本期共 {selectedPptBaseRecords.length} 筆　{pendingPptConfirmCount ? `／待確認 ${pendingPptConfirmCount} 筆` : "／全部已確認"}</span><button onClick={() => setPptPickerOpen(false)}>取消</button><button className="ppt-image-button" onClick={exportPptOrderImage}>產生圖片</button><button className="primary" onClick={exportPpt}>下載 PPT</button></div></div></div>}
    {pptAdHocOpen && <div className="modal-backdrop ppt-adhoc-backdrop"><div className="modal ppt-adhoc-modal"><div className="modal-head"><div><span>僅供本次 PPT</span><h2>{pptAdHocDraft.caseName || "尚未輸入案名"}</h2><p className="ppt-adhoc-live-title"><b>{pptAdHocDraft.address || "尚未輸入地址"}</b><em>開發：{developerFullNameText(pptAdHocDraft.developer || "") || "尚未輸入"}</em></p></div><button className="close" onClick={() => setPptAdHocOpen(false)}>×</button></div><div className="ppt-adhoc-grid">{([["type","種類"],["caseName","案名"],["address","地址"],["developer","開發"],["price","總價（萬）"],["landPing","地坪"],["buildingPing","建坪"],["indoorPing","室內坪"],["layout","格局"],["floor","樓層"],["direction","朝向"],["parking","車位"],["managementFee","管理費"],["completionDate","完工日期"],["communityName","社區名稱"],["currentState","現況"],["key","鑰匙"],["road","臨路"],["frontage","面寬"],["depth","深度"],["zoning","使用分區"],["coverage","建蔽率"],["far","容積率"],["notes","備註"]] as [string,string][]).map(([key,label]) => <label className={`field ppt-adhoc-${key}`} key={key}><span>{label}</span>{key === "type" ? <select value={pptAdHocDraft[key] || ""} onChange={event => setPptAdHocDraft({ ...pptAdHocDraft, [key]: event.target.value })}><option value="">請選擇</option><option>土地</option><option>透天</option><option>公寓</option><option>華廈</option><option>大樓</option><option>其他</option></select> : key === "notes" ? <textarea rows={3} value={pptAdHocDraft[key] || ""} onChange={event => setPptAdHocDraft({ ...pptAdHocDraft, [key]: event.target.value })}/> : <input type="text" value={pptAdHocDraft[key] || ""} onChange={event => setPptAdHocDraft({ ...pptAdHocDraft, [key]: event.target.value })}/>}</label>)}</div><div className="modal-foot"><span>資料只保留到這次關閉 PPT 視窗為止</span><button onClick={() => setPptAdHocOpen(false)}>取消</button><button className="primary" onClick={() => { const item = { ...pptAdHocDraft, id: pptAdHocDraft.id || newId(), status: "尚未進案", reportDate: "", _notEntered: "1" }; setPptAdHocRecords(previous => previous.some(record => record.id === item.id) ? previous.map(record => record.id === item.id ? item : record) : [...previous, item]); setPptAdHocOpen(false); flash("已加入本次 PPT"); }}>加入本次 PPT</button></div></div></div>}
    {pptPickerOpen && <div className="ppt-custom-period"><label><span>週期開始日期</span><input type="text" value={displayRocDate(pptCustomStart || defaultSelectedPptWeek.start)} onChange={event => setPptCustomStart(event.target.value)} onBlur={event => setPptCustomStart(normalizeDateInput(event.target.value) || defaultSelectedPptWeek.start)}/></label><label><span>週期結束日期</span><input type="text" value={displayRocDate(pptCustomEnd || defaultSelectedPptWeek.end)} onChange={event => setPptCustomEnd(event.target.value)} onBlur={event => setPptCustomEnd(normalizeDateInput(event.target.value) || defaultSelectedPptWeek.end)}/></label><label><span>報告日期</span><input type="text" value={displayRocDate(pptCustomMeeting || defaultSelectedPptWeek.meeting)} onChange={event => setPptCustomMeeting(event.target.value)} onBlur={event => setPptCustomMeeting(normalizeDateInput(event.target.value) || defaultSelectedPptWeek.meeting)}/></label><button type="button" onClick={resetPptCustomWeek}>恢復預設週期</button></div>}
    {notice && <div className="toast">{notice}</div>}
  </main>;
}

const tourColumns = ["propertyNo", "areaType", "caseName", "address", "price", "direction", "age", "floor", "layout", "indoorPing", "buildingPing", "landPing", "parking", "managementFee", "key", "currentState", "road", "frontageDepth", "zoning", "coverageFar", "developer", "notes", "reportDate"];
const tourDisplayColumns = tourColumns.filter(column => column !== "propertyNo");
const tourColumnLabel: Record<string, string> = { propertyNo: "物件編號", areaType: "地區\n種類", caseName: "案名", address: "地址", price: "總價", direction: "朝向", age: "屋齡", floor: "樓層", layout: "格局", indoorPing: "室內坪", buildingPing: "建坪", landPing: "地坪", parking: "車位", managementFee: "管理費", key: "鑰匙", currentState: "現況", road: "臨路", frontageDepth: "面寬\n深度", zoning: "使用分區", coverageFar: "建蔽\n容積", developer: "開發", notes: "備註欄", reportDate: "進案報件日期" };
const temporaryTourFields = [
  ["area", "地區"], ["type", "種類"], ["caseName", "案名"], ["developer", "開發"], ["address", "地址"], ["price", "總價（萬）"], ["direction", "朝向"], ["_tourAge", "屋齡"], ["floor", "樓層"], ["layout", "格局"], ["indoorPing", "室內坪"], ["buildingPing", "建坪"], ["landPing", "地坪"], ["parking", "車位"], ["managementFee", "管理費"], ["key", "鑰匙"], ["currentState", "現況"], ["road", "臨路"], ["frontage", "面寬"], ["depth", "深度"], ["zoning", "使用分區"], ["coverage", "建蔽"], ["far", "容積"], ["notes", "備註欄"],
] as const;

function TourPlanner({ records, drafts, items, setItems, history, setHistory, editRecord, updateDraftCaseName, tourDate, setTourDate, tourTitle, setTourTitle, notify, complete }: { records: RecordItem[]; drafts: IntakeData[]; items: TourItem[]; setItems: (items: TourItem[]) => void; history: TourHistory[]; setHistory: Dispatch<SetStateAction<TourHistory[]>>; editRecord: (record: RecordItem) => void; updateDraftCaseName: (id: string, caseName: string) => void; tourDate: string; setTourDate: (date: string) => void; tourTitle: string; setTourTitle: (title: string) => void; notify: (text: string) => void; complete: (date: string, recordIds: string[], draftIds: string[]) => void }) {
  const [search, setSearch] = useState("");
  const [pickerOpen, setPickerOpen] = useState(false);
  const [developerFilter, setDeveloperFilter] = useState("");
  const [reportDateFrom, setReportDateFrom] = useState("");
  const [reportDateTo, setReportDateTo] = useState("");
  const [propertyKindFilter, setPropertyKindFilter] = useState("");
  const [temporaryOpen, setTemporaryOpen] = useState(false);
  const [temporaryDraft, setTemporaryDraft] = useState<RecordItem>(() => blankRecord());
  const [temporaryEditId, setTemporaryEditId] = useState("");
  const unviewed = sortActiveRecords(records.filter(record => isActiveCommission(record) && !record.groupViewDate && !items.some(item => item.recordId === record.id)));
  const draftCandidates = drafts.filter(draft => !draft.linkedRecordId && !draft.groupViewDate && !items.some(item => item.data._intakeDraftId === draft.id)).map(draft => ({ ...intakeToRecord(draft), id: `draft-${draft.id}`, reportDate: "", status: "尚未進案", _intakeDraftId: draft.id, _notEntered: "1" }));
  const candidates = [...draftCandidates, ...unviewed];
  const developers = [...new Set(candidates.flatMap(record => developerNameLines(record.developer || "")))].sort((a, b) => a.localeCompare(b, "zh-TW"));
  const available = candidates.filter(record => {
    const reportDate = String(record.reportDate || "").slice(0, 10);
    const kind = typeShort(record.type) === "土地" ? "土地" : "房屋";
    return (!developerFilter || developerNameLines(record.developer || "").includes(developerFilter))
      && (!reportDateFrom || (!!reportDate && reportDate >= reportDateFrom))
      && (!reportDateTo || (!!reportDate && reportDate <= reportDateTo))
      && (!propertyKindFilter || kind === propertyKindFilter)
      && [record.propertyNo, record.caseName, record.address, developerFullNameText(record.developer)].join(" ").includes(search);
  });
  const ordered = items.slice().sort((a, b) => Number(a.sequence || 9999) - Number(b.sequence || 9999));
  // 新增時只補新案件的下一個序號，保留原本路線已手動填寫的順序。
  const nextTourSequence = () => {
    const used = items.map(item => Number(String(item.sequence || "").trim())).filter(value => Number.isFinite(value) && value > 0);
    return String(used.length ? Math.max(...used) + 1 : 1);
  };
  const addRecord = (record: RecordItem) => setItems([...items, { id: newId(), recordId: record._intakeDraftId ? undefined : record.id, sequence: nextTourSequence(), temporary: !!record._intakeDraftId, data: { ...record } }]);
  const openTemporary = () => { const data = blankRecord(); data.propertyNo = "臨時"; data.status = "臨時團看"; data.reportDate = ""; data._notEntered = "1"; setTemporaryEditId(""); setTemporaryDraft(data); setTemporaryOpen(true); };
  const editTemporary = (item: TourItem) => { setTemporaryEditId(item.id); setTemporaryDraft({ ...item.data }); setTemporaryOpen(true); };
  const addTemporary = () => { const normalizedDraft = normalizeRecordPings({ ...temporaryDraft, developer: developerStoredText(temporaryDraft.developer) }); if (temporaryEditId) setItems(items.map(item => item.id === temporaryEditId ? { ...item, data: { ...normalizedDraft } } : item)); else setItems([...items, { id: newId(), sequence: nextTourSequence(), temporary: true, data: { ...normalizedDraft } }]); setTemporaryOpen(false); setTemporaryEditId(""); };
  const updateItem = (id: string, patch: Partial<TourItem>) => setItems(items.map(item => item.id === id ? { ...item, ...patch } : item));
  const updateTemp = (item: TourItem, key: string, value: string) => updateItem(item.id, { data: { ...item.data, [key]: value } });
  // 團看項目可能在 JSON 匯入或雲端合併後換了內部 ID；正常委託中案件優先重新對應目前總表，避免顯示加入當時的舊快照。
  const sourceOf = (item: TourItem) => {
    // 歷史路線叫回後，必須以完成當下的整筆快照呈現，不能被目前委託中資料覆蓋。
    if (item.data?._tourHistorySnapshot === "1") return item.data;
    if (!item.recordId) return item.data;
    const no = String(item.data?.propertyNo || "").trim();
    const name = String(item.data?.caseName || "").trim();
    const address = String(item.data?.address || "").trim();
    return records.find(record => record.id === item.recordId)
      || (no ? records.find(record => String(record.propertyNo || "").trim() === no) : undefined)
      || (name && address ? records.find(record => String(record.caseName || "").trim() === name && String(record.address || "").trim() === address) : undefined)
      || item.data;
  };
  const isNotEnteredTourRecord = (record: RecordItem) => record._notEntered === "1" || record.status === "臨時團看" || !!record._intakeDraftId;
  const tourFloorText = (record: RecordItem) => {
    const short = floorShortFixed(record.floor || "");
    const total = short.match(/^(\d+)T$/)?.[1] || "";
    if (!total) return short;
    const current = String(record.currentFloor || "").match(/\d+/)?.[0] || String(record.address || "").match(/(\d+)樓/)?.[1] || "";
    return current === total ? `${current}/${total}` : short;
  };
  const renderValue = (record: RecordItem, column: string) => {
    if (column === "areaType") return <span className="tour-pair"><span>{areaCategory(record)}</span><span>{typeShort(record.type)}</span></span>;
    if (column === "age" && isNotEnteredTourRecord(record) && record._tourAge) return <>{record._tourAge}</>;
    if (column === "reportDate" && isNotEnteredTourRecord(record)) return <span className="not-entered">尚未進案</span>;
    if (column === "frontageDepth") return <span className="tour-pair"><span>{record.frontage || "—"}</span><span>{record.depth || "—"}</span></span>;
    if (column === "coverageFar") return <span className="tour-pair"><span>{record.coverage || "—"}</span><span>{record.far || "—"}</span></span>;
    if (column === "floor") return <>{tourFloorText(record) || "—"}</>;
    return <CellContent record={record} column={column}/>;
  };
  const tempInput = (item: TourItem, column: string) => {
    const record = item.data;
    if (column === "age") return <input value={record._tourAge || ""} onChange={event => updateTemp(item, "_tourAge", event.target.value)} placeholder="屋齡"/>;
    if (column === "areaType") return <span className="tour-pair inputs"><input value={record.area || ""} onChange={event => updateTemp(item, "area", event.target.value)} placeholder="地區"/><input value={record.type || ""} onChange={event => updateTemp(item, "type", event.target.value)} placeholder="種類"/></span>;
    if (column === "frontageDepth") return <span className="tour-pair inputs"><input value={record.frontage || ""} onChange={event => updateTemp(item, "frontage", event.target.value)} placeholder="面寬"/><input value={record.depth || ""} onChange={event => updateTemp(item, "depth", event.target.value)} placeholder="深度"/></span>;
    if (column === "coverageFar") return <span className="tour-pair inputs"><input value={record.coverage || ""} onChange={event => updateTemp(item, "coverage", event.target.value)} placeholder="建蔽"/><input value={record.far || ""} onChange={event => updateTemp(item, "far", event.target.value)} placeholder="容積"/></span>;
    return <input value={record[column] || ""} onChange={event => updateTemp(item, column, event.target.value)} />;
  };
  const imageDeveloper = (value = "") => developerNameLines(value).join("\n");
  const supervisorRows = ordered.map(item => { const record = sourceOf(item); const price = String(record.price || "").replace(/\s*萬(?:元)?\s*/g, ""); return [item.sequence, areaCategory(record) || record.area || "", record.caseName || "", record.address || "", price ? `${price}萬` : "", imageDeveloper(record.developer || "")]; });
  const copyText = async (text: string, message: string) => {
    if (!text.trim()) return notify("目前沒有可複製的團看物件");
    try { await navigator.clipboard.writeText(text); notify(message); }
    catch { const box = document.createElement("textarea"); box.value = text; box.style.position = "fixed"; box.style.opacity = "0"; document.body.appendChild(box); box.select(); document.execCommand("copy"); box.remove(); notify(message); }
  };
  const copySupervisor = () => copyText([tourTitle, "序\t地區\t案名\t地址\t開價\t開發", ...supervisorRows.map(row => row.join("\t"))].join("\n"), "已複製主管用團看清單");
  const copyAvailable = () => copyText(["目前尚未安排團看", "案名\t地址\t開發\t開價\t現況\t進案日期", ...available.map(record => [record.caseName, record.address, developerFullNameText(record.developer) || "未填開發", record.price ? `${String(record.price).replace(/\s*萬(?:元)?\s*/g, "")}萬` : "", record.currentState || "", record._intakeDraftId ? "尚未進案" : displayRocDate(record.reportDate) || ""].join("\t"))].join("\n"), "已複製目前尚未安排團看列表");
  const copyRoute = () => copyText([tourTitle, ["案名", "地址", "開發", "開價", "現況", "進案日期"].join("\t"), ...ordered.map(item => { const record = sourceOf(item); const price = String(record.price || "").replace(/\s*萬(?:元)?\s*/g, ""); return [record.caseName || "", record.address || "", developerFullNameText(record.developer) || "", price ? `${price}萬` : "", record.currentState || "", isNotEnteredTourRecord(record) ? "尚未進案" : displayRocDate(record.reportDate) || ""].join("\t"); })].join("\n"), "已複製本次團看路線");
  const saveTourHistory = () => {
    if (!items.length) return;
    const entry: TourHistory = { id: newId(), date: tourDate, title: tourTitle || `${displayRocDate(tourDate).replace(/\//g, ".")}團看`, items: items.map(item => ({ ...item, data: { ...sourceOf(item), _tourHistorySnapshot: "1" } })), completedAt: new Date().toISOString() };
    setHistory(previous => [entry, ...previous.filter(item => !(item.date === entry.date && item.title === entry.title))].slice(0, 100));
  };
  const restoreTourHistory = (entry: TourHistory) => {
    if (!entry.items.length) return;
    if (!confirm(`叫回「${entry.title}」的 ${entry.items.length} 筆團看路線？目前正在編排的路線不會刪除，請您確認後再自行調整。`)) return;
    setItems(entry.items.map(item => ({ ...item, id: newId(), data: { ...item.data, _tourHistorySnapshot: "1" } })));
    setTourDate(entry.date);
    setTourTitle(entry.title);
    notify(`已叫回 ${entry.title}，可再次產生圖片或列印`);
  };
  const createNewTour = () => {
    if (items.length && !confirm("要建立新的團看路線嗎？目前尚未完成的本次清單會先保留在畫面外，請先確認不需要再使用。")) return;
    const nextDate = today();
    setItems([]);
    setTourDate(nextDate);
    setTourTitle(`${displayRocDate(nextDate).replace(/\//g, ".")}團看`);
    notify("已建立新的本次團看路線，請加入案件");
  };
  const exportTourImage = () => {
    if (!ordered.length) return notify("請先加入團看物件");
    try {
    const headers = ["序", "地區\n種類", "案名", "地址", "總價", "朝向", "屋齡", "樓層", "格局", "室內坪", "建坪", "地坪", "車位", "管理費", "鑰匙", "現況", "臨路", "面寬\n深度", "使用分區", "建蔽\n容積", "開發", "備註欄"];
      const widths = [52, 78, 160, 210, 90, 68, 120, 110, 82, 108, 105, 105, 120, 110, 112, 96, 88, 138, 105, 119, 105, 388];
    const textOf = (record: RecordItem, column: string) => String(cellValue(record, column) || record[column] || "");
    const imageLayout = (record: RecordItem) => { if (typeShort(record.type) === "土地" || /^(?:土地\s*)+$/.test(record.layout || "")) return "土地"; const room = (record.layout || "").match(/(\d+)\s*房/)?.[1], hall = (record.layout || "").match(/(\d+)\s*廳/)?.[1], bath = (record.layout || "").match(/(\d+)\s*衛(?:浴)?/)?.[1]; const lines = [[room, "房"], [hall, "廳"], [bath, "衛"]].filter(([value]) => value !== undefined).map(([value, label]) => `${value}${label}`); return lines.length ? lines.join("\n") : record.layout || ""; };
    const imageAge = (record: RecordItem) => isNotEnteredTourRecord(record) && record._tourAge ? record._tourAge : ageOf(record);
    const dimensionValue = (value: unknown, kind: "frontage" | "depth") => { const prefix = kind === "frontage" ? /^(?:面寬|面)\s*/ : /^(?:深度|深)\s*/; const text = String(value || "").trim().replace(prefix, "").trim(); return /^(?:[-—–－_／/、.．]|無|未填|沒有|0)?$/.test(text) ? "" : text; };
      const rows = ordered.map(item => { const record = sourceOf(item); const price = String(record.price || "").replace(/\s*萬(?:元)?\s*/g, ""), frontage = dimensionValue(record.frontage, "frontage"), depth = dimensionValue(record.depth, "depth"), vertical = (value: unknown) => Array.from(String(value || "").trim()).join("\n"); return [item.sequence, `${areaCategory(record) || record.area || ""}\n${typeShort(record.type) || ""}`, record.caseName || "", chunkText(record.address || "", 12).join("\n"), price ? `${price}\n萬` : "", vertical(record.direction), imageAge(record), tourFloorText(record), imageLayout(record), record.indoorPing || "", record.buildingPing || "", record.landPing || "", parkingShort(record.parking || ""), record.managementFee || "", record.key || "", vertical(record.currentState), record.road || "", [frontage ? `面${frontage}` : "", depth ? `深${depth}` : ""].filter(Boolean).join("\n"), record.zoning || "", `${record.coverage || ""}\n${record.far || ""}`, imageDeveloper(record.developer || ""), displayNoteSegments(record.notes || "").join("； ")]; });
      // 管理費、鑰匙依本次團看內容彈性調整；短內容維持窄欄，長內容才加寬。
      const longestCellLength = (column: number) => Math.max(0, ...rows.map(row => Math.max(...String(row[column] || "").split("\n").map(line => Array.from(line).length))));
      const managementLength = longestCellLength(13), keyLength = longestCellLength(14);
      widths[13] = managementLength <= 5 ? 110 : managementLength <= 8 ? 130 : 150;
      widths[14] = keyLength <= 6 ? 112 : keyLength <= 10 ? 140 : 165;
      // 維持圖片總寬不變，把彈性欄位增減的空間交由備註欄吸收。
      widths[21] = 610 - widths[13] - widths[14];
    const margin = 32, headerHeight = 112, titleHeight = 132, fontSize = 30, lineHeight = 38;
    const wrapLines = (text: string, width: number) => { const perLine = Math.max(1, Math.floor((width - 12) / fontSize)); return String(text || "—").split("\n").flatMap(part => Array.from({ length: Math.max(1, Math.ceil(Array.from(part || "—").length / perLine)) }, (_, index) => Array.from(part || "—").slice(index * perLine, (index + 1) * perLine).join(""))); };
    const rowHeights = rows.map(row => Math.max(58, ...row.map((text, index) => ([7, 13].includes(index) ? 1 : wrapLines(text, widths[index]).length) * lineHeight + 18)));
    const tableWidth = widths.reduce((sum, width) => sum + width, 0);
    const canvas = document.createElement("canvas"); canvas.width = tableWidth + margin * 2; canvas.height = titleHeight + headerHeight + rowHeights.reduce((sum, height) => sum + height, 0) + margin * 2;
    const context = canvas.getContext("2d"); if (!context) return notify("圖片產生失敗"); context.fillStyle = "#ffffff"; context.fillRect(0, 0, canvas.width, canvas.height); context.textBaseline = "middle"; context.strokeStyle = "#8fa69e"; context.lineWidth = 1.5;
    context.fillStyle = "#000000"; context.font = "bold 50px Microsoft JhengHei"; context.textAlign = "center"; context.fillText(tourTitle || "團看", canvas.width / 2, margin + titleHeight / 2);
    const drawCell = (text: string, x: number, y: number, width: number, height: number, bold = false) => { context.strokeRect(x, y, width, height); context.fillStyle = "#000000"; context.font = `${bold ? "bold " : ""}${fontSize}px Microsoft JhengHei`; context.textAlign = "center"; const lines = wrapLines(text, width); lines.forEach((line, index) => context.fillText(line, x + width / 2, y + height / 2 + (index - (lines.length - 1) / 2) * lineHeight)); };
    const drawSizedCell = (text: string, x: number, y: number, width: number, height: number, size: number, bold = false, singleLine = false) => { context.strokeRect(x, y, width, height); context.fillStyle = "#000000"; context.font = `${bold ? "bold " : ""}${size}px Microsoft JhengHei`; context.textAlign = "center"; const lines = singleLine ? [String(text || "—").replace(/\s*\n\s*/g, "")] : String(text || "—").split("\n").filter(Boolean); const sizedLineHeight = Math.max(lineHeight, size + 4); lines.forEach((line, index) => context.fillText(line, x + width / 2, y + height / 2 + (index - (lines.length - 1) / 2) * sizedLineHeight)); };
    const drawSingleLineCell = (text: string, x: number, y: number, width: number, height: number, bold = false, size = 14) => { context.strokeRect(x, y, width, height); context.fillStyle = "#000000"; context.font = `${bold ? "bold " : ""}${size}px Microsoft JhengHei`; context.textAlign = "center"; context.fillText(String(text || "—").replace(/\s*\n\s*/g, ""), x + width / 2, y + height / 2); };
    const drawAgeCell = (text: string, x: number, y: number, width: number, height: number) => { context.strokeRect(x, y, width, height); const match = String(text).match(/^(.*?年建)（(.*?年屋)）$/); if (!match) return drawCell(text, x, y, width, height); context.fillStyle = "#000000"; context.textAlign = "center"; context.font = `${fontSize}px Microsoft JhengHei`; context.fillText(match[1], x + width / 2, y + height / 2 - 12); context.font = "15px Microsoft JhengHei"; context.fillText(match[2], x + width / 2, y + height / 2 + 14); };
    const drawFrontageDepthCell = (text: string, x: number, y: number, width: number, height: number) => { if (!String(text || "").trim() || text === "—") return drawCell("—", x, y, width, height); context.strokeRect(x, y, width, height); const lines = String(text).split("\n").filter(Boolean); context.fillStyle = "#000000"; context.textAlign = "left"; lines.forEach((line, index) => { const prefix = line.slice(0, 1), value = line.slice(1) || "—"; context.font = "14px Microsoft JhengHei"; const prefixWidth = context.measureText(prefix).width; context.font = "34px Microsoft JhengHei"; const valueWidth = context.measureText(value).width; const startX = x + (width - prefixWidth - valueWidth) / 2; const lineY = y + height / 2 + (index - (lines.length - 1) / 2) * lineHeight; context.font = "14px Microsoft JhengHei"; context.fillText(prefix, startX, lineY + 1); context.font = "34px Microsoft JhengHei"; context.fillText(value, startX + prefixWidth, lineY); }); };
    const drawNotesCell = (text: string, x: number, y: number, width: number, height: number) => { context.strokeRect(x, y, width, height); context.fillStyle = "#000000"; context.font = `${fontSize}px Microsoft JhengHei`; context.textAlign = "left"; const lines = wrapLines(text, width); lines.forEach((line, index) => context.fillText(line, x + 8, y + 12 + fontSize / 2 + index * lineHeight)); };
    let y = margin + titleHeight, x = margin; context.fillStyle = "#dcebe5"; context.fillRect(margin, y, tableWidth, headerHeight); headers.forEach((text, index) => { drawCell(text, x, y, widths[index], headerHeight, true); x += widths[index]; }); y += headerHeight;
    rows.forEach((row, rowIndex) => { x = margin; row.forEach((text, index) => { if (index === 4) drawSizedCell(text || "—", x, y, widths[index], rowHeights[rowIndex], 25, true); else if (index === 6) drawAgeCell(text || "—", x, y, widths[index], rowHeights[rowIndex]); else if ([7, 13].includes(index)) drawSizedCell(text || "—", x, y, widths[index], rowHeights[rowIndex], 24, false, true); else if (index === 8) drawSizedCell(text || "—", x, y, widths[index], rowHeights[rowIndex], 28, false); else if ([9, 10, 11].includes(index)) drawSizedCell(text || "—", x, y, widths[index], rowHeights[rowIndex], 24, false, true); else if (index === 17) drawFrontageDepthCell(text, x, y, widths[index], rowHeights[rowIndex]); else if (index === 20) drawSizedCell(text || "—", x, y, widths[index], rowHeights[rowIndex], 24, true); else if (index === 21) drawNotesCell(text || "—", x, y, widths[index], rowHeights[rowIndex]); else drawCell(text || "—", x, y, widths[index], rowHeights[rowIndex], index === 2); x += widths[index]; }); y += rowHeights[rowIndex]; });
    try {
      const link = document.createElement("a");
      link.href = canvas.toDataURL("image/png");
      link.download = `${(tourTitle || "團看路線").replace(/[\\/:*?"<>|]/g, "-")}.png`;
      document.body.appendChild(link); link.click(); link.remove();
      notify("已產生團看路線圖片");
    } catch { notify("圖片下載失敗，請再試一次"); }
    } catch (error) { console.error(error); notify("圖片產生失敗，請檢查團看欄位內容後再試一次"); }
  };
  return <>
    <section className="content tour-page">
      <div className="list-head"><SectionTitle title="團看安排" subtitle="挑選尚未團看的委託中物件，再依本次路線自行編排序號"/><div className="tour-head-actions"><button onClick={createNewTour}>＋ 新增本次團看</button><label className="tour-title-field">圖片標題<input type="text" value={tourTitle} onChange={event => setTourTitle(event.target.value)} placeholder="例如：115.08.13團看"/></label><button onClick={() => setPickerOpen(true)}>＋ 尚未團看物件</button><button onClick={openTemporary}>＋ 臨時案件</button></div></div>
      <div className="tour-list-head"><h3>本次團看路線</h3><div className="tour-copy-actions"><span>{items.length} 筆</span><button onClick={copyRoute}>複製文字</button><button className="primary" onClick={exportTourImage}>產生圖片（本次團看路線）</button></div></div>
      <div className="table-wrap tour-table"><table><thead><tr><th className="tour-remove"></th><th className="tour-sequence">序</th>{tourDisplayColumns.map(column => <th key={column} className={`tour-${column}`}>{tourColumnLabel[column].split("\n").map((line, index) => <Fragment key={line}>{index > 0 && <br/>}{line}</Fragment>)}</th>)}</tr></thead><tbody>{ordered.map(item => { const record = sourceOf(item); return <tr key={item.id}><td className="tour-remove"><button className="danger" title="移除" onClick={() => setItems(items.filter(current => current.id !== item.id))}>刪</button></td><td className="tour-sequence"><input type="number" min="1" value={item.sequence} onChange={event => updateItem(item.id, { sequence: event.target.value })}/></td>{tourDisplayColumns.map(column => <td key={column} className={`tour-${column}`}>{column === "caseName" ? <button className="case-link" onClick={() => record._intakeDraftId ? editRecord({ ...record, _editSource: "draft" }) : item.temporary ? editTemporary(item) : editRecord(record)}>{record.caseName || "未命名案件"}</button> : renderValue(record, column)}</td>)}</tr>;})}</tbody></table>{!items.length && <div className="contact-empty">目前尚未安排團看</div>}</div>
      <div className="tour-page-bottom"><div className="tour-complete-actions"><label>團看日期<input type="date" value={tourDate} onChange={event => setTourDate(event.target.value)}/></label><button className="primary" disabled={!items.length || !tourDate} onClick={() => { if (confirm(`確定完成 ${items.length} 筆團看，並將 ${displayRocDate(tourDate)} 寫入物件與草稿的團看日期？`)) { saveTourHistory(); complete(tourDate, items.map(item => item.recordId).filter(Boolean) as string[], items.map(item => item.data._intakeDraftId).filter(Boolean)); } }}>完成團看</button></div></div>
      {history.length > 0 && <section className="tour-history"><h3>歷史團看路線</h3>{history.map(entry => <details key={entry.id}><summary>{displayRocDate(entry.date)}　{entry.title}　{entry.items.length} 筆</summary><div className="tour-history-actions"><button className="primary" onClick={() => restoreTourHistory(entry)}>叫回此路線</button><span>叫回後可直接再次產生圖片或列印</span></div><ol>{entry.items.slice().sort((a, b) => Number(a.sequence || 9999) - Number(b.sequence || 9999)).map(item => <li key={item.id}><b>{item.data.caseName || "未命名案件"}</b><span>{item.data.address || ""}</span><em>{developerFullNameText(item.data.developer) || ""}</em></li>)}</ol></details>)}</section>}
    </section>
    {pickerOpen && <div className="modal-backdrop" onMouseDown={event => event.target === event.currentTarget && setPickerOpen(false)}><div className="modal tour-picker-modal"><div className="modal-head"><div><span>目前尚未安排團看</span><h2>選擇本次團看物件</h2></div><button className="close" onClick={() => setPickerOpen(false)}>×</button></div><div className="tour-picker-filters"><input value={search} onChange={event => setSearch(event.target.value)} placeholder="搜尋案名、地址、開發"/><label><span>進案日期起</span><input type="date" value={reportDateFrom} onChange={event => setReportDateFrom(event.target.value)}/></label><label><span>進案日期迄</span><input type="date" value={reportDateTo} onChange={event => setReportDateTo(event.target.value)}/></label><select value={developerFilter} onChange={event => setDeveloperFilter(event.target.value)}><option value="">全部開發人員</option>{developers.map(name => <option key={name}>{name}</option>)}</select><select value={propertyKindFilter} onChange={event => setPropertyKindFilter(event.target.value)}><option value="">土地＋房屋</option><option value="土地">土地</option><option value="房屋">房屋</option></select><button type="button" onClick={() => { setSearch(""); setReportDateFrom(""); setReportDateTo(""); setDeveloperFilter(""); setPropertyKindFilter(""); }}>清除篩選</button></div><div className="tour-candidate-list"><div className="tour-candidate-head"><b>案名</b><b>地址</b><b>開發</b><b>開價</b><b>現況</b><b>進案日期</b><b></b></div>{available.map(record => <div className="tour-candidate-row" key={record.id}><button className="case-link candidate-case-link" onClick={() => editRecord(record._intakeDraftId ? { ...record, _editSource: "draft" } : record)}>{record.caseName || "未命名案件"}</button><span>{record.address}</span><em>{developerFullNameText(record.developer) || "未填開發"}</em><span>{record.price ? `${String(record.price).replace(/\s*萬(?:元)?\s*/g, "")}萬` : "—"}</span><span>{record.currentState || "—"}</span><span className={record._intakeDraftId ? "not-entered" : ""}>{record._intakeDraftId ? "尚未進案" : displayRocDate(record.reportDate) || "—"}</span><button className="candidate-add" onClick={() => addRecord(record)}>＋ 加入</button></div>)}{!available.length && <div className="contact-empty">沒有符合篩選條件的尚未團看物件</div>}</div>
<div className="modal-foot"><span>共 {available.length} 筆</span><button onClick={copyAvailable}>複製目前列表</button><button className="primary" onClick={() => setPickerOpen(false)}>完成挑選</button></div></div></div>}
    {temporaryOpen && <div className="modal-backdrop" onMouseDown={event => event.target === event.currentTarget && setTemporaryOpen(false)}><div className="modal tour-temporary-modal"><div className="modal-head"><div><span>團看安排 · 所有欄位皆可留空</span><h2>{temporaryEditId ? "編輯團看案件" : "新增臨時案件"}</h2><p>先填目前知道的資料，之後可再次點案名修改。</p></div><button className="close" onClick={() => setTemporaryOpen(false)}>×</button></div><div className="temporary-form-grid">{temporaryTourFields.map(([key, label]) => <label className={`field temporary-field temporary-${key}${key === "address" || key === "notes" ? " temporary-wide" : ""}`} key={key}><span>{label}</span>{key === "notes" ? <textarea rows={4} value={temporaryDraft[key] || ""} onChange={event => setTemporaryDraft({ ...temporaryDraft, [key]: event.target.value })}/> : key === "type" ? <select value={temporaryDraft[key] || ""} onChange={event => setTemporaryDraft({ ...temporaryDraft, [key]: event.target.value })}><option value="">請選擇</option><option>土地</option><option>透天</option><option>公寓</option><option>華廈</option><option>大樓</option><option>其他</option></select> : <input type="text" value={temporaryDraft[key] || ""} onChange={event => setTemporaryDraft({ ...temporaryDraft, [key]: event.target.value })}/>}</label>)}</div><div className="modal-foot temporary-modal-foot"><span>所有欄位都不是必填</span><div className="temporary-save-actions">{temporaryEditId && !temporaryDraft._intakeDraftId && <span className="temporary-save-note">尚未進案～臨時加入團看</span>}<button onClick={() => setTemporaryOpen(false)}>取消</button><button className="primary" onClick={addTemporary}>{temporaryEditId ? "儲存修改" : "加入本次團看"}</button></div></div></div></div>}
  </>;
}

function printContactDirectory(people: Person[]) {
  const ordered = sortPeopleBySequence(people).slice(0, 33);
  const escape = (text: string) => text.replace(/[&<>"']/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character] || character));
  const cells = (sequence: number) => { const person = ordered[sequence - 1]; return `<td>${sequence}</td><td>${escape(person?.name || "")}</td><td>${escape(person?.phone ? displayPhone(person.phone) : "")}</td>`; };
  const rows = Array.from({ length: 11 }, (_, row) => `<tr>${[1, 12, 23].map(start => cells(start + row)).join("")}</tr>`).join("");
  const oldFrame = document.getElementById("contact-directory-print-frame");
  oldFrame?.remove();
  const frame = document.createElement("iframe");
  frame.id = "contact-directory-print-frame";
  frame.setAttribute("aria-hidden", "true");
  frame.style.cssText = "position:fixed;width:0;height:0;border:0;right:0;bottom:0;visibility:hidden";
  document.body.appendChild(frame);
  const printDocument = frame.contentDocument;
  if (!printDocument || !frame.contentWindow) { frame.remove(); return alert("目前無法開啟列印功能，請重新整理後再試一次。"); }
  printDocument.open();
  printDocument.write(`<!doctype html><html lang="zh-Hant"><head><meta charset="utf-8"><title>同仁通訊錄</title><style>@page{size:A4 landscape;margin:8mm}*{box-sizing:border-box}html,body{margin:0;background:#fff;color:#17242a;font-family:"Microsoft JhengHei",sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact}.card{border:1.2px solid #afc1b8;border-radius:5mm;padding:5mm;background:#fff;box-shadow:inset 0 0 0 1mm #f5faf7}.title{display:flex;align-items:center;justify-content:center;gap:4mm;margin:0 0 4mm;padding:2.8mm;border-radius:3mm;background:#fff;color:#234f43;font-size:20pt;font-weight:900;letter-spacing:.08em}.title:before,.title:after{content:"";width:18mm;height:1px;background:#7fa394}table{width:100%;border-collapse:separate;border-spacing:0;table-layout:fixed;overflow:hidden;border:1px solid #9eb3a8;border-radius:3mm}th,td{border-right:1px solid #b9c8c0;border-bottom:1px solid #c6d1cb;text-align:center;height:13.2mm;padding:1.2mm;font-size:12.5pt;background:#fff}tr:last-child td{border-bottom:0}th:last-child,td:last-child{border-right:0}th{height:10.5mm;background:#dcebe4;color:#28584a;font-weight:900}tbody tr:nth-child(even) td{background:#f7faf8}th:nth-child(3n+1),td:nth-child(3n+1){width:6.5%;color:#5a7168}th:nth-child(3n+2),td:nth-child(3n+2){width:10.5%;font-weight:800}th:nth-child(3n),td:nth-child(3n){width:16.33%;color:#174f90;font-weight:800;letter-spacing:.03em}</style></head><body><section class="card"><h1 class="title">台慶文化崇明店～同仁通訊錄～</h1><table><thead><tr>${[1,12,23].map(() => "<th>序</th><th>姓名</th><th>手機</th>").join("")}</tr></thead><tbody>${rows}</tbody></table></section></body></html>`);
  printDocument.close();
  const cleanup = () => window.setTimeout(() => frame.remove(), 800);
  frame.contentWindow.addEventListener("afterprint", cleanup, { once: true });
  window.setTimeout(() => { frame.contentWindow?.focus(); frame.contentWindow?.print(); window.setTimeout(cleanup, 30000); }, 120);
}

function ContactDirectory({ people, printable = false }: { people: Person[]; printable?: boolean }) {
  const bySequence = new Map<number, Person>();
  sortPeopleBySequence(people).slice(0, 33).forEach((person, index) => bySequence.set(index + 1, { ...person, sequence: String(index + 1), phone: contactDirectoryPhoneOverrides[person.name] || person.phone }));
  const lineHref = (value = "") => { const text = String(value || "").trim(); if (!text) return ""; const candidate = /^[a-z][a-z\d+.-]*:\/\//i.test(text) ? text : `https://${text}`; try { const parsed = new URL(candidate); return ["http:", "https:"].includes(parsed.protocol) ? parsed.href : ""; } catch { return ""; } };
  const groupStarts = [1, 12, 23];
  return <section className="contact-directory"><div className="contact-directory-head"><h3>台慶文化崇明店～同仁通訊錄～</h3>{printable && <button type="button" className="contact-print-button" onClick={() => printContactDirectory(people)}>列印通訊錄</button>}</div><div className="contact-table-scroll"><table><thead><tr>{groupStarts.map(start => <Fragment key={start}><th>序</th><th>姓名</th><th>手機</th></Fragment>)}</tr></thead><tbody>{Array.from({ length: 11 }, (_, row) => <tr key={row}>{groupStarts.map(start => { const sequence = start + row; const person = bySequence.get(sequence); const lineUrl = lineHref(person?.lineUrl); return <Fragment key={sequence}><td>{sequence}</td><td><span className="contact-person-name">{person?.name || ""}{lineUrl && <a className="contact-line-link" href={lineUrl} target="_blank" rel="noopener noreferrer" aria-label={`開啟${person?.name || "同仁"}的 LINE`} title="開啟 LINE">LINE</a>}</span></td><td>{person?.phone ? <a href={`tel:${String(person.phone).replace(/\D/g, "")}`}>{displayPhone(person.phone)}</a> : ""}</td></Fragment>; })}</tr>)}</tbody></table></div></section>;
}

const intakeDraftStamp = (draft: IntakeData) => Date.parse(draft.modifiedAt || draft.createdAt || "") || 0;
const normalizeIntakeIdentityText = (value = "") => String(value || "").normalize("NFKC").replace(/[\s　\-－—_、，,。．.()（）]/g, "").toLowerCase();
const intakeDraftIdentity = (draft: IntakeData) => {
  // Google 表單時間戳記在業務修正契約編號、地址後仍不變，優先用它辨識同一份回覆。
  const timestamp = normalizeIntakeIdentityText(intakeValue(draft.values, "時間戳記"));
  const submitter = normalizeIntakeIdentityText(intakeValue(draft.values, "表單填寫人"));
  const caseName = normalizeIntakeIdentityText(intakeValue(draft.values, "案名"));
  if (timestamp) return `form:${timestamp}|${submitter}|${caseName}`;
  return intakeValue(draft.values, "委託主約編號").trim() || draft.linkedRecordId || `${normalizeIntakeIdentityText(intakeValue(draft.values, "案名"))}|${normalizeIntakeIdentityText(intakeValue(draft.values, "物件(完整)地址"))}` || draft.id;
};
const findMatchingIntakeRecord = (draft: IntakeData, records: RecordItem[]) => {
  const propertyNo = intakeValue(draft.values, "委託主約編號").trim();
  if (propertyNo) {
    // 已有契約編號時只能以契約編號辨識案件。相同地址可能同時存在售件與租件，
    // 不可在編號不同時再用地址回退比對，否則新案件會覆蓋原案件。
    return records.find(record => String(record.propertyNo || "").trim() === propertyNo);
  }
  const address = normalizeIntakeIdentityText(intakeValue(draft.values, "物件(完整)地址"));
  if (address) {
    const exactAddress = records.filter(record => normalizeIntakeIdentityText(record.address) === address);
    if (exactAddress.length === 1) return exactAddress[0];
  }
  // 契約編號與地址可能被業務修正；案名只能在唯一命中時自動連結，避免同名案件連錯。
  const caseName = normalizeIntakeIdentityText(intakeValue(draft.values, "案名"));
  if (!caseName) return undefined;
  const sameName = records.filter(record => normalizeIntakeIdentityText(record.caseName) === caseName);
  return sameName.length === 1 ? sameName[0] : undefined;
};
const reconcileIntakeDraftLinks = (drafts: IntakeData[], records: RecordItem[]) => {
  const byId = new Map(records.map(record => [String(record.id || ""), record]));
  const reconciled = drafts.map(ensureIntakeTimestamp).map(draft => {
    if (draft.linkedRecordId && byId.has(draft.linkedRecordId)) return draft;
    const record = findMatchingIntakeRecord(draft, records);
    // 連結所指的正式案件已不存在時，這筆就是尚未進案草稿；
    // 不可只因殘留舊 linkedRecordId 而藏到「已進案列表」。
    if (!record) return draft.linkedRecordId || draft.enteredAt ? { ...draft, linkedRecordId: undefined, enteredAt: undefined } : draft;
    const enteredAt = draft.enteredAt || record.reportDate || record.lastModifiedAt || new Date().toISOString();
    return { ...draft, values: syncRecordToDraftValues(draft, record), linkedRecordId: record.id, enteredAt, modifiedAt: draft.modifiedAt || enteredAt };
  });
  // 本機與雲端若各留有同一正式案件的草稿，只保留較新的版本。
  const unique = new Map<string, IntakeData>();
  reconciled.forEach(draft => {
    const key = draft.linkedRecordId ? `record:${draft.linkedRecordId}` : `draft:${intakeDraftIdentity(draft)}`;
    const current = unique.get(key);
    if (!current || intakeDraftStamp(draft) >= intakeDraftStamp(current)) unique.set(key, draft);
  });
  return [...unique.values()].sort((a, b) => intakeDraftStamp(b) - intakeDraftStamp(a));
};
const isLegacyTestIntakeDraft = (draft: IntakeData) => {
  const propertyNo = intakeValue(draft.values, "委託主約編號").trim().toUpperCase();
  const caseName = intakeValue(draft.values, "案名").trim();
  const address = intakeValue(draft.values, "物件(完整)地址").trim();
  const developer = intakeValue(draft.values, "開發１/開發２").trim();
  const timestamp = intakeValue(draft.values, "時間戳記").trim();
  return propertyNo === "EG123456" || (!draft.linkedRecordId && !propertyNo && !caseName && !address && !developer && !timestamp);
};
const mergeIntakeDrafts = (localDrafts: IntakeData[], cloudDrafts: IntakeData[], deletedIds: Iterable<string> = []) => {
  const merged = new Map<string, IntakeData>();
  const deleted = new Set(deletedIds);
  [...cloudDrafts, ...localDrafts].map(ensureIntakeTimestamp).forEach(draft => {
    if (!draft?.id || deleted.has(draft.id) || isLegacyTestIntakeDraft(draft)) return;
    const key = intakeDraftIdentity(draft);
    const existing = merged.get(key);
    if (!existing || intakeDraftStamp(draft) >= intakeDraftStamp(existing)) merged.set(key, draft);
  });
  return [...merged.values()].sort((a, b) => intakeDraftStamp(b) - intakeDraftStamp(a));
};

const keySummaryLeft = [1, 2, 3, 5, 6, 7, 8, 17, 18, 19, 20, 21, 22, 23, 24, 33, 34, 35, 36, 37, 38, 39];
const keySummaryRight = [49, 50, 51, 52, 53, 55, 56, 65, 66, 67, 68, 69, 70, 71, 72, 81, 82, 83, 85, 86, 87, 88];

function ColorWorkbookAssetPicker({ record, photoPath, setPhotoPath, layoutPath, setLayoutPath, photoFiles, layoutFiles, photoFolderStatus, layoutFolderStatus, choosePhotoFolder, chooseLayoutFolder }: {
  record: RecordItem;
  photoPath: string;
  setPhotoPath: Dispatch<SetStateAction<string>>;
  layoutPath: string;
  setLayoutPath: Dispatch<SetStateAction<string>>;
  photoFiles: File[];
  layoutFiles: File[];
  photoFolderStatus: string;
  layoutFolderStatus: string;
  choosePhotoFolder: () => void;
  chooseLayoutFolder: () => void;
}) {
  const photoMatches = colorWorkbookPhotoMatches(photoFiles, record);
  const layoutMatches = colorWorkbookLayoutMatches(layoutFiles, record);
  const fileLabel = (file: File) => String((file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name);
  const status = (files: File[], matches: File[], emptyText: string) => {
    if (!files.length) return <small>{emptyText}</small>;
    if (!matches.length) return <small className="asset-status missing">找不到對應檔案，Excel 此框保持空白。</small>;
    if (matches.length === 1) return <small className="asset-status matched">已找到：{fileLabel(matches[0])}</small>;
    return <div className="asset-status conflict"><strong>比對衝突：找到 {matches.length} 筆，Excel 此框保持空白。</strong>{matches.slice(0, 5).map(file => <small key={fileLabel(file)}>{fileLabel(file)}</small>)}</div>;
  };
  const updatePath = (key: string, value: string, setter: Dispatch<SetStateAction<string>>) => { setter(value); localStorage.setItem(key, value); };
  return <section className="print-editor-section color-workbook-assets">
    <h3>Excel 圖片來源</h3>
    <p>第一次選擇後會記住資料夾並自動讀取；只有 Edge 取消授權時才需重新授權。只會用完整案名或完整地址比對。</p>
    <div className="color-asset-grid">
      <div className="field"><span>右邊第一張：物件照片 1</span><input type="text" value={photoPath} onChange={event => updatePath(COLOR_PHOTO_PATH_KEY, event.target.value, setPhotoPath)}/><button className="folder-picker" type="button" onClick={choosePhotoFolder}>選擇／重新授權照片資料夾</button><small>{photoFolderStatus}</small>{status(photoFiles, photoMatches, "尚未讀取照片資料夾")}</div>
      <div className="field"><span>右邊第二張：格局圖</span><input type="text" value={layoutPath} onChange={event => updatePath(COLOR_LAYOUT_PATH_KEY, event.target.value, setLayoutPath)}/><button className="folder-picker" type="button" onClick={chooseLayoutFolder}>選擇／重新授權格局圖資料夾</button><small>{layoutFolderStatus}</small>{status(layoutFiles, layoutMatches, "尚未讀取格局圖資料夾")}</div>
    </div>
  </section>;
}

async function downloadColorWorkbook(record: RecordItem, personnel: Person[] = [], photoFile?: File, layoutFile?: File, saveHandle?: WorkbookSaveHandle) {
  const downloadFileName = `單機 ${intakeDraftEditorTitle(recordToIntake(record))}.xlsx`;
  const isLandWorkbook = typeShort(record.type) === "土地" || /^(?:LG|LA)/i.test(record.propertyNo || "");
  const missingLandCoordinate = isLandWorkbook && !String(record.locationMapInput || "").trim();
  const coordinateField = document.querySelector<HTMLElement>(".print-editor-locationMapInput");
  coordinateField?.classList.toggle("missing-coordinate", missingLandCoordinate);
  const coordinateInput = coordinateField?.querySelector<HTMLInputElement>("input");
  if (coordinateInput) coordinateInput.setAttribute("aria-invalid", missingLandCoordinate ? "true" : "false");
  if (missingLandCoordinate) coordinateInput?.focus();
  const spreadsheetNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const isLand = typeShort(record.type) === "土地" || /^(?:LG|LA)/i.test(record.propertyNo || "");
  const qrPayload = colorWorkbookQrPayload(record.propertyNo);
  const qrDataUrl = await createColorWorkbookQr(qrPayload);
  const qrImage = new Image();
  qrImage.src = qrDataUrl;
  await qrImage.decode();
  const qrCanvas = document.createElement("canvas");
  qrCanvas.width = qrImage.naturalWidth;
  qrCanvas.height = qrImage.naturalHeight;
  const qrContext = qrCanvas.getContext("2d", { willReadFrequently: true });
  if (!qrContext) throw new Error("QR Code 驗證失敗：無法建立解碼畫布。");
  qrContext.drawImage(qrImage, 0, 0);
  const qrPixels = qrContext.getImageData(0, 0, qrCanvas.width, qrCanvas.height);
  const decodedQrPayload = jsQR(qrPixels.data, qrCanvas.width, qrCanvas.height, { inversionAttempts: "attemptBoth" })?.data || "";
  if (decodedQrPayload !== qrPayload) throw new Error(`QR Code 解碼驗證失敗：預期「${qrPayload}」，實際「${decodedQrPayload || "無法辨識"}」，未下載 Excel。`);
  const response = await fetch(colorWorkbookTemplateUrl);
  if (!response.ok) throw new Error("無法讀取彩色表 Excel 範本");
  const zip = await JSZip.loadAsync(await response.arrayBuffer());
  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  await placeColorWorkbookQr(zip, pngDataUrlBytes(qrDataUrl), parser, serializer);
  if (photoFile) {
    try { await placeColorWorkbookImage(zip, photoFile, "photo", isLand, parser, serializer); }
    catch (error) { console.warn("物件照片未嵌入，照片框保持空白：", error); }
  }
  if (layoutFile) {
    try { await placeColorWorkbookImage(zip, layoutFile, "layout", isLand, parser, serializer); }
    catch (error) { console.warn("格局圖未嵌入，格局圖框保持空白：", error); }
  }
  // 位置圖是加值內容。「查詢、產圖、嵌入範本」任一步驟失敗時，
  // 一律保留右側第三個空白框並繼續產生 Excel，不可中止整份下載。
  try {
    if (missingLandCoordinate) throw new Error("土地位置座標未填寫，略過位置圖。 ");
    const locationMap = await createColorWorkbookMap(record);
    await placeColorWorkbookMap(zip, locationMap.png, isLand, parser, serializer);
  } catch (error) {
    console.warn("彩色表位置圖未產生或未嵌入，Excel 仍繼續下載：", error);
  }
  const sheetPath = "xl/worksheets/sheet1.xml"; // 回應：範本內所有彩色表的資料來源
  const sheetXml = await zip.file(sheetPath)?.async("string");
  if (!sheetXml) throw new Error("Excel 範本缺少資料工作表");
  const sheetDocument = parser.parseFromString(sheetXml, "application/xml");
  const row = Array.from(sheetDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === "2");
  if (!row) throw new Error("Excel 範本缺少資料列");
  const setCell = (address: string, value: unknown) => {
    let cell = Array.from(row.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
    if (!cell) {
      cell = sheetDocument.createElementNS(spreadsheetNs, "c");
      cell.setAttribute("r", address);
      row.appendChild(cell);
    }
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.setAttribute("t", "inlineStr");
    const inline = sheetDocument.createElementNS(spreadsheetNs, "is");
    const textNode = sheetDocument.createElementNS(spreadsheetNs, "t");
    textNode.setAttribute("xml:space", "preserve");
    textNode.textContent = String(value ?? "");
    inline.appendChild(textNode);
    cell.appendChild(inline);
  };
  const setWorksheetCell = (document: Document, address: string, value: unknown, fontSize = 0) => {
    const rowNumber = address.match(/\d+/)?.[0] || "";
    let targetRow = Array.from(document.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === rowNumber);
    if (!targetRow) return;
    let cell = Array.from(targetRow.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
    if (!cell) { cell = document.createElementNS(spreadsheetNs, "c"); cell.setAttribute("r", address); targetRow.appendChild(cell); }
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.setAttribute("t", "inlineStr");
    const inline = document.createElementNS(spreadsheetNs, "is");
    if (fontSize) {
      const run = document.createElementNS(spreadsheetNs, "r");
      const properties = document.createElementNS(spreadsheetNs, "rPr");
      const size = document.createElementNS(spreadsheetNs, "sz"); size.setAttribute("val", String(fontSize)); properties.appendChild(size);
      const textNode = document.createElementNS(spreadsheetNs, "t"); textNode.setAttribute("xml:space", "preserve"); textNode.textContent = String(value ?? "");
      run.appendChild(properties); run.appendChild(textNode); inline.appendChild(run);
    } else {
      const textNode = document.createElementNS(spreadsheetNs, "t"); textNode.setAttribute("xml:space", "preserve"); textNode.textContent = String(value ?? ""); inline.appendChild(textNode);
    }
    cell.appendChild(inline);
  };
  const setWorksheetNumberCell = (document: Document, address: string, value: number) => {
    const rowNumber = address.match(/\d+/)?.[0] || "";
    const targetRow = Array.from(document.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === rowNumber);
    if (!targetRow) return;
    let cell = Array.from(targetRow.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
    if (!cell) { cell = document.createElementNS(spreadsheetNs, "c"); cell.setAttribute("r", address); targetRow.appendChild(cell); }
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.removeAttribute("t");
    const number = document.createElementNS(spreadsheetNs, "v"); number.textContent = String(value); cell.appendChild(number);
  };
  const setWorksheetRichCell = (document: Document, address: string, value: unknown, options: { size?: number; font?: string; color?: string; bold?: boolean } = {}) => {
    const rowNumber = address.match(/\d+/)?.[0] || "";
    const targetRow = Array.from(document.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === rowNumber);
    if (!targetRow) return;
    let cell = Array.from(targetRow.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
    if (!cell) { cell = document.createElementNS(spreadsheetNs, "c"); cell.setAttribute("r", address); targetRow.appendChild(cell); }
    while (cell.firstChild) cell.removeChild(cell.firstChild);
    cell.setAttribute("t", "inlineStr");
    const inline = document.createElementNS(spreadsheetNs, "is"); const run = document.createElementNS(spreadsheetNs, "r"); const properties = document.createElementNS(spreadsheetNs, "rPr");
    if (options.bold) properties.appendChild(document.createElementNS(spreadsheetNs, "b"));
    if (options.size) { const size = document.createElementNS(spreadsheetNs, "sz"); size.setAttribute("val", String(options.size)); properties.appendChild(size); }
    if (options.font) { const font = document.createElementNS(spreadsheetNs, "rFont"); font.setAttribute("val", options.font); properties.appendChild(font); }
    if (options.color) { const color = document.createElementNS(spreadsheetNs, "color"); color.setAttribute("rgb", options.color); properties.appendChild(color); }
    const textNode = document.createElementNS(spreadsheetNs, "t"); textNode.setAttribute("xml:space", "preserve"); textNode.textContent = String(value ?? "");
    run.appendChild(properties); run.appendChild(textNode); inline.appendChild(run); cell.appendChild(inline);
  };
  const replaceMergedField = (document: Document, original: string, labelRange: string, valueRange: string, oldValueCell: string, newValueCell: string) => {
    const mergeCells = document.getElementsByTagNameNS(spreadsheetNs, "mergeCells")[0];
    if (!mergeCells) return;
    const oldMerge = Array.from(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell")).find(node => node.getAttribute("ref") === original);
    if (!oldMerge) return;
    const oldCell = Array.from(document.getElementsByTagNameNS(spreadsheetNs, "c")).find(node => node.getAttribute("r") === oldValueCell);
    const rowNumber = newValueCell.match(/\d+/)?.[0] || "";
    const targetRow = Array.from(document.getElementsByTagNameNS(spreadsheetNs, "row")).find(node => node.getAttribute("r") === rowNumber);
    if (targetRow) {
      let newCell = Array.from(targetRow.getElementsByTagNameNS(spreadsheetNs, "c")).find(node => node.getAttribute("r") === newValueCell);
      if (!newCell) { newCell = document.createElementNS(spreadsheetNs, "c"); newCell.setAttribute("r", newValueCell); targetRow.appendChild(newCell); }
      const style = oldCell?.getAttribute("s");
      if (style) newCell.setAttribute("s", style);
    }
    oldMerge.parentNode?.removeChild(oldMerge);
    [labelRange, valueRange].filter(ref => { const [start, end] = ref.split(":"); return !end || start !== end; }).forEach(ref => {
      const node = document.createElementNS(spreadsheetNs, "mergeCell");
      node.setAttribute("ref", ref); mergeCells.appendChild(node);
    });
    mergeCells.setAttribute("count", String(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell").length));
  };
  const removeMergedRange = (document: Document, ref: string) => {
    const mergeCells = document.getElementsByTagNameNS(spreadsheetNs, "mergeCells")[0];
    const node = mergeCells && Array.from(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell")).find(item => item.getAttribute("ref") === ref);
    node?.parentNode?.removeChild(node);
    if (mergeCells) mergeCells.setAttribute("count", String(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell").length));
  };
  const cleanNumber = (value = "") => String(value || "").replace(/,/g, "").match(/-?\d+(?:\.\d+)?/)?.[0] || "";
  const truncated2 = (value = "") => { const number = Number(cleanNumber(value)); return Number.isFinite(number) && number !== 0 ? (Math.trunc(number * 100) / 100).toFixed(2) : ""; };
  const pingValue = (value = "") => `${truncated2(value)}坪`;
  const houseManagementFee = (value = "") => {
    const raw = String(value || "").trim();
    const amount = raw.replace(/元/g, "").replace(/[／/]\s*[年月]\s*/g, "").trim();
    const period = raw.match(/[／/]\s*([年月])/ )?.[1] || "月";
    return !amount || /^(?:無|\$?0(?:\.0+)?)$/.test(amount) ? "-/月" : `${amount}元/${period}`;
  };
  const houseCompletionDate = (value = "") => {
    const text = String(value || "").trim();
    const iso = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
    if (iso) return `${String(Number(iso[1]) - 1911).padStart(3, "0")}.${String(Number(iso[2])).padStart(2, "0")}.${String(Number(iso[3])).padStart(2, "0")}`;
    const roc = text.match(/^(\d{2,3})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
    return roc ? `${roc[1].padStart(3, "0")}.${roc[2].padStart(2, "0")}.${roc[3].padStart(2, "0")}` : text;
  };
  const houseBuildingAge = (value = "") => {
    const match = String(value || "").trim().match(/^(?:民國\s*)?(\d{1,4})(?:年(?:\d{1,2}月\d{1,2}日)?|[.\/-]\d{1,2}[.\/-]\d{1,2})?$/);
    const year = Number(match?.[1]);
    const roc = year >= 1912 ? year - 1911 : year;
    if (!roc || roc > 999) return null;
    const age = new Date().getFullYear() - 1911 - roc;
    return {
      formula: `IF(YEAR(TODAY())-1911<${roc},"","約"&(YEAR(TODAY())-1911-${roc})&"年屋")`,
      cached: age >= 0 ? `約${age}年屋` : "",
    };
  };
  const halfWidth = (value = "") => String(value || "").replace(/[０-９]/g, character => String.fromCharCode(character.charCodeAt(0) - 0xFEE0)).replace(/[～〜﹣－–—-]/g, "~");
  const currentFloorValue = (value = "") => {
    const normalized = halfWidth(value).replace(/\s+/g, "").replace(/^\u73fe\u6cc1/, "").trim();
    if (!normalized) return "";
    return normalized.startsWith("\u5728") ? normalized : `\u5728${normalized}`;
  };
  const taxValue = (value = "") => {
    const raw = String(value || "").trim();
    const number = cleanNumber(raw);
    if (!raw || (!number && !/[\d]/.test(raw))) return raw || "$0 依稅單為準";
    return !number || Number(number) === 0 ? "$0 依稅單為準" : `約$${Number(number).toLocaleString("en-US")}`;
  };
  const optionalPingValue = (value = "") => {
    const numeric = cleanNumber(value);
    return numeric && Number(numeric) === 0 ? "-" : pingValue(value);
  };
  const layoutNumber = (pattern: RegExp) => String(record.layout || "").match(pattern)?.[1] || "";
  const floorParts = String(record.floor || "").split(/[／/]/).map(value => value.trim()).filter(Boolean);
  const cleanNotes = colorSheetAttention(record.attentionNotes || "", "");
  const noteParts = [record.feature1, record.feature2, record.feature3, record.feature4].map(value => String(value || "").trim());
  const price = String(record.reducedPrice || record.price || "").replace(/\s*萬(?:元)?\s*/g, "");
  const aboutMeter = (value = "") => { const number = cleanNumber(value); return number ? `約${Number(number)}米` : "－米"; };
  const cells: Record<string, string> = {
    A2: new Date().toLocaleString("zh-TW"), C2: developerFullNameText(record.developer) || "", D2: record.propertyNo || "",
    E2: displayRocDate(record.entrustStart || ""), F2: displayRocDate(record.entrustEnd || ""),
    G2: record.caseName || "", H2: record.address || "", I2: record.currentState || "", J2: record.key || "",
    K2: record.type || "", L2: price, M2: cleanNumber(record.registryBuildingPing || record.buildingPing), N2: cleanNumber(record.registryIndoorPing || record.indoorPing),
    O2: cleanNumber(record.landSharePing || record.landPing), P2: cleanNotes, Q2: cleanNumber(record.road), R2: cleanNumber(record.frontage),
    S2: cleanNumber(record.depth), T2: record.zoning || "", U2: [record.coverage, record.far].filter(Boolean).join("/"),
    V2: record.completionDate || record.builtYear || "", W2: layoutNumber(/(\d+)\s*房/), X2: layoutNumber(/(\d+)\s*廳/),
    Y2: layoutNumber(/(\d+)\s*衛(?:浴)?/), Z2: layoutNumber(/(\d+)\s*陽台/),
    AB2: record.titleFloor || floorParts[0] || "", AC2: record.currentFloor || floorParts[1] || floorParts[0] || "", AD2: record.buildingName || "", AE2: record.elevatorCount || "", AF2: record.unitsPerFloor || "",
    AG2: isLand ? record.direction || "" : "", AH2: isLand ? "" : record.direction || "", AI2: isLand ? "" : record.direction || "",
    AJ2: record.managementMethod || "", AK2: record.managementFee || "", AL2: record.parkingOwnership || "", AM2: record.parkingMethod || record.parkingType || record.parking || "", AR2: record.parkingNo || "",
    AS2: noteParts[0] || "", AT2: noteParts[1] || "", AU2: noteParts[2] || "", AV2: noteParts[3] || "",
    AW2: record.school || "", BA2: record.market || "", BB2: record.park || "", BC2: cleanNotes, BJ2: ""
  };
  Object.entries(cells).forEach(([address, value]) => setCell(address, value));
  zip.file(sheetPath, serializer.serializeToString(sheetDocument));

  // 開發欄位有時會只輸入名字後兩字並直接相連（例如「庭宇妤宸」）。
  // 下載表格時以通訊錄的全名比對，保留原輸入中的先後順序。
  const developerRaw = String(record.developer || "").replace(/\s/g, "");
  const matchedDeveloperNames = personnel.map(person => {
    const name = String(person.name || "").trim();
    if (!name) return null;
    const aliases = [name, name.slice(-2), ...(name === "王啟山" ? ["王總"] : [])].filter(alias => alias.length >= 2);
    const positions = aliases.map(alias => developerRaw.indexOf(alias)).filter(position => position >= 0);
    return positions.length ? { name, position: Math.min(...positions) } : null;
  }).filter((item): item is { name: string; position: number } => !!item).sort((a, b) => a.position - b.position).map(item => item.name);
  const developerNames = matchedDeveloperNames.length ? matchedDeveloperNames : developerNameLines(record.developer || "");
  const developerContactRows = developerNames.map(name => {
    const person = personnel.find(item => item.name === name || item.name.includes(name) || name.includes(item.name));
    return { name: person?.name || name, phone: person?.phone ? displayPhone(person.phone) : "" };
  });
  const developerNameWidth = Math.max(0, ...developerContactRows.map(item => Array.from(item.name).length));
  const developerContact = developerContactRows.map(item => `${item.name}${"　".repeat(Math.max(0, developerNameWidth - Array.from(item.name).length) + 1)}${item.phone || ""}`).join("\n");
  const developerNamesText = developerContactRows.map(item => item.name).join("\n");
  const developerPhonesText = developerContactRows.map(item => item.phone || "").join("\n");

  // Write the visible sales sheet with final values instead of leaving template
  // formulas such as =KEY文字!... in the cells.
  const visibleSheetPath = isLand ? "xl/worksheets/sheet8.xml" : "xl/worksheets/sheet3.xml";
  const visibleSheetXml = await zip.file(visibleSheetPath)?.async("string");
  if (visibleSheetXml) {
    const visibleDocument = parser.parseFromString(visibleSheetXml, "application/xml");
    if (!isLand) {
      ["A9:A11", "B9:F11", "G9:M11", "G7:J7", "K7:M7", "P44:R44"].forEach(ref => removeMergedRange(visibleDocument, ref));
      const mergeCells = visibleDocument.getElementsByTagNameNS(spreadsheetNs, "mergeCells")[0];
      ["A9:A11", "B9:F11", "G9:M11", "G7:J7", "K7:M7", "P44:R44"].forEach(ref => { const node = visibleDocument.createElementNS(spreadsheetNs, "mergeCell"); node.setAttribute("ref", ref); mergeCells.appendChild(node); });
      mergeCells.setAttribute("count", String(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell").length));
      const allCells = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c"));
      const copyStyle = (source: string, target: string) => { const sourceCell = allCells.find(cell => cell.getAttribute("r") === source); const targetCell = allCells.find(cell => cell.getAttribute("r") === target); const style = sourceCell?.getAttribute("s"); if (style && targetCell) targetCell.setAttribute("s", style); };
      copyStyle("C9", "G9"); copyStyle("L7", "K7");
    }
    const leftRows: number[] = [];
    const rightRows: number[] = [];
    leftRows.forEach(rowNumber => {
      removeMergedRange(visibleDocument, `F${rowNumber}:G${rowNumber}`);
      removeMergedRange(visibleDocument, `F${rowNumber}:J${rowNumber}`);
      removeMergedRange(visibleDocument, `F${rowNumber}:M${rowNumber}`);
      const wideValue = rowNumber >= 33 ? `D${rowNumber}:J${rowNumber}` : rowNumber >= 29 ? `D${rowNumber}:M${rowNumber}` : `D${rowNumber}:G${rowNumber}`;
      replaceMergedField(visibleDocument, `B${rowNumber}:E${rowNumber}`, `B${rowNumber}:C${rowNumber}`, wideValue, `C${rowNumber}`, `D${rowNumber}`);
    });
    rightRows.forEach(rowNumber => replaceMergedField(visibleDocument, `I${rowNumber}:L${rowNumber}`, `I${rowNumber}:J${rowNumber}`, `K${rowNumber}:M${rowNumber}`, `J${rowNumber}`, `K${rowNumber}`));
    const commonValues: Record<string, string> = isLand
      ? { G1: " 銷 售 資 料 表", B6: record.caseName || "", O6: record.address || "", D7: record.propertyNo || "", G7: "KEY編號:", K7: record.key || "", B9: "總價:", G9: `${price}${price ? "萬" : ""}` }
      : { G1: " 銷 售 資 料 表", B6: record.caseName || "", O6: record.address || "", D7: record.propertyNo || "", G7: "KEY編號:", K7: record.key || "", N7: `現況:${record.currentState || ""}`, A9: "價格", B9: "總價:", G9: `${price}${price ? "萬" : ""}` };
    const noParking = [record.parkingOwnership, record.parkingType, record.parkingMethod, record.parking].some(value => String(value || "").includes("無車位"));
    const directValues: Record<string, string> = isLand ? {
      ...commonValues,
      B13: "土地坪數:", F13: pingValue(record.landSharePing || record.landPing), H13: "", I13: "每坪單價:", M13: record.landPing && price ? `$${Math.round(Number(cleanNumber(price)) * 10000 / Number(cleanNumber(record.landSharePing || record.landPing) || 1)).toLocaleString("en-US")}` : "",
      B14: "臨路約:", F14: aboutMeter(record.road).replace(/^約/, "").replace(/^－/, "-"), I14: "座向:", M14: record.direction || "",
      B15: "面寬約:", F15: aboutMeter(record.frontage).replace(/^約/, "").replace(/^－/, "-"), I15: "使用分區:", M15: record.zoning || "",
      B16: "深度約:", F16: aboutMeter(record.depth).replace(/^約/, "").replace(/^－/, "-"), I16: "建蔽/容積:", M16: [record.coverage, record.far].filter(Boolean).join("/"),
      B19: "市場:", F19: record.market || "", B20: "公園:", F20: record.park || "", B21: "學校:", F21: schoolSummary(record),
      B23: "一般增值稅:", F23: taxValue(record.generalLandValueTax || ""), B24: "自用增值稅:", F24: taxValue(record.selfUseLandValueTax || ""),
      C26: noteParts[0], C27: noteParts[1], C28: noteParts[2], C29: noteParts[3], B30: cleanNotes, P33: developerContact,
    } : {
      ...commonValues, F13: pingValue(record.registryBuildingPing || record.buildingPing), M13: pingValue(record.landSharePing || record.landPing), F14: pingValue(record.registryIndoorPing || record.indoorPing), M14: pingValue(record.buildingOtherPing || record.basementPing),
      F15: pingValue(record.mainBuildingPing), M15: noParking ? "無車位" : record.parkingType || record.parking || "", F16: pingValue(record.auxiliaryBuildingPing), M16: noParking ? "" : record.parkingMethod || "", F17: pingValue(record.commonAreaPing), M17: noParking ? "" : record.parkingNo || "",
      F19: typeShort(record.type), M19: record.buildingName || "", F20: `${record.unitsPerFloor || ""}戶`, M20: `${record.elevatorCount || ""}部`, F21: record.managementMethod || "", M21: houseManagementFee(record.managementFee), F22: layoutForHouseWorkbook(record.layout || "", record.type),
      F23: record.titleFloor || floorParts[0] || "", M23: currentFloorValue(record.currentFloor || floorParts[1] || ""), F24: houseCompletionDate(record.completionDate || record.builtYear), M24: "", F25: record.direction || "", M25: record.currentState || "",
      F27: aboutMeter(record.road), M27: [record.coverage, record.far].filter(Boolean).join("/"), F28: aboutMeter(record.frontage), M28: aboutMeter(record.depth), F29: record.market || "", F30: record.park || "", F31: schoolSummary(record),
      F33: taxValue(record.generalLandValueTax || ""), F34: taxValue(record.selfUseLandValueTax || ""), F35: "$- 依稅單為準", C37: noteParts[0], C38: noteParts[1], C39: noteParts[2], C40: noteParts[3], B41: cleanNotes, P44: developerContact,
    };
    // 注意事項內容格是 C30（土地）與 C41（房屋）；B 欄只是左側標題。
    directValues[isLand ? "C30" : "C41"] = cleanNotes;
    if (!isLand) {
      // 房屋 Excel：附屬、公設與建物其他坪數為 0 時直接顯示「-」。
      directValues.F16 = optionalPingValue(record.auxiliaryBuildingPing);
      directValues.F17 = optionalPingValue(record.commonAreaPing);
      directValues.M14 = optionalPingValue(record.buildingOtherPing || record.basementPing);
    }
    const featureAddresses = isLand ? ["C26", "C27", "C28", "C29"] : ["C37", "C38", "C39", "C40"];
    const longFeatureAddresses = new Set<string>();
    featureAddresses.forEach(address => { if (directValues[address]) { const normalized = String(directValues[address]).replace(/[\r\n]+/g, ""); if (Array.from(normalized).length > 27) longFeatureAddresses.add(address); directValues[address] = normalized; } });
    Object.entries(directValues).forEach(([address, value]) => setWorksheetCell(visibleDocument, address, value, isLand && address === "M15" ? 12 : 0));
    if (!isLand) {
      const f23 = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(cell => cell.getAttribute("r") === "F23");
      const m23 = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(cell => cell.getAttribute("r") === "M23");
      if (f23?.getAttribute("s") && m23) m23.setAttribute("s", f23.getAttribute("s") || "0");
    }
    // Separate 「約」 and the amount in tax rows: 「約」 stays at the left,
    // while the number keeps a centred field of its own.
    const taxRows = isLand
      ? [{ row: 23, value: taxValue(record.generalLandValueTax || "") }, { row: 24, value: taxValue(record.selfUseLandValueTax || "") }]
      : [{ row: 33, value: taxValue(record.generalLandValueTax || "") }, { row: 34, value: taxValue(record.selfUseLandValueTax || "") }];
    // 「約」直接和金額寫在同一個完整欄位，避免金額被窄欄縮小。
    taxRows.forEach(({ row, value }) => {
      const display = value.startsWith("約$") ? value.replace(/^約\$/, "約  ") : value;
      setWorksheetCell(visibleDocument, `F${row}`, display);
    });
    // The template already contains this company line as an editable text box.
    // Keep A4 empty so the cell text does not overlap the text box.
    setWorksheetCell(visibleDocument, "A4", "");
    setWorksheetRichCell(visibleDocument, "G9", `${price}${price ? "萬" : ""}`, { size: 36, font: "Microsoft JhengHei", bold: true, color: "FFFF0000" });
    if (!isLand) { setWorksheetRichCell(visibleDocument, "F13", directValues.F13 || "坪", { size: 16, bold: true }); setWorksheetRichCell(visibleDocument, "M15", directValues.M15 || "", { size: 14 }); }
    if (!isLand) setWorksheetRichCell(visibleDocument, "P44", developerContact, { size: 18, font: "DFKai-SB" });
    if (isLand) setWorksheetRichCell(visibleDocument, "P33", developerContact, { size: 12, font: "DFKai-SB" });
    const headerRow = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === "4");
    if (headerRow) { headerRow.setAttribute("ht", "20"); headerRow.setAttribute("customHeight", "1"); }
    const stylesXml = await zip.file("xl/styles.xml")?.async("string");
    if (stylesXml) {
      const stylesDocument = parser.parseFromString(stylesXml, "application/xml");
      const cellXfs = stylesDocument.getElementsByTagNameNS(spreadsheetNs, "cellXfs")[0];
      const fonts = stylesDocument.getElementsByTagNameNS(spreadsheetNs, "fonts")[0];
      const headerCell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === "A4");
      const baseStyle = Number(headerCell?.getAttribute("s") || "0");
      const baseXf = cellXfs.children[baseStyle] || cellXfs.children[0];
      const newXf = baseXf.cloneNode(true) as Element;
      const headerFont = stylesDocument.createElementNS(spreadsheetNs, "font");
      const headerSize = stylesDocument.createElementNS(spreadsheetNs, "sz"); headerSize.setAttribute("val", "12"); headerFont.appendChild(headerSize);
      const headerName = stylesDocument.createElementNS(spreadsheetNs, "name"); headerName.setAttribute("val", "PMingLiU"); headerFont.appendChild(headerName);
      const headerFamily = stylesDocument.createElementNS(spreadsheetNs, "family"); headerFamily.setAttribute("val", "1"); headerFont.appendChild(headerFamily);
      const headerCharset = stylesDocument.createElementNS(spreadsheetNs, "charset"); headerCharset.setAttribute("val", "136"); headerFont.appendChild(headerCharset);
      fonts.appendChild(headerFont); fonts.setAttribute("count", String(fonts.children.length));
      newXf.setAttribute("fontId", String(fonts.children.length - 1)); newXf.setAttribute("applyFont", "1"); newXf.setAttribute("applyProtection", "1");
      let alignment = Array.from(newXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
      if (!alignment) { alignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); newXf.appendChild(alignment); }
      alignment.removeAttribute("wrapText"); alignment.setAttribute("shrinkToFit", "1"); alignment.setAttribute("vertical", "center");
      let protection = Array.from(newXf.getElementsByTagNameNS(spreadsheetNs, "protection"))[0];
      if (!protection) { protection = stylesDocument.createElementNS(spreadsheetNs, "protection"); newXf.appendChild(protection); }
      protection.setAttribute("locked", "0"); protection.setAttribute("hidden", "0");
      cellXfs.appendChild(newXf); cellXfs.setAttribute("count", String(cellXfs.children.length));
      if (headerCell) headerCell.setAttribute("s", String(cellXfs.children.length - 1));
      if (isLand) {
        const mergeCells = visibleDocument.getElementsByTagNameNS(spreadsheetNs, "mergeCells")[0];
        const numberFormats = stylesDocument.getElementsByTagNameNS(spreadsheetNs, "numFmts")[0];
        const formatCode = '"約  "$#,##0';
        let formatId = Array.from(numberFormats?.getElementsByTagNameNS(spreadsheetNs, "numFmt") || []).find(item => item.getAttribute("formatCode") === formatCode)?.getAttribute("numFmtId") || "";
        if (!formatId && numberFormats) { const ids = Array.from(numberFormats.getElementsByTagNameNS(spreadsheetNs, "numFmt")).map(item => Number(item.getAttribute("numFmtId") || 163)); formatId = String(Math.max(163, ...ids) + 1); const format = stylesDocument.createElementNS(spreadsheetNs, "numFmt"); format.setAttribute("numFmtId", formatId); format.setAttribute("formatCode", formatCode); numberFormats.appendChild(format); numberFormats.setAttribute("count", String(numberFormats.children.length)); }
        taxRows.forEach(({ row, value }) => {
          const amount = Number(cleanNumber(value)); if (!value.startsWith("約") || !Number.isFinite(amount) || amount <= 0) return;
          removeMergedRange(visibleDocument, `F${row}:J${row}`);
          if (mergeCells) { const merge = visibleDocument.createElementNS(spreadsheetNs, "mergeCell"); merge.setAttribute("ref", `F${row}:J${row}`); mergeCells.appendChild(merge); mergeCells.setAttribute("count", String(mergeCells.getElementsByTagNameNS(spreadsheetNs, "mergeCell").length)); }
          setWorksheetNumberCell(visibleDocument, `F${row}`, amount);
          const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === `F${row}`);
          if (!cell || !formatId) return;
          const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
          const formattedXf = sourceXf.cloneNode(true) as Element;
          formattedXf.setAttribute("numFmtId", formatId); formattedXf.setAttribute("applyNumberFormat", "1");
          let alignment = Array.from(formattedXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0]; if (!alignment) { alignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); formattedXf.appendChild(alignment); }
          alignment.setAttribute("horizontal", "center"); alignment.setAttribute("vertical", "center");
          cellXfs.appendChild(formattedXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        });
      }
      taxRows.forEach(({ row }) => {
        const applyTaxAlignment = (address: string, horizontal: "left" | "center") => {
          const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
          if (!cell) return;
          const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
          const taxXf = sourceXf.cloneNode(true) as Element;
          let taxAlignment = Array.from(taxXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
          if (!taxAlignment) { taxAlignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); taxXf.appendChild(taxAlignment); }
          taxAlignment.setAttribute("horizontal", horizontal); taxAlignment.setAttribute("vertical", "center"); taxAlignment.removeAttribute("indent");
          cellXfs.appendChild(taxXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        };
        applyTaxAlignment(`F${row}`, "center");
        ["F"].forEach(column => {
          const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === `${column}${row}`);
          if (!cell) return;
          const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
          const largerXf = sourceXf.cloneNode(true) as Element;
          const sourceFont = fonts.children[Number(sourceXf.getAttribute("fontId") || "0")] || fonts.children[0];
          const largerFont = sourceFont.cloneNode(true) as Element;
          let size = Array.from(largerFont.getElementsByTagNameNS(spreadsheetNs, "sz"))[0];
          if (!size) { size = stylesDocument.createElementNS(spreadsheetNs, "sz"); largerFont.appendChild(size); }
          size.setAttribute("val", "16");
          fonts.appendChild(largerFont); fonts.setAttribute("count", String(fonts.children.length));
          largerXf.setAttribute("fontId", String(fonts.children.length - 1)); largerXf.setAttribute("applyFont", "1");
          cellXfs.appendChild(largerXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        });
      });
      if (!isLand) {
        const priceCell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === "G9");
        if (priceCell) {
          const priceBaseXf = cellXfs.children[Number(priceCell.getAttribute("s") || "0")] || cellXfs.children[0];
          const priceXf = priceBaseXf.cloneNode(true) as Element;
          let priceAlignment = Array.from(priceXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
          if (!priceAlignment) { priceAlignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); priceXf.appendChild(priceAlignment); }
          priceAlignment.setAttribute("horizontal", "center"); priceAlignment.setAttribute("vertical", "center"); priceAlignment.removeAttribute("wrapText"); priceAlignment.removeAttribute("shrinkToFit"); priceAlignment.removeAttribute("justifyLastLine");
          cellXfs.appendChild(priceXf); priceCell.setAttribute("s", String(cellXfs.children.length - 1));
        }
      }
      if (isLand) {
        ["G23", "G24"].forEach(address => {
          const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
          if (!cell) return;
          const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
          const amountXf = sourceXf.cloneNode(true) as Element;
          const sourceFont = fonts.children[Number(sourceXf.getAttribute("fontId") || "0")] || fonts.children[0];
          const amountFont = sourceFont.cloneNode(true) as Element;
          let amountSize = Array.from(amountFont.getElementsByTagNameNS(spreadsheetNs, "sz"))[0];
          if (!amountSize) { amountSize = stylesDocument.createElementNS(spreadsheetNs, "sz"); amountFont.appendChild(amountSize); }
          amountSize.setAttribute("val", "16");
          fonts.appendChild(amountFont); fonts.setAttribute("count", String(fonts.children.length));
          amountXf.setAttribute("fontId", String(fonts.children.length - 1)); amountXf.setAttribute("applyFont", "1");
          cellXfs.appendChild(amountXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        });
        const landZoningCell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === "M15");
        if (landZoningCell) {
          const sourceXf = cellXfs.children[Number(landZoningCell.getAttribute("s") || "0")] || cellXfs.children[0];
          const font12Xf = sourceXf.cloneNode(true) as Element;
          const sourceFont = fonts.children[Number(sourceXf.getAttribute("fontId") || "0")] || fonts.children[0];
          const font12 = sourceFont.cloneNode(true) as Element;
          let size = Array.from(font12.getElementsByTagNameNS(spreadsheetNs, "sz"))[0];
          if (!size) { size = stylesDocument.createElementNS(spreadsheetNs, "sz"); font12.appendChild(size); }
          size.setAttribute("val", "12");
          fonts.appendChild(font12); fonts.setAttribute("count", String(fonts.children.length));
          font12Xf.setAttribute("fontId", String(fonts.children.length - 1)); font12Xf.setAttribute("applyFont", "1");
          cellXfs.appendChild(font12Xf); landZoningCell.setAttribute("s", String(cellXfs.children.length - 1));
        }
      }
      ["F33", "F34", "F35"].forEach(address => {
        const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
        if (!cell) return;
        const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
        const centeredXf = sourceXf.cloneNode(true) as Element;
        let centeredAlignment = Array.from(centeredXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
        if (!centeredAlignment) { centeredAlignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); centeredXf.appendChild(centeredAlignment); }
        centeredAlignment.setAttribute("horizontal", "center"); centeredAlignment.setAttribute("vertical", "center");
        cellXfs.appendChild(centeredXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
      });
      featureAddresses.forEach(address => {
        const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
        if (!cell) return;
        const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
        const wrappedXf = sourceXf.cloneNode(true) as Element;
        const sourceFont = fonts.children[Number(sourceXf.getAttribute("fontId") || "0")] || fonts.children[0];
        const featureFont = sourceFont.cloneNode(true) as Element;
        let featureSize = Array.from(featureFont.getElementsByTagNameNS(spreadsheetNs, "sz"))[0];
        if (!featureSize) { featureSize = stylesDocument.createElementNS(spreadsheetNs, "sz"); featureFont.appendChild(featureSize); }
        featureSize.setAttribute("val", longFeatureAddresses.has(address) ? "12" : "14");
        fonts.appendChild(featureFont); fonts.setAttribute("count", String(fonts.children.length));
        wrappedXf.setAttribute("fontId", String(fonts.children.length - 1)); wrappedXf.setAttribute("applyFont", "1");
        let wrappedAlignment = Array.from(wrappedXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
        if (!wrappedAlignment) { wrappedAlignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); wrappedXf.appendChild(wrappedAlignment); }
        if (longFeatureAddresses.has(address)) wrappedAlignment.setAttribute("wrapText", "1"); else wrappedAlignment.removeAttribute("wrapText");
        wrappedAlignment.setAttribute("vertical", "center");
        cellXfs.appendChild(wrappedXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
      });
      if (!isLand) {
        // 市場／公園／學校：每列固定 0.95 公分，內容過長時在格內換行。
        [29, 30, 31].forEach(rowNumber => {
          const rowNode = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === String(rowNumber));
          if (rowNode) { rowNode.setAttribute("ht", "33.82"); rowNode.setAttribute("customHeight", "1"); }
        });
        ["F29", "F30", "F31"].forEach(address => {
          const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
          if (!cell) return;
          const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
          const wrappedXf = sourceXf.cloneNode(true) as Element;
          let alignment = Array.from(wrappedXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
          if (!alignment) { alignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); wrappedXf.appendChild(alignment); }
          alignment.setAttribute("wrapText", "1"); alignment.setAttribute("vertical", "center"); alignment.setAttribute("horizontal", "left");
          cellXfs.appendChild(wrappedXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        });
      }
      [isLand ? "P33" : "P44"].forEach(address => {
        const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === address);
        if (!cell) return;
        const sourceXf = cellXfs.children[Number(cell.getAttribute("s") || "0")] || cellXfs.children[0];
        const contactXf = sourceXf.cloneNode(true) as Element;
        const sourceFont = fonts.children[Number(sourceXf.getAttribute("fontId") || "0")] || fonts.children[0];
        const contactFont = sourceFont.cloneNode(true) as Element;
        let contactSize = Array.from(contactFont.getElementsByTagNameNS(spreadsheetNs, "sz"))[0];
        if (!contactSize) { contactSize = stylesDocument.createElementNS(spreadsheetNs, "sz"); contactFont.appendChild(contactSize); }
        contactSize.setAttribute("val", isLand ? "16" : "18");
        if (isLand && address === "P33") {
          let contactName = Array.from(contactFont.getElementsByTagNameNS(spreadsheetNs, "name"))[0];
          if (!contactName) { contactName = stylesDocument.createElementNS(spreadsheetNs, "name"); contactFont.appendChild(contactName); }
          contactName.setAttribute("val", "標楷體");
        }
        fonts.appendChild(contactFont); fonts.setAttribute("count", String(fonts.children.length));
        contactXf.setAttribute("fontId", String(fonts.children.length - 1)); contactXf.setAttribute("applyFont", "1");
        let contactAlignment = Array.from(contactXf.getElementsByTagNameNS(spreadsheetNs, "alignment"))[0];
        if (!contactAlignment) { contactAlignment = stylesDocument.createElementNS(spreadsheetNs, "alignment"); contactXf.appendChild(contactAlignment); }
        contactAlignment.setAttribute("horizontal", "center"); contactAlignment.removeAttribute("indent"); contactAlignment.setAttribute("vertical", "center"); contactAlignment.setAttribute("wrapText", "1");
        cellXfs.appendChild(contactXf); cell.setAttribute("s", String(cellXfs.children.length - 1));
        if (isLand && address === "P33") {
          const inline = Array.from(cell.getElementsByTagNameNS(spreadsheetNs, "is"))[0];
          const currentText = Array.from(cell.getElementsByTagNameNS(spreadsheetNs, "t")).map(node => node.textContent || "").join("");
          if (inline) {
            while (inline.firstChild) inline.removeChild(inline.firstChild);
            const run = visibleDocument.createElementNS(spreadsheetNs, "r");
            const runProperties = visibleDocument.createElementNS(spreadsheetNs, "rPr");
            const runFont = visibleDocument.createElementNS(spreadsheetNs, "rFont"); runFont.setAttribute("val", "標楷體");
            const runSize = visibleDocument.createElementNS(spreadsheetNs, "sz"); runSize.setAttribute("val", "16");
            runProperties.appendChild(runFont); runProperties.appendChild(runSize);
            const runText = visibleDocument.createElementNS(spreadsheetNs, "t"); runText.setAttribute("xml:space", "preserve"); runText.textContent = currentText;
            run.appendChild(runProperties); run.appendChild(runText); inline.appendChild(run);
          }
        }
      });
      cellXfs.setAttribute("count", String(cellXfs.children.length));
      zip.file("xl/styles.xml", serializer.serializeToString(stylesDocument));
    }
    // Write the physical row height again after all template adjustments.
    // This template's Excel display scale uses 33.82 pt for a 0.95 cm row.
    if (!isLand) [29, 30, 31].forEach(rowNumber => {
      const rowNode = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === String(rowNumber));
      if (rowNode) { rowNode.setAttribute("ht", "33.82"); rowNode.setAttribute("customHeight", "1"); }
    });
    (isLand ? [26, 27, 28, 29] : [37, 38, 39, 40]).forEach(rowNumber => {
      const rowNode = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === String(rowNumber));
      if (rowNode) { rowNode.setAttribute("ht", isLand ? "48.40" : "28.35"); rowNode.setAttribute("customHeight", "1"); }
    });
    Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "f")).forEach(formula => {
      const cell = formula.parentNode as Element | null;
      if (!cell || cell.localName !== "c") return;
      while (cell.firstChild) cell.removeChild(cell.firstChild);
      cell.setAttribute("t", "inlineStr");
      const inline = visibleDocument.createElementNS(spreadsheetNs, "is");
      const textNode = visibleDocument.createElementNS(spreadsheetNs, "t"); textNode.textContent = "";
      inline.appendChild(textNode); cell.appendChild(inline);
    });
    // 清除範本公式後再寫入屋齡，避免被上一段清空。保留原儲存格的列印樣式。
    if (!isLand) {
      const age = houseBuildingAge(String(record.completionDate || "").trim() || record.builtYear);
      const cell = Array.from(visibleDocument.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === "M24");
      if (age && cell) {
        const formula = visibleDocument.createElementNS(spreadsheetNs, "f");
        formula.textContent = age.formula;
        const cached = visibleDocument.createElementNS(spreadsheetNs, "v");
        cached.textContent = age.cached;
        cell.setAttribute("t", "str");
        while (cell.firstChild) cell.removeChild(cell.firstChild);
        cell.appendChild(formula);
        cell.appendChild(cached);
      }
    }
    zip.file(visibleSheetPath, serializer.serializeToString(visibleDocument));
  }

  const keyXml = await zip.file("xl/worksheets/sheet2.xml")?.async("string");
  if (keyXml) {
    const keyDocument = parser.parseFromString(keyXml, "application/xml");
    const keyRow = Array.from(keyDocument.getElementsByTagNameNS(spreadsheetNs, "row")).find(item => item.getAttribute("r") === "5");
    if (keyRow) {
      let contactCell = Array.from(keyRow.getElementsByTagNameNS(spreadsheetNs, "c")).find(item => item.getAttribute("r") === "F5");
      if (!contactCell) { contactCell = keyDocument.createElementNS(spreadsheetNs, "c"); contactCell.setAttribute("r", "F5"); keyRow.appendChild(contactCell); }
      while (contactCell.firstChild) contactCell.removeChild(contactCell.firstChild);
      contactCell.setAttribute("t", "inlineStr");
      const inline = keyDocument.createElementNS(spreadsheetNs, "is");
      const textNode = keyDocument.createElementNS(spreadsheetNs, "t");
      textNode.setAttribute("xml:space", "preserve"); textNode.textContent = developerContact;
      inline.appendChild(textNode); contactCell.appendChild(inline);
      zip.file("xl/worksheets/sheet2.xml", serializer.serializeToString(keyDocument));
    }
  }

  const workbookXml = await zip.file("xl/workbook.xml")?.async("string");
  if (workbookXml) {
    const workbookDocument = parser.parseFromString(workbookXml, "application/xml");
    const targetName = isLand ? "土地資料表" : "房屋資料表";
    const sheets = Array.from(workbookDocument.getElementsByTagNameNS(spreadsheetNs, "sheet"));
    sheets.forEach(sheet => {
      if (sheet.getAttribute("name") === targetName) sheet.removeAttribute("state");
      else sheet.setAttribute("state", "hidden");
    });
    const view = workbookDocument.getElementsByTagNameNS(spreadsheetNs, "workbookView")[0];
    if (view) view.setAttribute("activeTab", isLand ? "7" : "2");
    const calc = workbookDocument.getElementsByTagNameNS(spreadsheetNs, "calcPr")[0];
    if (calc) { calc.setAttribute("calcMode", "auto"); calc.setAttribute("fullCalcOnLoad", "1"); calc.setAttribute("forceFullCalc", "1"); }
    zip.file("xl/workbook.xml", serializer.serializeToString(workbookDocument));
  }
  // The template uses drawing shapes as the photo/place-map frames.  Make every
  // drawing selectable and editable in the downloaded workbook so users can
  // place, move and resize their own pictures without unlocking the sheet.
  const drawingPaths = Object.keys(zip.files).filter(path => /^xl\/drawings\/drawing\d+\.xml$/i.test(path));
  for (const drawingPath of drawingPaths) {
    const drawingXml = await zip.file(drawingPath)?.async("string");
    if (!drawingXml) continue;
    const drawingDocument = parser.parseFromString(drawingXml, "application/xml");
    if (isLand && /\/drawing4\.xml$/i.test(drawingPath)) {
      const xdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
      const fixedFrames: Record<string, { width: number; height: number }> = {
        "矩形 9": { width: 9.61, height: 7.22 },
        "矩形 10": { width: 9.63, height: 6.94 },
        "矩形 11": { width: 9.61, height: 7.12 },
      };
      Array.from(drawingDocument.getElementsByTagNameNS(xdrNs, "twoCellAnchor")).forEach(anchor => {
        const nameNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => fixedFrames[node.getAttribute("name") || ""]);
        if (!nameNode) return;
        const dimensions = fixedFrames[nameNode.getAttribute("name") || ""];
        const replacement = drawingDocument.createElementNS(xdrNs, "xdr:oneCellAnchor");
        const from = Array.from(anchor.children).find(node => node.localName === "from");
        if (!from) return;
        replacement.appendChild(from.cloneNode(true));
        const ext = drawingDocument.createElementNS(xdrNs, "xdr:ext");
        ext.setAttribute("cx", String(Math.round(dimensions.width * 360000)));
        ext.setAttribute("cy", String(Math.round(dimensions.height * 360000)));
        replacement.appendChild(ext);
        Array.from(anchor.children).filter(node => node.localName !== "from" && node.localName !== "to").forEach(node => replacement.appendChild(node.cloneNode(true)));
        anchor.parentNode?.replaceChild(replacement, anchor);
      });
      // Keep the three blue captions compact.  They are fixed-size shapes so
      // later row-height changes cannot stretch them or push the last frame
      // into the contact block.
      Array.from(drawingDocument.getElementsByTagNameNS(xdrNs, "twoCellAnchor")).forEach(anchor => {
        const captionNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => ["13", "14", "15"].includes(node.getAttribute("id") || ""));
        if (!captionNode) return;
        const replacement = drawingDocument.createElementNS(xdrNs, "xdr:oneCellAnchor");
        const from = Array.from(anchor.children).find(node => node.localName === "from");
        if (!from) return;
        replacement.appendChild(from.cloneNode(true));
        const ext = drawingDocument.createElementNS(xdrNs, "xdr:ext");
        ext.setAttribute("cx", String(Math.round(3.49 * 360000)));
        ext.setAttribute("cy", String(Math.round(1.31 * 360000)));
        replacement.appendChild(ext);
        Array.from(anchor.children).filter(node => node.localName !== "from" && node.localName !== "to").forEach(node => replacement.appendChild(node.cloneNode(true)));
        anchor.parentNode?.replaceChild(replacement, anchor);
      });
      const lastFrame = Array.from(drawingDocument.getElementsByTagNameNS(xdrNs, "oneCellAnchor")).find(anchor =>
        Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).some(node => node.getAttribute("id") === "12")
      );
      const lastFrameOffset = lastFrame ? Array.from(lastFrame.getElementsByTagNameNS(xdrNs, "rowOff"))[0] : null;
      if (lastFrameOffset) lastFrameOffset.textContent = String(Math.max(0, Number(lastFrameOffset.textContent || "0") - 180000));
      const fixedLandObjects: Record<string, { x: number; y: number; width: number; height: number; caption?: boolean }> = {
        "10": { x: 4546386, y: 2154621, width: Math.round(9.61 * 360000), height: Math.round(7.22 * 360000) },
        "11": { x: 4537421, y: 5185821, width: Math.round(9.63 * 360000), height: Math.round(6.94 * 360000) },
        "12": { x: 4546386, y: 8116221, width: Math.round(9.61 * 360000), height: Math.round(7.12 * 360000) },
        "15": { x: 4528457, y: 1758621, width: Math.round(3.49 * 360000), height: Math.round(1 * 360000), caption: true },
        "14": { x: 4528457, y: 4789821, width: Math.round(3.49 * 360000), height: Math.round(1 * 360000), caption: true },
        "13": { x: 4528457, y: 7720221, width: Math.round(3.49 * 360000), height: Math.round(1 * 360000), caption: true },
      };
      Array.from(drawingDocument.documentElement.children).forEach(anchor => {
        const idNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => fixedLandObjects[node.getAttribute("id") || ""]);
        if (!idNode) return;
        const config = fixedLandObjects[idNode.getAttribute("id") || ""];
        const replacement = drawingDocument.createElementNS(xdrNs, "xdr:absoluteAnchor");
        const pos = drawingDocument.createElementNS(xdrNs, "xdr:pos");
        pos.setAttribute("x", String(config.x)); pos.setAttribute("y", String(config.y));
        const ext = drawingDocument.createElementNS(xdrNs, "xdr:ext");
        ext.setAttribute("cx", String(config.width)); ext.setAttribute("cy", String(config.height));
        replacement.appendChild(pos); replacement.appendChild(ext);
        Array.from(anchor.children).filter(node => !["from", "to", "pos", "ext"].includes(node.localName)).forEach(node => replacement.appendChild(node.cloneNode(true)));
        anchor.parentNode?.replaceChild(replacement, anchor);
        const transform = Array.from(replacement.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
        if (transform) {
          const offset = Array.from(transform.children).find(node => node.localName === "off");
          const shapeExtent = Array.from(transform.children).find(node => node.localName === "ext");
          if (offset) { offset.setAttribute("x", String(config.x)); offset.setAttribute("y", String(config.y)); }
          if (shapeExtent) { shapeExtent.setAttribute("cx", String(config.width)); shapeExtent.setAttribute("cy", String(config.height)); }
        }
        if (config.caption) {
          const body = Array.from(replacement.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "bodyPr"))[0];
          if (body) body.setAttribute("anchor", "ctr");
          Array.from(replacement.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "pPr")).forEach(node => node.setAttribute("algn", "ctr"));
        }
      });
    }
    if (!isLand && /\/drawing2\.xml$/i.test(drawingPath)) {
      const xdrNs = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
      const positionFrame = Array.from(drawingDocument.getElementsByTagNameNS(xdrNs, "twoCellAnchor")).find(anchor =>
        Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).some(node => node.getAttribute("id") === "22")
      );
      if (positionFrame) {
        const replacement = drawingDocument.createElementNS(xdrNs, "xdr:oneCellAnchor");
        const from = Array.from(positionFrame.children).find(node => node.localName === "from");
        if (from) {
          replacement.appendChild(from.cloneNode(true));
          const ext = drawingDocument.createElementNS(xdrNs, "xdr:ext");
          ext.setAttribute("cx", "3480345");
          ext.setAttribute("cy", "2645112");
          replacement.appendChild(ext);
          Array.from(positionFrame.children).filter(node => node.localName !== "from" && node.localName !== "to").forEach(node => replacement.appendChild(node.cloneNode(true)));
          positionFrame.parentNode?.replaceChild(replacement, positionFrame);
        }
      }
      // Keep the complete right-side photo / layout / location block together.
      // Move all three blue captions and their white frames up by 0.3 cm.
      const up = 180000; // 0.5 cm in EMU
      const rightBlockIds = new Set(["22", "33", "35", "32", "34", "36"]);
      Array.from(drawingDocument.documentElement.children).forEach(anchor => {
        const idNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => rightBlockIds.has(node.getAttribute("id") || ""));
        if (!idNode) return;
        const extraFrameUp: Record<string, number> = {
          "35": 72000,  // 2 照片框：再上 0.2 cm
          "22": 288000, // 6 位置圖框：累計再上 0.2 cm
        };
        const shift = up + (extraFrameUp[idNode.getAttribute("id") || ""] || 0);
        Array.from(anchor.getElementsByTagNameNS(xdrNs, "rowOff")).forEach(offset => offset.textContent = String(Math.max(0, Number(offset.textContent || "0") - shift)));
        const transform = Array.from(anchor.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
        const offset = transform && Array.from(transform.children).find(node => node.localName === "off");
        if (offset) offset.setAttribute("y", String(Math.max(0, Number(offset.getAttribute("y") || "0") - shift)));
      });
      // Blue captions use a fixed 1.5 cm height, matching the house sales
      // sheet reference and preventing row changes from stretching the labels.
      const houseCaptionIds = new Set(["32", "34", "36"]);
      Array.from(drawingDocument.documentElement.children).forEach(anchor => {
        const idNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => houseCaptionIds.has(node.getAttribute("id") || ""));
        if (!idNode) return;
        const transform = Array.from(anchor.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
        const shapeExtent = transform && Array.from(transform.children).find(node => node.localName === "ext");
        const width = Number(shapeExtent?.getAttribute("cx") || "1256400");
        const from = Array.from(anchor.children).find(node => node.localName === "from");
        const captionShift: Record<string, number> = {
          "36": 756000, // 1 照片標題：再上 0.4 cm
          "34": -36000, // 3 格局圖標題：再下 0.2 cm
          "32": 72000,  // 5 位置圖標題：再上 0.3 cm
        };
        const shift = captionShift[idNode.getAttribute("id") || ""] || 0;
        Array.from(anchor.getElementsByTagNameNS(xdrNs, "rowOff")).forEach(offset => offset.textContent = String(Math.max(0, Number(offset.textContent || "0") - shift)));
        if (from && anchor.localName === "twoCellAnchor") {
          const replacement = drawingDocument.createElementNS(xdrNs, "xdr:oneCellAnchor");
          replacement.appendChild(from.cloneNode(true));
          const extent = drawingDocument.createElementNS(xdrNs, "xdr:ext");
          extent.setAttribute("cx", String(width)); extent.setAttribute("cy", String(1.5 * 360000));
          replacement.appendChild(extent);
          Array.from(anchor.children).filter(node => !["from", "to", "pos", "ext"].includes(node.localName)).forEach(node => replacement.appendChild(node.cloneNode(true)));
          const replacementTransform = Array.from(replacement.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
          const replacementExtent = replacementTransform && Array.from(replacementTransform.children).find(node => node.localName === "ext");
          if (replacementExtent) replacementExtent.setAttribute("cy", String(1.5 * 360000));
          anchor.parentNode?.replaceChild(replacement, anchor);
        }
        const target = anchor.localName === "twoCellAnchor" ? null : anchor;
        const targetTransform = target && Array.from(target.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
        const targetExtent = targetTransform && Array.from(targetTransform.children).find(node => node.localName === "ext");
        if (targetExtent) targetExtent.setAttribute("cy", String(1.5 * 360000));
      });
      // Use the same fixed caption-to-frame spacing as the now-correct land
      // sheet.  This keeps all six house objects stable even when Excel rows
      // or text sizes change.
      const fixedHouseObjects: Record<string, { x: number; y: number; width: number; height: number }> = {
        "35": { x: 4945403, y: 2558609, width: 3478714, height: 2606809 },
        "33": { x: 4958442, y: 5768789, width: 3480345, height: 2645112 },
        "22": { x: 4944588, y: 8969189, width: 3480345, height: 2645112 },
        "36": { x: 4936174, y: 2054609, width: 1335232, height: 468000 },
        "34": { x: 4936174, y: 5264789, width: 1335232, height: 468000 },
        "32": { x: 4922320, y: 8501189, width: 1335232, height: 468000 },
      };
      Array.from(drawingDocument.documentElement.children).forEach(anchor => {
        const idNode = Array.from(anchor.getElementsByTagNameNS(xdrNs, "cNvPr")).find(node => fixedHouseObjects[node.getAttribute("id") || ""]);
        if (!idNode) return;
        const config = fixedHouseObjects[idNode.getAttribute("id") || ""];
        const replacement = drawingDocument.createElementNS(xdrNs, "xdr:absoluteAnchor");
        const pos = drawingDocument.createElementNS(xdrNs, "xdr:pos"); pos.setAttribute("x", String(config.x)); pos.setAttribute("y", String(config.y));
        const extent = drawingDocument.createElementNS(xdrNs, "xdr:ext"); extent.setAttribute("cx", String(config.width)); extent.setAttribute("cy", String(config.height));
        replacement.appendChild(pos); replacement.appendChild(extent);
        Array.from(anchor.children).filter(node => !["from", "to", "pos", "ext"].includes(node.localName)).forEach(node => replacement.appendChild(node.cloneNode(true)));
        anchor.parentNode?.replaceChild(replacement, anchor);
        const transform = Array.from(replacement.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "xfrm"))[0];
        if (transform) {
          const offset = Array.from(transform.children).find(node => node.localName === "off");
          const shapeExtent = Array.from(transform.children).find(node => node.localName === "ext");
          if (offset) { offset.setAttribute("x", String(config.x)); offset.setAttribute("y", String(config.y)); }
          if (shapeExtent) { shapeExtent.setAttribute("cx", String(config.width)); shapeExtent.setAttribute("cy", String(config.height)); }
        }
      });
    }
    Array.from(drawingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "clientData")).forEach(node => {
      node.setAttribute("fLocksWithSheet", "0");
      node.setAttribute("fPrintsWithSheet", "1");
    });
    Array.from(drawingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "picLocks")).forEach(node => {
      ["noMove", "noResize", "noSelect", "noEditPoints", "noChangeAspect"].forEach(attribute => node.removeAttribute(attribute));
    });
    Array.from(drawingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "spLocks")).forEach(node => {
      ["noMove", "noResize", "noSelect", "noEditPoints", "noTextEdit"].forEach(attribute => node.removeAttribute(attribute));
    });
    Array.from(drawingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "graphicFrameLocks")).forEach(node => node.parentNode?.removeChild(node));
    Array.from(drawingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "cNvPr")).forEach(node => {
      node.removeAttribute("hidden"); node.removeAttribute("noSelect"); node.removeAttribute("locked");
    });
    zip.file(drawingPath, serializer.serializeToString(drawingDocument));
  }
  const worksheetPaths = Object.keys(zip.files).filter(path => /^xl\/worksheets\/sheet\d+\.xml$/i.test(path));
  for (const worksheetPath of worksheetPaths) {
    const worksheetXml = await zip.file(worksheetPath)?.async("string");
    if (!worksheetXml) continue;
    const worksheetDocument = parser.parseFromString(worksheetXml, "application/xml");
    Array.from(worksheetDocument.getElementsByTagNameNS(spreadsheetNs, "sheetProtection")).forEach(node => node.parentNode?.removeChild(node));
    Array.from(worksheetDocument.getElementsByTagNameNS(spreadsheetNs, "sheetView")).forEach(node => {
      if (worksheetPath === visibleSheetPath) node.setAttribute("tabSelected", "1");
      else node.removeAttribute("tabSelected");
    });
    zip.file(worksheetPath, serializer.serializeToString(worksheetDocument));
  }
  const unlockedWorkbookXml = await zip.file("xl/workbook.xml")?.async("string");
  if (unlockedWorkbookXml) {
    const unlockedWorkbookDocument = parser.parseFromString(unlockedWorkbookXml, "application/xml");
    Array.from(unlockedWorkbookDocument.getElementsByTagNameNS(spreadsheetNs, "workbookProtection")).forEach(node => node.parentNode?.removeChild(node));
    zip.file("xl/workbook.xml", serializer.serializeToString(unlockedWorkbookDocument));
  }
  // The sales sheet no longer needs VBA. Export a true .xlsx workbook so Excel
  // does not place the drawing placeholders behind macro-workbook restrictions.
  zip.remove("xl/vbaProject.bin");
  zip.remove("xl/calcChain.xml");
  const workbookRelsPath = "xl/_rels/workbook.xml.rels";
  const workbookRelsXml = await zip.file(workbookRelsPath)?.async("string");
  if (workbookRelsXml) {
    const relsDocument = parser.parseFromString(workbookRelsXml, "application/xml");
    Array.from(relsDocument.getElementsByTagName("Relationship")).filter(node => /(?:vbaProject|calcChain)/i.test(node.getAttribute("Type") || "") || /(?:vbaProject\.bin|calcChain\.xml)/i.test(node.getAttribute("Target") || "")).forEach(node => node.parentNode?.removeChild(node));
    zip.file(workbookRelsPath, serializer.serializeToString(relsDocument));
  }
  const contentTypesPath = "[Content_Types].xml";
  const contentTypesXml = await zip.file(contentTypesPath)?.async("string");
  if (contentTypesXml) {
    const contentTypesDocument = parser.parseFromString(contentTypesXml, "application/xml");
    Array.from(contentTypesDocument.getElementsByTagName("Override")).forEach(node => {
      if (/(?:vbaProject\.bin|calcChain\.xml)/i.test(node.getAttribute("PartName") || "")) node.parentNode?.removeChild(node);
      else if ((node.getAttribute("PartName") || "") === "/xl/workbook.xml") node.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
    });
    zip.file(contentTypesPath, serializer.serializeToString(contentTypesDocument));
  }
  const blob = await zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  if (saveHandle) {
    const writable = await saveHandle.createWritable();
    await writable.write(blob);
    await writable.close();
    return;
  }
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  // Excel 的下載名稱必須與案件編輯畫面顯示的「檔名：」完全一致。
  link.download = downloadFileName;
  document.body.appendChild(link); link.click(); link.remove();
  // Keep the blob URL alive for this local session. Edge may hand the temporary
  // download path to Excel a few seconds after the click; revoking immediately
  // can make Excel report that the downloaded file has already disappeared.
}

const code39Patterns: Record<string, string> = {
  "0":"nnnwwnwnn","1":"wnnwnnnnw","2":"nnwwnnnnw","3":"wnwwnnnnn","4":"nnnwwnnnw","5":"wnnwwnnnn","6":"nnwwwnnnn","7":"nnnwnnwnw","8":"wnnwnnwnn","9":"nnwwnnwnn",
  A:"wnnnnwnnw",B:"nnwnnwnnw",C:"wnwnnwnnn",D:"nnnnwwnnw",E:"wnnnwwnnn",F:"nnwnwwnnn",G:"nnnnnwwnw",H:"wnnnnwwnn",I:"nnwnnwwnn",J:"nnnnwwwnn",
  K:"wnnnnnnww",L:"nnwnnnnww",M:"wnwnnnnwn",N:"nnnnwnnww",O:"wnnnwnnwn",P:"nnwnwnnwn",Q:"nnnnnnwww",R:"wnnnnnwwn",S:"nnwnnnwwn",T:"nnnnwnwwn",
  U:"wwnnnnnnw",V:"nwwnnnnnw",W:"wwwnnnnnn",X:"nwnnwnnnw",Y:"wwnnwnnnn",Z:"nwwnwnnnn","-":"nwnnnnwnw",".":"wwnnnnwnn"," ":"nwwnnnwnn","*":"nwnnwnwnn",
};

function code39Svg(value: string) {
  const text = `*${String(value || "").trim().toUpperCase()}*`;
  const narrow = 2, wide = 5, gap = 2, height = 58;
  let x = 4; const bars: string[] = [];
  for (const character of text) {
    const pattern = code39Patterns[character];
    if (!pattern) continue;
    pattern.split("").forEach((widthCode, index) => { const width = widthCode === "w" ? wide : narrow; if (index % 2 === 0) bars.push(`<rect x="${x}" y="1" width="${width}" height="${height}"/>`); x += width; });
    x += gap;
  }
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${x + 4} ${height + 2}" preserveAspectRatio="none"><g fill="#000">${bars.join("")}</g></svg>`;
}

async function printKeyLabel(record: RecordItem) {
  const propertyNo = String(record.propertyNo || "").trim();
  if (!propertyNo) return alert("物件編號未填寫，無法產生鑰匙 PDF。");
  const keyNumber = String(record.key || "").match(/公司\s*[#＃]?\s*(\d+)/)?.[1] || "—";
  if (keyNumber === "—") return alert("公司鑰匙號碼未填寫，無法產生鑰匙 PDF。");
  const kind = typeShort(record.type || "");
  const ping = (label: string, value: string) => `${label} ${String(value || "—")}坪`;
  const metrics = kind === "土地" ? ping("地坪", record.landPing) : kind === "透天" ? [ping("建坪", record.buildingPing), ping("地坪", record.landPing), `車位 ${parkingShort(record.parking) || "—"}`].join("　") : [ping("建坪", record.buildingPing), ping("室內坪", record.indoorPing), `車位 ${parkingShort(record.parking) || "—"}`].join("　");
  const escapeHtml = (value = "") => String(value || "").replace(/[&<>"']/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character] || character));
  const frame = document.createElement("iframe");
  Object.assign(frame.style, { position: "fixed", right: "0", bottom: "0", width: "1px", height: "1px", border: "0", opacity: "0", pointerEvents: "none" });
  document.body.appendChild(frame);
  const printDocument = frame.contentDocument, printWindow = frame.contentWindow;
  if (!printDocument || !printWindow) { frame.remove(); return alert("無法開啟鑰匙標籤列印畫面，請再試一次。"); }
  printDocument.open();
  printDocument.write(`<!doctype html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>鑰匙標籤 ${escapeHtml(propertyNo)}</title><style>@page{margin:0}*{box-sizing:border-box}html,body{margin:0;padding:0;background:#fff;color:#000;font-family:PMingLiU,"新細明體",serif}.sheet *{font-family:PMingLiU,"新細明體",serif!important;font-weight:400!important}.sheet{position:relative;width:105mm;height:50mm;margin:5mm 0 0 5mm}.label{position:absolute;left:0;top:0;width:75mm;height:50mm;border:.35mm solid #000}.info{height:25mm;padding:.8mm 1.4mm .6mm;border-bottom:.3mm dashed #555;display:flex;flex-direction:column;justify-content:space-between}.info>.line,.info>.address,.info>.metrics{border-bottom:.25mm dotted #555}.line{display:flex;align-items:center;gap:1.2mm;white-space:nowrap}.top{font-size:10pt}.top b{font-size:11pt}.right{margin-left:auto}.case{font-size:10.5pt;max-width:52mm;overflow:hidden;text-overflow:ellipsis}.developer{margin-left:auto;font-size:9pt}.address{font-size:9.5pt;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.metrics{font-size:8.5pt}.company{font-size:8pt;display:flex;justify-content:space-between}.blank{height:25mm}.side{position:absolute;left:75mm;top:0;width:30mm;height:50mm}.side-top{height:25mm}.side-card{width:30mm;height:12.5mm;border:.35mm solid #000;padding:.6mm;display:flex;align-items:center;justify-content:center;text-align:center;line-height:1.05;overflow:hidden;overflow-wrap:anywhere}.side-case{font-size:9.5pt}.side-address{font-size:8.5pt}</style></head><body><main class="sheet"><section class="label"><div class="info"><div class="line top"><b>${escapeHtml(propertyNo)}</b><span class="right">公司#${escapeHtml(keyNumber)}</span></div><div class="line"><span class="case">${escapeHtml(record.caseName || "—")}</span><span class="developer">${escapeHtml(developerFullNameText(record.developer) || "—")}</span></div><div class="address">${escapeHtml(record.address || "—")}</div><div class="metrics">${escapeHtml(metrics)}</div><div class="company"><span>台南文化崇明加盟店</span><span>電話：06-3356699</span></div></div><div class="blank"></div></section><aside class="side"><div class="side-top"></div><div class="side-card side-case">${escapeHtml(record.caseName || "—")}</div><div class="side-card side-address">${escapeHtml(record.address || "—")}</div></aside></main></body></html>`);
  printDocument.close();
  const cleanup = () => setTimeout(() => frame.remove(), 1000);
  printWindow.addEventListener("afterprint", cleanup, { once: true });
  setTimeout(() => { printWindow.focus(); printWindow.print(); }, 300);
  setTimeout(() => { if (frame.isConnected) frame.remove(); }, 60000);
  return;
  await document.fonts?.ready;
  const canvas = document.createElement("canvas");
  canvas.width = 1240;
  canvas.height = 1748;
  const context = canvas.getContext("2d");
  if (!context) return alert("無法建立鑰匙 PDF，請重新整理後再試一次。");
  const mm = canvas.width / 105;
  const px = (value: number) => value * mm;
  context.fillStyle = "#ffffff";
  context.fillRect(0, 0, canvas.width, canvas.height);
  context.strokeStyle = "#000000";
  context.fillStyle = "#000000";
  context.lineWidth = 3;
  context.strokeRect(1.5, 1.5, px(75) - 3, px(50) - 3);
  context.setLineDash([8, 5]);
  context.beginPath(); context.moveTo(0, px(25)); context.lineTo(px(75), px(25)); context.stroke();
  context.setLineDash([]);
  const font = (size: number, weight = 800) => { context.font = `${weight} ${size}px "Microsoft JhengHei","Noto Sans TC",sans-serif`; context.textBaseline = "middle"; context.fillStyle = "#000000"; };
  const fit = (value: string, maxWidth: number) => { let text = String(value || "—"); if (context.measureText(text).width <= maxWidth) return text; while (text.length > 1 && context.measureText(`${text}…`).width > maxWidth) text = text.slice(0, -1); return `${text}…`; };
  const centeredLines = (value: string, left: number, top: number, width: number, height: number, size: number, maxLines: number) => {
    font(size, 900);
    const characters = Array.from(String(value || "—"));
    const lines: string[] = [];
    let line = "";
    characters.forEach(character => { const candidate = line + character; if (line && context.measureText(candidate).width > width - px(2)) { lines.push(line); line = character; } else line = candidate; });
    if (line) lines.push(line);
    const visible = lines.slice(0, maxLines);
    if (lines.length > maxLines && visible.length) visible[visible.length - 1] = fit(`${visible[visible.length - 1]}…`, width - px(2));
    const lineHeight = size * 1.08;
    const startY = top + (height - visible.length * lineHeight) / 2 + lineHeight / 2;
    context.textAlign = "center";
    visible.forEach((text, index) => context.fillText(text, left + width / 2, startY + index * lineHeight));
  };
  const left = px(2), right = px(73), row = px(5);
  font(43, 900); context.textAlign = "left"; context.fillText(propertyNo.toUpperCase(), left, row * .65);
  context.textAlign = "right"; context.fillText(`公司#${keyNumber}`, right, row * .65);
  font(38, 900); context.textAlign = "left"; context.fillText(fit(record.caseName || "—", px(55)), left, row * 1.65);
  font(31, 800); context.textAlign = "right"; context.fillText(fit(developerFullNameText(record.developer) || "—", px(17)), right, row * 1.65);
  font(33, 800); context.textAlign = "left"; context.fillText(fit(record.address || "—", px(71)), left, row * 2.65);
  font(29, 750); context.fillText(fit(metrics, px(71)), left, row * 3.65);
  font(26, 750); context.fillText("台南文化崇明加盟店", left, row * 4.55);
  context.textAlign = "right"; context.fillText("電話：06-3356699", right, row * 4.55);
  const sideLeft = px(75), sideWidth = px(30), sideTop = px(25), sideRowHeight = px(12.5);
  context.lineWidth = 3;
  context.strokeRect(sideLeft + 1.5, sideTop + 1.5, sideWidth - 3, sideRowHeight - 3);
  context.strokeRect(sideLeft + 1.5, sideTop + sideRowHeight + 1.5, sideWidth - 3, sideRowHeight - 3);
  centeredLines(record.caseName || "—", sideLeft, sideTop, sideWidth, sideRowHeight, 29, 3);
  centeredLines(record.address || "—", sideLeft, sideTop + sideRowHeight, sideWidth, sideRowHeight, 26, 3);
  const jpegData = canvas.toDataURL("image/jpeg", .96).split(",")[1];
  const jpeg = Uint8Array.from(atob(jpegData), character => character.charCodeAt(0));
  const encoder = new TextEncoder();
  const ascii = (value: string) => encoder.encode(value);
  const join = (...parts: Uint8Array[]) => { const result = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0)); let offset = 0; parts.forEach(part => { result.set(part, offset); offset += part.length; }); return result; };
  const pageWidth = 297.6378, pageHeight = 419.5276;
  const content = ascii(`q\n${pageWidth} 0 0 ${pageHeight} 0 0 cm\n/Im0 Do\nQ\n`);
  const objects = [
    ascii("<< /Type /Catalog /Pages 2 0 R >>"),
    ascii("<< /Type /Pages /Kids [3 0 R] /Count 1 >>"),
    ascii(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pageWidth} ${pageHeight}] /Resources << /XObject << /Im0 4 0 R >> >> /Contents 5 0 R >>`),
    join(ascii(`<< /Type /XObject /Subtype /Image /Width ${canvas.width} /Height ${canvas.height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${jpeg.length} >>\nstream\n`), jpeg, ascii("\nendstream")),
    join(ascii(`<< /Length ${content.length} >>\nstream\n`), content, ascii("endstream")),
  ];
  const chunks: Uint8Array[] = [ascii("%PDF-1.4\n%PDFKEY\n")];
  const offsets = [0];
  let length = chunks[0].length;
  objects.forEach((object, index) => { offsets.push(length); const wrapped = join(ascii(`${index + 1} 0 obj\n`), object, ascii("\nendobj\n")); chunks.push(wrapped); length += wrapped.length; });
  const xrefOffset = length;
  const xref = [`xref\n0 ${objects.length + 1}\n`, "0000000000 65535 f\n", ...offsets.slice(1).map(offset => `${String(offset).padStart(10, "0")} 00000 n\n`), `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF`].join("");
  chunks.push(ascii(xref));
  const pdf = new Blob([join(...chunks)], { type: "application/pdf" });
  const url = URL.createObjectURL(pdf);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = `PDF鑰匙 ${propertyNo.toUpperCase()}.pdf`;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

function printRecordDocument(record: RecordItem, kind: "color" | "cover") {
  const escapeHtml = (value = "") => String(value || "").replace(/[&<>"']/g, character => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[character] || character));
  const value = (key: string) => escapeHtml(key === "developer" ? (developerFullNameText(record.developer) || "—") : (record[key] || "—"));
  const date = (key: string) => escapeHtml(displayRocDate(record[key] || "") || "—");
  const photo = record.photos?.[0] || "";
  const common = `<style>@page{size:A4 portrait;margin:0}*{box-sizing:border-box}html,body{margin:0;background:#fff;color:#111;font-family:"Microsoft JhengHei",sans-serif}.page{width:210mm;height:297mm;padding:10mm;overflow:hidden}table{width:100%;border-collapse:collapse}th,td{border:1.2px solid #222;padding:4mm;text-align:center;vertical-align:middle}h1{margin:0;text-align:center;font-family:DFKai-SB,"標楷體",serif;letter-spacing:.35em}.blue{background:#078bc8;color:#fff}.red{color:#e93035}.small{font-size:10pt}.left{text-align:left}</style>`;
  const colorSheet = `<div class="page"><header><div style="display:flex;align-items:end;justify-content:space-between"><b style="font-size:24pt">台慶不動產</b><h1 style="font-size:32pt">銷售資料表</h1><b>台南文化崇明加盟店</b></div><p style="text-align:center;margin:2mm 0 3mm">連城不動產開發有限公司　台南市東區崇明路520號　06-3356699</p></header><table><tr><th class="blue" style="width:12mm">案名</th><td style="font-size:20pt;font-weight:700">${value("caseName")}</td><th class="blue" style="width:12mm">地址</th><td style="font-size:15pt">${value("address")}</td></tr></table><div style="display:flex;gap:12mm;margin:2mm 0;font-size:13pt"><span>物件編號：${value("propertyNo")}</span><span>KEY編號：${value("key")}</span><span>現況：${value("currentState")}</span></div><div style="display:grid;grid-template-columns:58% 42%;gap:4mm"><section><div style="font-size:22pt;margin:2mm 0">總價：<b class="red" style="font-size:36pt">${value("price")}萬</b></div><table><tr><th class="blue">面積</th><td class="left">建坪：${value("buildingPing")}坪<br/>室內坪：${value("indoorPing")}坪<br/>土地坪：${value("landPing")}坪</td></tr><tr><th class="blue">基本資料</th><td class="left">種類：${value("type")}<br/>格局：${value("layout")}<br/>樓層：${value("floor")}<br/>屋齡：${escapeHtml(ageOf(record))}<br/>朝向：${escapeHtml(directionShort(record.direction))}<br/>車位：${value("parking")}<br/>管理費：${value("managementFee")}</td></tr><tr><th class="blue">環境</th><td class="left">臨路：${value("road")}　面寬：${value("frontage")}　深度：${value("depth")}<br/>使用分區：${value("zoning")}　建蔽／容積：${value("coverage")}／${value("far")}</td></tr><tr><th class="blue">重點說明</th><td class="left" style="height:65mm">${value("notes")}</td></tr></table></section><aside><div class="blue" style="padding:3mm;text-align:center;font-size:18pt">照片</div><div style="height:105mm;border:1px solid #555;display:grid;place-items:center">${photo ? `<img src="${photo}" style="width:100%;height:100%;object-fit:cover">` : "尚無照片"}</div><div class="blue" style="padding:3mm;text-align:center;font-size:18pt;margin-top:4mm">案件資料</div><table><tr><th>開發</th><td>${value("developer")}</td></tr><tr><th>委託期間</th><td>${date("entrustStart")}～${date("entrustEnd")}</td></tr><tr><th>進案日期</th><td>${date("reportDate")}</td></tr></table></aside></div></div>`;
  const cover = `<div class="page" style="padding:14mm"><table style="height:270mm"><tr style="height:34mm"><td colspan="4"><h1 style="font-size:40pt">新進資料</h1></td></tr><tr><th style="width:22mm;font-size:18pt">案名</th><td colspan="3" style="font-size:21pt;font-weight:700">${value("caseName")}</td></tr><tr><th style="font-size:18pt">地址</th><td colspan="3" style="font-size:18pt">${value("address")}</td></tr><tr><th>經紀<br/>營業員</th><td style="font-size:18pt">開發　${value("developer")}</td><th>底價</th><td>${value("price")}萬</td></tr><tr><th rowspan="7" style="font-size:24pt">契<br/>約<br/>紀<br/>錄</th><th>契約編號</th><th>日期／委託起訖日</th><th>用途</th></tr><tr><td>${value("propertyNo")}</td><td>${date("entrustStart")}～${date("entrustEnd")}</td><td>開價${value("price")}萬</td></tr><tr><td>進案日期</td><td>${date("reportDate")}</td><td>—</td></tr><tr><td></td><td></td><td></td></tr><tr><td></td><td></td><td></td></tr><tr><td></td><td></td><td></td></tr><tr><td></td><td></td><td></td></tr><tr style="height:85mm"><th style="font-size:22pt">內<br/>附<br/>文<br/>件</th><td colspan="3" class="left" style="font-size:16pt;line-height:2">★主約　${value("propertyNo")}<br/>★契變　${value("contractChangeNo")}<br/>★原稿／草稿<br/>★土地權狀／建物權狀<br/>◎使用分區<br/>◎授權書</td></tr></table></div>`;
  const checked = (condition: boolean) => condition ? "☑" : "□";
  const bottomSource = record.coverBottomSource || "主約";
  const bottomText = record.coverBottomPrice ? `${escapeHtml(bottomSource)}${escapeHtml(record.coverBottomPrice)}萬` : "";
  const percentText = record.coverBottomPercent ? `${escapeHtml(record.coverPercentSource || "主約")}${escapeHtml(record.coverBottomPercent)}%` : "";
  const coverChangeNo = String(record.coverChangeNo || "").trim();
  const hasCoverChange = !!coverChangeNo && !isImportedDashPlaceholder(coverChangeNo);
  const coverNoChange = record.coverNoChange === "無契變" && !hasCoverChange;
  // 契變（ED）列的用途必須完全依照物件編輯「契變 → 用途」欄位，
  // 不可再用底價欄位自行拼接，否則會覆蓋業務實際填寫的用途。
  const coverChangePurpose = value("coverChangePurpose");
  const coverIsLand = typeShort(record.type) === "土地" || /^(?:LG|LA)/i.test(record.propertyNo || "");
  const coverZoningStatus = record.zoningDocumentStatus || (coverIsLand ? "" : "房屋不需要");
  const coverZoningDate = record.zoningApplicationDate ? displayRocDate(record.zoningApplicationDate) : "";
  const coverZoningCount = String(record.zoningCertificateCount || "").trim();
  const coverZoningChoice = coverZoningStatus === "房屋不需要" ? "house" : coverZoningStatus === "謄本已標示不用附" ? "deed" : coverZoningStatus === "需申請" || coverZoningDate ? "date" : coverZoningCount ? "count" : "";
  const coverZoningHouseBox = coverZoningChoice === "house" ? "✓" : coverZoningChoice ? "－" : "";
  const coverZoningDateBox = coverZoningChoice === "date" ? coverZoningDate : coverZoningChoice ? "－" : "";
  const coverZoningCountBox = coverZoningChoice === "count" ? coverZoningCount : coverZoningChoice === "date" ? "" : coverZoningChoice ? "－" : "";
  const coverZoningDeedBox = coverZoningChoice === "deed" ? "✓" : coverZoningChoice ? "－" : "";
  const coverContractRows = false ? `<table class="contract-grid-v3"><colgroup><col style="width:25mm"><col style="width:11mm"><col style="width:11mm"><col style="width:11mm"><col style="width:58mm"><col></colgroup><tbody>
      <tr style="height:9mm"><th rowspan="2">契約編號</th><th colspan="3">契管</th><th rowspan="2">日期／委託起訖日</th><td class="report">進案日期：　${date("reportDate")}</td></tr>
      <tr style="height:9mm"><th>房管</th><th>照片</th><th>紙本</th><th>用途</th></tr>
      <tr style="height:12mm"><td>${value("propertyNo")}</td><td></td><td></td><td></td><td>${date("entrustStart")}～${date("entrustEnd")}</td><td>開價${value("price")}萬</td></tr>
      <tr style="height:12mm"><td>${coverNoChange ? "無契變" : value("coverChangeNo")}</td><td></td><td></td><td></td><td>${coverNoChange ? "-" : record.coverChangeDate ? date("coverChangeDate") : "-"}</td><td>${coverNoChange ? "-" : record.coverChangePurpose ? value("coverChangePurpose") : "-"}</td></tr>
      <tr style="height:10.8mm"><td></td><td></td><td></td><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td><td></td><td></td><td></td></tr><tr style="height:10mm"><td></td><td></td><td></td><td></td><td></td><td></td></tr>
    </tbody></table>` : `<table class="contract-grid-v3"><colgroup><col style="width:36mm"><col style="width:58mm"><col></colgroup><tbody>
      <tr style="height:9mm"><th rowspan="2">契約編號</th><th rowspan="2">日期／委託起訖日</th><td class="report">進案日期：　${date("reportDate")}</td></tr>
      <tr style="height:9mm"><th>用途</th></tr>
      <tr style="height:12mm"><td>${value("propertyNo")}</td><td>${date("entrustStart")}～${date("entrustEnd")}</td><td>開價${value("price")}萬</td></tr>
      <tr style="height:12mm"><td>${coverNoChange ? "無契變" : (isImportedDashPlaceholder(record.coverChangeNo) ? "－" : value("coverChangeNo"))}</td><td>${coverNoChange || isImportedDashPlaceholder(record.coverChangeDate) ? "－" : date("coverChangeDate")}</td><td>${coverNoChange || isImportedDashPlaceholder(record.coverChangePurpose) && !hasCoverChange ? "－" : coverChangePurpose}</td></tr>
      <tr style="height:10.8mm"><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td></tr><tr style="height:10.8mm"><td></td><td></td><td></td></tr><tr style="height:10mm"><td></td><td></td><td></td></tr>
    </tbody></table>`;
  const coverV2 = `<div class="page intake-cover"><style>
    .intake-cover{padding:9mm 12mm;font-family:"Microsoft JhengHei",sans-serif}.intake-cover h1{font-family:inherit;font-size:30pt;letter-spacing:.55em;margin:0 0 4mm;color:#000}.cover-line{display:grid;grid-template-columns:26mm 1fr;border-bottom:1.3px solid #222;min-height:15mm;align-items:center;font-size:17pt}.cover-line b{letter-spacing:.25em}.cover-line span{font-size:18pt}.cover-agent{display:grid;grid-template-columns:1fr 85mm;border-bottom:1.3px solid #222}.cover-agent-left{display:flex;align-items:center;gap:8mm;min-height:26mm;font-size:16pt}.cover-agent-left b{letter-spacing:.12em}.cover-bottom{border-left:1.3px solid #222;display:grid;grid-template-rows:1fr 1fr}.cover-bottom div{display:flex;align-items:center;padding:2mm 4mm;font-size:15pt}.cover-bottom div+div{border-top:1px solid #777}.cover-bottom strong{min-width:27mm}.contract-title,.document-title{margin:5mm 0 1.5mm;font-size:18pt;font-weight:900;letter-spacing:.18em}.contract-table th,.contract-table td{padding:2.5mm 2mm;font-size:12pt;border:1px solid #333}.contract-table th{background:#f2f2f2}.contract-table td:nth-child(1){width:36mm}.contract-table td:nth-child(2){width:64mm}.contract-table td:nth-child(3){text-align:left}.document-box{border:1.4px solid #222;padding:4mm 5mm;font-size:13pt;line-height:1.8}.document-box .stars{font-size:14pt;font-weight:800}.document-box .sub{padding-left:7mm}.document-box .square{font-family:"Microsoft JhengHei",sans-serif;font-size:15pt}.document-box hr{border:0;border-top:1px solid #777;margin:2.5mm 0}.cover-foot{margin-top:4mm;text-align:center;font-size:10pt}
  </style><h1>新 進 資 料</h1>
  <div class="cover-line"><b>案名</b><span>${value("caseName")}</span></div>
  <div class="cover-line"><b>地址</b><span>${value("address")}</span></div>
  <div class="cover-agent"><div class="cover-agent-left"><b>經紀營業員</b><span>開發　${value("developer")}</span></div><div class="cover-bottom"><div><strong>底價</strong><span>${bottomText || "＿＿＿＿＿＿"}</span></div><div><strong>％數</strong><span>${percentText || "＿＿＿＿＿＿"}</span></div></div></div>
  <div class="contract-title">契約紀錄</div><table class="contract-table"><thead><tr><th>契約編號</th><th>日期／委託起訖日</th><th>用途</th></tr></thead><tbody>
    <tr><td>${value("propertyNo")}</td><td>${date("entrustStart")} ～ ${date("entrustEnd")}</td><td>開價 ${value("price")} 萬</td></tr>
    <tr><td>${coverNoChange ? "無契變" : value("coverChangeNo")}</td><td>${date("coverChangeDate")}</td><td>${value("coverChangePurpose")}</td></tr>
  </tbody></table>
  <div class="document-title">內附文件之正本</div><div class="document-box">
    <div class="stars">★主約編號：${value("propertyNo")}　　★契變編號：${value("coverChangeNo")}</div>
    <div class="stars">★土地權狀 <span class="square">□</span> ${value("landTitleCount")} 張　／　建物權狀 <span class="square">□</span> ${value("buildingTitleCount")} 張　／　${checked(record.titleUndertaking === "有切結")} 切結</div>
    <hr><div>◎ 使用分區：如果銷售土地為空白，必須申請。</div>
    <div class="sub">${checked(record.zoningDocumentStatus === "房屋不需要")} 此物件為銷售房子，不需要</div>
    <div class="sub">● ${checked(record.zoningDocumentStatus === "土地已附正式分區")} 此物件為銷售土地，需要且已附正式分區</div>
    <div class="sub">● ${checked(record.zoningDocumentStatus === "謄本已標示不用附")} 此物件為銷售土地，謄本已標示──不用附上使用分區</div>
    <hr><div>◎ ★授權書：眼看「謄本」、「權狀」、「主約」是否一樣</div>
    <div class="sub">● ${checked(record.authorizationStatus === "無需要")} 無需要　／　${checked(record.authorizationStatus === "已附上歸檔")} 已附上歸檔（${checked(record.authorizationCopyType === "影本")} 影本　${checked(record.authorizationCopyType === "正本")} 正本）</div>
  </div><div class="cover-foot">以上資料及文件請逐項核對後歸檔</div></div>`;
  const coverV3 = `<div class="page intake-cover-v3"><style>
    .intake-cover-v3{padding:10mm;font-family:DFKai-SB,"標楷體",serif;color:#000}.cover-sheet{height:277mm;border:1.6px solid #000;display:flex;flex-direction:column}.cover-sheet *{box-sizing:border-box}.cover-title{height:32mm;flex:none;display:flex;align-items:center;justify-content:center;border-bottom:1.3px solid #000;font-size:45pt;letter-spacing:.25em;padding-left:.25em}.cover-row{display:grid;grid-template-columns:21mm 1fr;height:20mm;flex:none;border-bottom:1.3px solid #000}.cover-row .label,.agent-label,.vertical-label{display:flex;align-items:center;justify-content:center;border-right:1.3px solid #000;font-size:18pt}.cover-row .value{display:flex;align-items:center;justify-content:center;padding:1.5mm 4mm;font-size:19pt}.cover-agent-v3{height:20mm;flex:none;display:grid;grid-template-columns:21mm 25mm 1fr 53mm;border-bottom:1.3px solid #000}.agent-label{font-size:15pt;line-height:1.55;text-align:center}.agent-kind,.agent-name{display:flex;align-items:center;justify-content:center;border-right:1.3px solid #000;font-size:17pt}.agent-name{font-size:19pt;border-right:0}.agent-price{display:grid;grid-template-columns:21mm 1fr;align-items:stretch;border:2.2px solid #000;margin:0}.agent-price>b{display:flex;align-items:center;justify-content:center;font-size:18pt;white-space:nowrap}.agent-price-values{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:1mm;padding:1mm;font-size:16pt;line-height:1.15}.agent-price-values span{white-space:nowrap}.agent-price-values .no-price{font-size:13pt}.contract-wrap{height:104mm;flex:none;display:grid;grid-template-columns:21mm 1fr;border-bottom:1.3px solid #000}.vertical-label{font-size:21pt;line-height:1.75;writing-mode:vertical-rl;letter-spacing:.28em;padding-top:.28em}.document-label{font-size:24pt;writing-mode:horizontal-tb;letter-spacing:0;padding:2mm 0;flex-direction:column;justify-content:space-evenly;line-height:1}.contract-grid-v3{width:100%;height:100%;border-collapse:collapse;table-layout:fixed}.contract-grid-v3 th,.contract-grid-v3 td{border:1px solid #000;border-top:0;padding:1mm 2mm;text-align:center;vertical-align:middle;font-weight:400}.contract-grid-v3 tr>*:first-child{border-left:0}.contract-grid-v3 tr>*:last-child{border-right:0}.contract-grid-v3 tr:last-child>*{border-bottom:0}.contract-grid-v3 th{font-size:15pt}.contract-grid-v3 td{font-size:13pt}.contract-grid-v3 .report{text-align:left;padding-left:4mm}.document-wrap{flex:1;min-height:0;display:grid;grid-template-columns:21mm 1fr}.document-content{display:flex;flex-direction:column;justify-content:space-between;padding:2mm 3mm;font-size:13.5pt;line-height:1.55}.document-content .stars{font-size:14.5pt}.document-content .sub{padding-left:7mm}.document-content .square{font-family:"Microsoft JhengHei",sans-serif;font-size:15pt}.document-content .red{color:#f00}.document-content .form-box{display:inline-flex;width:7mm;height:7mm;border:1px solid #000;align-items:center;justify-content:center;vertical-align:middle;margin:0 1mm;font-family:"Microsoft JhengHei",sans-serif;font-size:13pt;line-height:1}.document-content .cover-date-box{width:20mm}
  </style><div class="cover-sheet">
    <div class="cover-title">新 進 資 料</div>
    <div class="cover-row"><div class="label">案名</div><div class="value">${value("caseName")}</div></div>
    <div class="cover-row"><div class="label">地址</div><div class="value">${value("address")}</div></div>
    <div class="cover-agent-v3"><div class="agent-label">經紀<br>營業員</div><div class="agent-kind">開　發</div><div class="agent-name">${value("developer")}</div><div class="agent-price"><b>底價：</b><div class="agent-price-values"><span class="${/無底價/.test(record.coverBottomPrice || "") ? "no-price" : ""}">${bottomText}</span><span>${percentText}</span></div></div></div>
    <div class="contract-wrap"><div class="vertical-label">契約紀錄</div>${coverContractRows}</div>
    <div class="document-wrap"><div class="vertical-label document-label"><span>內</span><span>附</span><span>文</span><span>件</span><span>之</span><span>正</span><span>本</span></div><div class="document-content">
      <div class="stars">★主約　<span class="red">${value("propertyNo")}</span>　★契變　<span class="red">${coverNoChange ? "無契變" : (isImportedDashPlaceholder(record.coverChangeNo) ? "－" : value("coverChangeNo"))}</span></div>
      <div class="stars">★原稿/草稿；</div>
      <div class="stars">★土地權狀×<span class="form-box">${escapeHtml(record.landTitleCount || "")}</span>張/建物權狀×<span class="form-box">${escapeHtml(record.buildingTitleCount || "")}</span>張/<span class="form-box">${record.titleUndertaking === "有切結" ? "✓" : ""}</span>切結</div>
      <div>◎ 使用分區:如果銷售土地為空白*必申請。</div>
      <div class="sub"><span class="form-box">${coverZoningHouseBox}</span>此物件為銷售房子不需要</div>
      <div class="sub">●此物件為銷售都市土地,需申請分區申請日期：<span class="form-box cover-date-box">${escapeHtml(coverZoningDateBox)}</span></div>
      <div class="sub">●此物件為銷售都市土地,且已附分區證明×<span class="form-box">${escapeHtml(coverZoningCountBox)}</span>張</div>
      <div class="sub">●此物件為銷售土地，謄本<span class="form-box">${coverZoningDeedBox}</span>已標示--不用附上使用分區</div>
      <div>◎ ★授權書:<span class="form-box">${record.authorizationStatus === "缺授" ? "✓" : ""}</span>缺授/<span class="form-box">${record.authorizationStatus === "無需要" ? "✓" : ""}</span>無需要/已附上歸檔(影本×<span class="form-box">${escapeHtml(record.authorizationCopyCount || (record.authorizationCopyType === "影本" ? "1" : ""))}</span>張/正本×<span class="form-box">${escapeHtml(record.authorizationOriginalCount || (record.authorizationCopyType === "正本" ? "1" : ""))}</span>張)</div>
    </div></div>
  </div></div>`;
  const frame = document.createElement("iframe"); frame.style.position = "fixed"; frame.style.width = "0"; frame.style.height = "0"; frame.style.border = "0"; document.body.appendChild(frame); const printDocument = frame.contentDocument; if (!printDocument) { frame.remove(); return; } printDocument.open(); printDocument.write(`<!doctype html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>${kind === "color" ? "彩色表" : "新進封面"}</title>${common}</head><body>${kind === "color" ? colorSheet : coverV3}</body></html>`); printDocument.close(); setTimeout(() => { frame.contentWindow?.focus(); frame.contentWindow?.print(); setTimeout(() => frame.remove(), 1000); }, 300);
}

function printKeySummaryTable(tableHtml: string) {
  const frame = document.createElement("iframe");
  frame.setAttribute("aria-hidden", "true");
  Object.assign(frame.style, { position: "fixed", right: "0", bottom: "0", width: "1px", height: "1px", border: "0", opacity: "0", pointerEvents: "none" });
  document.body.appendChild(frame);
  const printDocument = frame.contentDocument; const printWindow = frame.contentWindow;
  if (!printDocument || !printWindow) { frame.remove(); return alert("無法開啟列印畫面，請再試一次。"); }
  printDocument.open();
  printDocument.write(`<!doctype html><html lang="zh-Hant"><head><meta charset="UTF-8"><title>鑰匙總表</title><style>@page{size:A3 landscape;margin:.8cm .2cm .2cm}*{box-sizing:border-box}html,body{margin:0;padding:0;background:#fff;font-family:"Microsoft JhengHei",sans-serif;color:#111}h1{margin:0 0 1.5mm;text-align:center;font-size:40pt}table{width:100%;border-collapse:collapse;table-layout:fixed}th,td{height:11.4mm;padding:.5mm .8mm;border:1px solid #555;text-align:center;vertical-align:middle;font-size:14pt;line-height:1;overflow-wrap:anywhere}th{height:9mm;background:#e5eee9;font-size:14pt;font-weight:900}th:nth-child(1),td:nth-child(1),th:nth-child(6),td:nth-child(6){width:4.5%}th:nth-child(2),td:nth-child(2),th:nth-child(7),td:nth-child(7){width:6%}th:nth-child(3),td:nth-child(3),th:nth-child(8),td:nth-child(8){width:16%}th:nth-child(4),td:nth-child(4),th:nth-child(9),td:nth-child(9){width:16%}th:nth-child(5),td:nth-child(5),th:nth-child(10),td:nth-child(10){width:7.5%}td:nth-child(4),td:nth-child(9){font-size:12.5pt}.key-two-lines{display:flex;min-height:2em;flex-direction:column;align-items:center;justify-content:center;line-height:1}.key-two-lines>span{display:block;white-space:nowrap}tr{break-inside:avoid}.key-number{font-size:17pt;font-weight:900}</style></head><body><h1>鑰匙總表</h1>${tableHtml}</body></html>`);
  printDocument.close();
  const cleanup = () => setTimeout(() => frame.remove(), 1000);
  printWindow.addEventListener("afterprint", cleanup, { once: true });
  setTimeout(() => { printWindow.focus(); printWindow.print(); }, 300);
  setTimeout(() => { if (frame.isConnected) frame.remove(); }, 60000);
}

function KeySummary({ records }: { records: RecordItem[] }) {
  // 同一把鑰匙可能同時對應售件、租件或不同案件；不可覆蓋前一筆。
  const byNumber = new Map<number, RecordItem[]>();
  records.forEach(record => { const match = String(record.key || "").match(/公司\s*[#＃]?\s*(\d+)/); if (!match) return; const number = Number(match[1]); byNumber.set(number, [...(byNumber.get(number) || []), record]); });
  const twoLineText = (value = "") => { const chars = Array.from(value); const lines = Array.from({ length: Math.ceil(chars.length / 15) }, (_, index) => chars.slice(index * 15, index * 15 + 15).join("")); return <span className="key-two-lines">{lines.slice(0, 2).map((line, index) => <span key={`${line}-${index}`}>{line}</span>)}</span>; };
  const keyCaseText = (value = "") => <span className="key-two-lines key-case-lines">{chunkText(value, 12).map((line, index) => <span key={`${line}-${index}`}>{line}</span>)}</span>;
  const actualDistrict = (record?: RecordItem) => {
    if (!record) return "";
    const address = String(record.address || "").replace(/臺/g, "台").trim();
    const fullDistrict = address.match(/^(.{2,3}?)(?:市|縣)([^市縣區]{1,4})區/);
    if (fullDistrict) return fullDistrict[1] === "台南" ? `${fullDistrict[2]}區` : `${fullDistrict[1]}${fullDistrict[2]}`;
    const district = address.match(/^([^市縣區]{1,4})區/)?.[1];
    if (district) return `${district}區`;
    const stored = String(record.area || "").replace(/臺/g, "台").trim();
    if (/^(?:外縣市|其他區|其他)$/.test(stored)) return "";
    const storedFull = stored.match(/^(.{2,3}?)(?:市|縣)([^市縣區]{1,4})區$/);
    if (storedFull) return storedFull[1] === "台南" ? `${storedFull[2]}區` : `${storedFull[1]}${storedFull[2]}`;
    return stored;
  };
  const cells = (number: number) => { const grouped = byNumber.get(number) || []; const primary = grouped[0]; const sameAddress = grouped.length > 0 && grouped.every(record => String(record.address || "").trim() === String(primary?.address || "").trim()); return <><td className="key-number">{number}</td><td>{sameAddress ? actualDistrict(primary) : <span className="key-two-lines">{grouped.map(record => <span key={record.id}>{actualDistrict(record)}</span>)}</span>}</td><td className="key-case">{grouped.map(record => <span key={record.id} className="key-two-lines key-case-lines">{chunkText(record.caseName || "", 12).map((line, index) => <span key={`${record.id}-${line}-${index}`}>{line}</span>)}{!isCommissioned(record) && record.archived && <small style={{ color: "#d71920", fontSize: "calc(.68em + 1.5pt)", fontWeight: 400, display: "block", whiteSpace: "nowrap" }}>{`${displayRocDate(record._archiveActionDate || record.archived)} ${archiveStatusOf(record)}${archiveStatusOf(record) === "下架洽開發" && record.archiveReason ? `：${record.archiveReason}` : ""}`}</small>}</span>)}</td><td className="key-address">{sameAddress ? twoLineText(primary?.address || "") : <span className="key-two-lines">{grouped.map(record => <span key={record.id}>{record.address || ""}</span>)}</span>}</td><td><span className="key-two-lines">{grouped.flatMap(record => developerNameLines(record.developer || "")).map((name, index) => <span key={`${name}-${index}`}>{name}</span>)}</span></td></>; };
  const printSummary = () => { const table = document.querySelector(".key-summary-table") as HTMLTableElement | null; if (table) { const copy = table.cloneNode(true) as HTMLTableElement; copy.querySelectorAll("th").forEach(cell => cell.setAttribute("style", "background:#d9d9d9;color:#222")); printKeySummaryTable(copy.outerHTML); } };
  return <section className="content key-summary-page"><div className="list-head"><SectionTitle title="鑰匙總表" subtitle="委託中與封存物件，只要鑰匙欄仍標示公司#編號就會顯示"/><button type="button" className="primary key-print-button" onClick={printSummary}>列印鑰匙總表</button></div><div className="key-summary-wrap"><table className="key-summary-table"><thead><tr><th>編號</th><th>地區</th><th>案名</th><th>地址</th><th>開發</th><th>編號</th><th>地區</th><th>案名</th><th>地址</th><th>開發</th></tr></thead><tbody>{keySummaryLeft.map((leftNumber, index) => <tr key={leftNumber}>{cells(leftNumber)}{cells(keySummaryRight[index])}</tr>)}</tbody></table></div></section>;
}

type ActivityEntry = { date: string; type: "新增" | "更新" | "下架"; detail: string; at?: string; name?: string; no?: string; address?: string; developer?: string; fields?: string[]; values?: Record<string,string> };
function activityEntries(r: RecordItem): ActivityEntry[] {
  try {
    const entries = JSON.parse(r._activityLog || "[]");
    return Array.isArray(entries) ? entries.filter(e => e && typeof e.date === "string" && typeof e.detail === "string") : [];
  } catch { return []; }
}
function activitySnapshot(r: RecordItem, event: ActivityEntry): ActivityEntry {
  const values = Object.fromEntries([...new Set([...dailyColumns, ...dailyActivityUpdateKeys, "reducedPrice", "registryIndoorPing", "registryBuildingPing", "landSharePing", "type", "builtYear", "completionDate", "titleFloor", "currentFloor", "parkingType", "parkingMethod", "parkingNo", "parkingOwnership", "coverage", "far"])].map(k => [k, String(r[k] ?? "")]));
  return { ...event, name: r.caseName, no: r.propertyNo, address: r.address, developer: r.developer, values };
}
function appendActivity(r: RecordItem, event: ActivityEntry): RecordItem {
  return Object.assign({}, r, { _activityLog: JSON.stringify([...activityEntries(r), activitySnapshot(r,event)]) });
}
// 舊版進案可能只有日期而沒有快照。第一次發布前取儲存前的資料，不能使用即將發布的新價格。
function priorActivities(r: RecordItem) {
  const entries = activityEntries(r);
  const latest = propertyActivityRows([r], addDaysIso(today(), 1))[0]?.event;
  if (!latest) return entries;
  // 同日同類別以最後寫入的那一筆為準。
  const last = entries.map(e => e.date + e.type).lastIndexOf(latest.date + latest.type);
  if (last < 0) entries.push(activitySnapshot(r, latest));
  else if (!entries[last].values) entries[last] = activitySnapshot(r, entries[last]);
  return entries;
}
function correctLatestActivity(previous: RecordItem, next: RecordItem) {
  const entries = priorActivities(previous);
  if (!entries.length) return next;
  const last = entries.reduce((i,e,j) => e.date >= entries[i].date ? j : i, 0);
  const event = entries[last];
  const fields = event.fields || [];
  const detail = event.type === "更新" && fields.length
    ? activityUpdateDetail(next, fields, event.detail.split("、").filter(x => /^(重新上架|恢復委託中)$/.test(x)).join("、"))
    : event.detail;
  entries[last] = activitySnapshot(next, { ...event, detail });
  return Object.assign({}, next, { _activityLog: JSON.stringify(entries) });
}
function logDailyArchive(r: RecordItem) {
  const status = archiveStatusOf(r);
  const reason = status === "下架洽開發" ? r.archiveReason : "";
  return appendActivity(r, { date: r._archiveActionDate || r.archived || today(), type: "下架", at: r.lastModifiedAt,
    detail: [displayRocDate(r.archived), status, reason].filter(Boolean).join(" ") });
}
function logDailyUpdate(previous: RecordItem, next: RecordItem, date: string, keys: string[], restore = "") {
  const fields = [...new Set(keys.filter(k => dailyActivityUpdateKeys.has(k) && !(restore && k === "caseNameNote")))];
  if (!fields.length && !restore) return next;
  const result = Object.assign({}, next, { _activityLog: JSON.stringify(priorActivities(previous)) });
  return appendActivity(result, { date, type: "更新", at: new Date().toISOString(), fields, detail: activityUpdateDetail(next, fields, restore) });
}
function activityUpdateDetail(next: RecordItem, fields: string[], restore: string) {
  const details = fields.map(k => {
    const label = dailyChangedLabels([k])[0];
    if (k === "notes") return label;
    const value = String(next[k] || "").trim();
    return label + "：" + (value ? value + (["price","reducedPrice"].includes(k) ? "萬" : "") : "清空");
  });
  return [restore, ...details].filter(Boolean).join("、");
}
function logDailyRestore(previous: RecordItem, next: RecordItem, fields: string[] = [], reopened = true) {
  const prior = previous.archived && !activityEntries(previous).some(e => e.type === "下架" && e.date === (previous._archiveActionDate || previous.archived))
    ? logDailyArchive(previous) : previous;
  return logDailyUpdate(prior, next, today(), fields, reopened ? "重新上架" : "恢復委託中");
}
function propertyActivityRows(records: RecordItem[], asOf = today()) {
  const rows: { record: RecordItem; event: ActivityEntry; search: string }[] = [];
  for (const r of records) {
    const entries = activityEntries(r);
    const seen = new Set(entries.map(e => e.date + e.type));
    const add = (date: string, type: ActivityEntry["type"], detail: string, fields?: string[]) => {
      if (!date || seen.has(date + type)) return;
      seen.add(date + type);
      entries.push({ date, type, detail, fields });
    };
    const day = (value = "") => normalizeDateInput(String(value).slice(0, 10));
    const restored = day(r._restoredAt);
    const added = day(r._dailyAddedAt || correctedReportDate(r));
    if (added !== restored || r._dailyAddedAt) add(added, "新增", "新增物件");
    for (const [date, keys] of Object.entries(recordUpdateHistory(r) || {})) {
      if (!Array.isArray(keys) || seen.has(date + "更新")) continue;
      const fields = dailyUpdateFields(r, date);
      if (fields.length) add(date, "更新", [date === restored ? "重新上架" : "", ...dailyChangedLabels(fields)].filter(Boolean).join("、"), fields);
    }
    if (restored) add(restored, "更新", "重新上架");
    if (r._lastArchivedAt && !entries.some(e => e.type === "下架" && e.detail.startsWith(displayRocDate(r._lastArchivedAt) + " ")))
      add(day(r._lastArchivedAt), "下架", r._lastArchiveReason || "下架");
    if (r.archived) add(day(r._archiveActionDate || r.archived), "下架", [displayRocDate(r.archived), archiveStatusOf(r), r.archiveReason].filter(Boolean).join(" "));
    for (const event of entries) {
      if (!event.date || !validDate(event.date) || event.date >= asOf) continue;
      const search = [event.date, displayRocDate(event.date), event.type + "物件", event.detail, event.name ?? r.caseName, event.no ?? r.propertyNo, event.address ?? r.address, event.values?.area ?? r.area, event.developer ?? r.developer, developerFullNameText(event.developer ?? r.developer), event.values?.price, event.values?.reducedPrice, event.values?.layout].join(" ").toLowerCase();
      rows.push({ record: r, event, search });
    }
  }
  return rows.reverse().sort((a,b) => b.event.date.localeCompare(a.event.date) || (b.event.at || "").localeCompare(a.event.at || ""));
}
const activityDayLabel = (date: string) => `${displayRocDate(date)}（${["日", "一", "二", "三", "四", "五", "六"][new Date(`${date}T12:00:00`).getDay()]}）`;
const historyTypes = [
  { type: "新增", key: "added" }, { type: "更新", key: "updated" }, { type: "下架", key: "removed" }
] as const;
type ActivityRow = ReturnType<typeof propertyActivityRows>[number];
function searchActivity(rows: ActivityRow[], query: string) {
  const terms = query.trim().toLowerCase().split(/\s+/).filter(Boolean);
  const conditions = terms.map(term => {
    const date = term.match(/^(?:(\d{2,4})[/.\-])?(\d{1,2})[/.\-](\d{1,2})$/);
    if (!date) return (row: ActivityRow) => row.search.includes(term);
    const monthDay = date[2].padStart(2, "0") + "-" + date[3].padStart(2, "0");
    const year = Number(date[1]);
    const iso = (year < 1911 ? year + 1911 : year) + "-" + monthDay;
    return (row: ActivityRow) => date[1] ? row.event.date === iso : row.event.date.slice(5) === monthDay;
  });
  const days = new Map<string, ActivityRow[]>();
  let count = 0;
  for (const row of rows) {
    if (!conditions.every(match => match(row))) continue;
    const date = row.event.date;
    if (!days.has(date)) days.set(date, []);
    days.get(date)!.push(row);
    count++;
  }
  return { days: [...days.entries()], count };
}
function activityTableRecord({ record, event }: ActivityRow, key: string, index: number, compact: boolean) {
  const fields = event.fields || [];
  const restored = /重新上架|恢復委託中/.test(event.detail);
  const note = event.type === "更新" ? (restored ? displayRocDate(event.date) : "更新：") + event.detail : event.type === "下架" ? event.detail : "";
  // 同一案件可以在同一天出現多次。只在畫面使用獨立列編號，編輯時仍回到原案件。
  return Object.assign({}, record, event.values, {
    id: record.id + "|" + event.date + "|" + key + "|" + index,
    _sourceActivityId: record.id,
    propertyNo: event.no ?? record.propertyNo, caseName: event.name ?? record.caseName,
    reportDate: correctedReportDate(Object.assign({}, record,event.values)),
    address: event.address ?? record.address, developer: event.developer ?? record.developer,
    archived: "", caseNameNote: note, _dailyAnnotation: "", _dailyHighlight: JSON.stringify(fields),
    _dailyHideKey: compact ? "" : event.date + "|" + key + "|" + record.id,
  });
}
function ActivityHistory({ records, onEdit, compact, hidden, asOf }: { records: RecordItem[]; onEdit?: (r: RecordItem) => void; compact: boolean; hidden: string[]; asOf: string }) {
  const [query, setQuery] = useState("");
  const [limit, setLimit] = useState(10);
  const all = useMemo(() => propertyActivityRows(records, asOf).filter(({record,event}) =>
    !hidden.includes(event.date + "|" + historyTypes.find(t => t.type === event.type)?.key + "|" + record.id)), [records, hidden, asOf]);
  const { days, count } = useMemo(() => searchActivity(all, query), [all, query]);
  const isSearching = query.trim().length > 0;
  return <section className="activity-log">
    <div className="history-heading"><h3>歷史動態總列表</h3><strong>共 {count} 筆</strong></div>
    <div className="history-tools">
      <input type="search" aria-label="搜尋歷史動態" placeholder="搜尋異動日期、編號、案名、地址、開發…" value={query} onChange={e => { setQuery(e.target.value); setLimit(10); }}/>
      {isSearching && <button type="button" onClick={() => { setQuery(""); setLimit(10); }}>清除搜尋</button>}
    </div>
    {days.slice(0,limit).map(([date, items]) => {
      const groups = historyTypes.map(group => ({ ...group, items: items.filter(row => row.event.type === group.type) })).filter(group => group.items.length);
      return <section key={date} className="history-day">
        <div className="history-date"><h3>{activityDayLabel(date)}</h3><span>{groups.map(g => g.type + " " + g.items.length).join("　")}</span></div>
        <div className="daily-cards">
          {groups.map(group => <article key={group.key} className={`daily-card ${group.key}`}>
            <header><h3>{group.type}物件</h3><b>{group.items.length}</b></header>
            <PropertyTable records={group.items.map((row,i) => activityTableRecord(row,group.key,i,compact))}
              columns={compact ? dailyColumns : ["dailyHide", ...dailyColumns]} publicMode dailyMode showAreaGroups
              onOpenCase={onEdit ? row => { const original = records.find(r => r.id === row._sourceActivityId); if (original) onEdit(original); } : undefined}
              onEdit={()=>{}}
              onArchive={()=>{}} onRestore={()=>{}} onRemove={()=>{}}/>
          </article>)}
        </div>
      </section>;
    })}
    {!count && <div className="daily-empty">{isSearching ? "沒有符合的歷史動態" : "尚無歷史動態"}</div>}
    {days.length > limit && <footer><button type="button" onClick={()=>setLimit(n => n+10)}>顯示更早動態（還有 {days.length-limit} 天）</button></footer>}
  </section>;
}

function DailyActivity({ records, compact = false, onEdit }: { records: RecordItem[]; compact?: boolean; onEdit?: (record: RecordItem) => void }) {
  const [selectedDate, setSelectedDate] = useState(today);
  useEffect(() => {
    const refresh = () => setSelectedDate(today());
    const timer = window.setInterval(refresh, 30000);
    window.addEventListener("focus", refresh);
    return () => { window.clearInterval(timer); window.removeEventListener("focus", refresh); };
  }, []);
  const [hiddenItems, setHiddenItems] = useState<string[]>(() => { try { return JSON.parse(localStorage.getItem(DAILY_HIDDEN_KEY) || "[]"); } catch { return []; } });
  useEffect(() => { localStorage.setItem(DAILY_HIDDEN_KEY, JSON.stringify(hiddenItems)); }, [hiddenItems]);
  useEffect(() => { const hide = (event: Event) => { const key = (event as CustomEvent<string>).detail; if (key) setHiddenItems(previous => [...new Set([...previous, key])]); }; window.addEventListener("hide-daily-item", hide); return () => window.removeEventListener("hide-daily-item", hide); }, []);
  const dateOnly = (value = "") => value.slice(0, 10);
  const adjacentDateLabel = activityDayLabel;
  const updateRecords = records.filter(record => {
    const changed = dailyUpdateFields(record, selectedDate);
    const restored = dateOnly(record._restoredAt) === selectedDate;
    // 已封存案件若在下架後又修改資料（例如鑰匙改成公司#2），仍要列在「更新物件」。
    if (record.archived) return changed.length > 0;
    return !isExpired(record) && record.status === "委託中" && (changed.length > 0 || restored);
  }).map(record => { const changed = dailyUpdateFields(record, selectedDate); const restored = dateOnly(record._restoredAt) === selectedDate; const followUpNote = record.showingFollowUp === "暫停帶看／等待業務回覆" ? `${displayRocDate(record.showingFollowUpDate || selectedDate)}暫停帶看` : ""; const displayCaseNote = dailyNoteWithRocYear(String(record.caseNameNote || "").trim() || followUpNote, selectedDate); const showingCaseNote = Boolean(displayCaseNote); const dailyHighlights = showingCaseNote ? changed.filter(key => key !== "caseNameNote" && key !== "caseNameNoteModifiedAt") : changed; return Object.assign({}, record, { caseNameNote: showingCaseNote ? displayCaseNote : (changed.length ? `更新：${dailyChangedLabels(changed).join("、")}` : ""), _dailyHighlight: JSON.stringify(dailyHighlights), ...(restored ? { _dailyAnnotation: `${displayRocDate(selectedDate)}重新上架`, _dailyAnnotationType: "restored" } : {}) }); });
  const removedRecords = records.filter(record => !isCommissioned(record) && dateOnly(record._archiveActionDate || record.archived) === selectedDate).map(record => {
    const status = archiveStatusOf(record);
    const reason = status === "下架洽開發" ? String(record.archiveReason || "").trim() : "";
    return Object.assign({}, record, { caseNameNote: `${displayRocDate(record.archived || record._archiveActionDate)}${status}${reason ? `：${reason}` : ""}`, _dailyHighlight: "[]" });
  });
  // 同一天新增後又發布更新時，新增區也必須讀取當時的版本。
  const addedRecords = records.filter(record => dateOnly(record._dailyAddedAt || record.reportDate) === selectedDate && dateOnly(record._restoredAt) !== selectedDate).map(record => {
    const entry = activityEntries(record).find(e => e.type === "新增" && e.date === selectedDate);
    return entry?.values ? Object.assign({}, record, entry.values, { caseNameNote: "", _dailyHighlight: "[]" }) : record;
  });
  const groups = [
    { key: "added", title: "新增物件", records: addedRecords },
    { key: "updated", title: "更新物件", records: updateRecords },
    { key: "removed", title: "下架物件", records: removedRecords },
  ].map(group => ({ ...group, records: group.records.filter(record => !hiddenItems.includes(`${selectedDate}|${group.key}|${record.id}`)).map(record => compact ? record : Object.assign({}, record, { _dailyHideKey: `${selectedDate}|${group.key}|${record.id}` })) }));

  return <section className={`daily-activity${compact ? " compact" : ""}`}>
    <div className="daily-activity-head">
      <div>
        <h2>{compact ? "每日物件動態" : "每日物件動態"}　{adjacentDateLabel(selectedDate)}</h2>
        {!compact && <p>今日新增、更新與下架物件</p>}
      </div>
    </div>
    <div className="daily-cards">
      {groups.map(group => <article className={`daily-card ${group.key}`} key={group.key}>
        <header><h3>{group.title}</h3><b>{group.records.length}</b></header>
        {group.records.length ? <PropertyTable records={group.records} columns={compact ? dailyColumns : ["dailyHide", ...dailyColumns]} publicMode dailyMode onOpenCase={onEdit ? row => { const original = records.find(r => r.id === row.id); if (original) onEdit(original); } : undefined} onEdit={() => {}} onArchive={() => {}} onRestore={() => {}} onRemove={() => {}}/> : <div className="daily-empty">當日無{group.title}</div>}
      </article>)}
    </div>
    <ActivityHistory records={records} onEdit={onEdit} compact={compact} hidden={hiddenItems} asOf={selectedDate}/>
  </section>;
}

const intakeEditFields = [
  ["時間戳記", "時間戳記"], ["表單填寫人", "表單填寫人"], ["開發１/開發２", "開發業務"], ["委託主約編號", "物件編號"], ["物件型態", "物件型態"],
  ["委託開始", "委託開始"], ["委託結束", "委託結束"], ["(物件)現況", "物件現況"], ["鑰匙位置", "鑰匙位置"], ["中人(介紹費)", "中人"],
  ["案名", "案名"], ["物件(完整)地址", "地址"],
  ["契約開價", "契約開價（萬）"], ["總建坪", "總建坪"], ["室內坪", "室內坪"], ["地坪", "地坪"],
  ["增建說明", "增建／坪數說明"], ["臨路", "臨路（米）"], ["面寬", "面寬（米）"], ["深度", "深度（米）"], ["使用分區", "使用分區"], ["建蔽率/容積率", "建蔽率／容積率"],
  ["特色說明1", "特色說明1"], ["特色說明2", "特色說明2"], ["特色說明3", "特色說明3"], ["特色說明4", "特色說明4"],
  ["鄰近國小", "鄰近國小"], ["鄰近國中", "鄰近國中"], ["鄰近高中", "鄰近高中"],
  ["鄰近大專", "鄰近大專"], ["市場/購物", "市場／購物"], ["公園綠地", "公園綠地"],
  ["注意事項", "注意事項"],
  ["建築完成日期", "建築完成日期"], ["格局 (房)", "房"], ["格局 (廳)", "廳"], ["格局 (衛浴)", "衛浴"], ["格局 (陽台)", "陽台"],
  ["有無電梯", "有無電梯"], ["權狀層數", "權狀層數"], ["透天請寫", "現況樓層"], ["大樓名稱", "大樓名稱"], ["電梯數", "電梯數"], ["每層戶數", "每層戶數"], ["警衛管理", "管理方式"], ["管理費", "管理費（月／元）"],
  ["車位", "車位"], ["車位編號", "車位編號"],
] as const;

const fullIntakeFields = new Set(["增建說明", "特色說明1", "特色說明2", "特色說明3", "特色說明4", "注意事項"]);
const quarterIntakeFields = new Set(["契約開價", "總建坪", "室內坪", "地坪"]);
const thirdIntakeFields = new Set(["鄰近國小", "鄰近國中", "鄰近高中", "鄰近大專", "市場/購物", "公園綠地"]);
const houseDetailFields = new Set(["建築完成日期", "格局 (房)", "格局 (廳)", "格局 (衛浴)", "格局 (陽台)", "有無電梯", "權狀層數", "透天請寫", "大樓名稱", "電梯數", "每層戶數", "警衛管理", "管理費", "車位", "車位編號"]);
const landHiddenIntakeFields = new Set(["建築完成日期", "格局 (房)", "格局 (廳)", "格局 (衛浴)", "格局 (陽台)", "有無電梯", "權狀層數", "透天請寫", "大樓名稱", "電梯數", "每層戶數", "警衛管理", "管理費", "車位", "車位編號"]);
const isLandIntakeDraft = (draft: IntakeData) => draft.propertyKind === "純土地" || /土地|農地|建地/.test([intakeValue(draft.values, "物件型態"), intakeValue(draft.values, "案名")].join(" "));
const intakeFieldClass = (key: string) => `field${fullIntakeFields.has(key) ? " full-field" : key === "案名" ? " case-field" : key === "物件(完整)地址" ? " address-field" : quarterIntakeFields.has(key) ? " quarter-field" : thirdIntakeFields.has(key) ? " third-field" : houseDetailFields.has(key) ? " house-detail-field" : ""}`;

const intakeDraftEditorTitle = (draft: IntakeData) => {
  const address = intakeValue(draft.values, "物件(完整)地址").trim();
  // 「新市區」不可在中間的「市」提前截斷，否則會產生「新市-區信義段…」。
  const addressParts = address.match(/^(?:臺灣省|台灣省)?([^縣市]{1,8}[縣市])(.{1,8}?(?:區|鄉|鎮|市(?!區)))(.*)$/);
  const city = addressParts?.[1]?.replace(/臺/g, "台") || "";
  const district = addressParts?.[2] || "";
  const area = city && city !== "台南市" && district
    ? `${city.replace(/[縣市]$/, "")}${district.replace(/[區鄉鎮市]$/, "")}`
    : district || "未填地區";
  const districtEnd = district ? address.indexOf(district) + district.length : -1;
  const shortAddress = (districtEnd >= district.length ? address.slice(districtEnd) : addressParts?.[3] || address).trim() || "未填地址";
  const caseName = intakeValue(draft.values, "案名").trim() || "未命名案件";
  // 草稿檔名的開發姓名直接相連，例如「柯育婷蔡宇育」，不使用頓號。
  const developer = (developerFullNameText(intakeValue(draft.values, "開發１/開發２").trim()) || "未填開發").replace(/[、，,]/g, "");
  // 檔名的分隔符號使用半形 -；Windows 禁用符號（例如 |）也改為 -。
  const fileNamePart = (text: string) => String(text)
    .replace(/[－–—]/g, "-")
    .replace(/[\\/:*?"<>|／：＊？＂＜＞｜＼]/g, "-")
    .replace(/\u3000/g, " ");
  return [area, caseName, shortAddress, developer].map(fileNamePart).join("-");
};

function PreviousIntakePanel({ raw, setRaw, drafts, draft, selectDraft, deleteDraft, analyze, updateValue, clear, confirmIntake }: { raw: string; setRaw: (value: string) => void; drafts: IntakeData[]; draft: IntakeData | null; selectDraft: (id: string) => void; deleteDraft: (id: string) => void; analyze: () => void; updateValue: (key: string, value: string) => void; clear: () => void; confirmIntake: (id?: string) => void }) {
  return <section className="content intake-page"><div className="list-head"><SectionTitle title="進案草稿" subtitle="貼串列印後保留在列表；文件實際收到才按正式進案"/></div><article className="panel paste-panel"><label className="field"><span>貼上新的表單整串文字（可直接修改）</span><textarea className="intake-raw" value={raw} onChange={e => setRaw(e.target.value)} placeholder="請貼上標題列及一筆資料列…" rows={7}/></label><div className="paste-actions"><button onClick={clear}>清除貼串</button><button className="primary analyze-button" onClick={analyze}>加入草稿列表</button></div></article><div className="draft-list-head"><h3>已貼串進案列表</h3><span>{drafts.length} 筆待處理</span></div><div className="draft-list">{drafts.map(item => <article className={`draft-card ${draft?.id === item.id ? "selected" : ""}`} key={item.id}><div><span className={`kind-badge ${item.propertyKind === "純土地" ? "land" : ""}`}>{item.propertyKind}</span><h3>{intakeValue(item.values, "案名") || "未命名案件"}</h3><p>{intakeValue(item.values, "委託主約編號")}　{intakeValue(item.values, "物件(完整)地址")}</p><small>貼串時間：{new Date(item.createdAt).toLocaleString("zh-TW")}</small></div><div className="draft-actions"><button onClick={() => selectDraft(item.id)}>編輯</button><button onClick={() => { selectDraft(item.id); setTimeout(() => window.print(), 0); }}>列印</button><button className="primary" onClick={() => { selectDraft(item.id); setTimeout(confirmIntake, 0); }}>進案</button><button className="danger" onClick={() => deleteDraft(item.id)}>刪除</button></div></article>)}{!drafts.length && <div className="empty-drafts">尚無進案草稿，貼上表單後按「加入草稿列表」。</div>}</div>{draft && <><div className="draft-editor-head"><div><b>編輯：{intakeValue(draft.values, "案名")}</b><span>修改會自動保留</span></div><div><button className="pill-button" onClick={() => window.print()}>列印進案</button><button className="pill-button primary intake-confirm-button" onClick={confirmIntake}>收件進案</button></div></div><div className="intake-kind"><b>列印格式：</b><button className={draft.propertyKind === "房屋" ? "selected" : ""} onClick={() => updateValue("物件型態", intakeValue(draft.values, "物件型態").replace("土地", "房屋") || "房屋")}>房屋</button><button className={draft.propertyKind === "純土地" ? "selected" : ""} onClick={() => updateValue("物件型態", "土地")}>純土地</button><span>所有欄位都可修改後再列印</span></div><div className="intake-edit-grid">{intakeEditFields.filter(([key]) => !isLandIntakeDraft(draft) || !landHiddenIntakeFields.has(key)).map(([key, label]) => <label className={`field ${["案名", "物件(完整)地址", "增建說明", "注意事項"].includes(key) ? "wide-field" : ""}`} key={key}><span>{label}</span><input value={intakeValue(draft.values, key)} onChange={e => updateValue(key, e.target.value)}/></label>)}</div><PrintableIntake draft={draft}/></>}</section>;
}

function IntakePanel({ raw, setRaw, drafts, draft, selectDraft, deleteDraft, analyze, addManualDraft, updateValue, clear, confirmIntake, markPrintedForSales }: { raw: string; setRaw: (value: string) => void; drafts: IntakeData[]; draft: IntakeData | null; selectDraft: (id: string) => void; deleteDraft: (id: string) => void; analyze: () => void; addManualDraft: () => void; updateValue: (key: string, value: string) => void; clear: () => void; confirmIntake: (id?: string) => void; markPrintedForSales: (id: string) => void }) {
  const [showEntered, setShowEntered] = useState(false);
  const [featuresCopied, setFeaturesCopied] = useState(false);
  const printDraft = (id: string) => { selectDraft(id); setTimeout(() => { window.print(); selectDraft(""); }, 0); };
  const pendingDrafts = drafts.filter(item => !item.linkedRecordId);
  const enteredDrafts = drafts.filter(item => !!item.linkedRecordId);
  const copyFeatures = async () => {
    if (!draft) return;
    const text = [1, 2, 3, 4].map(number => `${number}.${intakeValue(draft.values, `特色說明${number}`).trim()}`).join("\n");
    try { await navigator.clipboard.writeText(text); }
    catch { const textarea = document.createElement("textarea"); textarea.value = text; document.body.appendChild(textarea); textarea.select(); document.execCommand("copy"); textarea.remove(); }
    setFeaturesCopied(true); window.setTimeout(() => setFeaturesCopied(false), 1800);
  };
  const isEntrustDate = (key: string) => key === "委託開始" || key === "委託結束";
  const isCompletionDate = (key: string) => key === "建築完成日期";
  const draftCard = (item: IntakeData) => <article className={`draft-card ${draft?.id === item.id ? "selected" : ""}`} key={item.id}>
    <div className="draft-summary"><span className={`kind-badge ${item.propertyKind === "純土地" ? "land" : ""}`}>{item.propertyKind === "純土地" ? "土地" : item.propertyKind}</span><span>{intakeValue(item.values, "委託主約編號") || "—"}</span><button className="draft-case-link" onClick={() => selectDraft(item.id)}>{intakeValue(item.values, "案名") || "未命名案件"}</button><span className="draft-address">{intakeValue(item.values, "物件(完整)地址") || "—"}</span><span>{developerFullNameText(intakeValue(item.values, "開發１/開發２")) || "—"}</span><small>{intakeValue(item.values, "時間戳記") || "—"}</small></div>
    <div className="draft-actions"><button onClick={() => printDraft(item.id)}>列印</button><button className={item.printedForSalesAt ? "draft-printed-recorded" : ""} title={item.printedForSalesAt ? "再點一次可取消列印紀錄" : "記錄已列印草稿"} onClick={() => markPrintedForSales(item.id)}>{item.printedForSalesAt ? `已列印草稿${displayRocDate(String(item.printedForSalesAt).slice(0, 10))}` : "已列印草稿"}</button><button className="primary" disabled={!!item.linkedRecordId} onClick={() => confirmIntake(item.id)}>{item.linkedRecordId ? "已進案" : "進案"}</button><button className="danger" onClick={() => deleteDraft(item.id)}>刪除</button></div>
  </article>;
  return <section className="content intake-page">
    <div className="list-head"><SectionTitle title="進案草稿" subtitle=""/><button className="manual-intake-button" onClick={addManualDraft}>＋ 手動新增案件</button></div>
    <article className="panel paste-panel"><label className="field"><textarea className="intake-raw" value={raw} onChange={e => setRaw(e.target.value)} rows={7}/></label><div className="paste-actions"><button onClick={clear}>清除貼串</button><button className="primary analyze-button" onClick={analyze}>加入草稿列表</button></div></article>
    <div className="draft-list-head"><h3>已貼串進案列表</h3><span>{pendingDrafts.length} 筆待處理</span></div>
    <div className="draft-list compact-drafts"><div className="draft-card draft-columns"><div className="draft-summary"><b>種類</b><b>契約編號</b><b>案名</b><b>地址</b><b>開發業務</b><b>時間戳記</b></div><span className="draft-action-title">操作</span></div>{pendingDrafts.map(draftCard)}{!pendingDrafts.length && <div className="empty-drafts">目前沒有待進案草稿。</div>}</div>
    <div className="draft-list-head entered-list-head" role="button" tabIndex={0} onClick={() => setShowEntered(value => !value)} onKeyDown={event => (event.key === "Enter" || event.key === " ") && setShowEntered(value => !value)}><h3>已進案列表</h3><div><span>{enteredDrafts.length} 筆已進案</span><b className="entered-toggle">{showEntered ? "收合 ▲" : "展開 ▼"}</b></div></div>
    {showEntered && <div className="draft-list compact-drafts entered-drafts"><div className="draft-card draft-columns"><div className="draft-summary"><b>種類</b><b>契約編號</b><b>案名</b><b>地址</b><b>開發業務</b><b>時間戳記</b></div><span className="draft-action-title">操作</span></div>{enteredDrafts.map(draftCard)}{!enteredDrafts.length && <div className="empty-drafts">目前沒有已進案資料。</div>}</div>}
    {draft && <>
      <div className="modal-backdrop intake-modal-backdrop" onMouseDown={event => event.target === event.currentTarget && selectDraft("")}><div className="modal intake-draft-modal">
        <div className="draft-editor-head"><div><b>　檔名: {intakeDraftEditorTitle(draft)}</b><span>{draft.linkedRecordId ? "已進案；修改會同步更新總表" : "修改會自動保留"}</span></div><div><button className="pill-button" onClick={() => window.print()}>列印進案</button><button className="pill-button primary intake-confirm-button" disabled={!!draft.linkedRecordId} onClick={() => confirmIntake(draft.id)}>{draft.linkedRecordId ? "已進案" : "收件進案"}</button><button className="pill-button" onClick={() => selectDraft("")}>存檔（關閉）</button></div></div>
        <div className="intake-kind"><b>列印格式：</b><button className={draft.propertyKind === "房屋" ? "selected" : ""} onClick={() => updateValue("物件型態", intakeValue(draft.values, "物件型態").replace("土地", "房屋") || "房屋")}>房屋</button><button className={draft.propertyKind === "純土地" ? "selected" : ""} onClick={() => updateValue("物件型態", "土地")}>土地</button><span>所有欄位都可修改後再列印</span></div>
        <div className="intake-edit-grid">{intakeEditFields.filter(([key]) => !isLandIntakeDraft(draft) || !landHiddenIntakeFields.has(key)).map(([key, label]) => { const rawValue = intakeValue(draft.values, key); const dateField = isEntrustDate(key); const completionDateField = isCompletionDate(key); const normalizedDate = normalizeDateInput(rawValue); return <label className={intakeFieldClass(key)} key={key}><span className={key === "特色說明1" ? "intake-feature-title" : ""}>{label}{key === "特色說明1" && <button type="button" className="copy-features-button" onClick={copyFeatures}>{featuresCopied ? "已複製" : "複製特色1～4"}</button>}</span><input inputMode={dateField || completionDateField ? "numeric" : undefined} placeholder={dateField ? "例如 115/8/6" : completionDateField ? "例如 079.11.17" : undefined} value={dateField ? displayRocDate(normalizedDate) : completionDateField ? displayRocDotDate(normalizedDate) : rawValue} onChange={e => updateValue(key, e.target.value)} onBlur={dateField || completionDateField ? e => updateValue(key, normalizeDateInput(e.target.value)) : undefined}/></label>; })}</div>
        <div className="intake-modal-preview"><PrintableIntake draft={draft}/></div>
      </div></div>
      <div className="print-output-only"><PrintableIntake draft={draft}/></div>
    </>}
  </section>;
}

function buildingAgeText(value: string) {
  const year = Number((value || "").trim().split(/[./年-]/)[0]);
  if (!year) return "";
  const rocYear = new Date().getFullYear() - 1911;
  return `${Math.max(0, rocYear - year)}年屋`;
}

function halfWidthDigits(value: string) {
  return value.replace(/[０-９]/g, digit => String.fromCharCode(digit.charCodeAt(0) - 0xFEE0));
}

function measurementNumber(value: string) {
  const match = halfWidthDigits(value || "").match(/\d+(?:\.\d+)?/);
  return match?.[0] || (value || "").replace(/[mM米.。\s]+$/g, "");
}

function PrintableIntake({ draft }: { draft: IntakeData }) {
  const v = draft.values;
  const val = (...keys: string[]) => { const value = intakeValue(v, ...keys); return keys.includes("開發１/開發２") ? (developerFullNameText(value) || "　") : (value || "　"); };
  const features = [1, 2, 3, 4].map(n => val(`特色說明${n}`));
  const completion = val("建築完成日期");
  const age = buildingAgeText(completion);
  const rawContractPrice = val("契約開價").trim();
  const contractPrice = /萬\s*$/.test(rawContractPrice) ? rawContractPrice : `${rawContractPrice} 萬`;
  const parkingTypes = intakeAll(v, "車位型態").filter(Boolean).join("／");
  const direction = [
    ["朝向 [土地朝]", val("朝向 [土地朝]", "朝向[土地朝]", "朝向{土地朝}")],
    ["朝向 [房屋朝]", val("朝向 [房屋朝]")],
    ["朝向 [大門朝]", val("朝向 [大門朝]")]
  ];
  return <section className="print-document">
    <article className={`print-page data-page excel-print ${draft.propertyKind === "純土地" ? "land-print" : "house-print"}`}>
      <div className="print-brand"><div className="print-logo"><b>台慶不動產</b><small>台南文化崇明加盟店</small></div><h1>物件資料表　送件審核</h1></div>
      <p className="company-line">連城不動產開發有限公司　店址：台南市東區崇明路520號　電話：06-3356699　傳真：06-2681166</p>
      <div className="case-band"><b>案名</b><strong>{val("案名")}</strong><b>屋址</b><span>{val("物件(完整)地址")}</span></div>
      <div className="hero-price"><b>價格</b><span>總　價：</span><strong>{contractPrice}</strong><em>□有符合契約簽訂開價</em></div>
      <div className="print-main"><div className="print-left">
        {draft.propertyKind === "純土地" ? <>
          <PrintSection title="面積"><div className="excel-lines"><p className="large-line">土地坪數：<strong>{val("地坪")}坪</strong></p></div></PrintSection>
          <PrintSection title="土地資訊"><div className="land-info-lines"><p>使用分區：<strong>{val("使用分區")}</strong></p><p>建蔽率／容積率：{val("建蔽率/容積率")}</p><p>座　向：{val("朝向 [土地朝]", "朝向[土地朝]", "朝向{土地朝}")}</p><p>臨　路：約 {measurementNumber(val("臨路"))} 米</p><p>面　寬：約 {measurementNumber(val("面寬"))} 米</p><p>深　度：約 {measurementNumber(val("深度"))} 米</p></div></PrintSection>
        </> : <>
          <PrintSection title="面積"><div className="excel-lines area-lines"><p className="print-data-pair"><span className="print-data-cell"><b>總建物坪數：</b><i><strong>{val("總建坪")}坪</strong></i></span><span className="print-data-cell print-data-right"><b>土地坪數：</b><i>{val("地坪")}坪</i></span></p><p className="print-data-pair"><span className="print-data-cell"><b>室內坪數：</b><i>{val("室內坪")}坪</i></span></p></div></PrintSection>
          <PrintSection title="增建說明"><div className="excel-lines addition-lines"><p>{val("增建說明")}</p></div></PrintSection>
          <PrintSection title="車位"><div className="excel-lines parking-lines"><p className="print-data-pair"><span className="print-data-cell"><b>車位產權：</b><i>{val("車位")}</i></span></p><p className="print-data-pair"><span className="print-data-cell"><b>車位型態：</b><i>{parkingTypes || "　"}</i></span><span className="print-data-cell print-data-right"><b>車位編號：</b><i>{val("車位編號")}</i></span></p></div></PrintSection>
          <PrintSection title="基本資料"><div className="excel-lines basic-lines">
            <p className="basic-pair"><span className="basic-cell"><b>物件類型：</b><i>{typeShort(val("物件型態"))}</i></span><span className="basic-cell right-cell building-name-cell"><b>大樓名稱：</b><i>{val("大樓名稱")}</i></span></p>
            <p className="basic-pair"><span className="basic-cell"><b>每層戶數：</b><i>{val("每層戶數")}</i></span><span className="basic-cell right-cell"><b>電梯數：</b><i>{val("電梯數")}</i></span></p>
            <p className="management-row"><span><span className="basic-cell"><b>管理方式：</b><i>{val("警衛管理")}</i></span><span className="basic-cell"><b>管理費：</b><i>{val("管理費")}</i></span></span><span className="basic-cell right-cell zoning-cell"><b><span className="zoning-top"><i>土</i><i>地</i></span><span className="zoning-bottom"><i>使</i><i>用</i><i>分</i><i>區</i></span></b><i>{val("使用分區")}</i></span></p>
            <p className="layout-line basic-cell"><b>格局：</b><i>{val("格局 (房)")}{val("格局 (廳)")}{val("格局 (衛浴)")}{val("格局 (陽台)")}</i></p>
            <p className="basic-pair floor-row"><span className="basic-cell"><b>現況樓層：</b><i>{halfWidthDigits(val("透天請寫"))}</i></span><span className="basic-cell right-cell"><b>權狀樓別：</b><i>{halfWidthDigits(val("權狀層數"))}</i></span></p>
            <p className="basic-pair"><span className="basic-cell"><b>建築完成日：</b><i>{completion}</i></span><span className="basic-cell right-cell"><b>屋齡：</b><i>{age}</i></span></p>
            <p className="direction-line"><b className="direction-label"><i>座</i><i>向</i><i>：</i></b><span className="direction-values">{direction.map(([label, value], index) => <span className="direction-item" key={label}>{label}：<small>{value}</small>{index < direction.length - 1 ? "　" : ""}</span>)}</span></p>
          </div></PrintSection>
          <PrintSection title="環境"><div className="excel-lines environment-lines"><p className="print-data-pair"><span className="print-data-cell"><b>臨路：</b><i>約 {val("臨路")}米</i></span><span className="print-data-cell print-data-right"><b>建蔽／容積：</b><i>{val("建蔽率/容積率")}</i></span></p><p className="print-data-pair"><span className="print-data-cell"><b>面寬：</b><i>約 {val("面寬")}米</i></span><span className="print-data-cell print-data-right"><b>深度：</b><i>約 {val("深度")}米</i></span></p></div></PrintSection>
        </>}
        <PrintSection title="重點說明" className="features-section"><div className="feature-lines">{features.map((feature, i) => <p key={i}><b>{i + 1}.</b><span>{feature}</span></p>)}</div></PrintSection>
      </div><div className="print-right">
        <PrintRightRow label="物件編號" value={val("委託主約編號")}/><PrintRightRow label="鑰匙位置" value={val("鑰匙位置")}/><PrintRightRow label="物件現況" value={val("(物件)現況")}/><PrintRightRow label="國小" value={val("鄰近國小")}/><PrintRightRow label="國中" value={val("鄰近國中")}/><PrintRightRow label="高中" value={val("鄰近高中")}/><PrintRightRow label="大專" value={val("鄰近大專")}/><PrintRightRow label="市場" value={val("市場/購物")}/><PrintRightRow label="公園" value={val("公園綠地")}/><hr/><PrintRightRow label="格局圖" value={printIntakeFileStatus(val("進案文件 [格局圖]"))}/><PrintRightRow label="現詢調" value={printIntakeFileStatus(val("進案文件 [現詢調]"))}/><PrintRightRow label="智能照片" value={printIntakeFileStatus(val("進案文件 [物件照片 上傳系統]"))}/><PrintRightRow label="智能主約" value={printIntakeFileStatus(val("進案文件 [主約 契約拍照 上傳系統]"))}/><PrintRightRow label="智能契變" value={printIntakeFileStatus(val("進案文件 [契變 照片上傳系統]"))}/><div className="attention"><b>帶看注意事項：</b><span>中人：{val("中人(介紹費)")}</span><p>{val("注意事項")}</p></div>
      </div></div>
      <footer className="approval-footer excel-approval"><span>店東審核</span><span>開發1／開發2<br/><b>{val("開發１/開發２")}</b></span><span>以上<span className="red-text">資料無誤</span>簽名</span><span>助理收件日期：</span><span>進案序號：</span></footer>
      <small className="legal-note">◎以上資訊如有記載錯誤，一律依地政機關謄本登記簿為準。</small>
    </article>
    <ChecklistPageV2 val={val}/>
    <div className="preview-print-row"><button className="pill-button primary" onClick={() => window.print()}>列印</button></div>
  </section>;
}

const printIntakeFileStatus = (value = "") => String(value || "").replace(/[（(].*$/s, "").trim();

function PrintRightRow({ label, value }: { label: string; value: string }) {
  const schoolRow = ["國小", "國中", "高中", "大專", "市場", "公園"].includes(label);
  const documentRow = ["格局圖", "現詢調", "智能照片", "智能主約", "智能契變"].includes(label);
  return <p className={`print-right-row${schoolRow ? " print-right-row-wrap" : ""}${documentRow ? " print-right-row-document" : ""}`}><b>{label}：</b><span>{value}</span></p>;
}

function PreviousPrintableIntake({ draft }: { draft: IntakeData }) {
  const v = draft.values; const val = (...keys: string[]) => { const value = intakeValue(v, ...keys); return keys.includes("開發１/開發２") ? (developerFullNameText(value) || "　") : (value || "　"); };
  const features = [1,2,3,4].map(n => val(`特色說明${n}`));
  const parking = [val("車位"), ...intakeAll(v, "車位型態"), val("車位編號")].filter(x => x.trim()).join("／");
  return <section className="print-document"><article className={`print-page data-page ${draft.propertyKind === "純土地" ? "land-print" : "house-print"}`}><div className="print-brand"><div className="print-logo"><b>台慶不動產</b><small>台南文化崇明加盟店</small></div><h1>物件資料表　送件審核</h1></div><p className="company-line">連城不動產開發有限公司　店址：台南市東區崇明路520號　電話：06-3356699　傳真：06-2681166</p><div className="case-band"><b>案名</b><strong>{val("案名")}</strong><b>屋址</b><span>{val("物件(完整)地址")}</span></div><div className="hero-price"><b>價格</b><span>總　價：</span><strong>{val("契約開價")} 萬</strong><em>□有符合契約簽訂開價</em></div><div className="print-main"><div className="print-left">{draft.propertyKind === "純土地" ? <><PrintSection title="面積"><p className="large-line">土地坪數：<strong>{val("地坪")}坪</strong></p></PrintSection><PrintSection title="土地資訊"><p className="large-line">使用分區：<strong>{val("使用分區")}</strong></p><p>建蔽率／容積率：{val("建蔽率/容積率")}</p><p>座　向：{val("朝向 [土地朝]")}</p><p>臨　路：約 {val("臨路")} 米</p><p>面　寬：約 {val("面寬")} 米</p><p>深　度：約 {val("深度")} 米</p></PrintSection></> : <><PrintSection title="面積"><p>總建物坪數：<strong>{val("總建坪")}坪</strong>　｜土地坪數：{val("地坪")}坪</p><p>室內坪數：{val("室內坪")}坪</p></PrintSection><PrintSection title="增建說明"><p>{val("增建說明")}</p></PrintSection><PrintSection title="車位"><p>車位產權／型態／編號：{parking}</p></PrintSection><PrintSection title="基本資料"><p>物件類型：{val("物件型態")}　｜大樓名稱：{val("大樓名稱")}</p><p>每層戶數：{val("每層戶數")}　｜電梯數：{val("電梯數")}</p><p>管理方式：{val("警衛管理")}　｜管理費：{val("管理費")}</p><p>格局：{val("格局 (房)")}{val("格局 (廳)")}{val("格局 (衛浴)")}{val("格局 (陽台)")}</p><p>現況樓層：{val("透天請寫")}　｜權狀樓別：{val("權狀層數")}</p><p>建築完成日：{val("建築完成日期")}　｜屋齡：　　　　　</p><p>座向：{val("朝向 [房屋朝]", "朝向 [大門朝]")}</p></PrintSection><PrintSection title="環境"><p>臨路：約 {val("臨路")}米　｜建蔽／容積：{val("建蔽率/容積率")}</p><p>面寬：約 {val("面寬")}米　｜深度：約 {val("深度")}米</p></PrintSection></>}<PrintSection title="重點說明" className="features-section">{features.map((feature, i) => <p key={i}>{i + 1}.　{feature}</p>)}</PrintSection></div><div className="print-right"><p>物件編號：{val("委託主約編號")}</p><p>鑰匙位置：{val("鑰匙位置")}</p><p>物件現況：{val("(物件)現況")}</p><p>國小：{val("鄰近國小")}</p><p>國中：{val("鄰近國中")}</p><p>高中：{val("鄰近高中")}</p><p>大專：{val("鄰近大專")}</p><p>市場：{val("市場/購物")}</p><p>公園：{val("公園綠地")}</p><hr/><p>物件相片：{val("當下進案文件 [物件相片]")}</p>{draft.propertyKind === "房屋" && <p>格局圖：{val("進案文件 [格局圖]")}</p>}<p>現詢調：{val("進案文件 [現詢調]")}</p><p>智能照片：{val("進案文件 [物件照片 上傳系統]")}</p>{draft.propertyKind === "房屋" && <><p>智能主約：{val("進案文件 [主約 契約拍照 上傳系統]")}</p><p>智能契變：{val("進案文件 [契變 照片上傳系統]")}</p></>}<div className="attention"><b>帶看注意事項：</b><span>中人：{val("中人(介紹費)")}</span><p>{val("注意事項")}</p></div></div></div><footer className="approval-footer"><span>店東審核</span><span>開發1／開發2<br/><b>{val("開發１/開發２")}</b></span><span>以上資料無誤簽名</span><span>業務交件日期：</span><span>助理收件日期：</span></footer><small className="legal-note">◎以上資訊如有記載錯誤，一律依地政機關謄本登記簿為準。</small></article><ChecklistPage val={val}/></section>;
}

function PrintSection({ title, children, className = "" }: { title: string; children: React.ReactNode; className?: string }) { return <section className={`print-section ${className}`}><b className="vertical-title">{title}</b><div>{children}</div></section>; }

function ChecklistPageV2({ val }: { val: (...keys: string[]) => string }) {
  return <article className="print-page checklist-page">
    <div className="check-strip">案名：{val("案名")}　　標的物：{val("物件(完整)地址")}</div>
    <h1>請開發業務填寫檢查以下資訊</h1>
    <div className="check-price">
      <div><p><b>1.　<span className="label-highlight">底價：</span></b>寫在委託主約 P.2 特約____________萬</p><div className="choice-lines"><div><p className="price-indent">寫在契變____________萬</p><p className="price-indent">賣方口頭____________萬</p></div><span>擇一</span></div></div>
      <div><p><b>2.　<span className="label-highlight">%數：</span></b>寫在委託主約第一面______%</p><div className="choice-lines"><div><p className="price-indent">寫在契變______%</p><p className="price-indent">賣方口頭______%</p></div><span>擇一</span></div></div>
    </div>
    <div className="check-middle">
      <div><b>3.　<span className="label-highlight">中人</span></b>　☐無，☐有介紹人：____________元</div>
      <div className="check-entrust-period"><b>4.</b>{(() => { const period = intakeEntrustPeriod(val("委託開始 日期", "委託開始"), val("委託結束 日期", "委託結束")); return period ? <>委託開始:{period.start}~委託結束:{period.end}<small>(共{period.months}個月)</small></> : <>委託開始:________~委託結束:________<small>(共____個月)</small></>; })()}</div>
    </div>
    <div className="registry-block">
      <div className="registry-table"><b><span>5.</span><span>地</span><span>號</span></b><div className="registry-label"><span className="registry-count">共<i aria-hidden="true"/>筆</span></div><div className="registry-cases">{[1,2,3,4,5,6,7,8,9].map(n=><div key={n}><small>{n}.</small><span><strong className="registry-checkbox">☐</strong>紙本已附</span><span><strong className="registry-checkbox">☐</strong>已調請印</span><span><strong className="registry-checkbox">☐</strong>協助調閱</span></div>)}</div></div>
      <div className="registry-table building"><b><span>6.</span><span>建</span><span>號</span></b><div className="registry-label"><span className="registry-count">共<i aria-hidden="true"/>筆</span></div><div className="registry-cases">{[1,2,3,4,5].map(n=><div key={n}><small>{n}.</small><span><strong className="registry-checkbox">☐</strong>紙本已附</span><span><strong className="registry-checkbox">☐</strong>已調請印</span><span><strong className="registry-checkbox">☐</strong>協助調閱</span></div>)}</div></div>
    </div>
    <div className="check-lines">
      <p><b>7.　<span className="label-highlight">地籍圖</span></b>　☐大樓：無須調　│　房屋／土地（☐紙本已附件　☐曾經調閱請列印　☐請協助調閱）</p>
      <p><b>8.　<span className="label-highlight">成果圖</span></b>　☐土地：無須調　│　有建號（☐紙本已附件　☐曾經調閱請列印　☐請協助調閱）</p>
      <p>9. ☐說明書簽名OK、☐個資法簽名OK：檢查委託人(賣方)-是否已簽名</p>
    </div>
    <div className="check-columns"><div><p className="column-heading"><span className="section-number">10. </span><b>委託契約：</b>檢查是否有填寫</p><p>☐ (1).　委託日期</p><p>☐ (2).　{(() => { const price = String(val("契約開價", "總價") || "").replace(/\s*萬(?:元)?\s*/g, "").trim() || "______"; const contractNo = String(val("委託主約編號", "委託主約編號:", "物件編號") || "").trim() || "__________"; return <>廣告開價<span className="contract-price-value">{price}</span>萬有符合契約{contractNo}簽訂</>; })()}</p><p>☐ (3).　承辦人開發簽名</p><p>☐ (4).　契約現況勾選</p></div><div><p className="column-heading"><span className="section-number">11. </span><b>賣方資訊：</b>檢查是否有填寫</p><div className="seller-info-columns"><div><p>☐ (1).　委託人簽名</p><p>☐ (2).　賣方 ID</p><p>☐ (3).　賣方生日</p><p>☐ (4).　賣方地址</p><p>☐ (5).　賣方電話</p></div><div><p>☐ (1).　代理人簽名</p><p>☐ (2).　代理人 ID</p><p>☐ (3).　代理人生日</p><p>☐ (4).　代理人地址</p><p>☐ (5).　代理人電話</p></div></div></div></div>
    <div className="check-acquire"><b>12. 產權取得年份</b>_____年____月，取得原因：☐買賣　☐法拍　☐繼承　☐贈與　其他：______</div>
    <div className="deed-lines"><p><b>13. 建物權狀</b>共________張　<span className="deed-choice-mark">A</span>☐已附紙本　<span className="deed-choice-mark">B</span>☐已<span className="line-print-icon">LINE</span>助理，請找對話紀錄列印　<span className="deed-choice-mark">C</span>☐無權狀切結</p><p><b>14. 土地權狀</b>共________張　<span className="deed-choice-mark">A</span>☐已附紙本　<span className="deed-choice-mark">B</span>☐已<span className="line-print-icon">LINE</span>助理，請找對話紀錄列印　<span className="deed-choice-mark">C</span>☐無權狀切結</p></div>
    <div className="check-tail"><p><span className="section-number">15. </span><b>契變：</b>　☐進案「無」契變<br/>　　　　　　☐進案【有】契變（契變編號：____________－檢查契變上☐承辦人開發簽名　☐委託人賣方簽名）</p><section className="auth-block"><b>16. <span className="ownership-highlight">賣方產權</span>共_________人</b><div className="auth-table"><strong>所有權人</strong><strong className="rights-heading">權利範圍</strong><strong>本人親簽</strong><strong>代理人</strong><strong>授權書</strong><strong>授權書後補</strong>{[1,2,3].map(n=><><span key={'a'+n}>賣方：____________________</span><span key={'b'+n}>　</span><span key={'c'+n}>☐本人親簽</span><span key={'d'+n}>☐代理人</span><span key={'e'+n} className="authorization-copies"><i>☐正本_______張</i><i>☐影本_______張</i></span><span key={'f'+n}>☐授權書後補</span></>)}</div></section><section className="zoning-block"><div className="zoning-heading"><span className="section-number">17. </span><b>土地<span className="zoning-highlight">使用分區</span>：</b><span>(1)　☐本件是房屋不需分區</span></div><p><span>(2)</span><span>都內土地：☐進案已附　☐曾經申請請列印　☐請協助申請日期________。</span></p><p><span>(3)</span><span>都外土地：使 用 分 區 ：________________________，使用地類別：________________________。</span></p></section><p className="other-files"><span className="section-number">18. </span><b>進案其他文件：</b><i className="other-files-line" aria-hidden="true"/></p></div>
    <div className="signature-box"><span>以上檢查資訊，填寫人簽名：</span><i aria-hidden="true"/></div>
    <div className="check-strip bottom">案名：{val("案名")}　　標的物：{val("物件(完整)地址")}</div>
  </article>;
}

function ChecklistPage({ val }: { val: (...keys: string[]) => string }) { return <article className="print-page checklist-page"><div className="check-strip">案名：{val("案名")}　　標的物：{val("物件(完整)地址")}</div><h1>請開發業務填寫檢查以下資訊</h1><div className="check-price"><div><b>1.　底價：</b>寫在委託主約 P.2 特約____________萬<br/>　　　　寫在契變____________萬<br/>　　　　賣方口頭____________萬　<span>擇一</span></div><div><b>2.　%數：</b>寫在委託主約第一面______%<br/>　　　　寫在契變______%<br/>　　　　賣方口頭______%　<span>擇一</span></div></div><ol className="check-list" start={3}><li><b>中人</b>　□無，□有介紹人：____________元</li><li><b>地號謄本</b>×_____筆　□紙本已附件　□曾經調閱請列印　□未調閱，請助理協助<br/>　備註：____________________________________________</li><li><b>建號謄本</b>×_____筆　□紙本已附件　□曾經調閱請列印　□未調閱，請助理協助<br/>　備註：____________________________________________</li><li><b>地籍圖</b>　□大樓：無須調　房屋／土地（□紙本已附件　□曾經調閱請列印　□未調閱）</li><li><b>成果圖</b>　□土地：無須調　有建號（□紙本已附件　□曾經調閱請列印　□未調閱）</li><li>檢查□ 委託人（賣方）- <b>說明書 是否已簽名</b></li><li>檢查□ 委託人（賣方）- <b>個資法 是否已簽名</b></li><li><b>建物權狀</b>共____張　□已附紙本　◆已傳_____LINE 請列印　◆賣方沒給開發寫無權狀切結□已附上</li><li><b>土地權狀</b>共____張　□已附紙本　◆已傳_____LINE 請列印　◆賣方沒給開發寫無權狀切結□已附上</li></ol><div className="check-columns"><div><b>12. 委託契約：</b>檢查是否有填寫<p>□ (1).　委託日期</p><p>□ (2).　廣告開價</p><p>□ (3).　承辦人開發簽名</p><p>□ (4).　契約現況勾選</p><b>13. 檢查□勾選委託主約 P2：是否一年內取得</b></div><div><b>14. 賣方資訊：</b>檢查是否有填寫<p>□ (1).　委託人簽名</p><p>□ (2).　賣方 ID</p><p>□ (3).　賣方生日</p><p>□ (4).　賣方地址</p><p>□ (5).　賣方電話</p></div></div><div className="check-tail"><p><b>15. 契變：</b>　□進案「無」契變<br/>　　　　　　□進案【有】契變（契變編號：________－檢查契變上□承辦人開發簽名　□委託人賣方簽名）</p><p><b>16. 授權書：</b>(1)出售所有權人共_____人，本件賣方親簽<br/>　　　　　　(2)代理人：進案附上授權書（□正本共_____張／□影本共_____張）。□授權書後補<br/>　　Note：____________________________________________</p><p><b>17. 土地使用分區：</b>□本件房屋不需分區<br/>　　　　為都內土地：□進案已附　□曾經申請請列印　□本件為土地請助理申請<br/>　　　　都外土地：使用分區請填寫____________，使用地類別：____________</p><p><b>18. 進案其他文件：</b>____________________________________________</p></div><div className="signature-box"><span>以上檢查資訊，填寫人簽名：</span><i aria-hidden="true"/></div><div className="check-strip bottom">案名：{val("案名")}　　標的物：{val("物件(完整)地址")}</div></article>; }

const numericPrice = (value = "") => { const match = String(value).replace(/,/g, "").match(/\d+(?:\.\d+)?/); return match ? Number(match[0]) : Number.NaN; };
const adjustedPriceLabel = (price = "", adjusted = "") => { const original = numericPrice(price), next = numericPrice(adjusted); return Number.isFinite(original) && Number.isFinite(next) ? next < original ? "降" : next > original ? "調" : "" : ""; };
function cellValue(r: RecordItem, key: string) { if (key === "age") return ageOf(r); if (key === "bookLocation") return locationOf(r); if (key === "coverageFar") return [r.coverage, r.far].filter(Boolean).join("／"); if (key === "status") return displayStatus(r); if (key === "archived") return displayRocDate(r.archived || (isExpired(r) ? today() : "")); if (dateKeys.has(key)) return displayRocDate(r[key]); if (key === "price") { const label = adjustedPriceLabel(r.price, r.reducedPrice); return label ? `${r.price || "—"}${label}${r.reducedPrice}` : r.price || ""; } if (key === "type") return typeShort(r.type); if (key === "layout") return typeShort(r.type) === "土地" ? "土地" : layoutFull(r.layout, r.type); if (key === "contractType") return contractShort(contractFromNo(r.propertyNo) || r.contractType); return r[key] || ""; }

function AdvancedFilterModal({ value, setValue, onClose, onReset }: { value: AdvancedFilter; setValue: (next: AdvancedFilter) => void; onClose: () => void; onReset: () => void }) {
  const change = (key: string, next: string) => setValue({ ...value, [key]: next });
  const text = (key: string, label: string, placeholder = "") => <label className="filter-field"><span>{label}</span><input value={value[key] || ""} placeholder={placeholder} onChange={event => change(key, event.target.value)}/></label>;
  const dateRange = (from: string, to: string, label: string) => <div className="filter-field range-field"><span>{label}</span><div><input value={value[from] || ""} aria-label={`${label}開始`} onChange={event => change(from, event.target.value)}/><i>至</i><input value={value[to] || ""} aria-label={`${label}結束`} onChange={event => change(to, event.target.value)}/></div></div>;
  const numberRange = (from: string, to: string, label: string, unit = "") => <div className="filter-field range-field"><span>{label}</span><div><input inputMode="decimal" value={value[from] || ""} placeholder="最小" onChange={event => change(from, event.target.value)}/><i>至</i><input inputMode="decimal" value={value[to] || ""} placeholder="最大" onChange={event => change(to, event.target.value)}/>{unit && <em>{unit}</em>}</div></div>;
  const select = (key: string, label: string, options: string[]) => <label className="filter-field"><span>{label}</span><select value={value[key] || ""} onChange={event => change(key, event.target.value)}><option value="">不限</option>{options.map(option => <option key={option} value={option}>{option === "filled" ? "已填" : option === "empty" ? "未填" : option}</option>)}</select></label>;
  const choices = (key: string, label: string, options: string[]) => <div className="filter-field choice-field"><span>{label}</span><div>{options.map(option => { const shown = option === "filled" ? "已填" : option === "empty" ? "未填" : option; return <label key={option}><input type="checkbox" checked={value[key] === option} onChange={() => change(key, value[key] === option ? "" : option)}/><b>{shown}</b></label>; })}</div></div>;
  const sites: [string, string][] = [["yes319", "YES319"], ["houseinfor", "HOUSE INFOR"], ["homeWeb", "我家網"], ["platform591", "591"], ["price5168", "5168"], ["windowAd", "櫥窗"], ["led", "LED"], ["goldExposure", "黃金曝光"]];
  return <div className="modal-backdrop"><div className="modal advanced-filter-modal"><div className="modal-head"><div><span>物件搜尋</span><h2>進階篩選</h2></div><button className="close" onClick={onClose}>×</button></div><div className="advanced-filter-body">
    <section><h3>搜尋來源</h3><div className="advanced-source-choices"><label><input type="checkbox" checked={value.sourceActive === "1"} onChange={event => change("sourceActive", event.target.checked ? "1" : "")}/><b>委託中物件</b></label><label><input type="checkbox" checked={value.sourceArchive === "1"} onChange={event => change("sourceArchive", event.target.checked ? "1" : "")}/><b>封存中</b></label></div></section>
    <section><h3>基本條件</h3><div className="advanced-filter-grid">{text("propertyNo", "物件編號")}{text("caseName", "案名")}{text("address", "地址")}{choices("type", "種類", ["透天", "華廈", "大樓", "公寓", "廠房", "土地"])}{text("direction", "朝向")}{text("developer", "開發業務")}{text("zoning", "使用分區")}{text("key", "鑰匙")}{text("currentState", "現況")}{choices("parking", "車位", ["坡道", "平面", "機械", "昇降", "庭院", "平移"])}{choices("salesBook", "銷售本", ["製作", "未製作", "完成"])}{choices("photoInfo", "照片", ["filled", "empty"])}</div></section>
    <section><h3>日期</h3><div className="advanced-filter-grid dates">{dateRange("entrustStartFrom", "entrustStartTo", "委託開始")}{dateRange("entrustEndFrom", "entrustEndTo", "委託結束")}{dateRange("reportFrom", "reportTo", "進案日期")}{dateRange("updateFrom", "updateTo", "更新日期")}{dateRange("groupFrom", "groupTo", "團看日期")}{dateRange("bookFrom", "bookTo", "物件本位置日期")}{dateRange("salesFrom", "salesTo", "銷售本日期")}</div></section>
    <section><h3>價格、坪數與樓層</h3><div className="advanced-filter-grid">{numberRange("priceFrom", "priceTo", "開價（萬）", "萬")}{numberRange("ageFrom", "ageTo", "屋齡", "年")}{text("floor", "所在樓層", "例：2")}{numberRange("indoorFrom", "indoorTo", "室內坪", "坪")}{numberRange("buildingFrom", "buildingTo", "建坪", "坪")}{numberRange("landFrom", "landTo", "土地坪", "坪")}{numberRange("roadFrom", "roadTo", "臨路", "米")}{numberRange("frontageFrom", "frontageTo", "面寬", "米")}{numberRange("depthFrom", "depthTo", "深度", "米")}{text("rooms", "格局－房", "例：3")}{text("halls", "格局－廳", "例：2")}{text("baths", "格局－衛", "例：2")}</div></section>
    <section><h3>網站編號</h3><p className="filter-help">勾選「已填」或「未填」，可和其他條件一起篩選。</p><div className="advanced-filter-grid website-filter-grid">{sites.map(([key, label]) => choices(key, label, ["filled", "empty"]))}</div></section>
  </div><div className="modal-foot"><button onClick={onReset}>清除全部條件</button><button className="primary" onClick={onClose}>套用篩選</button></div></div></div>;
}

function PropertyTable({ records, columns, publicMode = false, dailyMode = false, archiveMode = false, activeLead = false, expiryAnnotation = false, showAreaGroups = false, zoom = 100, onOpenCase, onEdit, onArchive, onRestore, onRemove, onPptChange }: { records: RecordItem[]; columns: string[]; publicMode?: boolean; dailyMode?: boolean; archiveMode?: boolean; activeLead?: boolean; expiryAnnotation?: boolean; showAreaGroups?: boolean; zoom?: number; onOpenCase?: (r: RecordItem) => void; onEdit: (r: RecordItem) => void; onArchive: (r: RecordItem, status?: string) => void; onRestore: (r: RecordItem) => void; onRemove: (r: RecordItem) => void; onPptChange?: (r: RecordItem, patch: Partial<RecordItem>) => void }) {
  const [publicScrollLeft, setPublicScrollLeftState] = useState(0);
  const setPublicScrollLeft = (value: number) => setPublicScrollLeftState(value > 0 ? value + 81 : 0);
  const [hoveredPublicCase, setHoveredPublicCase] = useState("");
  const [hoveredPublicCaseTop, setHoveredPublicCaseTopState] = useState(0);
  const setHoveredPublicCaseTop = (value: number) => setHoveredPublicCaseTopState(Math.max(0, (value - 6) * zoom / 100 + 6));
  useEffect(() => {
    if (!publicMode) return;
    const rows = Array.from(document.querySelectorAll<HTMLTableRowElement>(".public-table tbody tr:not(.area-group-row)"));
    const cleanups = rows.map((row, index) => {
      const activate = () => {
        const record = records[index];
        if (!record) return;
        setHoveredPublicCase(record.caseName || record.propertyNo || "未命名案件");
        setHoveredPublicCaseTop(row.offsetTop + 6);
      };
      row.addEventListener("touchstart", activate, { passive: true });
      row.addEventListener("pointerdown", activate, { passive: true });
      return () => { row.removeEventListener("touchstart", activate); row.removeEventListener("pointerdown", activate); };
    });
    return () => cleanups.forEach(cleanup => cleanup());
  }, [publicMode, records, zoom]);
  const showPpt = !!onPptChange && !publicMode;
  const areaGroup = (record: RecordItem) => isRentalRecord(record) ? "租件" : areaCategory(record);
  const stickyCount = publicMode ? 0 : activeLead ? 7 : 4;
  const displayedRecords = publicMode ? (records.some(record => record.archived) ? sortArchivedRecords(records) : sortActiveRecords(records)) : records;
  if (publicMode) { records = displayedRecords; showAreaGroups = true; }
  const caseNameCell = (r: RecordItem, highlightCaseName = false) => {
    const rawNote = String(r.caseNameNote || "").trim();
    const restoreDate = String(r._restoredAt || r.updateDate || today()).slice(0, 10);
    const note = rawNote.includes("重新上架") ? dailyNoteWithRocYear(rawNote, restoreDate) : rawNote;
    const restoredLabel = r._restoredAt ? displayRocDate(r._restoredAt) : "";
    const archiveDate = r.archived || (isExpired(r) ? r.entrustEnd : "");
    const archiveStatus = r.archived ? archiveStatusOf(r) : "到期下架";
    const archiveLabel = `${displayRocDate(archiveDate)}${archiveStatus}${archiveStatus === "下架洽開發" && r.archiveReason ? `：${r.archiveReason}` : ""}`;
    const publicName = publicMode && chunkText(r.caseName || "—", 10).map((line, lineIndex) => <span key={`${line}-${lineIndex}`}>{line}</span>);
    if (publicMode) return <>{onOpenCase ? <button type="button" className="public-case-name history-case-link" onClick={() => onOpenCase(r)}>{publicName}</button> : <span className="public-case-name">{publicName}</span>}{note && !r.archived && <small className="case-name-note">{note}</small>}{dailyMode && r._dailyAnnotation && !note.includes(r._dailyAnnotation) && <small className="daily-case-annotation">{r._dailyAnnotation}</small>}{r.archived && <small className="public-archive-annotation">{archiveLabel}</small>}{expiryAnnotation && daysUntil(r.entrustEnd) >= 0 && daysUntil(r.entrustEnd) <= 30 && <small className="mine-expiry-annotation">提醒{displayRocDate(r.entrustEnd)}到期</small>}</>;
    const name = r.caseName || "—";
    const changedIndexes = highlightCaseName ? changedCharacterIndexes(r._previousCaseName || "", name) : new Set<number>();
    let offset = 0;
    const renderedName = chunkText(name, activeLead ? 12 : 15).map((line, lineIndex) => { const start = offset; offset += [...line].length; return <span className="case-name-line" key={`${line}-${lineIndex}`}>{[...line].map((character, index) => <span className={changedIndexes.has(start + index) ? "case-name-changed-character" : ""} key={`${start + index}-${character}`}>{character}</span>)}</span>; });
    return <span className={activeLead ? "active-case-name-cell" : ""}><button className="case-link" onClick={() => onEdit(r)}>{renderedName}</button>{note && <span className="case-name-note active-case-name-note">{note}</span>}{activeLead && restoredLabel && !note.includes("重新上架") && <span className="restore-case-annotation">{restoredLabel}</span>}{archiveMode && <small className="archive-case-annotation">{archiveLabel}</small>}</span>;
  };
  return <div className={`table-wrap ${publicMode ? "public-table" : ""} ${dailyMode ? "daily-table" : ""} ${activeLead ? "active-lead-table" : ""}`} onScroll={event => publicMode && setPublicScrollLeft(event.currentTarget.scrollLeft)}>
    {publicMode && publicScrollLeft > 80 && hoveredPublicCase && <div className="public-floating-case-name" style={{ left: publicScrollLeft + 8, top: hoveredPublicCaseTop }}>{hoveredPublicCase}</div>}
    <table style={publicMode ? { zoom: zoom / 100 } : undefined}><thead><tr>
      {columns.map((k, i) => <th key={k} className={`${i < stickyCount ? `sticky sticky-${i}` : ""} col-${k}`}><ColumnLabel column={k}/></th>)}
      {showPpt && <><th className="ppt-col">加入PPT</th><th className="ppt-type-col">PPT分類</th></>}
      {!publicMode && records.some(r => r.archived || isExpired(r) || r.status !== "委託中") && <th className="actions-col">操作</th>}
    </tr></thead><tbody>{records.map((r, recordIndex) => {
      const highlighted: string[] = activeLead ? dailyUpdateFields(r, today()) : (() => { try { return JSON.parse(r._dailyHighlight || "[]"); } catch { return []; } })();
      const isHighlighted = (key: string) => highlighted.includes(key) || (key === "caseName" && highlighted.includes("caseNameNote")) || (key === "coverageFar" && (highlighted.includes("coverage") || highlighted.includes("far")));
      return <Fragment key={r.id}>
        {showAreaGroups && (recordIndex === 0 || areaGroup(records[recordIndex - 1]) !== areaGroup(r)) && <tr className="area-group-row"><td colSpan={columns.length + (showPpt ? 2 : 0)}><span>{areaGroup(r)}</span></td></tr>}
        <tr onMouseEnter={event => { if (publicMode) { setHoveredPublicCase(r.caseName || r.propertyNo || "未命名案件"); setHoveredPublicCaseTop(event.currentTarget.offsetTop + 6); } }} onMouseLeave={() => publicMode && setHoveredPublicCase("")}>
          {columns.map((k, i) => <td key={k} className={`${i < stickyCount ? `sticky sticky-${i}` : ""} col-${k} ${dateKeys.has(k) && k !== "groupViewDate" && !(k === "coverChangeDate" && r[k] === "空白") && !validDate(r[k]) ? "date-error" : ""} ${(dailyMode || activeLead) && k !== "notes" && k !== "caseName" && isHighlighted(k) ? "daily-updated-cell" : ""}`}>{k === "caseName" ? caseNameCell(r, isHighlighted("caseName")) : k === "status" ? <span className={`status ${displayStatus(r) === "委託中" ? "live" : "off"}`}>{displayStatus(r)}</span> : <CellContent record={r} column={k} dailyMode={dailyMode} highlightNotes={isHighlighted("notes")}/>}</td>)}
          {showPpt && <><td className="ppt-col"><input type="checkbox" checked={pptIncluded(r)} onChange={e => onPptChange(r, { pptSelected: e.target.checked ? "1" : "0", pptCategory: r.pptCategory || (isCurrentPptWeek(r.reportDate) ? "本週進案" : "臨時新增") })}/></td><td className="ppt-type-col"><select value={pptCategory(r)} onChange={e => onPptChange(r, { pptCategory: e.target.value, pptSelected: "1" })}><option>本週進案</option><option>臨時新增</option></select></td></>}
          {!publicMode && (r.archived || isExpired(r) || r.status !== "委託中") && <td className="actions-col"><div className="row-actions"><button onClick={() => onRestore(r)}>恢復</button><button className="danger" onClick={() => onRemove(r)}>刪除</button></div></td>}
        </tr>
      </Fragment>;
    })}</tbody></table>
  </div>;
}

function ColumnLabel({ column }: { column: string }) {
  if (column === "dailyHide") return null;
  if (column === "price") return <>總價<small>（萬）</small></>;
  if (column === "coverageFar") return <>建蔽率<br/>容積率</>;
  if (column === "reportDate") return <>進案報件<br/>日期</>;
  if (column === "entrustPeriod") return <>委託開始<br/>委託結束</>;
  if (column === "bookLocation") return <>物件本<br/>位置</>;
  if (column === "zoning") return <>使用<br/>分區</>;
  if (column === "managementFee") return <>管理費</>;
  if (column === "road") return <>臨路</>;
  if (column === "frontage") return <>面寬</>;
  if (column === "depth") return <>深度</>;
  if (column === "houseinfor") return <>HOUSE<br/>INFOR</>;
  if (column === "windowAd") return <>櫥窗廣告<small>（只上專簽）</small></>;
  if (column === "led") return <>LED<small>（只上專簽）</small></>;
  if (column === "price5168") return <>5168<br/>實價網</>;
  if (column === "coverage") return <>建蔽率</>;
  if (column === "far") return <>容積率</>;
  if (column === "coverageFar") return <>建蔽率<br/>容積率</>;
  return <>{labels[column]}</>;
}

function CellContent({ record: r, column: k, dailyMode = false, highlightNotes = false }: { record: RecordItem; column: string; dailyMode?: boolean; highlightNotes?: boolean }) {
  if (k === "type") return <>{typeShort(r.type) || "—"}</>;
  if (k === "direction") return <>{directionShort(r.direction) || "—"}</>;
  if (k === "dailyHide") return r._dailyHideKey ? <button className="daily-hide-button" type="button" title="不顯示於前台每日物件動態" onClick={() => window.dispatchEvent(new CustomEvent("hide-daily-item", { detail: r._dailyHideKey }))}>刪</button> : null;
  if (k === "propertyNo" && r._dailyHideKey) return <span className="daily-property-number"><button type="button" title="不顯示於前台每日物件動態" onClick={() => window.dispatchEvent(new CustomEvent("hide-daily-item", { detail: r._dailyHideKey }))}>刪</button><span>{r.propertyNo || "—"}</span></span>;
  if (k === "propertyNo" && r._showEntrustEndInPropertyNo === "1") { const remaining = daysUntil(r.entrustEnd); const expiring = remaining >= 0 && remaining <= 30; return <span className="mine-property-number"><b>{r.propertyNo || "—"}</b><small className={expiring ? "expiring" : ""}>{displayRocDate(r.entrustEnd) || "—"}到期</small></span>; }
  if (k === "area") { const district = districtFromAddress(r.address) || String(r.area || "").trim(); const lineSize = Array.from(district).length === 4 ? 2 : 4; return <span className="area-lines">{chunkText(district, lineSize).map((line, index) => <span key={`${line}-${index}`}>{line}</span>)}</span>; }
  if (k === "housingRemoval") return r.housingDownDate ? <small className="archive-down-note">{displayRocDate(r.housingDownDate)}下架</small> : <span className="archive-down-pending">待下架</span>;
  if (k === "entrustPeriod") return <span className="two-line-value entrust-period-value"><span>{displayRocDate(r.entrustStart) || "—"}</span><span>{displayRocDate(r.entrustEnd) || "—"}</span></span>;
  if (["platform591", "price5168", "goldExposure", "yes319", "houseinfor", "homeWeb", "windowAd", "led"].includes(k)) {
    if (r[`${k}None`] === "1") return <>無</>;
    const website = websiteCellDisplay(r, k);
    return <span className="two-line-value website-list-value"><span>{website.value}</span>{website.notes.map((note, index) => <small className={note.includes("下架") ? "website-inline-note archive-down-note" : "website-inline-note"} key={`${note}-${index}`}>{note}</small>)}</span>;
  }
  if (k === "salesBook") return <span className="two-line-value archive-field-value"><span>{displayRocDate(r.salesBookDate || "") || "—"}</span>{(r.salesBookDate || r.salesBook) && <small>{String(r.salesBook || "").includes("更新") ? "更新" : "製作"}</small>}{r.salesBookDownDate && <small className="archive-down-note">{displayRocDate(r.salesBookDownDate)}下架</small>}</span>;
  if (k === "updateDate") return <>{displayRocDate(r.updateDate) || "—"}</>;
  if (k === "key") { const value = String(r.key || "").trim(); const landNoKey = value.match(/^土地\s*[（(]\s*無鑰匙\s*[）)]$/); if (landNoKey) return <span className="two-line-value land-no-key"><span>土地</span><small>（無鑰匙）</small></span>; const lines = chunkText(value, 5); const keyLength = Array.from(value).length; const sizeClass = keyLength > 10 ? " key-text-long" : keyLength > 5 ? " key-text-medium" : ""; return lines.length ? <span className={`floor-lines key-cell-value${sizeClass}`}>{lines.map((line, index) => <span key={`${line}-${index}`}>{line}</span>)}</span> : <>—</>; }
  if (k === "entrustEnd") { const remaining = daysUntil(r.entrustEnd); return <span className="two-line-value"><span className={remaining >= 0 && remaining <= 30 ? "expiry-date-text" : ""}>{displayRocDate(r.entrustEnd) || "—"}</span>{r.contractChangeNo && <small className="contract-change-number">{r.contractChangeNo}</small>}</span>; }
  if (k === "developer") { const names = developerNameLines(r.developer, developerPersonnelForDisplay); return names.length ? <span className="floor-lines developer-cell-value">{names.map((name, index) => <span key={`${name}-${index}`}>{name}</span>)}</span> : <>—</>; }
  if (k === "price") { const price = String(r.price || "").replace(/\s*萬(?:元)?\s*/g, "").trim(); const adjusted = String(r.reducedPrice || "").replace(/\s*萬(?:元)?\s*/g, "").trim(); const label = adjustedPriceLabel(price, adjusted); const dailyFields: string[] = (() => { try { return JSON.parse(r._dailyHighlight || "[]"); } catch { return []; } })(); return <span className="two-line-value"><b className={dailyFields.includes("price") ? "daily-price-original-updated" : ""}>{price || "—"}</b>{label && <span className={`price-reduction${dailyFields.includes("reducedPrice") ? " daily-price-reduction-updated" : ""}`}>{label}{adjusted}</span>}</span>; }
  if (k === "floor") { const titleFloor = String(r.titleFloor || "").trim(); const currentFloor = String(r.currentFloor || "").trim(); if (!titleFloor && !currentFloor) return <></>; const invalidFloorParts = String(r.floor || "").split(/[／/]/).map(value => value.replace(/\s/g, "").toUpperCase()).filter(Boolean); if (invalidFloorParts.length && invalidFloorParts.every(value => ["土地", "建地", "無", "0T", "農地", "遊樂區"].includes(value))) return <></>; const floor = floorShortFixed(r.floor); const parts = floor.match(/^(\d+T)(\/.*增建)$/); return parts ? <span className="two-line-value"><span>{parts[1]}</span><small>{parts[2]}</small></span> : <>{floor || "—"}</>; }
  if (k === "layout") return <>{layoutShort(r.layout, r.type) || "—"}</>;
  if (k === "parking") {
    if (typeShort(r.type) === "土地" || /^(?:LG|LA)/i.test(String(r.propertyNo || ""))) return <></>;
    const ownership = String(r.parkingOwnership || "").trim();
    if (ownership === "無車位" || /無車位/.test(String(r.parking || ""))) return <>無車位</>;
    const combined = String(r.parking || "");
    const method = String(r.parkingMethod || r.parkingType || "").trim() || ["坡道/平面", "坡道/機械", "昇降/平面", "昇降/機械", "獨立車庫", "庭院", "車庫", "平移/機械"].find(value => combined.includes(value)) || "";
    const methodShort: Record<string, string> = { "坡道/平面": "坡平", "坡道/機械": "坡機", "昇降/平面": "昇平", "昇降/機械": "昇機", "獨立車庫": "車庫", "庭院": "庭院", "車庫": "車庫", "平移/機械": "平機" };
    const shortType = methodShort[method] || method;
    const parkingNo = String(r.parkingNo || "").trim().replace(/號$/g, "");
    if (!shortType && !parkingNo) return <>{parkingShort(combined) || "—"}</>;
    return <span className="two-line-value parking-list-value"><span>{shortType || "—"}</span>{parkingNo && <small>{parkingNo}</small>}</span>;
  }
  if (k === "indoorPing") return <>{String(r.registryIndoorPing || r.indoorPing || "").replace(/\s*坪\s*$/, "").trim() || "—"}</>;
  if (["buildingPing", "landPing"].includes(k)) return <>{String(r[k] || "").replace(/\s*坪\s*$/, "").trim() || "—"}</>;
  if (k === "zoning") { const chars = Array.from(r.zoning || ""); const lines = Array.from({ length: Math.ceil(chars.length / 4) }, (_, index) => chars.slice(index * 4, index * 4 + 4).join("")); return lines.length ? <span className="floor-lines zoning-lines">{lines.map((line, index) => <span key={`${line}-${index}`}>{line}</span>)}</span> : <>—</>; }
  if (k === "coverageFar") { const pairs = String(r.coverageCombined || "").split(/[、,，\n]+/).map(value => value.trim()).filter(value => /^\d+(?:\.\d+)?[\/／]\d+(?:\.\d+)?$/.test(value)); return pairs.length > 1 ? <span className="coverage-far-value coverage-pair-value">{pairs.map((pair, index) => <span key={`${pair}-${index}`}>{pair.replace("／", "/")}</span>)}</span> : <span className="coverage-far-value"><span>{r.coverage ? `${r.coverage.replace(/\s*%\s*$/, "")}%` : "—"}</span><span>{r.far ? `${r.far.replace(/\s*%\s*$/, "")}%` : "—"}</span></span>; }
  if (k === "age") { const text = ageOf(r); const parts = text.match(/^(.*?建)（(.*)）$/); return parts ? <span className="two-line-value"><b>{parts[1]}</b><small>（{parts[2]}）</small></span> : <>{text || "—"}</>; }
  if (k === "bookLocation") { const rocDate = displayRocDate(r.bookLocationDate || ""); const shortDate = rocDate ? rocDate.split("/").slice(-2).join("/") : ""; const location = r.bookLocationType || ""; return <span className="book-location-value"><b>{shortDate || "—"}{location || ""}</b>{!isCommissioned(r) && r.bookDownDate && <small className="archive-down-note">{displayRocDate(r.bookDownDate)}下架</small>}</span>; }
  if (k === "road") { const values = String(r.road || "").match(/\d+(?:\.\d+)?/g) || []; return values.length ? <span className="floor-lines road-lines">{values.map((value, index) => <span className="measure-number" key={`${value}-${index}`}>{value}</span>)}<small>米</small></span> : <>—</>; }
  if (["frontage", "depth"].includes(k)) { const measure = String(r[k] || "").replace(/\s*米\s*$/, "").trim(); const isHouseZero = typeShort(r.type) !== "土地" && /^(?:0|0\.0+)$/.test(measure); const values = measure.match(/\d+(?:\.\d+)?/g) || []; return isHouseZero ? <>-</> : values.length ? <span className="two-line-value measure-value">{values.map((value, index) => <span className="measure-number" key={`${value}-${index}`}>{value}</span>)}<small>米</small></span> : measure ? <>{measure}</> : <>—</>; }
  if (["coverage", "far"].includes(k)) return r[k] ? <span className="two-line-value"><b>{r[k].replace(/\s*%\s*$/, "")}</b><small>%</small></span> : <>—</>;
  if (k === "managementFee") {
    const rawFee = String(r.managementFee || "").trim();
    const fee = rawFee.replace(/元/g, "").trim();
    if (!fee) return <>—</>;
    if (/^無(?:\$?0(?:\.0+)?)?(?:\s*[\/／]\s*月)?$/.test(fee) || /^\$?0(?:\.0+)?(?:\s*[\/／]\s*月)?$/.test(fee)) return <>無$0</>;
    if (/[\/／]\s*(?:年|月)$/.test(fee)) return <>{fee.replace(/／/g, "/")}</>;
    return <>{`${fee}/月`}</>;
  }
  if (k === "notes") {
    const segments = displayNoteSegments(r.notes || "");
    const storedLatestSegments: string[] = (() => { try { return JSON.parse(r._latestNoteSegments || "[]"); } catch { return []; } })();
    const storedLatestFragments: string[] = (() => { try { return JSON.parse(r._latestNoteFragments || "[]"); } catch { return []; } })();
    const lastModifiedDate = String(r.lastModifiedAt || "").slice(0, 10);
    // V530 前的舊紅字照常保留；自 115/11/6 起，只有按「儲存並發布每日動態」才顯示紅字。
    const showPublishedHighlight = !dailyMode || highlightNotes;
    const latestSegments = showPublishedHighlight && (r._latestNoteSegmentsPublishedAt || !lastModifiedDate || lastModifiedDate < "2026-11-06") ? storedLatestSegments : [];
    // V531 曾把「缺.../原備註」整段判成新增內容；沒有片段紀錄時，只取前方新增的缺件文字。
    const inferredMissingFragment = !storedLatestFragments.length && latestSegments.includes(String(r.notes || "")) ? String(r.notes || "").match(/^缺[^/／]*[/／]/)?.[0] || "" : "";
    const latestFragments = showPublishedHighlight ? [...storedLatestFragments, inferredMissingFragment].filter(Boolean) : [];
    const highlightParts = (segment: string) => {
      if (!latestFragments.length) return segment;
      const pattern = latestFragments.map(fragment => fragment.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).sort((a, b) => b.length - a.length).join("|");
      return segment.split(new RegExp(`(${pattern})`, "g")).filter(Boolean).map((part, index) => latestFragments.includes(part) ? <span className="notes-latest-fragment" key={`${part}-${index}`}>{part}</span> : <Fragment key={`${part}-${index}`}>{part}</Fragment>);
    };
    return segments.length ? <span className="notes-display notes-segments">{segments.map((segment, index) => <span className={!latestFragments.length && latestSegments.includes(segment) ? "notes-middleman-note" : "notes-standard-note"} key={`${segment}-${index}`}>{highlightParts(segment)}</span>)}</span> : <>—</>;
  }
  return <>{cellValue(r, k) || "—"}</>;
}

function PropertyBookReview({ records, settings, openRequest, submit, openRecord, visible }: { records: RecordItem[]; settings: Settings; openRequest: number; submit: (reviews: Array<{ record: RecordItem; status: string }>) => void; openRecord: (record: RecordItem) => void; visible: boolean }) {
  const cycleStart = normalizeDateInput(settings.bookReviewCurrentDate || "") || "2026-07-30";
  const nextCheckDate = normalizeDateInput(settings.bookReviewNextDate || "") || "2026-09-30";
  const reviewCycle = today() >= cycleStart ? `book-${cycleStart}` : "";
  // 一輪物件本確認只需完成一次；確認日在本次起始日之後（例如 8/10 完成 7/30 這輪）即不再列入。
  const dueRecords = reviewCycle ? records.filter(record => {
    const confirmedDate = normalizeDateInput(record._bookReviewAt || record.bookLocationDate || "");
    return isActiveCommission(record) && (!confirmedDate || confirmedDate < cycleStart);
  }) : [];
  const [reviewOpen, setReviewOpen] = useState(false); const [reviewVisible, setReviewVisible] = useState(true); const [values, setValues] = useState<Record<string, string>>({}); const [scannerOpen, setScannerOpen] = useState(false); const [scannedId, setScannedId] = useState(""); const [scannedIds, setScannedIds] = useState<string[]>([]); const [scanMessage, setScanMessage] = useState(""); const [archivedScanRecord, setArchivedScanRecord] = useState<RecordItem | null>(null); const videoRef = useRef<HTMLVideoElement | null>(null); const streamRef = useRef<MediaStream | null>(null); const scannedSetRef = useRef<Set<string>>(new Set());
  useEffect(() => { if (openRequest > 0) { setReviewVisible(true); setReviewOpen(true); } }, [openRequest]);
  const reportMobileResult = (id: number | undefined, ok: boolean, message: string) => { if (!id) return; void fetch("http://localhost:8765/api/mobile-qr-result", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ id, ok, message }) }).catch(() => {}); };
  const locateCode = (raw: string, mobileEventId?: number) => { const clean = String(raw || "").trim(); const record = records.find(item => clean.includes(item.propertyNo) || (item.address && clean.includes(item.address)) || (item.caseName && clean.includes(item.caseName))); if (!record) { const message = `刷到的 QR Code 不在目前物件本：${clean || "未讀到內容"}`; setScanMessage(`警示：${message}`); reportMobileResult(mobileEventId, false, message); alert(`警示：${message}`); return; } if (scannedSetRef.current.has(record.id)) { const message = `${record.propertyNo} 已掃描，請刷下一件`; setScanMessage(message); reportMobileResult(mobileEventId, false, message); return; } if (!isActiveCommission(record)) { const message = `${record.propertyNo}「${record.caseName || "未命名案件"}」已${displayStatus(record) || "下架"}`; scannedSetRef.current.add(record.id); setScannerOpen(false); setReviewOpen(true); setArchivedScanRecord(record); setScanMessage(`通知：${message}。`); reportMobileResult(mobileEventId, false, message); return; } scannedSetRef.current.add(record.id); setScannedId(record.id); setScannedIds(previous => [...previous, record.id]); setScanMessage(`委託中物件，完成，下一件：${record.propertyNo}`); reportMobileResult(mobileEventId, true, "委託中物件，完成，下一件"); submit([{ record, status: record.bookLocationType || "架上" }]); };
  const decodeWithJsQR = (source: CanvasImageSource, width: number, height: number) => { const canvas = document.createElement("canvas"); canvas.width = width; canvas.height = height; const context = canvas.getContext("2d", { willReadFrequently: true }); if (!context) return ""; context.drawImage(source, 0, 0, width, height); const image = context.getImageData(0, 0, width, height); return jsQR(image.data, width, height, { inversionAttempts: "attemptBoth" })?.data || ""; };
  const decodeImage = async (file?: File) => { if (!file) return; try { const bitmap = await createImageBitmap(file); const Detector = (window as any).BarcodeDetector; let raw = ""; if (Detector) { const codes = await new Detector({ formats: ["qr_code"] }).detect(bitmap); raw = codes[0]?.rawValue || ""; } if (!raw) raw = decodeWithJsQR(bitmap, bitmap.width, bitmap.height); bitmap.close(); if (!raw) return alert("圖片中沒有辨識到QR Code，請換一張較清楚的照片"); locateCode(raw); } catch { alert("QR Code圖片讀取失敗，請換一張較清楚的照片"); } };
  // 手機掃描頁在區網服務（8765/8766），但總表可從 GitHub Pages 開啟；
  // 因此桌面總表固定向本機掃描服務讀取，掃描後才能即時寫回目前的總表資料。
  useEffect(() => { let stopped = false; const endpoint = "http://localhost:8765/api/mobile-qr"; const poll = async () => { try { const response = await fetch(endpoint, { cache: "no-store" }); if (!response.ok) return; const data = await response.json(); if (!stopped) (data.events || []).forEach((event: { id?: number; code?: string }) => event.code && locateCode(event.code, event.id)); } catch {} }; poll(); const timer = window.setInterval(poll, 900); return () => { stopped = true; clearInterval(timer); }; }, [records.map(record => `${record.id}:${record._bookReviewAt || ""}`).join("|")]);
  useEffect(() => { if (!scannerOpen) { streamRef.current?.getTracks().forEach(track => track.stop()); streamRef.current = null; return; } let stopped = false, timer = 0; const start = async () => { const Detector = (window as any).BarcodeDetector; try { const stream = await navigator.mediaDevices.getUserMedia({ video: { facingMode: "environment" } }); streamRef.current = stream; if (!videoRef.current) return; videoRef.current.srcObject = stream; await videoRef.current.play(); const detector = Detector ? new Detector({ formats: ["qr_code"] }) : null; timer = window.setInterval(async () => { if (stopped || !videoRef.current || videoRef.current.readyState < 2) return; let raw = ""; if (detector) { const codes = await detector.detect(videoRef.current); raw = codes[0]?.rawValue || ""; } if (!raw) raw = decodeWithJsQR(videoRef.current, videoRef.current.videoWidth, videoRef.current.videoHeight); if (raw) locateCode(raw); }, 500); } catch { alert("無法開啟相機，請允許相機權限或改用上傳QR圖片"); setScannerOpen(false); } }; start(); return () => { stopped = true; if (timer) clearInterval(timer); streamRef.current?.getTracks().forEach(track => track.stop()); streamRef.current = null; }; }, [scannerOpen]);
  useEffect(() => { const close = (event: KeyboardEvent) => { if (event.key !== "Escape" || !reviewVisible) return; event.stopImmediatePropagation(); if (scannerOpen) setScannerOpen(false); else setReviewVisible(false); }; window.addEventListener("keydown", close, true); return () => window.removeEventListener("keydown", close, true); }, [reviewVisible, scannerOpen]);
  // 全數完成時按鈕與視窗都隱藏；下一輪日期到或有新待確認物件時才再次顯示。
  if (!visible || !reviewVisible || !dueRecords.length) return null;
  const statusOf = (record: RecordItem) => record.bookLocationType || "架上";
  const bookAreaOrder = ["北區", "東區", "中西區", "南區", "永康區", "安平區", "仁德區", "安南區", "其他區", "外縣市"];
  const groupedDueRecords = bookAreaOrder.map(area => ({ area, items: dueRecords.filter(record => areaCategory(record) === area) })).filter(group => group.items.length);
  return <div className="modal-backdrop book-review-reminder-backdrop"><section className={`book-review-panel ${reviewOpen ? "book-review-open" : "book-review-collapsed"}`}><div className="book-review-head" role="button" tabIndex={0} onClick={() => setReviewOpen(open => !open)} onKeyDown={event => (event.key === "Enter" || event.key === " ") && setReviewOpen(open => !open)}><div className="book-review-title"><b>物件本確認</b><span>本次確認：{displayRocDate(cycleStart)}　下次確認：{displayRocDate(nextCheckDate)}</span></div><div className="book-review-actions" onClick={event => event.stopPropagation()} onKeyDown={event => event.stopPropagation()}><strong>{dueRecords.length} 筆待確認</strong>{reviewOpen && <><button onClick={() => { setScanMessage(""); setArchivedScanRecord(null); setScannerOpen(true); }}>掃描QR Code</button><label className="file-button">上傳QR圖片<input type="file" accept="image/*" capture="environment" onChange={event => { decodeImage(event.target.files?.[0]); event.target.value = ""; }}/></label></>}<button className="close book-review-close" title="關閉" onClick={() => setReviewVisible(false)}>×</button></div></div>{reviewOpen && <>{archivedScanRecord && <div className="book-archived-scan-notice"><span>{archivedScanRecord.propertyNo}「{archivedScanRecord.caseName || "未命名案件"}」已{archivedScanRecord.status || "下架"}</span><button type="button" onClick={() => { setReviewVisible(false); openRecord(archivedScanRecord); }}>開啟案件編輯</button><button type="button" onClick={() => setArchivedScanRecord(null)}>留在掃描</button></div>}<div className="book-review-list">{groupedDueRecords.map(group => <Fragment key={group.area}><div className="book-review-area"><span>{group.area}</span><small>{group.items.length}筆</small></div>{group.items.map(record => <div id={`book-review-${record.id}`} className="book-review-row" key={record.id}><div><b>{record.caseName || record.propertyNo}</b><small className="book-record-line"><span>{record.propertyNo}</span><span>{record.address || "未填地址"}</span><span>開發：{record.developer || "未填寫"}</span></small></div><div className="book-review-side"><small className="book-current-note">{displayRocDate(record.bookLocationDate || "") || "未填日期"}　{record.bookLocationType || "未填位置"}</small><div className="book-review-confirm"><strong className="book-scan-status">待確認</strong><button type="button" onClick={() => submit([{ record, status: statusOf(record) }])}>今日確認</button></div></div></div>)}</Fragment>)}</div><div className="book-review-foot"><span>本次已掃描 {scannedIds.length} 筆</span></div></>}{scannerOpen && <div className="qr-scanner-backdrop"><div className="qr-scanner-modal"><div><b>連續掃描物件QR Code</b><button className="close" onClick={() => setScannerOpen(false)}>×</button></div><video ref={videoRef} playsInline muted/><strong className="qr-scan-count">已掃描 {scannedIds.length} 筆</strong><p>{scanMessage || "將QR Code放在畫面中央，掃完一件可直接刷下一件。"}</p><button className="primary qr-scan-done" onClick={() => setScannerOpen(false)}>掃描完成</button></div></div>}</section></div>;
}

function MonthlyConfirmationProgress({ records, people, lastLogins, close }: { records: RecordItem[]; people: Person[]; lastLogins: Record<string, string>; close: () => void }) {
  type ProgressSortKey = "person" | "total" | "completed" | "pending" | "lastLogin" | "latest" | "status";
  const [sort, setSort] = useState<{ key: ProgressSortKey; direction: "asc" | "desc" }>({ key: "pending", direction: "desc" });
  const activePeople = people.filter(person => person.status === "在職" && person.role !== "秘書");
  const progress = activePeople.map(person => {
    const personRecords = records.filter(record => nameMatches(record.developer, person.name));
    const batchReports = personRecords.flatMap(record => Object.values(monthlyReportsOf(record._monthlyReports)) as any[]).filter(report => report.personId === person.id && report.cycleMode === "batch-v1" && report.reportedAt).sort((a, b) => String(b.reportedAt).localeCompare(String(a.reportedAt)));
    const latestBatchDate = String(batchReports[0]?.reportedAt || "").slice(0, 10);
    const batchDue = !!latestBatchDate && Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${latestBatchDate}T00:00:00`)) / 86400000) >= 45;
    const legacyAssigned = personRecords.filter(record => {
      const date = normalizeDateInput(record.reportDate || "");
      return !!date && Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${date}T00:00:00`)) / 86400000) >= 30;
    });
    const assigned = latestBatchDate ? personRecords : legacyAssigned;
    const reportOf = (record: RecordItem) => (Object.values(monthlyReportsOf(record._monthlyReports)) as any[]).filter(report => report.personId === person.id).sort((a, b) => String(b.reportedAt || "").localeCompare(String(a.reportedAt || "")))[0];
    const dueFollowUps = assigned.filter(record => { const report = reportOf(record); return report?.status === "待確認" && String(report.dueDate || "") <= today(); });
    const pending = latestBatchDate ? (batchDue ? assigned : dueFollowUps) : assigned.filter(record => { const report = reportOf(record); if (!report) return true; if (report.status === "待確認") return String(report.dueDate || "") <= today(); const date = String(report.reportedAt || "").slice(0, 10); return !date || Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${date}T00:00:00`)) / 86400000) >= 45; });
    const latest = assigned.map(reportOf).filter(Boolean).sort((a, b) => String(b.reportedAt || "").localeCompare(String(a.reportedAt || "")))[0];
    return { person, total: assigned.length, pending: pending.length, completed: Math.max(0, assigned.length - pending.length), latest: latest?.reportedAt || "", lastLogin: lastLogins[person.id] || "" };
  });
  const sortValue = (item: typeof progress[number], key: ProgressSortKey) => key === "person" ? item.person.name : key === "status" ? (item.pending ? "尚未完成" : "全數完成") : key === "lastLogin" || key === "latest" ? (item[key] ? new Date(item[key]).getTime() : 0) : item[key];
  const sortedProgress = [...progress].sort((a, b) => { const av = sortValue(a, sort.key), bv = sortValue(b, sort.key); const compared = typeof av === "number" && typeof bv === "number" ? av - bv : String(av).localeCompare(String(bv), "zh-TW"); return sort.direction === "asc" ? compared : -compared; });
  const sortBy = (key: ProgressSortKey) => setSort(current => current.key === key ? { key, direction: current.direction === "asc" ? "desc" : "asc" } : { key, direction: "asc" });
  const heading = (key: ProgressSortKey, label: string) => <button type="button" className={sort.key === key ? "selected" : ""} onClick={() => sortBy(key)}>{label}<small>{sort.key === key ? (sort.direction === "asc" ? "▲" : "▼") : "↕"}</small></button>;
  const printProgress = () => {
    const printStyle = document.createElement("style");
    printStyle.id = "monthly-progress-print-page";
    printStyle.textContent = "@page{size:A4 landscape;margin:5mm}";
    document.head.appendChild(printStyle);
    document.body.classList.add("printing-monthly-progress");
    const cleanup = () => { document.body.classList.remove("printing-monthly-progress"); printStyle.remove(); };
    window.addEventListener("afterprint", cleanup, { once: true });
    window.print();
    window.setTimeout(cleanup, 1500);
  };
  return <div className="modal-backdrop monthly-progress-backdrop"><section className="monthly-progress-modal"><header><div><b>45天確認進度</b><span>查看業務進入前台與回報進度；點選標題可排序</span></div><button className="close" onClick={close}>×</button></header><div className="monthly-progress-list"><div className="monthly-progress-row monthly-progress-labels">{heading("person", "業務")}{heading("total", "應確認")}{heading("completed", "已完成")}{heading("pending", "尚未回報")}{heading("lastLogin", "最後進入前台")}{heading("latest", "最後回報")}{heading("status", "狀態")}</div>{sortedProgress.map(item => <div className={`monthly-progress-row ${item.pending ? "has-pending" : "is-complete"}`} key={item.person.id}><strong>{item.person.name}</strong><span>{item.total} 件</span><span>{item.completed} 件</span><span>{item.pending} 件</span><span>{item.lastLogin ? new Date(item.lastLogin).toLocaleString("zh-TW") : "尚無進入紀錄"}</span><span>{item.latest ? new Date(item.latest).toLocaleString("zh-TW") : "尚無回報"}</span><em>{item.pending ? "尚未完成" : "全數完成"}</em></div>)}{!progress.length && <p className="monthly-progress-empty">尚未設定在職業務人員。</p>}</div><footer><button type="button" onClick={printProgress}>列印</button><button className="primary" onClick={close}>關閉</button></footer></section></div>;
}

function BusinessReportInbox({ records, resolve, changeReport, archive }: { records: RecordItem[]; resolve: (record: RecordItem, reportKey: string, keepActive?: boolean) => void; changeReport: (record: RecordItem, reportKey: string, status: string, reason?: string) => void; archive: (record: RecordItem, status: string, reason?: string) => void }) {
  const [developerFilter, setDeveloperFilter] = useState("");
  const items = records.filter(isActiveCommission).flatMap(record => {
    const reports = monthlyReportsOf(record._monthlyReports);
    return Object.entries(reports).map(([key, report]) => ({ record, key, report })).filter(item => item.report?.status && !item.report.adminHandledAt);
  }).sort((a, b) => String(b.report.reportedAt || "").localeCompare(String(a.report.reportedAt || "")));
  if (!items.length) return null;
  const developers = Array.from(new Set(items.flatMap(item => developerNameLines(item.record.developer))));
  const shownItems = developerFilter ? items.filter(item => developerNameLines(item.record.developer).includes(developerFilter)) : items;
  const action = (item: { record: RecordItem; key: string; report: any }) => {
    if (item.report.status === "售出下架") return <button type="button" className="primary" onClick={() => { if (confirm(`確定將「${item.record.caseName || item.record.propertyNo}」售出下架？`)) archive(item.record, "售出下架"); }}>確認售出下架</button>;
    if (item.report.status === "下架洽開發") return <button type="button" className="primary" onClick={() => { if (confirm(`確定將「${item.record.caseName || item.record.propertyNo}」下架？\n原因：${item.report.reason || "未填"}`)) archive(item.record, "下架洽開發", item.report.reason || ""); }}>確認下架</button>;
    if (item.report.status === "請跟開發業務2確認") return <small className="business-report-wait">等待另一位開發確認委託中</small>;
    return <button onClick={() => void resolve(item.record, item.key, true)}>確認完成</button>;
  };
  return <section className="business-report-inbox"><header><div><div className="business-report-title-row"><b>業務回報待處理</b><div className="business-report-developer-filter">{developers.map(name => <button key={name} className={developerFilter === name ? "selected" : ""} onClick={() => setDeveloperFilter(current => current === name ? "" : name)}>#{name}</button>)}</div></div><span>業務回傳後，可先變更回報狀況，再完成下架或確認作業</span></div><strong>{shownItems.length}{developerFilter ? `／${items.length}` : ""} 筆</strong></header><div className="business-report-list">{shownItems.map(item => <article key={`${item.record.id}-${item.key}`}><div className="business-report-case"><div className="business-report-case-title"><b>{item.record.propertyNo || "—"}　{item.record.caseName || "未命名案件"}</b><small>開發：{developerFullNameText(item.record.developer) || "未填"}</small></div><small className="business-report-address">地址：{item.record.address || "未填地址"}</small><div className="business-report-action-row"><span>回報：<em>{item.report.status}</em>{item.report.reason ? `　原因：${item.report.reason}` : ""}</span><div className="business-report-action-meta"><small className="business-report-person">{item.report.personName || "業務人員"}　{new Date(item.report.reportedAt || Date.now()).toLocaleString("zh-TW")}</small><select className="business-report-status-select" aria-label="變更回報狀況" value={item.report.status} onChange={event => { const status = event.target.value; const reason = status === "下架洽開發" ? window.prompt("請輸入下架原因", item.report.reason || "") : ""; if (status === "下架洽開發" && reason === null) return; if (status === "下架洽開發" && !reason?.trim()) return alert("下架洽開發必須填寫原因"); changeReport(item.record, item.key, status, reason || ""); }}><option>委託中</option><option>售出下架</option><option>下架洽開發</option><option>待確認</option><option>請跟開發業務2確認</option></select>{action(item)}</div></div>{item.report.status === "待確認" && item.report.dueDate && <i>下次確認：{displayRocDate(item.report.dueDate)}</i>}</div></article>)}</div></section>;
}

function MonthlyPropertyReport({ records, person, submit, holdUntil }: { records: RecordItem[]; person: Person; submit: (entries: Array<{ record: RecordItem; status: string; reason: string }>) => Promise<boolean>; holdUntil: number }) {
  const [choices, setChoices] = useState<Record<string, string>>({}); const [reasons, setReasons] = useState<Record<string, string>>({}); const [missingChoices, setMissingChoices] = useState<string[]>([]); const [pendingChoiceChange, setPendingChoiceChange] = useState<{ recordId: string; caseName: string; from: string; to: string } | null>(null); const [now, setNow] = useState(Date.now()); const firstConfirmationDate = "2026-07-30";
  const reportOf = (record: RecordItem) => (Object.values(monthlyReportsOf(record._monthlyReports)) as any[]).filter(report => report.personId === person.id).sort((a, b) => String(b.reportedAt || "").localeCompare(String(a.reportedAt || "")))[0];
  const oldEnoughRecords = records.filter(record => { const date = normalizeDateInput(record.reportDate || ""); return !!date && Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${date}T00:00:00`)) / 86400000) >= 30; });
  const batchCycleReports = records.flatMap(record => Object.values(monthlyReportsOf(record._monthlyReports)) as any[]).filter(report => report.personId === person.id && report.cycleMode === "batch-v1" && report.reportedAt).sort((a, b) => String(b.reportedAt).localeCompare(String(a.reportedAt)));
  const latestBatchCycleDate = String(batchCycleReports[0]?.reportedAt || "").slice(0, 10);
  const batchCycleDue = !!latestBatchCycleDate && Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${latestBatchCycleDate}T00:00:00`)) / 86400000) >= 45;
  const dueFollowUpRecords = records.filter(record => { const report = reportOf(record); return report?.status === "待確認" && String(report.dueDate || "") <= today(); });
  // 舊制維持到人員下一次送出；送出後改為整批週期，45天內的新案件留到下一輪一起確認。
  const eligibleRecords = latestBatchCycleDate ? (batchCycleDue ? records : dueFollowUpRecords) : oldEnoughRecords.filter(record => { const report = reportOf(record); if (!report) return true; if (report.status === "待確認") return report.dueDate <= today(); const lastDate = String(report.reportedAt || "").slice(0, 10); return !lastDate || Math.floor((Date.parse(`${today()}T00:00:00`) - Date.parse(`${lastDate}T00:00:00`)) / 86400000) >= 45; });
  const overdue = eligibleRecords.filter(record => { const report = reportOf(record); return report?.status === "待確認" && report.dueDate <= today(); });
  useEffect(() => { if (overdue.length) setTimeout(() => alert(`有 ${overdue.length} 筆待確認物件已到期，請重新確認`), 100); }, [overdue.map(record => record.id).join("|")]);
  const reportOptions = ["委託中", "請跟開發業務2確認", "售出下架", "下架洽開發", "待確認"];
  useEffect(() => { if (!holdUntil || holdUntil <= now) return; const timer = window.setInterval(() => setNow(Date.now()), 250); return () => window.clearInterval(timer); }, [holdUntil, now]);
  const holdSeconds = Math.max(0, Math.ceil((holdUntil - now) / 1000));
  if (today() < firstConfirmationDate) return null;
  if (!eligibleRecords.length) return <section className="monthly-report-panel monthly-report-complete"><div className="monthly-report-head"><div><b>每45天物件確認</b><span>{person.name}，本次待確認物件已全部送出。</span></div><strong>已完成</strong></div></section>;
  const submitAll = async () => { const selected = eligibleRecords.filter(record => !!choices[record.id]); if (!selected.length) return alert("請至少選擇一筆物件回報"); const missingReason = selected.find(record => choices[record.id] === "下架洽開發" && !String(reasons[record.id] || "").trim()); if (missingReason) { setMissingChoices([missingReason.id]); setTimeout(() => document.getElementById(`report-${missingReason.id}`)?.scrollIntoView({ behavior: "smooth", block: "center" }), 50); return alert(`${missingReason.caseName || missingReason.propertyNo} 必須填寫下架原因`); } const ok = await submit(selected.map(record => ({ record, status: choices[record.id], reason: reasons[record.id] || "" }))); if (ok) { setChoices({}); setReasons({}); setMissingChoices([]); } };
  const applyChoice = (recordId: string, option: string) => {
    setChoices(previous => {
      const next = { ...previous, [recordId]: option };
      return next;
    });
    setMissingChoices(previous => previous.filter(id => id !== recordId));
  };
  const allChoicesSelected = eligibleRecords.length > 0 && eligibleRecords.every(record => Boolean(choices[record.id]));
  return <section className={`monthly-report-panel ${allChoicesSelected ? "all-selected" : ""}`}><div className="monthly-report-head"><div><b>每45天物件確認</b><span>{person.name}，最近45天已確認過的物件不會重複列出</span></div><strong>{eligibleRecords.length} 筆待處理</strong></div><div className="monthly-report-list">{eligibleRecords.map(record => { const report = reportOf(record), choice = choices[record.id] || ""; const options = developerNameLines(record.developer).length > 1 ? reportOptions : reportOptions.filter(option => option !== "請跟開發業務2確認"); return <div id={`report-${record.id}`} className={`monthly-report-row pill-report-row ${report?.status === "待確認" && report.dueDate <= today() ? "overdue" : ""} ${missingChoices.includes(record.id) ? "missing-choice" : ""}`} key={record.id}><div className="monthly-report-case"><b>{record.caseName || record.propertyNo}</b><small>{record.propertyNo}　{record.address}</small>{report?.status === "待確認" && <em>待確認已到期：{displayRocDate(report.dueDate)}</em>}</div><div className="monthly-report-pills">{options.map(option => <Fragment key={option}><button type="button" className={choice === option ? "selected" : ""} disabled={holdSeconds > 0} onClick={() => { if (!choice) applyChoice(record.id, option); else if (choice !== option) setPendingChoiceChange({ recordId: record.id, caseName: record.caseName || record.propertyNo, from: choice, to: option }); }}>{option}</button>{option === "下架洽開發" && choice === option && <input className="inline-report-reason" value={reasons[record.id] || ""} onChange={event => { setReasons(previous => ({ ...previous, [record.id]: event.target.value })); if (event.target.value.trim()) setMissingChoices(previous => previous.filter(id => id !== record.id)); }} placeholder="請填寫下架原因"/>}</Fragment>)}</div></div>; })}</div><div className="monthly-report-submit">{!allChoicesSelected && <button className="primary" disabled={holdSeconds > 0} onClick={submitAll}>{holdSeconds > 0 ? `雲端已收到，請保留畫面 ${holdSeconds} 秒` : "送出回報"}</button>}{holdSeconds > 0 && <small>回報已送達雲端，請勿關閉或重新整理此頁。</small>}</div>{allChoicesSelected && holdSeconds === 0 && <div className="monthly-submit-fixed"><div><b>已全部選擇，尚未送出</b><span>請檢查後送出回報</span></div><button type="button" onClick={() => void submitAll()}>送出回報</button></div>}{pendingChoiceChange && <div className="monthly-choice-change-backdrop" onMouseDown={event => event.target === event.currentTarget && setPendingChoiceChange(null)}><div className="monthly-choice-change-dialog"><button type="button" className="monthly-choice-change-close" aria-label="關閉" onClick={() => setPendingChoiceChange(null)}>×</button><b>確定要更改選擇？</b><small>{pendingChoiceChange.caseName}</small><p>目前選擇：<strong>{pendingChoiceChange.from}</strong></p><p>改為：<strong>{pendingChoiceChange.to}</strong></p><button type="button" className="primary" onClick={() => { applyChoice(pendingChoiceChange.recordId, pendingChoiceChange.to); setPendingChoiceChange(null); }}>確認</button></div></div>}</section>;
  return <section className={`monthly-report-panel ${allChoicesSelected ? "all-selected" : ""}`}><div className="monthly-report-head"><div><b>每45天物件確認</b><span>{person.name}，最近45天已確認過的物件不會重複列出</span></div><strong>{eligibleRecords.length} 筆待處理</strong></div><div className="monthly-report-list">{eligibleRecords.map(record => { const report = reportOf(record), choice = choices[record.id] || ""; return <div className={`monthly-report-row ${report?.status === "待確認" && report.dueDate <= today() ? "overdue" : ""}`} key={record.id}><div><b>{record.caseName || record.propertyNo}</b><small>{record.propertyNo}　{record.address}</small>{report?.status === "待確認" && <em>待確認已到期：{displayRocDate(report.dueDate)}</em>}</div><select value={choice} onChange={event => setChoices(previous => ({ ...previous, [record.id]: event.target.value }))}><option value="">選擇回報</option><option>委託中</option><option>請跟 B 業務確認</option><option>請跟開發業務確認</option><option>售出下架</option><option>下架洽開發</option><option>待確認</option></select>{choice === "下架洽開發" && <input value={reasons[record.id] || ""} onChange={event => setReasons(previous => ({ ...previous, [record.id]: event.target.value }))} placeholder="請填寫下架原因"/>}<button disabled={!choice || (choice === "下架洽開發" && !String(reasons[record.id] || "").trim())} onClick={() => submit(record, choice, reasons[record.id] || "")}>送出</button></div>; })}</div></section>;
}

function CompactGroupsOverview({ records, settings, groups }: { records: RecordItem[]; settings: Settings; groups: InventoryGroup[] }) {
  const [filter, setFilter] = useState<"ALL" | InventoryGroup["id"]>(groups.length > 1 ? "ALL" : groups[0]?.id || "A");
  const [monthlyOpenIds, setMonthlyOpenIds] = useState<string[]>([]);
  const [stockOpenIds, setStockOpenIds] = useState<string[]>([]);
  const [sort, setSort] = useState<{ key: "name" | "role" | "monthly" | "stock"; direction: "asc" | "desc" }>({ key: "monthly", direction: "desc" });
  const peopleById = new Map(settings.personnel.map(person => [person.id, person]));
  const secretaryNames = settings.personnel.filter(person => person.role === "秘書").map(person => person.name.trim()).filter(Boolean);
  const namesFor = (record: RecordItem) => { const names = [...new Set(developerNameLines(String(record.developer || "").replace(/[\s、，,／/+&和與]/g, ""), settings.personnel).filter(name => !secretaryNames.includes(name)))]; return names.length ? names : ["未歸屬業務"]; };
  const weightFor = (record: RecordItem, name: string) => { const names = namesFor(record); return names.includes(name) ? 1 / names.length : 0; };
  const numberText = (value: number) => Number.isInteger(value) ? String(value) : value.toFixed(2).replace(/0+$/, "").replace(/\.$/, "");
  const monthlyRecords = records.filter(record => normalizeDateInput(record.reportDate).slice(0, 7) === today().slice(0, 7));
  const activeRecords = records.filter(isActiveCommission);
  const visibleGroups = filter === "ALL" ? groups : groups.filter(group => group.id === filter);
  const rowsFor = (group: InventoryGroup) => group.members.map(member => { const name = peopleById.get(member.personId)?.name || ""; return { member, name, monthly: monthlyRecords.reduce((sum, record) => sum + weightFor(record, name), 0), stock: activeRecords.reduce((sum, record) => sum + weightFor(record, name), 0) }; }).filter(row => row.name).sort((left, right) => { const difference = sort.key === "name" ? left.name.localeCompare(right.name, "zh-TW") : sort.key === "role" ? left.member.role.localeCompare(right.member.role, "zh-TW") || left.name.localeCompare(right.name, "zh-TW") : left[sort.key] - right[sort.key]; return (sort.direction === "asc" ? difference : -difference) || left.name.localeCompare(right.name, "zh-TW"); });
  const visibleRows = visibleGroups.flatMap(rowsFor);
  const monthlyIds = visibleRows.filter(row => row.monthly > 0).map(row => row.member.personId), stockIds = visibleRows.filter(row => row.stock > 0).map(row => row.member.personId);
  const allMonthlyOpen = monthlyIds.length > 0 && monthlyIds.every(id => monthlyOpenIds.includes(id)), allStockOpen = stockIds.length > 0 && stockIds.every(id => stockOpenIds.includes(id));
  const toggle = (ids: string[], id: string) => ids.includes(id) ? ids.filter(value => value !== id) : [...ids, id];
  const changeSort = (key: typeof sort.key) => setSort(current => ({ key, direction: current.key === key && current.direction === "desc" ? "asc" : "desc" }));
  const arrow = (key: typeof sort.key) => sort.key === key ? sort.direction === "desc" ? "↓" : "↑" : "↕";
  const caseList = (items: RecordItem[], name: string, prefix: string) => <div className="compact-case-list">{items.map(record => ({ record, weight: weightFor(record, name) })).filter(item => item.weight > 0).map(({ record, weight }) => <div key={`${prefix}-${record.id}`}><b>{record.caseName || "未命名案件"}</b><span>{record.address || "—"}</span><strong>{numberText(weight)}件</strong></div>)}</div>;
  return <section className="compact-groups-overview">
    <div className="compact-groups-toolbar"><div className="compact-group-filters">{groups.length > 1 && <button className={filter === "ALL" ? "selected" : ""} onClick={() => setFilter("ALL")}>全部</button>}{groups.map(group => <button className={`${filter === group.id ? "selected" : ""} group-${group.id.toLowerCase()}`} onClick={() => setFilter(group.id)} key={group.id}>{group.name || `${group.id}組`}</button>)}</div><div className="compact-expand-actions"><button className="monthly" onClick={() => setMonthlyOpenIds(allMonthlyOpen ? [] : monthlyIds)}>{allMonthlyOpen ? "收合本月進案明細" : "展開本月進案明細"}</button><button className="stock" onClick={() => setStockOpenIds(allStockOpen ? [] : stockIds)}>{allStockOpen ? "收合庫存明細" : "展開庫存明細"}</button></div></div>
    <div className="compact-groups-table-wrap"><table><colgroup><col className="compact-person-col"/><col className="compact-role-col"/><col className="compact-monthly-col"/><col className="compact-stock-col"/></colgroup><tbody>{visibleGroups.map(group => <Fragment key={group.id}><tr className={`compact-group-heading group-${group.id.toLowerCase()}`}><td><b>{group.name || `${group.id}組`}</b><button onClick={() => changeSort("name")}>人員 <strong>{arrow("name")}</strong></button></td><td><button onClick={() => changeSort("role")}>身分 <strong>{arrow("role")}</strong></button></td><td><button onClick={() => changeSort("monthly")}>本月進案 <strong>{arrow("monthly")}</strong></button></td><td><button onClick={() => changeSort("stock")}>目前庫存 <strong>{arrow("stock")}</strong></button></td></tr>{rowsFor(group).map(row => { const monthlyOpen = monthlyOpenIds.includes(row.member.personId), stockOpen = stockOpenIds.includes(row.member.personId); return <Fragment key={`${group.id}-${row.member.personId}`}><tr className="compact-person-row"><td>{row.name}</td><td>{row.member.role}</td><td><button className="compact-count monthly" disabled={!row.monthly} onClick={() => setMonthlyOpenIds(ids => toggle(ids, row.member.personId))}>{numberText(row.monthly)}</button></td><td><button className="compact-count stock" disabled={!row.stock} onClick={() => setStockOpenIds(ids => toggle(ids, row.member.personId))}>{numberText(row.stock)}</button></td></tr>{(monthlyOpen || stockOpen) && <tr className="compact-detail-row"><td colSpan={2}></td><td className="monthly-detail">{monthlyOpen && <><h4>{row.name}　本月進案明細</h4>{caseList(monthlyRecords, row.name, "monthly")}</>}</td><td className="stock-detail">{stockOpen && <><h4>{row.name}　目前庫存明細</h4>{caseList(activeRecords, row.name, "stock")}</>}</td></tr>}</Fragment>; })}</Fragment>)}</tbody></table></div>
  </section>;
}

function LegacyLeaderTeamOverview({ records, settings, group }: { records: RecordItem[]; settings: Settings; group: InventoryGroup }) {
  const [monthlyDetailPersonIds, setMonthlyDetailPersonIds] = useState<string[]>([]);
  const [stockDetailPersonIds, setStockDetailPersonIds] = useState<string[]>([]);
  const [teamSort, setTeamSort] = useState<{ key: "monthly" | "stock"; direction: "asc" | "desc" }>({ key: "monthly", direction: "desc" });
  const peopleById = new Map(settings.personnel.map(person => [person.id, person]));
  const secretaryNames = settings.personnel.filter(person => person.role === "秘書").map(person => person.name.trim()).filter(Boolean);
  const namesFor = (record: RecordItem) => {
    const parsed = [...new Set(developerNameLines(String(record.developer || "").replace(/[\s、，,／/+&和與]/g, ""), settings.personnel).filter(name => !secretaryNames.includes(name)))];
    return parsed.length ? parsed : ["未歸屬業務"];
  };
  const weightFor = (record: RecordItem, name: string) => { const names = namesFor(record); return names.includes(name) ? 1 / names.length : 0; };
  const numberText = (value: number) => Number.isInteger(value) ? String(value) : value.toFixed(2).replace(/0+$/, "").replace(/\.$/, "");
  const currentMonth = today().slice(0, 7);
  const monthlyRecords = records.filter(record => normalizeDateInput(record.reportDate).slice(0, 7) === currentMonth);
  const activeRecords = records.filter(isActiveCommission);
  const rows = group.members.map(member => {
    const person = peopleById.get(member.personId);
    const name = person?.name || "";
    return { member, name, monthly: monthlyRecords.reduce((sum, record) => sum + weightFor(record, name), 0), stock: activeRecords.reduce((sum, record) => sum + weightFor(record, name), 0) };
  }).filter(row => row.name);
  const detailItems = (items: RecordItem[], name: string) => items.map(record => ({ record, weight: weightFor(record, name) })).filter(item => item.weight > 0);
  const sortedRows = [...rows].sort((left, right) => { const difference = left[teamSort.key] - right[teamSort.key]; return (teamSort.direction === "asc" ? difference : -difference) || left.name.localeCompare(right.name, "zh-TW"); });
  const changeTeamSort = (key: "monthly" | "stock") => setTeamSort(current => ({ key, direction: current.key === key && current.direction === "desc" ? "asc" : "desc" }));
  const monthlyExpandableIds = rows.filter(row => row.monthly > 0).map(row => row.member.personId);
  const stockExpandableIds = rows.filter(row => row.stock > 0).map(row => row.member.personId);
  const allMonthlyExpanded = monthlyExpandableIds.length > 0 && monthlyExpandableIds.every(id => monthlyDetailPersonIds.includes(id));
  const allStockExpanded = stockExpandableIds.length > 0 && stockExpandableIds.every(id => stockDetailPersonIds.includes(id));
  const toggleId = (ids: string[], id: string) => ids.includes(id) ? ids.filter(value => value !== id) : [...ids, id];
  return <section className={`leader-team-overview group-${group.id.toLowerCase()}`}><header><div><small>{group.id}組</small><h3>{group.name || `${group.id}組`}目前狀況</h3></div><div className="leader-team-head-actions"><button type="button" onClick={() => setMonthlyDetailPersonIds(allMonthlyExpanded ? [] : monthlyExpandableIds)}>{allMonthlyExpanded ? "收合本月進案明細" : "展開本月進案明細"}</button><button type="button" onClick={() => setStockDetailPersonIds(allStockExpanded ? [] : stockExpandableIds)}>{allStockExpanded ? "收合庫存明細" : "展開庫存明細"}</button><span>僅組長可查看</span></div></header><div className="leader-team-summary"><div><b>{rows.length}</b><span>組內人數</span></div><div><b>{numberText(rows.reduce((sum, row) => sum + row.monthly, 0))}</b><span>本月進案</span></div><div><b>{numberText(rows.reduce((sum, row) => sum + row.stock, 0))}</b><span>目前庫存</span></div></div><div className="leader-team-table-wrap"><table><thead><tr><th>人員</th><th>身分</th><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("monthly")}>本月進案 <b>{teamSort.key === "monthly" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("stock")}>目前庫存 <b>{teamSort.key === "stock" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th></tr></thead><tbody>{sortedRows.map(row => <Fragment key={row.member.personId}><tr><td>{row.name}</td><td>{row.member.role}</td><td><button type="button" className="leader-detail-button monthly" disabled={!row.monthly} onClick={() => setMonthlyDetailPersonIds(ids => toggleId(ids, row.member.personId))}>{numberText(row.monthly)}</button></td><td><button type="button" className="leader-detail-button stock" disabled={!row.stock} onClick={() => setStockDetailPersonIds(ids => toggleId(ids, row.member.personId))}>{numberText(row.stock)}</button></td></tr>{monthlyDetailPersonIds.includes(row.member.personId) && <tr className="leader-detail-row monthly"><td colSpan={2}></td><td><b>{row.name}　本月進案明細</b><div className="leader-case-list">{detailItems(monthlyRecords, row.name).map(({ record, weight }) => <div key={`leader-month-${record.id}`}><span>{record.caseName || "未命名案件"}</span><small>{record.address || "—"}</small><strong>{numberText(weight)}件</strong></div>)}</div></td><td></td></tr>}{stockDetailPersonIds.includes(row.member.personId) && <tr className="leader-detail-row stock"><td colSpan={3}></td><td><b>{row.name}　目前庫存明細</b><div className="leader-case-list">{detailItems(activeRecords, row.name).map(({ record, weight }) => <div key={`leader-stock-${record.id}`}><span>{record.caseName || "未命名案件"}</span><small>{record.address || "—"}</small><strong>{numberText(weight)}件</strong></div>)}</div></td></tr>}</Fragment>)}</tbody></table></div></section>;
}

function LeaderTeamOverview({ records, settings, group }: { records: RecordItem[]; settings: Settings; group: InventoryGroup }) {
  const [monthlyDetailPersonIds, setMonthlyDetailPersonIds] = useState<string[]>([]);
  const [stockDetailPersonIds, setStockDetailPersonIds] = useState<string[]>([]);
  const [teamSort, setTeamSort] = useState<{ key: "name" | "role" | "monthly" | "stock"; direction: "asc" | "desc" }>({ key: "monthly", direction: "desc" });
  if (group.name === "全部組別") {
    const groupIds: InventoryGroup["id"][] = ["A", "B", "C", "D"];
    const separatedGroups = groupIds.map(id => ({ id, name: `${id}組`, members: group.members.filter(member => String(member.role).startsWith(`${id}組 `)).map(member => ({ ...member, role: String(member.role).replace(`${id}組 `, "") as InventoryGroupMember["role"] })) }));
    return <CompactGroupsOverview records={records} settings={settings} groups={separatedGroups}/>;
  }
  return <CompactGroupsOverview records={records} settings={settings} groups={[group]}/>;
  const peopleById = new Map(settings.personnel.map(person => [person.id, person]));
  const secretaryNames = settings.personnel.filter(person => person.role === "秘書").map(person => person.name.trim()).filter(Boolean);
  const namesFor = (record: RecordItem) => {
    const parsed = [...new Set(developerNameLines(String(record.developer || "").replace(/[\s、，,／/+&和與]/g, ""), settings.personnel).filter(name => !secretaryNames.includes(name)))];
    return parsed.length ? parsed : ["未歸屬業務"];
  };
  const weightFor = (record: RecordItem, name: string) => { const names = namesFor(record); return names.includes(name) ? 1 / names.length : 0; };
  const numberText = (value: number) => Number.isInteger(value) ? String(value) : value.toFixed(2).replace(/0+$/, "").replace(/\.$/, "");
  const monthlyRecords = records.filter(record => normalizeDateInput(record.reportDate).slice(0, 7) === today().slice(0, 7));
  const activeRecords = records.filter(isActiveCommission);
  const rows = group.members.map(member => {
    const name = peopleById.get(member.personId)?.name || "";
    return { member, name, monthly: monthlyRecords.reduce((sum, record) => sum + weightFor(record, name), 0), stock: activeRecords.reduce((sum, record) => sum + weightFor(record, name), 0) };
  }).filter(row => row.name);
  const detailItems = (items: RecordItem[], name: string) => items.map(record => ({ record, weight: weightFor(record, name) })).filter(item => item.weight > 0);
  const sortedRows = [...rows].sort((left, right) => {
    const difference = teamSort.key === "name" ? left.name.localeCompare(right.name, "zh-TW") : teamSort.key === "role" ? left.member.role.localeCompare(right.member.role, "zh-TW") || left.name.localeCompare(right.name, "zh-TW") : left[teamSort.key] - right[teamSort.key];
    return (teamSort.direction === "asc" ? difference : -difference) || left.name.localeCompare(right.name, "zh-TW");
  });
  const changeTeamSort = (key: "name" | "role" | "monthly" | "stock") => setTeamSort(current => ({ key, direction: current.key === key && current.direction === "desc" ? "asc" : "desc" }));
  const monthlyExpandableIds = rows.filter(row => row.monthly > 0).map(row => row.member.personId);
  const stockExpandableIds = rows.filter(row => row.stock > 0).map(row => row.member.personId);
  const allMonthlyExpanded = monthlyExpandableIds.length > 0 && monthlyExpandableIds.every(id => monthlyDetailPersonIds.includes(id));
  const allStockExpanded = stockExpandableIds.length > 0 && stockExpandableIds.every(id => stockDetailPersonIds.includes(id));
  const toggleId = (ids: string[], id: string) => ids.includes(id) ? ids.filter(value => value !== id) : [...ids, id];
  const caseList = (items: RecordItem[], name: string, prefix: string) => <div className="leader-case-list">{detailItems(items, name).map(({ record, weight }) => <div key={`${prefix}-${record.id}`}><span>{record.caseName || "未命名案件"}</span><small>{record.address || "—"}</small><strong>{numberText(weight)}件</strong></div>)}</div>;
  return <section className={`leader-team-overview group-${group.id.toLowerCase()}`}>
    <header><div className="leader-team-head-actions"><button type="button" onClick={() => setMonthlyDetailPersonIds(allMonthlyExpanded ? [] : monthlyExpandableIds)}>{allMonthlyExpanded ? "收合本月進案明細" : "展開本月進案明細"}</button><button type="button" onClick={() => setStockDetailPersonIds(allStockExpanded ? [] : stockExpandableIds)}>{allStockExpanded ? "收合庫存明細" : "展開庫存明細"}</button></div></header>
    <div className="leader-team-summary"><div><b>{rows.length}</b><span>組內人數</span></div><div><b>{numberText(rows.reduce((sum, row) => sum + row.monthly, 0))}</b><span>本月進案</span></div><div><b>{numberText(rows.reduce((sum, row) => sum + row.stock, 0))}</b><span>目前庫存</span></div></div>
    <div className="leader-team-table-wrap"><table><thead><tr><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("name")}>人員 <b>{teamSort.key === "name" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("role")}>身分 <b>{teamSort.key === "role" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("monthly")}>本月進案 <b>{teamSort.key === "monthly" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th><th><button type="button" className="leader-sort-button" onClick={() => changeTeamSort("stock")}>目前庫存 <b>{teamSort.key === "stock" ? teamSort.direction === "desc" ? "↓" : "↑" : "↕"}</b></button></th></tr></thead><tbody>{sortedRows.map(row => {
      const monthlyOpen = monthlyDetailPersonIds.includes(row.member.personId), stockOpen = stockDetailPersonIds.includes(row.member.personId);
      return <Fragment key={row.member.personId}><tr><td>{row.name}</td><td>{row.member.role}</td><td><button type="button" className="leader-detail-button monthly" disabled={!row.monthly} onClick={() => setMonthlyDetailPersonIds(ids => toggleId(ids, row.member.personId))}>{numberText(row.monthly)}</button></td><td><button type="button" className="leader-detail-button stock" disabled={!row.stock} onClick={() => setStockDetailPersonIds(ids => toggleId(ids, row.member.personId))}>{numberText(row.stock)}</button></td></tr>{(monthlyOpen || stockOpen) && <tr className="leader-detail-row combined"><td colSpan={2}></td><td className="leader-monthly-detail-cell">{monthlyOpen && <><b>{row.name}　本月進案明細</b>{caseList(monthlyRecords, row.name, "leader-month")}</>}</td><td className="leader-stock-detail-cell">{stockOpen && <><b>{row.name}　目前庫存明細</b>{caseList(activeRecords, row.name, "leader-stock")}</>}</td></tr>}</Fragment>;
    })}</tbody></table></div>
  </section>;
}

function BusinessInventory({ records, settings, setSettings }: { records: RecordItem[]; settings: Settings; setSettings: (settings: Settings) => void }) {
  const people = settings.personnel;
  const [month, setMonth] = useState(today().slice(0, 7));
  const [monthlyDetailName, setMonthlyDetailName] = useState("");
  const [monthlyExpanded, setMonthlyExpanded] = useState(false);
  const [stockExpanded, setStockExpanded] = useState(false);
  const [groupSettingsOpen, setGroupSettingsOpen] = useState(false);
  useEffect(() => {
    if (!groupSettingsOpen) return;
    const frame = requestAnimationFrame(() => document.querySelectorAll<HTMLSelectElement>(".inventory-group-member select:nth-child(2)").forEach(select => {
      if ([...select.options].some(option => option.value === "全部組別")) return;
      const option = document.createElement("option"); option.value = "全部組別"; option.textContent = "全部組別"; select.append(option);
    }));
    return () => cancelAnimationFrame(frame);
  }, [groupSettingsOpen, settings.inventoryGroups]);
  const [stockDetailName, setStockDetailName] = useState("");
  const [inventoryGroupFilter, setInventoryGroupFilter] = useState<"ALL" | InventoryGroup["id"] | "UNGROUPED">("ALL");
  const monthAt = (offset: number) => { const [year, value] = today().slice(0, 7).split("-").map(Number); const date = new Date(year, value - 1 + offset, 1); return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}`; };
  const previousMonth = monthAt(-1), currentMonth = monthAt(0);
  const shortMonth = (value: string) => `${Number(value.split("-")[1])}月`;
  const activeRecords = records.filter(isActiveCommission);
  const knownNames = people.filter(person => person.role !== "秘書").map(person => String(person.name || "").trim()).filter(Boolean);
  const secretaryNames = people.filter(person => person.role === "秘書").map(person => String(person.name || "").trim()).filter(Boolean);
  const namesFor = (record: RecordItem) => {
    const raw = String(record.developer || "").replace(/[\s、，,／/+&和與]/g, "");
    const parsed = [...new Set(developerNameLines(raw, people).filter(name => !secretaryNames.includes(name)))];
    return parsed.length ? parsed : ["未歸屬業務"];
  };
  const allNames = Array.from(new Set([...knownNames, ...records.flatMap(record => namesFor(record))].filter(Boolean)));
  const monthMatches = (value = "") => normalizeDateInput(value).slice(0, 7) === month;
  const weightFor = (record: RecordItem, name: string) => {
    const names = namesFor(record);
    return names.includes(name) && names.length ? 1 / names.length : 0;
  };
  const sum = (items: RecordItem[], name: string) => items.reduce((total, record) => total + weightFor(record, name), 0);
  const isLand = (record: RecordItem) => /^L/i.test(String(record.propertyNo || "")) || String(record.type || "").includes("土地");
  const isExclusive = (record: RecordItem) => /^(EA|LA|EC)/i.test(String(record.propertyNo || "")) || String(contractFromNo(record.propertyNo) || record.contractType || "").includes("專約");
  const monthlyEntry = records.filter(record => monthMatches(record.reportDate));
  const monthlyArchive = records.filter(record => { const archiveDate = normalizeDateInput(record._archiveActionDate || record.archived); const reportDate = normalizeDateInput(record.reportDate); return !isCommissioned(record) && Boolean(record.archived) && monthMatches(reportDate) && monthMatches(archiveDate) && reportDate <= archiveDate; });
  const numberText = (value: number) => Number.isInteger(value) ? String(value) : value.toFixed(2).replace(/0+$/, "").replace(/\.$/, "");
  const categoryTotals = (items: RecordItem[], name: string) => {
    const exclusiveHouse = sum(items.filter(record => !isRentalRecord(record) && isExclusive(record) && !isLand(record)), name);
    const exclusiveLand = sum(items.filter(record => !isRentalRecord(record) && isExclusive(record) && isLand(record)), name);
    const generalHouse = sum(items.filter(record => !isRentalRecord(record) && !isExclusive(record) && !isLand(record)), name);
    const generalLand = sum(items.filter(record => !isRentalRecord(record) && !isExclusive(record) && isLand(record)), name);
    const rental = sum(items.filter(isRentalRecord), name);
    return { exclusiveHouse, exclusiveLand, generalHouse, generalLand, rental, total: exclusiveHouse + exclusiveLand + generalHouse + generalLand + rental };
  };
  const monthlyRows = allNames.map(name => {
    const entered = categoryTotals(monthlyEntry, name), archived = categoryTotals(monthlyArchive, name);
    const total = { ...entered };
    return { name, entered, archived, total };
  }).filter(row => row.total.total > 0).sort((a, b) => b.total.total - a.total.total || a.name.localeCompare(b.name, "zh-TW"));
  const stockRows = allNames.map(name => {
    const exclusiveHouse = sum(activeRecords.filter(record => !isRentalRecord(record) && isExclusive(record) && !isLand(record)), name);
    const exclusiveLand = sum(activeRecords.filter(record => !isRentalRecord(record) && isExclusive(record) && isLand(record)), name);
    const generalHouse = sum(activeRecords.filter(record => !isRentalRecord(record) && !isExclusive(record) && !isLand(record)), name);
    const generalLand = sum(activeRecords.filter(record => !isRentalRecord(record) && !isExclusive(record) && isLand(record)), name);
    const rental = sum(activeRecords.filter(isRentalRecord), name);
    return { name, exclusiveHouse, exclusiveLand, generalHouse, generalLand, rental, total: exclusiveHouse + exclusiveLand + generalHouse + generalLand + rental };
  }).sort((a, b) => b.total - a.total || a.name.localeCompare(b.name, "zh-TW"));
  const groupIds: InventoryGroup["id"][] = ["A", "B", "C", "D"];
  const savedGroupMap = new Map((settings.inventoryGroups || []).map(group => [group.id, group]));
  const fallbackGroupMap = new Map(defaultInventoryGroups(people).map(group => [group.id, group]));
  const inventoryGroups = groupIds.map(id => savedGroupMap.get(id) || fallbackGroupMap.get(id)!);
  const activeSalesPeople = sortPeopleBySequence(people.filter(person => person.status === "在職" && person.role !== "秘書" && person.name.trim()));
  const saveInventoryGroups = (groups: InventoryGroup[]) => setSettings({ ...settings, inventoryGroups: groups });
  const updateInventoryGroup = (groupId: InventoryGroup["id"], patch: Partial<InventoryGroup>) => saveInventoryGroups(inventoryGroups.map(group => group.id === groupId ? { ...group, ...patch } : group));
  const addInventoryMember = (groupId: InventoryGroup["id"]) => {
    const assigned = new Set(inventoryGroups.flatMap(group => group.members.map(member => member.personId)).filter(Boolean));
    const available = activeSalesPeople.find(person => !assigned.has(person.id));
    updateInventoryGroup(groupId, { members: [...(inventoryGroups.find(group => group.id === groupId)?.members || []), { personId: available?.id || "", role: "組員" }] });
  };
  const changeInventoryMember = (groupId: InventoryGroup["id"], index: number, personId: string) => {
    const withoutSelected = inventoryGroups.map(group => ({ ...group, members: group.members.filter((member, memberIndex) => !personId || member.personId !== personId || (group.id === groupId && memberIndex === index)) }));
    saveInventoryGroups(withoutSelected.map(group => group.id === groupId ? { ...group, members: group.members.map((member, memberIndex) => memberIndex === index ? { ...member, personId } : member) } : group));
  };
  const changeInventoryRole = (groupId: InventoryGroup["id"], index: number, role: InventoryGroupMember["role"]) => updateInventoryGroup(groupId, { members: (inventoryGroups.find(group => group.id === groupId)?.members || []).map((member, memberIndex) => ({ ...member, role: memberIndex === index ? role : role === "組長" && member.role === "組長" ? "組員" : member.role })) });
  const removeInventoryMember = (groupId: InventoryGroup["id"], index: number) => updateInventoryGroup(groupId, { members: (inventoryGroups.find(group => group.id === groupId)?.members || []).filter((_, memberIndex) => memberIndex !== index) });
  const stockForPerson = (personId: string) => {
    const person = people.find(item => item.id === personId);
    const row = stockRows.find(item => item.name === person?.name);
    return { person, exclusive: (row?.exclusiveHouse || 0) + (row?.exclusiveLand || 0), general: (row?.generalHouse || 0) + (row?.generalLand || 0), total: row?.total || 0 };
  };
  const emptyCategory = () => ({ exclusiveHouse: 0, exclusiveLand: 0, generalHouse: 0, generalLand: 0, rental: 0, total: 0 });
  const emptyStockRow = (name: string) => ({ name, ...emptyCategory() });
  const emptyMonthlyRow = (name: string) => ({ name, entered: emptyCategory(), archived: emptyCategory(), total: emptyCategory() });
  const personNameById = (personId: string) => people.find(person => person.id === personId)?.name || "";
  const assignedNames = new Set(inventoryGroups.flatMap(group => group.members.map(member => personNameById(member.personId))).filter(Boolean));
  const groupSections = [
    ...inventoryGroups.map(group => ({ id: group.id as InventoryGroup["id"] | "UNGROUPED", name: group.name || `${group.id}組`, members: group.members.map(member => ({ ...member, name: personNameById(member.personId) })).filter(member => member.name) })),
    { id: "UNGROUPED" as const, name: "未分組", members: Array.from(new Set([...stockRows.filter(row => row.total > 0).map(row => row.name), ...monthlyRows.filter(row => row.total.total > 0).map(row => row.name)])).filter(name => !assignedNames.has(name)).map(name => ({ personId: activeSalesPeople.find(person => person.name === name)?.id || "", role: "組員" as const, name })) },
  ];
  const nonEmptyGroupSections = groupSections.filter(section => section.id !== "UNGROUPED" || section.members.length > 0);
  const visibleGroupSections = inventoryGroupFilter === "ALL" ? nonEmptyGroupSections : nonEmptyGroupSections.filter(section => section.id === inventoryGroupFilter);
  const addCategories = (items: ReturnType<typeof emptyCategory>[]) => items.reduce((sum, item) => ({ exclusiveHouse: sum.exclusiveHouse + item.exclusiveHouse, exclusiveLand: sum.exclusiveLand + item.exclusiveLand, generalHouse: sum.generalHouse + item.generalHouse, generalLand: sum.generalLand + item.generalLand, rental: sum.rental + item.rental, total: sum.total + item.total }), emptyCategory());
  const groupFilterButtons = <div className="inventory-group-filter"><button className={inventoryGroupFilter === "ALL" ? "selected" : ""} onClick={() => setInventoryGroupFilter("ALL")}>全部</button>{inventoryGroups.map(group => <button className={`${inventoryGroupFilter === group.id ? "selected" : ""} group-${group.id.toLowerCase()}`} onClick={() => setInventoryGroupFilter(group.id)} key={group.id}>{group.name || `${group.id}組`}</button>)}{groupSections.some(section => section.id === "UNGROUPED" && section.members.length > 0) && <button className={inventoryGroupFilter === "UNGROUPED" ? "selected" : ""} onClick={() => setInventoryGroupFilter("UNGROUPED")}>未分組</button>}</div>;
  const rocMonth = (() => { const [year, value] = month.split("-"); return `${Number(year) - 1911}年${Number(value)}月`; })();
  const monthlyGrandTotal = monthlyRows.reduce((total, row) => total + row.total.total, 0);
  const stockGrandTotal = stockRows.reduce((total, row) => total + row.total, 0);
  const categoryText = (values: { exclusiveHouse: number; exclusiveLand: number; generalHouse: number; generalLand: number; rental: number; total: number }, totalOnly = false) => { const parts = ([['房專', values.exclusiveHouse], ['土專', values.exclusiveLand], ['房一', values.generalHouse], ['土一', values.generalLand], ['租', values.rental]] as const).filter(([, count]) => count > 0).map(([label, count]) => `${label}${numberText(count)}`); return totalOnly ? `共${numberText(values.total)}件` : parts.length ? `${parts.join(" +\u200b")}=\u200b${numberText(values.total)}` : "-"; };
  const categorySummary = (values: { exclusiveHouse: number; exclusiveLand: number; generalHouse: number; generalLand: number; rental: number; total: number }, totalOnly = false) => <div className="inventory-category-summary">{totalOnly ? <b>{categoryText(values, true)}</b> : <span>{categoryText(values)}</span>}</div>;
  const shortPropertyNo = (record: RecordItem) => String(record.propertyNo || "").match(/^[A-Za-z]{2}/)?.[0]?.toUpperCase() || String(record.propertyNo || "").slice(0, 2);
  const inventoryCaseLine = (record: RecordItem) => <><b>{shortPropertyNo(record)}　{record.caseName || "未命名案件"}</b><span>{record.address || "未填地址"}</span></>;
  const monthlyArchiveIds = new Set(monthlyArchive.map(record => record.id));
  const monthlyItemsFor = (name: string) => monthlyEntry.filter(record => weightFor(record, name) > 0).map(record => ({ record, action: monthlyArchiveIds.has(record.id) ? "本月進案／下架" : "本月進案", weight: weightFor(record, name) }));
  const stockItemsFor = (name: string) => activeRecords.filter(record => weightFor(record, name) > 0).sort((a, b) => String(a.propertyNo || "").localeCompare(String(b.propertyNo || ""), "zh-TW")).map(record => ({ record, weight: weightFor(record, name) }));
  const monthlyDetailItems = monthlyDetailName ? monthlyItemsFor(monthlyDetailName) : [];
  const stockDetailRecords = stockDetailName ? activeRecords.filter(record => weightFor(record, stockDetailName) > 0).sort((a, b) => { const rank = (record: RecordItem) => /^[A-Z]A/i.test(String(record.propertyNo || "")) ? 0 : /^[A-Z]G/i.test(String(record.propertyNo || "")) ? 1 : 2; return rank(a) - rank(b) || String(a.propertyNo || "").localeCompare(String(b.propertyNo || ""), "zh-TW"); }) : [];
  const exportInventoryCanvas = () => {
    const title = `${rocMonth}進案與目前庫存統計`;
    const headers = ["組別", "身分", "人員", "本月進案", "本月下架", "本月件數", "房專", "土專", "房一", "土一", "租件", "庫存總數"];
    const rows = visibleGroupSections.flatMap(section => section.members.map(member => { const monthly = monthlyRows.find(item => item.name === member.name) || emptyMonthlyRow(member.name); const stock = stockRows.find(item => item.name === member.name) || emptyStockRow(member.name); return [section.name, member.role, member.name, categoryText(monthly.entered), categoryText(monthly.archived), categoryText(monthly.total, true), numberText(stock.exclusiveHouse), numberText(stock.exclusiveLand), numberText(stock.generalHouse), numberText(stock.generalLand), numberText(stock.rental), `${numberText(stock.total)}件`]; }));
    const widths = [150, 130, 200, 460, 280, 220, 135, 135, 135, 135, 125, 175]; const margin = 44, titleHeight = 124, headerHeight = 88, rowHeight = 86, tableWidth = widths.reduce((sum, value) => sum + value, 0);
    const canvas = document.createElement("canvas"); canvas.width = (tableWidth + margin * 2) * 2; canvas.height = (titleHeight + headerHeight + Math.max(rows.length, 1) * rowHeight + margin * 2) * 2; const context = canvas.getContext("2d"); if (!context) return alert("圖片產生失敗"); context.scale(2, 2); context.fillStyle = "#ffffff"; context.fillRect(0, 0, canvas.width, canvas.height); context.textAlign = "center"; context.textBaseline = "middle"; context.fillStyle = "#183f34"; context.font = "bold 52px Microsoft JhengHei"; context.fillText(title, margin + tableWidth / 2, margin + titleHeight / 2);
    let x = margin, y = margin + titleHeight; context.font = "bold 34px Microsoft JhengHei"; headers.forEach((header, index) => { context.fillStyle = index >= 3 && index <= 5 ? "#f8dfc1" : index >= 6 ? "#d8edf0" : "#e7ece9"; context.fillRect(x, y, widths[index], headerHeight); context.strokeStyle = index >= 3 && index <= 5 ? "#d7a66c" : index >= 6 ? "#77aeb6" : "#9fb0a8"; context.lineWidth = 1.8; context.strokeRect(x, y, widths[index], headerHeight); context.fillStyle = index >= 3 && index <= 5 ? "#7c4a18" : index >= 6 ? "#225e67" : "#354b43"; context.fillText(header, x + widths[index] / 2, y + headerHeight / 2); x += widths[index]; });
    const shownRows = rows.length ? rows : [["目前沒有資料", ...headers.slice(1).map(() => "-")]]; shownRows.forEach((row, rowIndex) => { x = margin; y = margin + titleHeight + headerHeight + rowIndex * rowHeight; row.forEach((value, index) => { context.fillStyle = index >= 3 && index <= 5 ? "#fffaf3" : index >= 6 ? index === row.length - 1 ? "#e9f6f7" : "#f5fbfc" : "#ffffff"; context.fillRect(x, y, widths[index], rowHeight); context.strokeStyle = index >= 3 && index <= 5 ? "#e1c5a1" : index >= 6 ? "#afd0d4" : "#bdc9c3"; context.lineWidth = 1.8; context.strokeRect(x, y, widths[index], rowHeight); context.fillStyle = index === row.length - 1 ? "#176775" : index >= 3 && index <= 5 ? "#6d4a28" : "#17242a"; context.font = `${index === 0 || index === row.length - 1 ? "bold " : ""}27px Microsoft JhengHei`; context.fillText(String(value), x + widths[index] / 2, y + rowHeight / 2); x += widths[index]; }); });
    canvas.toBlob(blob => { if (!blob) return alert("圖片產生失敗"); const link = document.createElement("a"); const url = URL.createObjectURL(blob); link.href = url; link.download = `${rocMonth}進案與目前庫存統計.png`; document.body.appendChild(link); link.click(); setTimeout(() => { URL.revokeObjectURL(url); link.remove(); }, 3000); }, "image/png");
  };
  const exportPanelImage = (panelId: string, fileName: string) => {
    const source = document.getElementById(panelId); if (!source) return;
    const clone = source.cloneNode(true) as HTMLElement; clone.querySelectorAll("button").forEach(button => button.remove());
    const width = Math.max(source.scrollWidth, source.clientWidth), height = Math.max(source.scrollHeight, source.clientHeight);
    const css = Array.from(document.styleSheets).map(sheet => { try { return Array.from(sheet.cssRules).map(rule => rule.cssText).join("\n"); } catch { return ""; } }).join("\n");
    const body = document.createElement("div"); body.setAttribute("xmlns", "http://www.w3.org/1999/xhtml"); body.style.width = `${width}px`; body.style.background = "#ffffff"; const style = document.createElement("style"); style.textContent = css; body.append(style, clone);
    const markup = new XMLSerializer().serializeToString(body); const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}"><foreignObject width="100%" height="100%">${markup}</foreignObject></svg>`;
    const saveImage = (blob: Blob) => { const link = document.createElement("a"); const imageUrl = URL.createObjectURL(blob); link.href = imageUrl; link.download = `${fileName}.png`; link.style.display = "none"; document.body.appendChild(link); link.click(); setTimeout(() => { URL.revokeObjectURL(imageUrl); link.remove(); }, 3000); };
    const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml;charset=utf-8" })); const image = new Image(); image.onload = () => { const canvas = document.createElement("canvas"); canvas.width = width * 2; canvas.height = height * 2; const context = canvas.getContext("2d"); if (!context) return alert("圖片產生失敗"); context.scale(2, 2); context.drawImage(image, 0, 0); URL.revokeObjectURL(url); canvas.toBlob(blob => { if (blob) saveImage(blob); else alert("圖片產生失敗"); }, "image/png"); }; image.onerror = () => { URL.revokeObjectURL(url); alert("圖片產生失敗，請再試一次"); }; image.src = url;
  };
  return <section className="content business-inventory-page">
    <div className="list-head"><SectionTitle title="物件庫存件數表" subtitle="共同開發案件依人數平均計算；未對應人員的案件列入未歸屬業務"/><div className="inventory-month-controls"><b>統計月份</b><button className={month === previousMonth ? "selected" : ""} onClick={() => setMonth(previousMonth)}>上月 {shortMonth(previousMonth)}</button><button className={month === currentMonth ? "selected" : ""} onClick={() => setMonth(currentMonth)}>本月 {shortMonth(currentMonth)}</button><label className="inventory-month"><span>選月份</span><input type="month" value={month} onChange={event => setMonth(event.target.value)}/></label></div></div>
    <section className={`inventory-group-settings${groupSettingsOpen ? " open" : " collapsed"}`}><div className="inventory-group-settings-head"><div><h3>A～D 分組人員設定</h3><p>指定每位人員所屬組別及組長；預設收合以節省畫面空間。</p></div><button type="button" className="group-settings-toggle" onClick={() => setGroupSettingsOpen(value => !value)}>{groupSettingsOpen ? "收合設定" : "展開設定分組"}</button></div>{groupSettingsOpen && <div className="inventory-group-grid">{inventoryGroups.map(group => <article className={`inventory-group-card group-${group.id.toLowerCase()}`} key={group.id}><header><b>{group.id}</b><input value={group.name} onChange={event => updateInventoryGroup(group.id, { name: event.target.value })}/><button type="button" onClick={() => addInventoryMember(group.id)}>＋ 新增</button></header><div className="inventory-group-labels"><span>人員</span><span>身分</span><span>專</span><span>一般</span><span>計數</span><span></span></div>{group.members.map((member, index) => { const stock = stockForPerson(member.personId); return <div className="inventory-group-member" key={`${group.id}-${index}-${member.personId}`}><select value={member.personId} onChange={event => changeInventoryMember(group.id, index, event.target.value)}><option value="">選擇人員</option>{activeSalesPeople.map(person => <option value={person.id} key={person.id}>{person.name}</option>)}</select><select value={member.role} onChange={event => changeInventoryRole(group.id, index, event.target.value as InventoryGroupMember["role"])}><option>組長</option><option>組員</option></select><span>{numberText(stock.exclusive)}</span><span>{numberText(stock.general)}</span><strong>{numberText(stock.total)}</strong><button type="button" className="danger" onClick={() => removeInventoryMember(group.id, index)}>×</button></div>})}{!group.members.length && <div className="inventory-group-empty">尚未設定人員</div>}</article>)}</div>}</section>
    <div className="inventory-panel combined-inventory-panel" id="combined-inventory-image">
      <div className="inventory-panel-title"><div><h3>{rocMonth}進案與目前庫存統計</h3><p>本月進案 {numberText(monthlyGrandTotal)} 件　｜　目前庫存 {numberText(stockGrandTotal)} 件</p>{groupFilterButtons}</div><div className="inventory-title-actions"><button onClick={exportInventoryCanvas}>產圖</button><button className="monthly-expand-button" onClick={() => setMonthlyExpanded(value => !value)}>{monthlyExpanded ? "收合本月進案明細" : "展開本月進案明細"}</button><button className="stock-expand-button" onClick={() => setStockExpanded(value => !value)}>{stockExpanded ? "收合目前庫存明細" : "展開目前庫存明細"}</button></div></div>
      <table><colgroup><col className="identity-col"/><col className="identity-col"/><col className="monthly-person-col"/><col className="monthly-stat-col"/><col className="monthly-stat-col"/><col className="monthly-stat-col"/><col className="stock-person-col"/><col className="stock-stat-col"/><col className="stock-stat-col"/><col className="stock-stat-col"/><col className="stock-stat-col"/><col className="stock-stat-col"/><col className="stock-stat-col"/></colgroup><thead><tr><th rowSpan={2}>組別</th><th rowSpan={2}>身分</th><th className="monthly-stat-head" colSpan={4}>{rocMonth}進案統計</th><th className="stock-stat-head" colSpan={7}>目前庫存</th></tr><tr><th className="monthly-stat-subhead">人員</th><th className="monthly-stat-subhead">本月進案</th><th className="monthly-stat-subhead">本月下架</th><th className="monthly-stat-subhead">本月件數</th><th className="stock-stat-subhead">人員</th><th className="stock-stat-subhead">房專</th><th className="stock-stat-subhead">土專</th><th className="stock-stat-subhead">房一</th><th className="stock-stat-subhead">土一</th><th className="stock-stat-subhead">租件</th><th className="stock-stat-subhead">總件數</th></tr></thead>
      <tbody>{visibleGroupSections.map(section => { const rows = section.members.map(member => ({ member, monthly: monthlyRows.find(row => row.name === member.name) || emptyMonthlyRow(member.name), stock: stockRows.find(row => row.name === member.name) || emptyStockRow(member.name) })); const entered = addCategories(rows.map(item => item.monthly.entered)); const archived = addCategories(rows.map(item => item.monthly.archived)); const monthlyTotal = addCategories(rows.map(item => item.monthly.total)); const stockTotal = addCategories(rows.map(item => item.stock)); return <Fragment key={`combined-${section.id}`}><tr className={`inventory-group-heading group-${String(section.id).toLowerCase()}`}><td colSpan={13}><b>{section.name}</b><span>{section.members.length} 人</span></td></tr>{rows.map(({ member, monthly, stock }) => <Fragment key={`${section.id}-${member.name}`}><tr><td><span className={`inventory-group-badge group-${String(section.id).toLowerCase()}`}>{section.name}</span></td><td>{member.role === "組長" ? <strong className="inventory-leader-badge">組長</strong> : <span className="inventory-member-label">組員</span>}</td><td className="monthly-stat-cell person-repeat-cell">{member.name}</td><td className="monthly-stat-cell">{categorySummary(monthly.entered)}</td><td className="monthly-stat-cell">{categorySummary(monthly.archived)}</td><td className="monthly-stat-cell inventory-total"><button className="inventory-count-button" onClick={() => setMonthlyDetailName(member.name)}>{categorySummary(monthly.total, true)}</button></td><td className="stock-stat-cell person-repeat-cell">{member.name}</td><td className="stock-stat-cell">{numberText(stock.exclusiveHouse)}</td><td className="stock-stat-cell">{numberText(stock.exclusiveLand)}</td><td className="stock-stat-cell">{numberText(stock.generalHouse)}</td><td className="stock-stat-cell">{numberText(stock.generalLand)}</td><td className="stock-stat-cell">{numberText(stock.rental)}</td><td className="stock-stat-cell inventory-total"><button className="inventory-count-button" onClick={() => setStockDetailName(member.name)}>{numberText(stock.total)}</button></td></tr>{monthlyExpanded && monthly.total.total > 0 && <tr className="inventory-month-detail-row monthly-expanded-detail"><td colSpan={2}></td><td colSpan={4}><b className="inline-detail-title">{member.name}　本月進案明細</b><div className="inventory-case-list inventory-inline-detail">{monthlyItemsFor(member.name).map(({ record, action, weight }, index) => <div key={`${record.id}-${action}-${index}`}><em>{action}</em>{inventoryCaseLine(record)}<strong>{numberText(weight)}件</strong></div>)}</div></td><td colSpan={7}></td></tr>}{stockExpanded && stock.total > 0 && <tr className="inventory-month-detail-row stock-expanded-detail"><td colSpan={2}></td><td colSpan={4}></td><td colSpan={7}><b className="inline-detail-title">{member.name}　目前庫存明細</b><div className="inventory-case-list inventory-inline-detail">{stockItemsFor(member.name).map(({ record, weight }) => <div key={`stock-${record.id}`}><em>庫存</em>{inventoryCaseLine(record)}<strong>{numberText(weight)}件</strong></div>)}</div></td></tr>}</Fragment>)}<tr className="inventory-group-subtotal"><td colSpan={2}>{section.name}小計</td><td className="monthly-stat-cell">{section.name}</td><td className="monthly-stat-cell">{categorySummary(entered)}</td><td className="monthly-stat-cell">{categorySummary(archived)}</td><td className="monthly-stat-cell">{categorySummary(monthlyTotal, true)}</td><td className="stock-stat-cell">{section.name}</td><td className="stock-stat-cell">{numberText(stockTotal.exclusiveHouse)}</td><td className="stock-stat-cell">{numberText(stockTotal.exclusiveLand)}</td><td className="stock-stat-cell">{numberText(stockTotal.generalHouse)}</td><td className="stock-stat-cell">{numberText(stockTotal.generalLand)}</td><td className="stock-stat-cell">{numberText(stockTotal.rental)}</td><td className="stock-stat-cell">{numberText(stockTotal.total)}</td></tr></Fragment>; })}{!visibleGroupSections.some(section => section.members.length) && <tr><td colSpan={13} className="inventory-empty">目前沒有分組人員</td></tr>}{inventoryGroupFilter === "ALL" && <tr className="inventory-company-total"><td colSpan={5}>全公司總計</td><td>{numberText(monthlyGrandTotal)}件</td><td colSpan={6}></td><td>{numberText(stockGrandTotal)}件</td></tr>}</tbody></table>
      <small>本月件數以案件去重計算；本月進案後又在同月下架，仍只計原本的 1 件或共同開發的分攤件數。重新上架不重複計入。</small>
    </div>
    {monthlyDetailName && <div className="modal-backdrop"><div className="modal inventory-detail-modal"><div className="modal-head"><div><span>本月件數明細</span><h2>{monthlyDetailName}　總計 {numberText(monthlyRows.find(row => row.name === monthlyDetailName)?.total.total || 0)}件</h2></div><button className="close" onClick={() => setMonthlyDetailName("")}>×</button></div><div className="inventory-case-list monthly-detail-list">{monthlyDetailItems.map(({ record, action, weight }, index) => <div key={`${record.id}-${action}-${index}`}><em>{action}</em>{inventoryCaseLine(record)}<strong>{numberText(weight)}件</strong></div>)}</div><div className="modal-foot"><b>總計：{numberText(monthlyRows.find(row => row.name === monthlyDetailName)?.total.total || 0)}件</b><button onClick={() => setMonthlyDetailName("")}>完成</button></div></div></div>}
    {stockDetailName && <div className="modal-backdrop"><div className="modal inventory-detail-modal"><div className="modal-head"><div><span>目前總件數明細</span><h2>{stockDetailName}　{numberText(stockRows.find(row => row.name === stockDetailName)?.total || 0)}件</h2></div><button className="close" onClick={() => setStockDetailName("")}>×</button></div><div className="inventory-case-list monthly-detail-list stock-detail-list">{stockDetailRecords.map(record => <div key={record.id}>{inventoryCaseLine(record)}</div>)}</div><div className="modal-foot"><button onClick={() => setStockDetailName("")}>完成</button></div></div></div>}
  </section>;
}

function DeveloperTextInput({ value, onCommit }: { value: string; onCommit: (value: string) => void }) {
  // 與可正常使用中文輸入法的人員姓名欄位採用完全相同的事件順序：
  // 組字期間不回寫，選字完成後才儲存。
  return <input
    type="text"
    lang="zh-Hant-TW"
    inputMode="text"
    autoComplete="off"
    spellCheck={false}
    defaultValue={value}
    onChange={event => { if (!event.nativeEvent.isComposing) onCommit(event.currentTarget.value); }}
    onCompositionEnd={event => onCommit(event.currentTarget.value)}
    onBlur={event => onCommit(event.currentTarget.value)}
  />;
}

function Field({ fieldKey, label, record, records, setRecord }: { fieldKey: string; label: string; record: RecordItem; records: RecordItem[]; setRecord: (r: RecordItem) => void }) {
  const value = record[fieldKey] || ""; const inputValue = fieldKey === "layout" && typeShort(record.type) === "土地" ? "" : value; const set = (v: string) => setRecord(fieldKey === "propertyNo" ? { ...record, propertyNo: v, contractType: contractFromNo(v) } : fieldKey === "coverChangeNo" ? { ...record, coverChangeNo: v, coverNoChange: v.trim() ? "" : record.coverNoChange } : { ...record, [fieldKey]: v });
  const websiteInput = (key: string, siteLabel: string, expiryKey = "") => { const noneKey = `${key}None`; const none = record[noneKey] === "1"; const changeValue = (next: string) => { if (key === "windowAd" && next) { if (!/^\d+$/.test(next) || Number(next) < 1 || Number(next) > 15) return alert("櫥窗編號只能輸入 1～15"); const duplicate = records.find(item => item.id !== record.id && String(item.windowAd || "").trim() === next.trim() && item.windowAdNone !== "1"); if (duplicate) return alert(`櫥窗編號 ${next} 已由「${duplicate.caseName || duplicate.propertyNo}」使用`); } const detectedExpiry = expiryKey && !record[expiryKey] ? websiteEffectiveDate(next) : ""; setRecord({ ...record, [key]: next, ...(detectedExpiry ? { [expiryKey]: detectedExpiry } : {}) }); }; return <label className={`field website-field ${none ? "website-none" : ""}`}><span className="website-field-head"><b>{siteLabel}</b><i><input type="checkbox" checked={none} onChange={event => { if (event.target.checked && String(record[key] || "").trim() && !confirm(`${siteLabel}已有內容「${record[key]}」，確定要改成無並清除內容嗎？`)) return; setRecord({ ...record, [noneKey]: event.target.checked ? "1" : "", ...(event.target.checked ? { [key]: "", ...(expiryKey ? { [expiryKey]: "" } : {}) } : {}) }); }}/>無</i></span><input type="text" disabled={none} value={record[key] || ""} onChange={event => changeValue(event.target.value)} placeholder={none ? "不需刊登" : "輸入網站編號或註記"}/>{expiryKey && <><span className="website-expiry-label">{siteLabel}到期日期</span><input type="text" inputMode="numeric" disabled={none} value={displayRocDate(record[expiryKey] || websiteEffectiveDate(record[key] || ""))} onChange={event => setRecord({ ...record, [expiryKey]: event.target.value })} onBlur={event => setRecord({ ...record, [expiryKey]: normalizeDateInput(event.target.value) })} placeholder="例如 115/10/19"/></>}</label>; };
  if (["colorSheetHeader", "coverHeader", "websiteHeader"].includes(fieldKey)) return <div className="record-edit-section-title"><b>{label}</b><span>{fieldKey === "colorSheetHeader" ? "供彩色表 Excel 使用" : fieldKey === "coverHeader" ? "供列印新進資料封面使用" : "輸入各網站刊登編號"}</span></div>;
  if (fieldKey === "areaPaste") return <label className="field area-paste-field"><span>{label}</span><textarea rows={8} value={value} onPaste={event => { const textarea = event.currentTarget; window.setTimeout(() => { const raw = textarea.value; const differences = areaPasteDifferences(raw, parseAreaPaste(raw, record), record); if (differences.length) alert(`房管面積與原本資料不同（只比較整數）：\n${differences.map(item => `${item.label}：原本 ${item.before} 坪／房管 ${item.after} 坪`).join("\n")}`); }, 0); }} onChange={event => setRecord(parseAreaPaste(event.target.value, record))} placeholder="貼上建物面積、土地面積、建築完成日與主要建材整串文字，系統會自動抓取下方數字。"/><small>已抓取的內容仍可在下方個別修改；面積只比較整數，不比較小數點後數字。</small></label>;
  const pillChoices: Record<string, string[]> = {
    coverBottomSource: ["主約", "契變", "口頭"], coverPercentSource: ["主約", "契變", "口頭"], coverNoChange: ["無契變"], coverOriginalType: ["原稿", "草稿"], titleUndertaking: ["有切結", "無切結"],
    authorizationStatus: ["缺授", "無需要"],
    parkingOwnership: ["無車位", "停自有地", "固定車位", "車位另租", "抽籤決定", "先到先停"], parkingMethod: ["坡道/平面", "坡道/機械", "昇降/平面", "昇降/機械", "庭院", "車庫", "平移/機械"]
  };
  if (fieldKey === "coverNoChange") { const hasChangeNo = !!String(record.coverChangeNo || "").trim() && !isImportedDashPlaceholder(record.coverChangeNo); return <label className={`field cover-pill-field cover-pill-${fieldKey}`}><span>{label}</span><span className="pill-options">{hasChangeNo ? <button type="button" className="active" disabled>有契變</button> : <button type="button" className={value === "無契變" ? "active" : ""} onClick={() => setRecord(value === "無契變" ? { ...record, coverNoChange: "" } : { ...record, coverNoChange: "無契變", coverChangeNo: "", coverChangeDate: "", coverChangePurpose: "" })}>無契變</button>}</span></label>; }
  if (fieldKey === "zoningDocumentStatus") { const options = ["房屋不需要", "謄本已標示不用附", "需申請"]; return <label className={`field cover-pill-field cover-pill-${fieldKey}`}><span>{label}</span><span className="pill-options">{options.map(option => <button type="button" className={value === option ? "active" : ""} onClick={() => { if (value === option) return set(""); setRecord({ ...record, zoningDocumentStatus: option, zoningCertificateCount: "", ...(option === "需申請" ? {} : { zoningApplicationDate: "" }) }); }} key={option}>{option}</button>)}</span></label>; }
  if (pillChoices[fieldKey]) { const displayedValue = fieldKey === "parkingMethod" && !value && pillChoices.parkingMethod.includes(record.parkingType || "") ? record.parkingType : value; const selectPill = (option: string) => fieldKey === "parkingMethod" ? setRecord({ ...record, parkingMethod: displayedValue === option ? "" : option, parkingType: "" }) : set(displayedValue === option ? "" : option); return <label className={`field cover-pill-field cover-pill-${fieldKey}`}><span>{label}</span><span className="pill-options">{pillChoices[fieldKey].map(option => <button type="button" className={displayedValue === option ? "active" : ""} onClick={() => selectPill(option)} key={option}>{option}</button>)}</span></label>; }
  if (fieldKey === "reducedPrice") return null;
  if (fieldKey === "caseNameNote") return <label className="field case-name-note-field"><span>{label}{record.caseNameNoteModifiedAt && <small>修改:{displayModifiedAt(record.caseNameNoteModifiedAt)}</small>}</span><input type="text" value={value} onChange={event => setRecord({ ...record, caseNameNote: event.target.value, caseNameNoteModifiedAt: new Date().toISOString() })}/></label>;
  if (fieldKey === "developer") return <label className="field"><span>{label}</span><DeveloperTextInput value={value} onCommit={next => set(next)}/></label>;
  if (fieldKey === "showingFollowUpDueDate") return <label className="field showing-follow-up-date-field"><span>{label}</span><input type="text" inputMode="numeric" value={displayRocDate(value)} onChange={event => setRecord({ ...record, showingFollowUpDueDate: event.target.value, showingFollowUp: event.target.value ? "暫停帶看／等待業務回覆" : "", showingFollowUpDate: event.target.value ? record.showingFollowUpDate || today() : "" })} onBlur={event => { const date = normalizeDateInput(event.target.value); setRecord({ ...record, showingFollowUpDueDate: date, showingFollowUp: date ? "暫停帶看／等待業務回覆" : "", showingFollowUpDate: date ? record.showingFollowUpDate || today() : "" }); }} placeholder="例如 115/8/15"/><small>清空日期即解除追蹤</small></label>;
  if (fieldKey === "completionDate") { const parsed = record.areaPaste ? parseAreaPaste(record.areaPaste, record) : record; const shownDate = value || parsed.completionDate || ""; const yearText = String(shownDate || record.builtYear || "").match(/\d{2,4}/)?.[0] || ""; const yearNumber = Number(yearText); const westernYear = yearNumber ? (yearNumber > 1911 ? yearNumber : yearNumber + 1911) : 0; const age = westernYear ? new Date().getFullYear() - westernYear : NaN; return <label className="field completion-age-field"><span>{label}{Number.isFinite(age) && age >= 0 && <small>約 {age} 年屋</small>}</span><input type="text" inputMode="numeric" value={displayRocDate(shownDate)} onChange={event => set(event.target.value)} onBlur={event => set(normalizeDateInput(event.target.value))} placeholder="例如 074.04.16"/></label>; }
  if (["buildingPing", "indoorPing", "landPing", "registryBuildingPing", "registryIndoorPing", "landSharePing"].includes(fieldKey)) { const parsed = record.areaPaste ? parseAreaPaste(record.areaPaste, record) : record; const compared = fieldKey === "buildingPing" ? parsed.registryBuildingPing : fieldKey === "indoorPing" ? parsed.registryIndoorPing : fieldKey === "landPing" ? parsed.landSharePing : fieldKey === "registryBuildingPing" ? record.buildingPing : fieldKey === "registryIndoorPing" ? record.indoorPing : record.landPing; const fromHouseManager = ["registryBuildingPing", "registryIndoorPing", "landSharePing"].includes(fieldKey); const currentInteger = integerPing(value), comparedInteger = integerPing(compared); const mismatch = Boolean(record.areaPaste && currentInteger !== null && comparedInteger !== null && currentInteger !== comparedInteger); const prefix = fromHouseManager ? "進案" : "房管"; return <label className={`field compared-ping-field${mismatch ? " ping-mismatch" : ""}`}><span><b>{label}</b>{compared && <small>{prefix} {compared} 坪{mismatch ? "　⚠ 整數不同" : ""}</small>}</span><input inputMode="decimal" value={value} onChange={event => set(event.target.value)}/></label>; }
  if (fieldKey === "price") return <div className="price-pair"><label className="field"><span>開價（萬）</span><input inputMode="decimal" value={record.price || ""} onChange={e => setRecord({ ...record, price: e.target.value, priceModifiedAt: new Date().toISOString() })}/></label><label className="field reduced-price-field"><span>降價/調價(萬){record.reducedPrice && <small>修改：{displayModifiedAt(record.reducedPriceModifiedAt || record.lastModifiedAt)}</small>}</span><input inputMode="decimal" value={record.reducedPrice || ""} onChange={e => setRecord({ ...record, reducedPrice: e.target.value, reducedPriceModifiedAt: e.target.value ? new Date().toISOString() : "" })}/></label></div>;
  if (fieldKey === "bookLocationNo") return null;
  if (fieldKey === "bookLocationReason") {
    if (record.bookLocationType !== "旁5") return null;
    return <label className="field book-location-reason-field"><span>旁5原因 <b className="required-mark">必填</b></span><input type="text" value={value} onChange={e => set(e.target.value)} placeholder="請填寫原因"/></label>;
  }
  if (fieldKey === "contractType") return <label className="field contract-field"><span>{label}<small>EG 房一、EA 房專、LG 土一、LA 土專、EB 租一、EC 租專、RG 預一、RA 預專</small></span><input value={contractFromNo(record.propertyNo) || value} readOnly placeholder="依物件編號自動判斷"/></label>;
  if (fieldKey === "coverage") { const combinedValue = record.coverageCombined || [record.coverage, record.far].filter(Boolean).join("/"); return <label className="field coverage-combined-field"><span>建蔽率%/容積率%</span><input type="text" inputMode="decimal" value={combinedValue} onChange={event => { const raw = event.target.value.replace(/／/g, "/"); const pairs = raw.split(/[、,，\n]+/).map(value => value.trim()).filter(Boolean).map(value => value.split("/")); const coverage = pairs.map(pair => pair[0] || "").filter(Boolean).join("/"); const far = pairs.map(pair => pair[1] || "").filter(Boolean).join("/"); setRecord({ ...record, coverageCombined: raw, coverage, far }); }} placeholder="例如 60/240；兩組可輸入 60/360、80/320"/></label>; }
  if (["platform591", "price5168", "goldExposure"].includes(fieldKey)) { const expiryKey = `${fieldKey}Expiry`; const siteLabel = fieldKey === "platform591" ? "591" : fieldKey === "price5168" ? "5168" : "黃金曝光"; return websiteInput(fieldKey, siteLabel, expiryKey); }
  if (fieldKey === "yes319") return <div className="website-stack">{websiteInput("yes319", "YES319")}{websiteInput("houseinfor", "HOUSE INFOR")}</div>;
  if (fieldKey === "windowAd") return <div className="website-stack">{websiteInput("windowAd", "櫥窗（專）")}{websiteInput("led", "LED（專）")}</div>;
  if (fieldKey === "homeWeb") return websiteInput("homeWeb", "我家網");
  if (["houseinfor", "led"].includes(fieldKey)) return null;
  if (fieldKey === "bookLocationType") return <div className="field combined-book-field"><span className="combined-field-title">物件本<button type="button" className="inline-today-button" onClick={() => setRecord({ ...record, bookLocationDate: today() })}>今天</button></span><div className="book-combined-row"><input type="text" inputMode="numeric" value={displayRocDate(record.bookLocationDate || "")} onChange={e => setRecord({ ...record, bookLocationDate: e.target.value })} onBlur={e => setRecord({ ...record, bookLocationDate: normalizeDateInput(e.target.value) })} placeholder="日期，例如 115/7/29"/><div className="pill-options">{["架上", "旁5"].map(o => <button type="button" key={o} className={value === o ? "selected" : ""} onClick={() => { const websiteKeys = ["platform591", "yes319", "houseinfor", "windowAd", "led", "homeWeb", "price5168", "goldExposure"]; const expiryKeys = ["platform591Expiry", "price5168Expiry", "goldExposureExpiry"]; if (o === "旁5") setRecord({ ...record, bookLocationType: o, ...Object.fromEntries(websiteKeys.map(key => [key, "旁5"])), ...Object.fromEntries(expiryKeys.map(key => [key, ""])) }); else { if (String(record.bookLocationReason || "").trim() && !confirm("旁5原因已有填寫內容，確定改為架上？")) return; setRecord({ ...record, bookLocationType: o, ...Object.fromEntries(websiteKeys.filter(key => record[key] === "旁5").map(key => [key, ""])) }); } }}>{o}</button>)}</div></div></div>;
  if (fieldKey === "salesBook") { const selected = String(record.salesBook || "").includes("更新") ? "更新" : "製作"; return <div className="field combined-sales-field"><span className="combined-field-title">銷售本<button type="button" className="inline-today-button" onClick={() => setRecord({ ...record, salesBookDate: today() })}>今天</button></span><div className="sales-combined-row"><input type="text" inputMode="numeric" value={displayRocDate(record.salesBookDate || "")} onChange={e => setRecord({ ...record, salesBookDate: e.target.value })} onBlur={e => setRecord({ ...record, salesBookDate: normalizeDateInput(e.target.value) })} placeholder="日期，例如 115/7/29"/><div className="pill-options sales-book-options">{["製作", "更新"].map(option => <button type="button" key={option} className={selected === option ? "selected" : ""} onClick={() => setRecord({ ...record, salesBook: option })}>{option}</button>)}</div></div></div>; }
  if (["notes", "additionNotes", "attentionNotes"].includes(fieldKey)) return <label className="field span-2"><span>{label}</span><textarea value={value} onChange={e => set(e.target.value)} rows={3}/></label>;
  if (fieldKey === "zoningCertificateCount") return <label className="field"><span>{label}</span><input type="text" inputMode="numeric" value={value} onChange={event => { const count = event.target.value.replace(/\D/g, ""); setRecord({ ...record, zoningCertificateCount: count, ...(count ? { zoningDocumentStatus: "", zoningApplicationDate: "" } : {}) }); }} placeholder="請填張數"/></label>;
  if (["authorizationCopyCount", "authorizationOriginalCount"].includes(fieldKey)) return <label className="field"><span>{label}</span><input type="text" inputMode="numeric" value={value} onChange={event => set(event.target.value.replace(/\D/g, ""))} placeholder="請填張數"/></label>;
  if (fieldKey === "type") { const selectedType = selectOptions.type.find(option => typeShort(option) === typeShort(value)) || value; return <label className="field"><span>{label}</span><select value={selectedType} onChange={e => set(e.target.value)}><option value="">請選擇</option>{selectOptions.type.map(o => <option key={o} value={o}>{o}</option>)}</select></label>; }
  if (selectOptions[fieldKey]) return <label className="field"><span>{label}</span><select value={value} onChange={e => set(e.target.value)}><option value="">請選擇</option>{selectOptions[fieldKey].map(o => <option key={o}>{o}</option>)}</select></label>;
  if (fieldKey === "groupViewDate") return <label className="field"><span>{label}</span><input type="text" placeholder="例如：115年7月28日、已團看" value={value} onChange={e => set(e.target.value)}/><small>可輸入日期或中文註記</small></label>;
  if (fieldKey === "updateDate") return <label className="field update-date-field"><span>{label}</span><input type="text" inputMode="numeric" value={displayRocDate(value)} onChange={e => set(normalizeCompleteDateInput(e.target.value))} onBlur={e => set(normalizeDateInput(e.target.value))} placeholder="例如 115/7/29"/><small>{record.lastModifiedAt ? `最後修改:${displayModifiedAt(record.lastModifiedAt)}` : "尚無修改時間"}</small></label>;
  if (dateKeys.has(fieldKey)) { const zoningRequired = fieldKey === "zoningApplicationDate" && record.zoningDocumentStatus === "需申請"; const acceptsBlankText = fieldKey === "coverChangeDate"; const blankText = acceptsBlankText && String(value || "").trim() === "空白"; const invalidDate = !!value && !blankText && !validDate(normalizeDateInput(value)); const normalizeAllowedDate = (next: string) => acceptsBlankText && next.trim() === "空白" ? "空白" : normalizeDateInput(next); const setDate = (next: string) => fieldKey === "zoningApplicationDate" && next ? setRecord({ ...record, zoningApplicationDate: next, zoningDocumentStatus: "需申請", zoningCertificateCount: "" }) : set(next); return <label className={`field ${invalidDate || zoningRequired && !normalizeDateInput(value) ? "invalid" : ""}`}><span>{label}{zoningRequired && <b className="required-mark">必填</b>}</span><input type="text" inputMode={acceptsBlankText ? "text" : "numeric"} placeholder={acceptsBlankText ? "例如 7/24 或空白" : "例如 7/24"} value={blankText ? "空白" : displayRocDate(normalizeDateInput(value))} onChange={e => setDate(normalizeCompleteDateInput(e.target.value))} onBlur={e => setDate(normalizeAllowedDate(e.target.value))}/>{fieldKey !== "zoningApplicationDate" && <small>{acceptsBlankText ? "可輸入 7/24 或空白" : "可輸入 7/24，自動轉為民國日期"}</small>}</label>; }
  if (fieldKey === "layout") return <label className="field"><span>{label}<small>可輸入 1.0.1.0、1.0.1、文字</small></span><input type="text" value={inputValue} onChange={event => set(event.target.value)} onBlur={event => { const raw = event.target.value.trim(); set(/^\d+(?:\.\d+){2,3}$/.test(raw) ? layoutFull(raw, record.type) : raw); }} placeholder="例如 1.0.1 或 1.0.1.0"/></label>;
  return <label className="field"><span>{label}{fieldKey === "propertyNo" || fieldKey === "caseName" ? " *" : ""}</span><input type="text" inputMode={["price", "reducedPrice", "builtYear", "indoorPing", "buildingPing", "landPing", "coverage", "far", "zoningCertificateCount", "authorizationCopyCount", "authorizationOriginalCount"].includes(fieldKey) ? "decimal" : undefined} value={inputValue} onChange={e => set(e.target.value)}/>{fieldKey === "builtYear" && value && <small>目前換算：{ageOf(record)}</small>}</label>;
}

function SettingsPanel({ settings, setSettings, supabasePush, supabasePull, cloudSession, cloudUploadStatus, cloudUploadError, supabaseSignIn, supabaseSignOut }: { settings: Settings; setSettings: (s: Settings) => void; supabasePush: () => void; supabasePull: () => void; cloudSession: CloudSession | null; cloudUploadStatus: string; cloudUploadError: string; supabaseSignIn: (email: string, password: string, signUp?: boolean) => void; supabaseSignOut: () => void }) {
  const set = (k: keyof Settings, v: string) => setSettings({ ...settings, [k]: v });
  useEffect(() => {
    const personnelPanel = document.querySelector<HTMLElement>(".settings .personnel-panel");
    if (!personnelPanel) return;
    const panel = document.createElement("article");
    panel.className = "panel expiry-settings-panel";
    panel.innerHTML = `<h3>公司到期提醒</h3><p>591、5168 會在到期前 1 天提醒；經紀人會在到期前 1 個月提醒。</p><div class="form-grid"><label class="field"><span>591 到期日</span><input data-expiry-key="expiry591" placeholder="例如 115/8/31"></label><label class="field"><span>5168 到期日</span><input data-expiry-key="expiry5168" placeholder="例如 115/8/31"></label><label class="field"><span>經紀人到期日</span><input data-expiry-key="brokerExpiry" placeholder="例如 115/8/31"></label></div>`;
    panel.classList.remove("expiry-open");
    const toggleExpiryPanel = (event: MouseEvent) => { if ((event.target as HTMLElement).closest("input,select,textarea,button,label")) return; panel.classList.toggle("expiry-open"); };
    panel.addEventListener("click", toggleExpiryPanel);
    personnelPanel.parentElement?.insertBefore(panel, personnelPanel);
    const values: Record<string, string> = { expiry591: displayRocDate(settings.expiry591 || ""), expiry5168: displayRocDate(settings.expiry5168 || ""), brokerExpiry: displayRocDate(settings.brokerExpiry || "") };
    const handlers = Array.from(panel.querySelectorAll<HTMLInputElement>("[data-expiry-key]")).map(input => {
      input.value = values[input.dataset.expiryKey || ""] || "";
      const handler = () => setSettings({ ...settings, [input.dataset.expiryKey || ""]: normalizeDateInput(input.value) });
      input.addEventListener("blur", handler);
      return { input, handler };
    });
    return () => { panel.removeEventListener("click", toggleExpiryPanel); handlers.forEach(({ input, handler }) => input.removeEventListener("blur", handler)); panel.remove(); };
  }, [settings.expiry591, settings.expiry5168, settings.brokerExpiry]);
  useEffect(() => {
    const personnelPanel = document.querySelector<HTMLElement>(".settings .personnel-panel");
    const head = personnelPanel?.querySelector<HTMLElement>(".personnel-head");
    if (!personnelPanel || !head) return;
    personnelPanel.classList.remove("personnel-open");
    const togglePanel = (event: MouseEvent) => { if ((event.target as HTMLElement).closest("input,select,textarea,button,label")) return; personnelPanel.classList.toggle("personnel-open"); };
    personnelPanel.addEventListener("click", togglePanel);
    return () => { personnelPanel.removeEventListener("click", togglePanel); };
  }, []);
  const [cloudEmail, setCloudEmail] = useState("");
  const [cloudPassword, setCloudPassword] = useState("");
  const updatePerson = (id: string, patch: Partial<Person>) => setSettings({ ...settings, personnel: settings.personnel.map(p => p.id === id ? { ...p, ...patch } : p) });
  const reorderPerson = (id: string, rawSequence: string) => {
    const current = settings.personnel.find(person => person.id === id);
    if (!current) return;
    const sameStatus = sortPeopleBySequence(settings.personnel.filter(person => person.id !== id && person.status === current.status));
    const otherStatus = sortPeopleBySequence(settings.personnel.filter(person => person.status !== current.status));
    const requested = Math.floor(Number(rawSequence));
    const position = Number.isFinite(requested) && requested > 0 ? Math.min(requested, sameStatus.length + 1) : sameStatus.length + 1;
    sameStatus.splice(position - 1, 0, current);
    const ordered = current.status === "在職" ? [...sameStatus, ...otherStatus] : [...otherStatus, ...sameStatus];
    setSettings({ ...settings, personnel: ordered.map((person, index) => ({ ...person, sequence: String(index + 1) })) });
  };
  const personTextInput = (person: Person, field: "name" | "nationalId" | "phone" | "lineUrl", placeholder: string, type = "text") => {
    const normalize = (value: string) => field === "nationalId" ? value.toUpperCase() : value;
    const save = (value: string) => updatePerson(person.id, { [field]: normalize(value) } as Partial<Person>);
    return <input type={type} defaultValue={person[field] || ""} placeholder={placeholder}
      onChange={event => { if (!event.nativeEvent.isComposing) save(event.currentTarget.value); }}
      onCompositionEnd={event => save(event.currentTarget.value)}
      onBlur={event => save(event.currentTarget.value)} />;
  };
  const removePerson = (id: string) => {
    if (!confirm("確定刪除這位人員？刪除後序號會自動重新編排。")) return;
    const currentScrollTop = window.scrollY;
    const personnel = sortPeopleBySequence(settings.personnel.filter(person => person.id !== id)).map((person, index) => ({ ...person, sequence: String(index + 1) }));
    setSettings({ ...settings, personnel });
    requestAnimationFrame(() => requestAnimationFrame(() => window.scrollTo({ top: Math.min(currentScrollTop, Math.max(0, document.documentElement.scrollHeight - window.innerHeight)), behavior: "auto" })));
  };
  const addPerson = () => setSettings({ ...settings, personnel: [...settings.personnel, { id: newId(), sequence: String(settings.personnel.length + 1), name: "", nationalId: "", phone: "", lineUrl: "", role: "業務", status: "在職" }] });
  const activePeople = sortPeopleBySequence(settings.personnel.filter(p => p.status === "在職"));
  const formerPeople = sortPeopleBySequence(settings.personnel.filter(p => p.status === "離職"));
  const personRow = (p: Person) => <div className="person-row" key={p.id}><input key={`${p.id}-${p.sequence || ""}`} className="person-sequence" type="number" min="1" defaultValue={p.sequence || ""} onBlur={e => reorderPerson(p.id, e.currentTarget.value)} onKeyDown={e => { if (e.key === "Enter") e.currentTarget.blur(); }} placeholder="序"/>{personTextInput(p, "name", "姓名")}{personTextInput(p, "nationalId", "身分證字號")}{personTextInput(p, "phone", "手機號碼", "tel")}{personTextInput(p, "lineUrl", "貼上 LINE 網址", "url")}<select value={p.role || "業務"} onChange={e => updatePerson(p.id, { role: e.target.value as Person["role"] })}><option>業務</option><option>秘書</option></select><select value={p.status} onChange={e => updatePerson(p.id, { status: e.target.value as Person["status"] })}><option>在職</option><option>離職</option></select><button className="danger" onClick={() => removePerson(p.id)}>刪除</button></div>;
  return <section className="settings content"><SectionTitle title="系統設定" subtitle=""/><details className="supabase"><summary><span>進階：Supabase 雲端同步</span><small>{cloudSession ? `已登入：${cloudSession.email || "雲端帳號"}（${cloudUploadStatus}）` : "預設隱藏"}</small></summary><div className="supabase-body"><div className="warning">登入後，開啟系統會自動取得最新雲端資料；修改後等待 6 秒自動上傳。照片檔案不會上傳到雲端。</div><div className="form-grid"><label className="field"><span>Project URL</span><input value={settings.supabaseUrl} onChange={e => set("supabaseUrl", e.target.value)}/></label><label className="field"><span>Supabase Publishable key</span><input type="password" value={settings.supabaseKey} onChange={e => set("supabaseKey", e.target.value)} placeholder="貼上 anon / publishable key"/></label></div>{cloudSession ? <div className="backup-actions"><span className="cloud-auto-sync-status">已啟用自動下載與自動上傳</span><button className="primary" onClick={() => void supabasePush(false)}>立即重試上傳</button><button onClick={supabaseSignOut}>{cloudUploadStatus === "上傳失敗" ? "重新登入雲端帳號" : "登出雲端帳號"}</button></div> : <><div className="form-grid"><label className="field"><span>雲端登入 Email</span><input type="email" value={cloudEmail} onChange={e => setCloudEmail(e.target.value)}/></label><label className="field"><span>雲端登入密碼</span><input type="password" value={cloudPassword} onChange={e => setCloudPassword(e.target.value)}/></label></div><div className="backup-actions"><button onClick={() => void supabaseSignIn(cloudEmail, cloudPassword, false)}>登入</button><button className="primary" onClick={() => void supabaseSignIn(cloudEmail, cloudPassword, true)}>第一次使用：註冊雲端帳號</button></div></>}{cloudUploadError && <p className="cloud-upload-error">上傳未完成：{cloudUploadError}</p>}</div></details><details className="panel book-review-settings-panel"><summary><span>物件本確認日期</span></summary><div className="form-grid"><label className="field"><span>本次確認日期</span><input type="text" inputMode="numeric" value={displayRocDate(settings.bookReviewCurrentDate || "2026-07-30")} onChange={e => set("bookReviewCurrentDate", e.target.value)} onBlur={e => set("bookReviewCurrentDate", normalizeDateInput(e.target.value) || "2026-07-30")} placeholder="115/7/30"/></label><label className="field"><span>下次確認日期</span><input type="text" inputMode="numeric" value={displayRocDate(settings.bookReviewNextDate || "2026-09-30")} onChange={e => set("bookReviewNextDate", e.target.value)} onBlur={e => set("bookReviewNextDate", normalizeDateInput(e.target.value) || "2026-09-30")} placeholder="115/9/30"/></label></div></details><article className="panel personnel-panel personnel-open"><div className="personnel-head"><h3>人員設定</h3><button className="primary" onClick={addPerson}>＋ 新增人員</button></div><div className="personnel-table"><div className="person-row person-labels"><span>序</span><span>人員</span><span>身分證字號（前台密碼）</span><span>手機號碼</span><span>LINE 網址</span><span>職務</span><span>狀態</span><span>操作</span></div>{activePeople.map(personRow)}{!activePeople.length && <div className="no-person">尚未新增在職人員</div>}</div>{formerPeople.length > 0 && <details className="former-people"><summary>離職人員（{formerPeople.length}）</summary><div className="personnel-table">{formerPeople.map(personRow)}</div></details>}</article></section>;
}

function SectionTitle({ title, subtitle }: { title: string; subtitle: string }) { return <div className="section-title"><h2>{title}</h2>{subtitle && <p>{subtitle}</p>}</div>; }
function Empty({ text }: { text: string }) { return <div className="empty"><span>⌂</span><h3>{text}</h3><p>新案件請先由進案草稿確認後正式進案。</p></div>; }
