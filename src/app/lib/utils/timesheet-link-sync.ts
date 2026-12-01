import type { AppData } from "../../types";
import { getCenterInfoByL07, getL07FromFileName } from "./center-utils";
import { normalizeTimesheetL07, type TimesheetLinkInput } from "./timesheet-center-coverage";
import { shouldSkipTimesheetSource } from "./timesheet-input-resolver";
import { replaceTimesheetRosterRows } from "./timesheet-roster-utils";
import { formatTimesheetSyncDate } from "./timesheet-sync-date";
import { withDeadline } from "../cloud/deadline";

export const DEFAULT_TIMESHEET_FOLDER_URL = "https://drive.google.com/drive/folders/1gU6Hcrv94Bx_yv1qNTqH0vQNy7ElKzXJ";
export const MKT_LOCAL_NORTH_URL = "https://docs.google.com/spreadsheets/d/1z7DJYJAyWqBw8IXNYbEIHhGXBMumsRA4rUHT1prBsFo/edit?gid=1119129159#gid=1119129159";

type DriveFile = { id: string; name: string; modifiedTime?: string; createdTime?: string; webViewLink?: string; url?: string };
export function fetchTimesheetFolderFiles(folderId: string, timeoutMs = 60_000): Promise<DriveFile[]> {
  return withDeadline(async signal => {
    const response = await fetch(`/api/drive-folder-files?folderId=${encodeURIComponent(folderId)}`, { signal, cache: "no-store" });
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error(data.error || "Không thể lấy danh sách file từ thư mục. Vui lòng kiểm tra quyền truy cập.");
    if (!data.success || !Array.isArray(data.files)) throw new Error("Không tìm thấy file nào trong thư mục.");
    return data.files;
  }, "Tải danh sách Google Drive quá lâu. Vui lòng thử lại.", timeoutMs);
}

export async function resolveTimesheetLink(input: TimesheetLinkInput) {
  if (input.url?.trim()) return { url: input.url.trim(), date: input.date };
  const l07 = normalizeTimesheetL07(input.l07);
  if (l07.replace(/_/g, " ") === "MKT LOCAL NORTH") return { url: MKT_LOCAL_NORTH_URL, date: input.date };
  if (!l07) throw new Error("Không có mã L07 để tìm kiếm.");

  const folderId = DEFAULT_TIMESHEET_FOLDER_URL.split("/").pop()!;
  const files = await fetchTimesheetFolderFiles(folderId);
  const file = files
    .filter((candidate) => !candidate.name.toLowerCase().includes("copy")
      && !shouldSkipTimesheetSource(candidate.name, candidate.webViewLink, candidate.url)
      && normalizeTimesheetL07(getL07FromFileName(candidate.name)) === l07)
    .sort((a, b) => (Date.parse(b.modifiedTime || b.createdTime || "") || 0) - (Date.parse(a.modifiedTime || a.createdTime || "") || 0))[0];
  if (!file) throw new Error(`Không tìm thấy file nào cho trung tâm ${l07} trong thư mục GDrive.`);
  return {
    url: `https://docs.google.com/spreadsheets/d/${file.id}/edit`,
    date: formatTimesheetSyncDate(new Date(file.modifiedTime || file.createdTime || Date.now())),
  };
}

/** Include legacy IDs and filenames, but protect other configured sources. */
export function getTimesheetLinkReplacementOptions(
  data: AppData, input: TimesheetLinkInput, fileName: string,
): Parameters<typeof replaceTimesheetRosterRows>[2] {
  const targetL07 = normalizeTimesheetL07(input.l07);
  const sameCenter = data.Timesheet_InputList.filter(row =>
    row.id === input.id || (!!targetL07 && normalizeTimesheetL07(row.l07) === targetL07));
  const otherCenters = data.Timesheet_InputList.filter(row => !sameCenter.includes(row));
  return {
    sourceRowIds: new Set([input.id, ...(input.legacyRowIds || []),
      ...sameCenter.flatMap(row => [row.id, ...(row.legacyRowIds || [])])]),
    targetL07: input.l07,
    targetAeCode: input.aeCode || getCenterInfoByL07(input.l07)?.aeCode || "",
    sourceFileNames: [input.fileName, fileName, ...sameCenter.map(row => row.fileName)],
    protectedSourceRowIds: otherCenters.flatMap(row => [row.id, ...(row.legacyRowIds || [])]),
  };
}

export function applyTimesheetLinkResult(
  previous: AppData,
  input: TimesheetLinkInput,
  rows: Record<string, unknown>[],
  source: { url: string; fileName: string; date: string; lastSyncedAt?: string },
  prepared?: { original: Record<string, unknown>[]; rows: Record<string, unknown>[] },
): AppData {
  const currentInput = previous.Timesheet_InputList.find((row) => row.id === input.id);
  // A deleted or reassigned source must not reappear when its request finishes.
  if (!currentInput || normalizeTimesheetL07(currentInput.l07) !== normalizeTimesheetL07(input.l07)) return previous;
  if (currentInput.url !== input.url && currentInput.url !== source.url) return previous;
  const options = getTimesheetLinkReplacementOptions(previous, input, source.fileName);
  const roster = prepared && previous.Timesheet_Roster === prepared.original
      ? prepared.rows : replaceTimesheetRosterRows(previous.Timesheet_Roster || [], rows, options);
  const inputs = previous.Timesheet_InputList.map((row) => row.id === input.id ? {
      ...row, ...source, status: "success" as const, count: rows.length, legacyRowIds: [],
    } : row);
  // Reset to default must not resurrect sessions deleted in the live Sheet.
  // Refresh only this source in the previous baseline, keeping unrelated
  // centers' original rows and avoiding cloning the entire live roster per link.
  const originalRoster = previous.TableOriginals?.Timesheet_Roster;
  const originalInputs = previous.TableOriginals?.Timesheet_InputList;
  const baselineRoster = originalRoster && originalRoster !== previous.Timesheet_Roster
    ? replaceTimesheetRosterRows(originalRoster, rows, options) : roster;
  const baselineInputs = originalInputs
    ? originalInputs.map(row => row.id === input.id ? inputs.find(item => item.id === input.id)! : row)
    : inputs;
  return {
    ...previous,
    Timesheet_Roster: roster,
    Timesheet_InputList: inputs,
    TableOriginals: {
      ...previous.TableOriginals,
      Timesheet_Roster: baselineRoster,
      Timesheet_InputList: baselineInputs.some(row => row.id === input.id) ? baselineInputs
        : [...baselineInputs, inputs.find(row => row.id === input.id)!],
    },
  };
}
