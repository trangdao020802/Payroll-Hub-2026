/* eslint-disable @typescript-eslint/no-explicit-any */
import path from "path";
import fs from "fs";
import { google, type sheets_v4 } from "googleapis";
import { googleRosterWorkbookUrl, isRosterDateHeader, spreadsheetDayKey } from "../src/app/lib/utils/roster-spreadsheet.js";

const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

// Use a single grid snapshot. Joining two reads by row number can attach a
// shift to the wrong day if a user inserts or sorts rows during the export.
export function rosterGridValues(rows: sheets_v4.Schema$RowData[]): string[][] {
  const dateColumns = new Set<number>();
  return rows.map(({ values }, rowIndex) => {
    const cells = values || [];
    if (rowIndex < 50 && !dateColumns.size && cells.filter(cell => cell.formattedValue?.trim()).length >= 2) {
      cells.forEach((cell, index) => {
        if (isRosterDateHeader(cell.formattedValue)) dateColumns.add(index);
      });
    }
    return cells.map((cell, column) => {
      const serial = cell.effectiveValue?.numberValue;
      const type = cell.effectiveFormat?.numberFormat?.type;
      if (dateColumns.has(column) && typeof serial === "number" && (type === "DATE" || type === "DATE_TIME")) {
        return spreadsheetDayKey(serial) || (cell.formattedValue ?? "");
      }
      return cell.formattedValue ?? "";
    });
  });
}

function cleanPrivateKey(key?: string): string | undefined {
  if (!key) return undefined;
  let cleaned = key.trim();
  if ((cleaned.startsWith('"') && cleaned.endsWith('"')) || (cleaned.startsWith("'") && cleaned.endsWith("'"))) {
    cleaned = cleaned.slice(1, -1).trim();
  }
  let formatted = cleaned.replace(/\\n/g, '\n');
  if (!formatted.includes('\n')) {
    const pemMatch = formatted.match(/(-----BEGIN [A-Z ]+-----)(.*?)(-----END [A-Z ]+-----)/);
    if (pemMatch) {
      const header = pemMatch[1];
      const body = pemMatch[2].trim().replace(/\s+/g, '\n');
      const footer = pemMatch[3];
      formatted = `${header}\n${body}\n${footer}`;
    }
  }
  return formatted;
}

async function fetchWithRetry(url: string, retries = 3, delay = 1000): Promise<any> {
  const response = await fetch(url, { cache: "no-store", headers: { "Cache-Control": "no-cache" } });
  
  if (response.status === 429 && retries > 0) {
    await new Promise(resolve => setTimeout(resolve, delay));
    return fetchWithRetry(url, retries - 1, delay * 2);
  }
  return response;
}

function normalizeSheetTitle(value: unknown): string {
  return String(value || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .replace(/[^A-Z0-9]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function rosterSheetScore(title: unknown): number {
  const normalized = normalizeSheetTitle(title);
  if (normalized === "Q ROSTER") return 100;
  if (normalized === "ROSTER") return 95;
  if (!normalized.includes("ROSTER")) return 0;

  let score = normalized.startsWith("Q ROSTER") ? 85 : 75;
  if (/\b(OLD|COPY|BACKUP|ARCHIVE|TEMP)\b/.test(normalized)) score -= 35;
  return score;
}

function looksLikeRosterValues(rows: unknown[][]): boolean {
  const keywords = new Set([
    "CENTER",
    "LOCATION",
    "EMPLOYEE",
    "TEACHER",
    "DURATION",
    "HOURS",
    "CLASS",
    "CLASS NAME",
    "DATE",
    "FROM",
    "TO",
    "TASK",
    "S CODE",
    "ID NUMBER",
    "MA NV",
    "HO VA TEN",
  ]);

  return rows.slice(0, 50).some((row) => {
    let matches = 0;
    for (const cell of row || []) {
      const normalized = normalizeSheetTitle(cell);
      if (
        keywords.has(normalized) ||
        normalized.includes("CHARGE TO CENTER") ||
        normalized.includes("SO GIO") ||
        normalized.includes("GIO LAM")
      ) {
        matches++;
      }
    }
    return matches >= 2;
  });
}

function parseCsvPreview(csvText: string): string[][] {
  return csvText
    .split(/\r?\n/)
    .slice(0, 50)
    .map((line) => line.split(",").map((cell) => cell.replace(/^"|"$/g, "")));
}

function looksLikeHtmlPayload(value: string): boolean {
  const preview = String(value || "")
    .replace(/^\uFEFF/, "")
    .trimStart()
    .slice(0, 2048);
  return /^(?:<!--[\s\S]{0,512}?-->\s*)?<\s*(?:!doctype\s+html|html|head|body|script|title|meta|link)\b/i.test(
    preview,
  );
}

async function fetchPublicRosterCsv(
  spreadsheetId: string,
): Promise<{ csvText: string; sheetTitle: string } | null> {
  const candidates = ["Q_Roster", "Q Roster", "Roster", "ROSTER"];
  for (const sheetTitle of candidates) {
    const targetUrl =
      `https://docs.google.com/spreadsheets/d/${spreadsheetId}/gviz/tq` +
      `?tqx=out:csv&sheet=${encodeURIComponent(sheetTitle)}`;
    try {
      const response = await fetchWithRetry(targetUrl);
      if (!response.ok) continue;
      const csvText = await response.text();
      if (
        !csvText ||
        looksLikeHtmlPayload(csvText) ||
        !looksLikeRosterValues(parseCsvPreview(csvText))
      ) {
        continue;
      }
      return { csvText, sheetTitle };
    } catch (error) {
      console.warn(`[API] Public sheet candidate ${sheetTitle} failed:`, error);
    }
  }
  return null;
}

export default async function handler(req: any, res: any) {
  // Allow CORS
  res.setHeader("Cache-Control", "private, no-store, max-age=0");
  res.setHeader("Access-Control-Allow-Credentials", "true");
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET,OPTIONS,PATCH,DELETE,POST,PUT");
  res.setHeader(
    "Access-Control-Allow-Headers",
    "X-CSRF-Token, X-Requested-With, Accept, Accept-Version, Content-Length, Content-MD5, Content-Type, Date, X-Api-Version"
  );

  if (req.method === "OPTIONS") {
    res.status(200).end();
    return;
  }

  const { url, rosterDates } = req.body || {};
  const typedRoster = rosterDates === true;
  console.log(`[API] gs-export called for: ${url}`);
  try {
    if (!url || typeof url !== "string") {
      console.warn("[API] No URL provided in body");
      return res.status(400).json({ error: "No URL provided" });
    }

    let spreadsheetId = "";
    const credsPath = path.join(process.cwd(), "credentials.json");
    const hasEnvCreds = Boolean(
      process.env.GOOGLE_CLIENT_EMAIL && process.env.GOOGLE_PRIVATE_KEY,
    );
    const hasCredentialConfig = hasEnvCreds || fs.existsSync(credsPath);
    const published = url.includes("docs.google.com/spreadsheets/d/e/");
    const gidMatch = url.match(/[#&?]gid=([0-9]+)/);
    const hasExplicitGid = Boolean(gidMatch);

    // A public CSV has already lost the cell type and date ordering.
    if (typedRoster && (published || hasExplicitGid || !hasCredentialConfig)) {
      const workbookUrl = googleRosterWorkbookUrl(url);
      if (!workbookUrl) return res.status(400).json({ error: "Invalid Google Sheet URL" });
      try {
        const response = await fetchWithRetry(workbookUrl);
        if (!response.ok) throw new Error(`Google Sheets HTTP ${response.status}`);
        const bytes = Buffer.from(await response.arrayBuffer());
        if (bytes[0] !== 0x50 || bytes[1] !== 0x4b) throw new Error("Google Sheets chưa trả về bảng tính gốc.");
        res.setHeader("Content-Type", workbookType);
        return res.send(bytes);
      } catch (error) {
        if (published || !hasCredentialConfig) throw error;
        // A private link with a gid still needs the authenticated sheet lookup.
      }
    }
    
    // Handle Published to Web URLs (2PACX-...)
    if (!typedRoster && published) {
      const pubMatch = url.match(/\/d\/e\/([a-zA-Z0-9-_]{20,})/);
      if (pubMatch) {
        const pubId = pubMatch[1];
        const pubExportUrl = `https://docs.google.com/spreadsheets/d/e/${pubId}/pub?output=csv`;
        try {
          const resPub = await fetchWithRetry(pubExportUrl);
          if (resPub.ok) {
            const txt = await resPub.text();
            if (looksLikeHtmlPayload(txt)) {
              throw new Error("Google trả về trang HTML thay vì dữ liệu CSV.");
            }
            res.setHeader("Content-Type", "text/csv; charset=utf-8");
            return res.send(txt);
          }
        } catch (e) {
          console.warn("Published sheet fetch failed:", e);
        }
      }
    }

    const dMatch = url.match(/\/d\/([a-zA-Z0-9-_]{15,})/);
    const idMatch = url.match(/[?&]id=([a-zA-Z0-9-_]{15,})/);
    
    if (dMatch) {
      spreadsheetId = dMatch[1];
    } else if (idMatch) {
      spreadsheetId = idMatch[1];
    } else if (url.match(/^[a-zA-Z0-9-_]{15,}$/)) {
      spreadsheetId = url;
    }

    if (!spreadsheetId) return res.status(400).json({ error: "Invalid Google Sheet URL" });
    
    const gid = gidMatch?.[1] ?? "0";

    const exportUrl = `https://docs.google.com/spreadsheets/d/${spreadsheetId}/export?format=csv&gid=${gid}`;
    
    let responseOk = false;
    let csvText = "";

    if (!typedRoster && !hasExplicitGid && !hasCredentialConfig) {
      const publicRoster = await fetchPublicRosterCsv(spreadsheetId);
      if (publicRoster) {
        csvText = publicRoster.csvText;
        responseOk = true;
        res.setHeader("X-Worksheet-Name", encodeURIComponent(publicRoster.sheetTitle));
        res.setHeader(
          "Access-Control-Expose-Headers",
          "X-Spreadsheet-Name, X-Worksheet-Name",
        );
        console.log(
          `[API] Public roster sheet selected: "${publicRoster.sheetTitle}"`,
        );
      }
    }

    if (!typedRoster && !responseOk && hasExplicitGid) {
      try {
        console.log(`[API] Attempting public fetch for: ${exportUrl}`);
        const response = await fetchWithRetry(exportUrl);
        if (response.ok) {
          csvText = await response.text();
          responseOk = true;
          // Check if it's an HTML login page instead of CSV
          if (looksLikeHtmlPayload(csvText)) {
            console.log("[API] Public fetch returned HTML (login page), will fallback to credentials.");
            responseOk = false;
          } else {
            console.log("[API] Public fetch successful.");
          }
        } else {
          console.log(`[API] Public fetch returned status ${response.status}, proceeding with credentials fallback...`);
        }
      } catch (err) {
        console.warn("[API] Public fetch exception:", err);
      }
    }

    // Fallback to credentials if public fetch failed or returned HTML
    if (!responseOk) {
      let auth;

      if (hasEnvCreds) {
        auth = new google.auth.GoogleAuth({
          credentials: {
            client_email: process.env.GOOGLE_CLIENT_EMAIL,
            private_key: cleanPrivateKey(process.env.GOOGLE_PRIVATE_KEY),
          },
          scopes: ['https://www.googleapis.com/auth/drive.readonly', 'https://www.googleapis.com/auth/spreadsheets.readonly'],
        });
      } else {
        if (!fs.existsSync(credsPath)) {
          throw new Error("Không thể tải Google Sheet. Vui lòng thiết lập biến môi trường GOOGLE_CLIENT_EMAIL và GOOGLE_PRIVATE_KEY trên Vercel, hoặc thêm file credentials.json.");
        }

        auth = new google.auth.GoogleAuth({
          keyFile: credsPath,
          scopes: ['https://www.googleapis.com/auth/drive.readonly', 'https://www.googleapis.com/auth/spreadsheets.readonly'],
        });
      }

      const client = await auth.getClient();
      const drive = google.drive({ version: 'v3', auth: client as any });

      try {
        // Check file metadata first to handle Shared Drives and determine mimeType
        let fileMetadata: any = null;
        try {
          const meta = await drive.files.get({
            fileId: spreadsheetId,
            fields: 'id, name, mimeType, size, shortcutDetails',
            supportsAllDrives: true
          });
          fileMetadata = meta.data;
          
          // Resolve shortcut
          if (fileMetadata.mimeType === 'application/vnd.google-apps.shortcut' && fileMetadata.shortcutDetails?.targetId) {
            console.log(`[API] Resolving shortcut for ${fileMetadata.name} -> ${fileMetadata.shortcutDetails.targetId}`);
            spreadsheetId = fileMetadata.shortcutDetails.targetId;
            // Fetch target metadata
            const targetMeta = await drive.files.get({
              fileId: spreadsheetId,
              fields: 'id, name, mimeType, size',
              supportsAllDrives: true
            });
            fileMetadata = targetMeta.data;
          }
          
          console.log(`[API] File metadata found: ${fileMetadata.name} (${fileMetadata.mimeType})`);
          if (fileMetadata.name) {
            res.setHeader("X-Spreadsheet-Name", encodeURIComponent(fileMetadata.name));
            res.setHeader("Access-Control-Expose-Headers", "X-Spreadsheet-Name");
          }
        } catch (metaErr: any) {
          console.warn(`[API] Could not fetch file metadata for ID ${spreadsheetId}: ${metaErr.message}`);
        }

        const isGoogleDoc = fileMetadata?.mimeType?.startsWith('application/vnd.google-apps.');
        const isSpreadsheet = fileMetadata?.mimeType === 'application/vnd.google-apps.spreadsheet';

        if (isSpreadsheet) {
          try {
            const sheets = google.sheets({ version: 'v4', auth: client as any });
            const ss = await sheets.spreadsheets.get({ spreadsheetId, fields: "sheets(properties(sheetId,title))" });
            const sheetsList = ss.data.sheets || [];
            
            console.log(`[API] Sheets found in ${fileMetadata.name || spreadsheetId}:`, sheetsList.map(s => s.properties?.title));
            
            const sheetByExplicitGid = hasExplicitGid
              ? sheetsList.find(
                  (sheet) => String(sheet.properties?.sheetId ?? "") === gid,
                )
              : undefined;
            if (typedRoster && hasExplicitGid && !sheetByExplicitGid) {
              throw new Error(`Không tìm thấy sheet có gid=${gid}.`);
            }
            const rankedRosterSheets = sheetsList
              .map((sheet) => ({
                sheet,
                score: rosterSheetScore(sheet.properties?.title),
              }))
              .filter((item) => item.score > 0)
              .sort((left, right) => right.score - left.score);

            let chosenSheet = sheetByExplicitGid || rankedRosterSheets[0]?.sheet;

            if (!chosenSheet) {
              for (const sheet of sheetsList) {
                const candidateTitle = sheet.properties?.title || "";
                if (!candidateTitle) continue;
                try {
                  const escapedTitle = candidateTitle.replace(/'/g, "''");
                  const preview = await sheets.spreadsheets.values.get({
                    spreadsheetId,
                    range: `'${escapedTitle}'!1:50`,
                    valueRenderOption: "FORMATTED_VALUE",
                  });
                  if (looksLikeRosterValues(preview.data.values || [])) {
                    chosenSheet = sheet;
                    break;
                  }
                } catch (previewError) {
                  console.warn(
                    `[API] Could not inspect sheet "${candidateTitle}":`,
                    previewError,
                  );
                }
              }
            }

            if (!chosenSheet) {
              const availableSheets = sheetsList
                .map((sheet) => sheet.properties?.title)
                .filter(Boolean)
                .join(", ");
              throw new Error(
                `Không tìm thấy sheet Roster hoặc Q_Roster trong file. Các sheet hiện có: ${availableSheets || "(trống)"}`,
              );
            }

            const sheetTitle = chosenSheet.properties?.title || "Sheet1";
            console.log(`[API] Chosen sheet to export: "${sheetTitle}"`);
            res.setHeader("X-Worksheet-Name", encodeURIComponent(sheetTitle));
            res.setHeader(
              "Access-Control-Expose-Headers",
              "X-Spreadsheet-Name, X-Worksheet-Name",
            );

            // Fetch values using Sheets API and convert to CSV to ensure perfect export of correct sheet
            const escapedSheetTitle = sheetTitle.replace(/'/g, "''");
            const range = `'${escapedSheetTitle}'`;
            let rows: unknown[][];
            if (typedRoster) {
              const grid = await sheets.spreadsheets.get({
                spreadsheetId,
                ranges: [range],
                fields: "sheets(data(rowData(values(formattedValue,effectiveValue(numberValue),effectiveFormat(numberFormat(type))))))",
              });
              rows = rosterGridValues(grid.data.sheets?.[0]?.data?.[0]?.rowData || []);
            } else {
              const valuesRes = await sheets.spreadsheets.values.get({
                spreadsheetId, range, valueRenderOption: "FORMATTED_VALUE",
              });
              rows = valuesRes.data.values || [];
            }
            if (typedRoster && !looksLikeRosterValues(rows)) {
              throw new Error("Tab nguồn không có tiêu đề Roster hợp lệ; dữ liệu cũ được giữ lại.");
            }
            
            // Convert 2D array to CSV
            csvText = rows.map(row => 
              row.map(val => {
                const stringVal = val === null || val === undefined ? '' : String(val);
                if (stringVal.includes(',') || stringVal.includes('\n') || stringVal.includes('\r') || stringVal.includes('"')) {
                  return `"${stringVal.replace(/"/g, '""')}"`;
                }
                return stringVal;
              }).join(',')
            ).join('\n');
            
            responseOk = true;
          } catch (sheetErr: any) {
            // Drive CSV loses date types and its full-workbook export could
            // include unrelated private tabs. Keep the old Roster on failure.
            if (typedRoster) throw sheetErr;
            console.warn("[API] Failed fetching via Sheets API, falling back to Drive export:", sheetErr.message);
            // Fallback to Drive export
            const resDrive = await drive.files.export({
              fileId: spreadsheetId,
              mimeType: 'text/csv'
            }, { responseType: 'text' });
            
            if (resDrive.data) {
              csvText = resDrive.data as unknown as string;
              responseOk = true;
            } else {
              throw new Error("Empty response from Drive API export fallback");
            }
          }
        } else if (isGoogleDoc) {
          try {
            const resDrive = await drive.files.export({
              fileId: spreadsheetId,
              mimeType: 'text/csv'
            }, { responseType: 'text' });
            
            if (resDrive.data) {
              csvText = resDrive.data as unknown as string;
              responseOk = true;
            } else {
              throw new Error("Empty response from Drive API export");
            }
          } catch (exportErr: any) {
            console.error("Drive API export error:", exportErr.response?.data || exportErr.message);
            throw exportErr;
          }
        } else {
          // Non-Google Doc (e.g. .xlsx, .csv file uploaded to drive)
          try {
            const resMedia = await drive.files.get({
              fileId: spreadsheetId,
              alt: 'media',
              supportsAllDrives: true
            }, { responseType: 'arraybuffer' });
            
            if (resMedia.data) {
              // If it was already a CSV file, convert to string
              if (fileMetadata?.mimeType === 'text/csv') {
                const decoder = new TextDecoder('utf-8');
                csvText = decoder.decode(resMedia.data as any);
                responseOk = true;
              } else {
                // It's likely an Excel file, return as binary
                res.setHeader("Content-Type", fileMetadata?.mimeType || "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
                return res.send(Buffer.from(resMedia.data as any));
              }
            }
          } catch (mediaErr: any) {
            console.error("Direct media download error:", mediaErr.response?.data || mediaErr.message);
            throw mediaErr;
          }
        }
      } catch (driveErr: any) {
         console.error("[API] Drive API error details:", JSON.stringify(driveErr.response?.data || driveErr, null, 2));
         
         let errorMsg = driveErr.message;
         const googleError = driveErr.response?.data?.error;
         if (googleError && googleError.message) {
           errorMsg = googleError.message;
         }

         if (errorMsg && (errorMsg.includes("invalid_grant") || errorMsg.toLowerCase().includes("jwt signature"))) {
           let serviceAccountEmail = "email trong file credentials.json";
           try {
             const credsContent = fs.readFileSync(credsPath, 'utf8');
             const credsJson = JSON.parse(credsContent);
             if (credsJson.client_email) {
               serviceAccountEmail = credsJson.client_email;
             }
           } catch { /* ignore */ }
           
           throw new Error(`LỖI KHÓA LIÊN KẾT GOOGLE (Invalid JWT Signature / invalid_grant)\n\nKhóa bảo mật trong file credentials.json hiện tại đã BỊ HẾT HẠN, BỊ XÓA hoặc BỊ THU HỒI trên Google Cloud Console.\n\nCÁCH KHẮC PHỤC NHANH:\n1. Truy cập vào Google Cloud Console (https://console.cloud.google.com).\n2. Vào mục IAM & Admin -> Service Accounts (Tài khoản dịch vụ).\n3. Chọn tài khoản dịch vụ của bạn (Ví dụ: ${serviceAccountEmail}).\n4. Nhấp vào tab "Keys" (Khóa), bấm "Add Key" -> "Create new key" -> Chọn định dạng JSON rồi tải về.\n5. Đổi tên file vừa tải về thành "credentials.json" (phải viết thường chính xác).\n6. Kéo thả hoặc upload đè file "credentials.json" mới này vào cột thư mục bên trái phần mềm.\n7. Thử bấm "Đồng bộ" lại.`);
         }

         if (errorMsg && (errorMsg.toLowerCase().includes("file not found") || errorMsg.toLowerCase().includes("forbidden") || driveErr.status === 404 || driveErr.status === 403)) {
           let serviceAccountEmail = "email trong file credentials.json";
           try {
             const credsContent = fs.readFileSync(credsPath, 'utf8');
             const credsJson = JSON.parse(credsContent);
             if (credsJson.client_email) {
               serviceAccountEmail = credsJson.client_email;
             }
           } catch { /* ignore */ }
           
           throw new Error(`BẠN CHƯA CẤP QUYỀN TRUY CẬP cho file/sheet này.\n\nHÃY LÀM THEO CÁC BƯỚC SAU:\n1. Mở file/thư mục trên Google Drive.\n2. Bấm nút "Share" (Chia sẻ).\n3. Copy và dán email sau vào ô người nhận:\n👉 ${serviceAccountEmail}\n4. Chọn quyền "Viewer" (Người xem) và bấm "Send" (Gửi).`);
         }
         
         throw new Error(`[Google Drive Error] ${errorMsg}`);
      }
    }
    
    if (!responseOk) {
      throw new Error("Không thể tải Google Sheet.");
    }

    if (typedRoster && !looksLikeRosterValues(parseCsvPreview(csvText))) {
      throw new Error("Không xác minh được dữ liệu Roster từ Google Sheets; giữ dữ liệu cũ.");
    }
    if (looksLikeHtmlPayload(csvText)) {
      throw new Error(
        "Google Sheet trả về trang HTML thay vì dữ liệu. Vui lòng kiểm tra quyền chia sẻ file.",
      );
    }
    
    res.setHeader("Content-Type", "text/csv; charset=utf-8");
    return res.send(csvText);
  } catch (error: any) {
    console.error("[API] gs-export error:", error);
    return res.status(500).json({ error: `[Server Error] ${error.message}` });
  }
}
