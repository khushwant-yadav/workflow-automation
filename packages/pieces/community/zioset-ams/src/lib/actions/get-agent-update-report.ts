import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when the single "all data" API is ready.
// Today: the paginated API. The count API gives the total, which becomes perPage,
//        so every record comes in one call.
// Later: set ENDPOINT to the new path, USE_COUNT_API = false and PAGING = {}.
// The server address comes from the connection (Instance URL).
// ---------------------------------------------------------------------------
const ENDPOINT = '/agent-update/get-all-updates';
const COUNT_ENDPOINT = '/agent-update/update-count';
const USE_COUNT_API = true;
const COUNT_BUFFER = 100; // extra records asked for, in case updates are added between the two calls
const FALLBACK_PER_PAGE = 100000; // used only if the count API fails
const PAGING: Record<string, string> = { pageNo: '1' }; // perPage is added automatically

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

// Plain text from the user -> safe HTML, keeping line breaks
const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');

const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const txt = (v: any) => (v === null || v === undefined ? '' : String(v).trim());
const dash = (s: any) => (txt(s) === '' ? '-' : txt(s));

// Report date in IST, so the value is correct even if the server runs in UTC
const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2025-12-10T18:48:00" (no time zone) is only reformatted. With a time zone it is converted to IST.
// Result: dd-mm-yyyy hh:mm:ss
const fmtDateTime = (v: any): string => {
    const s = txt(v);
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        const ms = Date.parse(s);
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)} ${iso.slice(11, 19)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return s;
    return `${m[3]}-${m[2]}-${m[1]} ${m[4] ?? '00'}:${m[5] ?? '00'}:${m[6] ?? '00'}`;
};

// "2025-12-10" -> "10-12-2025" (date only)
const fmtDate = (v: any): string => {
    const s = txt(v);
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : s;
};

// Moment in time (milliseconds), only used for sorting by date
const toMs = (v: any): number => {
    const s = txt(v);
    if (!s) return 0;
    const ms = HAS_TZ.test(s) ? Date.parse(s) : Date.parse(s.replace(' ', 'T') + 'Z');
    return Number.isNaN(ms) ? 0 : ms;
};

// Finds the list in the API response: a plain array, JSON text, or an array inside an object
function extractList(body: any): any[] | null {
    let b = body;
    if (typeof b === 'string') {
        if (b.trim() === '') return [];
        try {
            b = JSON.parse(b);
        } catch {
            return null;
        }
    }
    if (Array.isArray(b)) return b;
    if (b && typeof b === 'object') {
        for (const k of ['data', 'content', 'result', 'results', 'list', 'records', 'items']) {
            if (Array.isArray(b[k])) return b[k];
        }
        const firstArray = Object.values(b).find(v => Array.isArray(v));
        if (firstArray) return firstArray as any[];
    }
    return null;
}

const preview = (body: any) => {
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    return String(text ?? '').slice(0, 300);
};

// GET with the Bearer token. A rejected token gives a clear message instead of a bare HTTP error.
async function authGet(url: string, token: string, queryParams: Record<string, string> | undefined, timeout: number) {
    try {
        return await httpClient.sendRequest<any>({
            method: HttpMethod.GET,
            url,
            headers: { authorization: `Bearer ${token}` },
            queryParams,
            timeout,
        });
    } catch (e: any) {
        const status = e?.response?.status;
        if (status === 401 || status === 403) {
            throw new Error(
                `Authorization failed (status ${status}) for ${url}. The token was rejected. Reconnect the AMS connection and check Instance URL, username and password.`
            );
        }
        throw e;
    }
}

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

type SortKey = 'targetTime' | 'createdAt' | 'files' | 'systems';

type SystemInfo = { serial: string; updated: boolean; updatedAt: string; hostName: string };

type Row = {
    srNo: number;
    uuid: string;
    targetTime: string;
    files: string; // one file per line
    filesInline: string;
    targetSystems: number;
    updatedSystems: number;
    createdAt: string;
    systems: SystemInfo[];
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    totalUpdates: number;
    totalTargetSystems: number;
    updatedSystems: number;
    pendingSystems: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, totalUpdates, totalTargetSystems, updatedSystems, pendingSystems, shownRows } = opts;

    const tableRows = shownRows
        .map((r, i) => {
            const done = r.targetSystems > 0 && r.updatedSystems >= r.targetSystems;
            const badge = r.targetSystems === 0 ? 'none' : done ? 'yes' : r.updatedSystems > 0 ? 'part' : 'no';
            return `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="UUID" class="name">${esc(dash(r.uuid))}</td>
  <td data-label="Target Time">${esc(dash(r.targetTime))}</td>
  <td data-label="Files">${textToHtml(dash(r.files))}</td>
  <td data-label="Target Systems" class="num">${num(r.targetSystems)}</td>
  <td data-label="Updated"><span class="badge ${badge}">${num(r.updatedSystems)} / ${num(r.targetSystems)}</span></td>
  <td data-label="Created At">${esc(dash(r.createdAt))}</td>
</tr>`;
        })
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="7" style="padding:18px;text-align:center;color:#64748b;">No agent updates found.</td></tr>`
        : '';

    const truncated = totalUpdates > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalUpdates)} updates.${
              hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''
          }`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list is attached as an Excel file with this email.'
        : '';

    const intro = topText.trim() !== '' ? `<div class="intro">${textToHtml(topText.trim())}</div>` : '';

    return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${esc(title)}</title>
<style>
  body{margin:0;padding:0;background:#f0f9ff;font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;}
  .wrap{width:100%;padding:24px 12px;box-sizing:border-box;}
  .intro{max-width:1000px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:1000px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#0f766e,#0891b2);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.92;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-upd .v{color:#0f766e;} .k-sys .v{color:#0369a1;} .k-ok .v{color:#16a34a;} .k-pen .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:12px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;font-size:12px;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .badge.yes{background:#dcfce7;color:#15803d;} .badge.no{background:#fee2e2;color:#b91c1c;}
  .badge.part{background:#fef3c7;color:#b45309;} .badge.none{background:#e2e8f0;color:#475569;}
  .note{margin-top:18px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f0f9ff;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

  @media only screen and (max-width:600px){
    .intro{font-size:14px;}
    .header{padding:22px 16px;} .content{padding:16px;}
    .kpis,.kpis tbody,.kpis tr,.kpis td{display:block;width:100%;}
    .kpis{border-spacing:0;margin:0 0 12px;}
    .kpis td{margin-bottom:10px;}
    table.data thead{display:none;}
    table.data,table.data tbody,table.data tr,table.data td{display:block;width:100%;box-sizing:border-box;}
    table.data tr{display:flex;flex-direction:column;margin-bottom:12px;border:1px solid #e2e8f0;border-radius:10px;overflow:hidden;background:#fff;}
    table.data tr.alt td{background:#fff;}
    table.data td{display:flex;justify-content:space-between;align-items:center;text-align:right;border-bottom:1px solid #f1f5f9;padding:9px 12px;}
    table.data td:last-child{border-bottom:none;}
    table.data td:before{content:attr(data-label);font-weight:600;color:#64748b;text-align:left;font-size:12px;text-transform:uppercase;margin-right:12px;}
    table.data td.name{order:-1;background:#ecfeff;color:#0f766e;font-size:13px;justify-content:flex-start;}
    table.data td.name:before{content:'';margin:0;}
  }
</style>
</head>
<body>
<div class="wrap">
  ${intro}
  <div class="card">
    <div class="header">
      <h1>${esc(title)}</h1>
      <p>As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-upd"><span class="v">${num(totalUpdates)}</span><span class="l">Updates</span></td>
        <td class="kpi k-sys"><span class="v">${num(totalTargetSystems)}</span><span class="l">Target Systems</span></td>
        <td class="kpi k-ok"><span class="v">${num(updatedSystems)}</span><span class="l">Updated</span></td>
        <td class="kpi k-pen"><span class="v">${num(pendingSystems)}</span><span class="l">Pending</span></td>
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>UUID</th><th>Target Time</th><th>Files</th><th class="num">Target Systems</th><th>Updated</th><th>Created At</th>
        </tr></thead>
        <tbody>${tableRows}${emptyRow}</tbody>
      </table>

      ${note ? `<p class="note">${esc(note)}</p>` : ''}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const getAgentUpdates = createAction({
    auth: zioSetAmsAuth,
    name: 'get_agent_updates',
    displayName: 'Get Agent Updates',
    description: 'Gets the agent updates (UUID, target time, files, target systems, created date). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the list of agent updates from the Agent Management System and returns one row for each update with UUID, Target Time, Files (file name and update type), ' +
            'Target Systems (number of systems) and Created At. Each update also has how many of its target systems are already updated. ' +
            'The number of updates is read from the count API and used as perPage, so all updates come in one call. ' +
            'Options: sort column, email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), ' +
            'target systems detail sheet in Excel on/off, Excel on/off, email template on/off. ' +
            'Totals: number of updates, total target systems, updated systems and pending systems. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows (Sr No, UUID, Target Time, Files, Target Systems, Created At) and, if turned on, a second sheet with every target system (serial number, updated or not, updated at). ' +
            'The optional HTML email body has KPI cards (always based on all rows) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Install System and Get Unregistered Assets actions for installed and unregistered systems.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Agent Updates Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the agent updates report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'targetTime',
            options: {
                options: [
                    { label: 'Target Time (latest first)', value: 'targetTime' },
                    { label: 'Created At (latest first)', value: 'createdAt' },
                    { label: 'Target Systems (high to low)', value: 'systems' },
                    { label: 'Files', value: 'files' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
            required: false,
        }),
        includeSystemsSheet: Property.Checkbox({
            displayName: 'Include Target Systems Sheet In Excel',
            description: 'Turn ON to add a second Excel sheet with every target system (serial number, updated or not, updated at). The first sheet stays Sr No, UUID, Target Time, Files, Target Systems, Created At.',
            required: false,
            defaultValue: true,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (Sr No, UUID, Target Time, Files, Target Systems, Created At)',
            required: false,
            defaultValue: true,
        }),
        generateEmailTemplate: Property.Checkbox({
            displayName: 'Generate Email Template',
            description: 'Turn ON to create the responsive HTML email body',
            required: false,
            defaultValue: true,
        }),
    },

    async run(context) {
        const { baseUrl, token } = await getAmsToken(context.auth);

        const title = String(context.propsValue.title ?? '').trim() || 'Agent Updates Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'targetTime') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const includeSystemsSheet = context.propsValue.includeSystemsSheet ?? true;
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch ----
        const query: Record<string, string> = { ...PAGING };
        let countFromApi = 0;
        if (USE_COUNT_API) {
            let perPage = FALLBACK_PER_PAGE;
            try {
                const c = await authGet(`${baseUrl}${COUNT_ENDPOINT}`, token, undefined, 60000);
                const n = Number(c.body?.data);
                if (Number.isFinite(n) && n >= 0) {
                    countFromApi = n;
                    perPage = n + COUNT_BUFFER;
                }
            } catch {
                // keep the fallback; if the token is bad, the list call below shows the clear error
            }
            query['perPage'] = String(Math.max(perPage, 1));
        }

        const url = `${baseUrl}${ENDPOINT}`;
        const res = await authGet(url, token, Object.keys(query).length ? query : undefined, 180000);

        const raw = extractList(res.body);
        if (raw === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(
                `Unexpected response from ${url} (status ${res.status}). Expected a list of updates. Response starts with: ${preview(res.body)}`
            );
        }

        const isTrue = (v: any) => v === true || String(v).toLowerCase() === 'true';

        // ---- map, sort, number ----
        const valid = raw.filter(r => r && typeof r === 'object');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => {
            const fileList: any[] = Array.isArray(r.files) ? r.files : [];
            const fileTexts = fileList
                .map(f => {
                    const name = txt(f?.fileName);
                    const type = txt(f?.updateTypeLabel) || txt(f?.updateType);
                    return name ? (type ? `${name} (${type})` : name) : '';
                })
                .filter(Boolean);

            const sysList: any[] = Array.isArray(r.targetSystems) ? r.targetSystems : [];
            const systems: SystemInfo[] = sysList
                .filter(s => s && typeof s === 'object')
                .map(s => ({
                    serial: txt(s.systemSerialNumber),
                    updated: isTrue(s.updated),
                    updatedAt: fmtDateTime(s.updatedAt),
                    hostName: txt(s.hostName),
                }));

            // Target Systems = the count from the API; if it is missing, the number of systems in the list
            const apiCount = Number(r.targetSystemsCount);
            const targetSystems = Number.isFinite(apiCount) ? apiCount : systems.length;

            return {
                uuid: txt(r.uuid),
                targetTime: fmtDateTime(r.targetDateTime),
                targetMs: toMs(r.targetDateTime),
                files: fileTexts.join('\n'),
                filesInline: fileTexts.join('; '),
                targetSystems,
                updatedSystems: systems.filter(s => s.updated).length,
                createdAt: fmtDate(r.createdAt),
                createdMs: toMs(r.createdAt),
                systems,
            };
        });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'createdAt':
                    return b.createdMs - a.createdMs || b.targetMs - a.targetMs;
                case 'systems':
                    return b.targetSystems - a.targetSystems;
                case 'files':
                    return cmpText(a.filesInline, b.filesInline);
                default:
                    return b.targetMs - a.targetMs;
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map((r, i) => ({
            srNo: i + 1,
            uuid: r.uuid,
            targetTime: r.targetTime,
            files: r.files,
            filesInline: r.filesInline,
            targetSystems: r.targetSystems,
            updatedSystems: r.updatedSystems,
            createdAt: r.createdAt,
            systems: r.systems,
        }));

        // KPI cards always use all rows
        const totalUpdates = finalRows.length;
        const totalTargetSystems = finalRows.reduce((s, r) => s + r.targetSystems, 0);
        const updatedSystems = finalRows.reduce((s, r) => s + r.updatedSystems, 0);
        const pendingSystems = Math.max(totalTargetSystems - updatedSystems, 0);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const headStyle = (ws: ExcelJS.Worksheet) => {
                const head = ws.getRow(1);
                head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
                head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
                ws.views = [{ state: 'frozen', ySplit: 1 }];
            };

            const ws = wb.addWorksheet('Agent Updates');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'UUID', key: 'uuid', width: 40 },
                { header: 'Target Time', key: 'targetTime', width: 22 },
                { header: 'Files', key: 'files', width: 46 },
                { header: 'Target Systems', key: 'targetSystems', width: 16 },
                { header: 'Created At', key: 'createdAt', width: 14 },
            ];
            headStyle(ws);
            finalRows.forEach(r =>
                ws.addRow({
                    srNo: r.srNo,
                    uuid: r.uuid,
                    targetTime: r.targetTime,
                    files: r.files,
                    targetSystems: r.targetSystems,
                    createdAt: r.createdAt,
                })
            );
            ws.getColumn('files').alignment = { wrapText: true, vertical: 'top' };
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 6 } };

            if (includeSystemsSheet) {
                const ws2 = wb.addWorksheet('Target Systems');
                ws2.columns = [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Update UUID', key: 'uuid', width: 40 },
                    { header: 'Serial Number', key: 'serial', width: 22 },
                    { header: 'Host Name', key: 'hostName', width: 24 },
                    { header: 'Updated', key: 'updated', width: 12 },
                    { header: 'Updated At', key: 'updatedAt', width: 22 },
                ];
                headStyle(ws2);
                let n = 0;
                for (const r of finalRows) {
                    for (const s of r.systems) {
                        n++;
                        const row = ws2.addRow({
                            srNo: n,
                            uuid: r.uuid,
                            serial: s.serial,
                            hostName: s.hostName,
                            updated: s.updated ? 'Yes' : 'No',
                            updatedAt: s.updatedAt,
                        });
                        row.getCell(5).font = { color: { argb: s.updated ? 'FF15803D' : 'FFB91C1C' }, bold: true };
                    }
                }
                ws2.getColumn('serial').numFmt = '@';
                ws2.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 6 } };
            }

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Agent_Updates_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({
                title,
                dateStr,
                topText,
                hasExcel: generateExcel,
                totalUpdates,
                totalTargetSystems,
                updatedSystems,
                pendingSystems,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            countFromApi,
            apiRecordCount: raw.length,
            skippedRows,
            totalUpdates,
            totalTargetSystems,
            updatedSystems,
            pendingSystems,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalUpdates > 0,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});