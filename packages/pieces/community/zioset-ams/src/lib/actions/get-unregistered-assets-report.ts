import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken} from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when the single "all data" API is ready.
// Today: the paginated API. The count API gives the total, which becomes perPage,
//        so every record comes in one call.
// Later: set ENDPOINT to the new path, USE_COUNT_API = false and PAGING = {}.
// The server address comes from the connection (Instance URL).
// ---------------------------------------------------------------------------
const ENDPOINT = '/unregistered-assets/getUnRegisteredAssetsByLimit';
const COUNT_ENDPOINT = '/unregistered-assets/count';
const USE_COUNT_API = true;
const COUNT_BUFFER = 100; // extra records asked for, in case assets are added between the two calls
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

// "2025-06-30T03:38:29.000+00:00" (with time zone) is converted to IST.
// A value without time zone is only reformatted. Result: dd-mm-yyyy hh:mm:ss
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

// Operating system text from the API -> one of 4 groups.
// "darwin" contains "win", so Mac is checked before Windows.
type OsGroup = 'windows' | 'mac' | 'linux' | 'other';
const osGroup = (s: string): OsGroup => {
    const k = s.toLowerCase();
    if (/mac|darwin|os\s?x/.test(k)) return 'mac';
    if (/win/.test(k)) return 'windows';
    if (/linux|ubuntu|debian|centos|red\s?hat|rhel|fedora|suse|alma|rocky|oracle linux|unix/.test(k)) return 'linux';
    return 'other';
};
const OS_LABEL: Record<string, string> = { all: 'All', windows: 'Windows', mac: 'Mac', linux: 'Linux' };

type SortKey = 'serial' | 'computerName' | 'os' | 'addedAt';

type Row = {
    srNo: number;
    serial: string;
    computerName: string;
    os: string;
    group: OsGroup;
    addedAt: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    osLabel: string;
    hasExcel: boolean;
    totalAssets: number;
    windows: number;
    mac: number;
    linux: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, osLabel, hasExcel, totalAssets, windows, mac, linux, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Serial Number" class="name">${esc(dash(r.serial))}</td>
  <td data-label="Computer Name">${esc(dash(r.computerName))}</td>
  <td data-label="OS"><span class="badge os-${r.group}">${esc(dash(r.os))}</span></td>
  <td data-label="Added At">${esc(dash(r.addedAt))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="5" style="padding:18px;text-align:center;color:#64748b;">No unregistered assets found for the selected filter.</td></tr>`
        : '';

    const truncated = totalAssets > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalAssets)} assets.${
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
  .intro{max-width:900px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:900px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#0f766e,#0891b2);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.92;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-total .v{color:#0f766e;} .k-win .v{color:#0369a1;} .k-mac .v{color:#7c3aed;} .k-lin .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:12px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;}
  .os-windows{background:#e0f2fe;color:#0369a1;} .os-mac{background:#ede9fe;color:#6d28d9;}
  .os-linux{background:#fef3c7;color:#b45309;} .os-other{background:#e2e8f0;color:#475569;}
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
    table.data td.name{order:-1;background:#ecfeff;color:#0f766e;font-size:15px;justify-content:flex-start;}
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
      <p>Operating System: ${esc(osLabel)} &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-total"><span class="v">${num(totalAssets)}</span><span class="l">Total Assets</span></td>
        <td class="kpi k-win"><span class="v">${num(windows)}</span><span class="l">Windows</span></td>
        <td class="kpi k-mac"><span class="v">${num(mac)}</span><span class="l">Mac</span></td>
        <td class="kpi k-lin"><span class="v">${num(linux)}</span><span class="l">Linux</span></td>
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Serial Number</th><th>Computer Name</th><th>OS</th><th>Added At</th>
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

export const getUnregisteredAssets = createAction({
    auth: zioSetAmsAuth,
    name: 'get_unregistered_assets',
    displayName: 'Get Unregistered Assets',
    description: 'Gets the unregistered assets (serial number, computer name, operating system, added time) with an operating system filter. Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the list of unregistered assets from the Agent Management System and returns one row for each asset with Serial Number, Computer Name, OS and Added At (IST). ' +
            'The number of assets is read from the count API and used as perPage, so all assets come in one call. ' +
            'Options: Operating System filter (All, Windows, Mac or Linux; default All), sort column, email top text (optional message shown at the very top of the email), ' +
            'rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: total assets and how many are Windows, Mac, Linux and other (counted on the filtered list). If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows of the chosen filter (Sr No, Serial Number, Computer Name, OS, Added At). The optional HTML email body has KPI cards (always based on all filtered rows) and a table, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Install System action for systems where the agent is installed.',
        idempotent: true,
    },
    props: {
        osFilter: Property.StaticDropdown({
            displayName: 'Operating System',
            description: 'All = every unregistered asset. Windows, Mac or Linux = only that operating system.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Windows', value: 'windows' },
                    { label: 'Mac', value: 'mac' },
                    { label: 'Linux', value: 'linux' },
                ],
            },
        }),
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Unregistered Assets Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the unregistered assets report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'addedAt',
            options: {
                options: [
                    { label: 'Added At (latest first)', value: 'addedAt' },
                    { label: 'Serial Number', value: 'serial' },
                    { label: 'Computer Name', value: 'computerName' },
                    { label: 'Operating System', value: 'os' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (Sr No, Serial Number, Computer Name, OS, Added At)',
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

        const osChoice = String(context.propsValue.osFilter || 'all');
        const title = String(context.propsValue.title ?? '').trim() || 'Unregistered Assets Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'addedAt') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;
        const osLabel = OS_LABEL[osChoice] ?? 'All';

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
                `Unexpected response from ${url} (status ${res.status}). Expected a list of assets. Response starts with: ${preview(res.body)}`
            );
        }

        // ---- filter, sort, number ----
        const all = raw
            .filter(r => r && typeof r === 'object')
            .map(r => {
                const os = txt(r.operatingSystem);
                return {
                    serial: txt(r.systemSerialNumber),
                    computerName: txt(r.computerName),
                    os,
                    group: osGroup(os),
                    addedAt: fmtDateTime(r.addedDateTime),
                    addedMs: toMs(r.addedDateTime),
                };
            });
        const skippedRows = raw.length - all.length;

        const list = all.filter(r => (osChoice === 'all' ? true : r.group === osChoice));

        const cmpText = (x: string, y: string) => {
            if (!x && !y) return 0;
            if (!x) return 1; // empty values always at the end
            if (!y) return -1;
            return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
        };
        list.sort((a, b) => {
            switch (sortBy) {
                case 'serial':
                    return cmpText(a.serial, b.serial);
                case 'computerName':
                    return cmpText(a.computerName, b.computerName);
                case 'os':
                    return cmpText(a.os, b.os) || cmpText(a.computerName, b.computerName);
                default:
                    return b.addedMs - a.addedMs;
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = list.map((r, i) => ({
            srNo: i + 1,
            serial: r.serial,
            computerName: r.computerName,
            os: r.os,
            group: r.group,
            addedAt: r.addedAt,
        }));

        // KPI cards use all rows of the chosen filter
        const totalAssets = finalRows.length;
        const countGroup = (g: OsGroup) => finalRows.filter(r => r.group === g).length;
        const windows = countGroup('windows');
        const mac = countGroup('mac');
        const linux = countGroup('linux');
        const other = totalAssets - windows - mac - linux;

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Unregistered Assets');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Serial Number', key: 'serial', width: 24 },
                { header: 'Computer Name', key: 'computerName', width: 26 },
                { header: 'OS', key: 'os', width: 16 },
                { header: 'Added At', key: 'addedAt', width: 22 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r =>
                ws.addRow({ srNo: r.srNo, serial: r.serial, computerName: r.computerName, os: r.os, addedAt: r.addedAt })
            );
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 5 } };
            // Serial numbers must stay text
            ws.getColumn('serial').numFmt = '@';

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Unregistered_Assets_${osLabel}_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, osLabel, hasExcel: generateExcel, totalAssets, windows, mac, linux, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            operatingSystemFilter: osLabel,
            countFromApi,
            apiRecordCount: raw.length,
            skippedRows,
            totalAssets,
            windowsCount: windows,
            macCount: mac,
            linuxCount: linux,
            otherCount: other,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalAssets > 0,
            subject: `${title}${osChoice === 'all' ? '' : ` (${osLabel})`} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});