import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken} from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// The server address comes from the connection (Instance URL).
// ---------------------------------------------------------------------------
const API = {
    windows: '/installed-systems/get-all-list',
    macCount: '/mac-installed-systems/count',
    macList: '/mac-installed-systems/getMACInstalledSystemEntityByLimit',
};
const MAC_COUNT_BUFFER = 100; // extra records asked for, in case systems are added between the two calls
const MAC_COUNT_FALLBACK = 100000; // used only if the count API fails

// The Response column: false = short summary (for example "23 files downloaded | Configured"),
// true = the full text exactly as the API returns it.
const FULL_RESPONSE = false;

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

// Plain text from the user -> safe HTML, keeping line breaks
const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');

const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const dash = (s: any) => (String(s ?? '').trim() === '' ? '-' : String(s).trim());

// Report date in IST, so the value is correct even if the server runs in UTC
const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2025-11-21T13:40:45" (no Z) is only reformatted. With Z it is converted to IST.
// Result: dd-mm-yyyy hh:mm:ss
const fmtDateTime = (v: any): string => {
    const s = String(v ?? '').trim();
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
    const s = String(v ?? '').trim();
    if (!s) return 0;
    const ms = HAS_TZ.test(s) ? Date.parse(s) : Date.parse(s.replace(' ', 'T') + 'Z');
    return Number.isNaN(ms) ? 0 : ms;
};

// Finds the list in the API response: a plain array, JSON text, or an array inside an object
function extractList(body: any): any[] | null {
    let b = body;
    if (typeof b === 'string') {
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

// installationResponse is a Python style text, for example
// "{'store': [{'status': True, 'response': 'File downloaded ...'}], 'works': [{'status': True, 'message': 'Configured'}]}"
function summarizeResponse(raw: any): string {
    const s = String(raw ?? '').trim();
    if (!s || s === '{}' || s === 'null') return '';
    if (FULL_RESPONSE) return s;

    const storeIdx = s.indexOf("'store'");
    const worksIdx = s.indexOf("'works'");
    if (storeIdx < 0 && worksIdx < 0) return s.length > 300 ? s.slice(0, 300) + '...' : s;

    const parts: string[] = [];

    if (storeIdx >= 0) {
        const storePart = worksIdx > storeIdx ? s.slice(storeIdx, worksIdx) : s.slice(storeIdx);
        const ok = (storePart.match(/['"]status['"]\s*:\s*true/gi) || []).length;
        const bad = (storePart.match(/['"]status['"]\s*:\s*false/gi) || []).length;
        if (ok + bad > 0) parts.push(`${ok} file${ok === 1 ? '' : 's'} downloaded${bad > 0 ? `, ${bad} failed` : ''}`);
    }

    if (worksIdx >= 0) {
        const worksPart = s.slice(worksIdx);
        const messages: string[] = [];
        const re = /['"]message['"]\s*:\s*['"]([^'"]*)['"]/g;
        let match: RegExpExecArray | null;
        while ((match = re.exec(worksPart)) !== null) {
            if (match[1].trim()) messages.push(match[1].trim());
        }
        if (messages.length) parts.push(messages.join('; '));
        else if (/['"]status['"]\s*:\s*false/i.test(worksPart)) parts.push('Not configured');
    }

    return parts.join(' | ');
}

type SystemType = 'windows' | 'mac';
type InstalledFilter = 'both' | 'true' | 'false';
type SortKey = 'serial' | 'installedAt' | 'installReqAt';

type Row = {
    srNo: number;
    serial: string;
    installed: boolean;
    installReqAt: string;
    installedAt: string;
    response: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    systemLabel: string;
    filterLabel: string;
    hasExcel: boolean;
    totalSystems: number;
    installedCount: number;
    notInstalledCount: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, systemLabel, filterLabel, hasExcel, totalSystems, installedCount, notInstalledCount, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Serial Number" class="name">${esc(dash(r.serial))}</td>
  <td data-label="Is Installed"><span class="badge ${r.installed ? 'yes' : 'no'}">${r.installed ? 'True' : 'False'}</span></td>
  <td data-label="Install Req. At">${esc(dash(r.installReqAt))}</td>
  <td data-label="Installed At">${esc(dash(r.installedAt))}</td>
  <td data-label="Response">${esc(dash(r.response))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="6" style="padding:18px;text-align:center;color:#64748b;">No systems found for the selected filter.</td></tr>`
        : '';

    const truncated = totalSystems > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalSystems)} systems.${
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
  .intro{max-width:960px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:960px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#0f766e,#0891b2);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.92;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-total .v{color:#0f766e;} .k-yes .v{color:#16a34a;} .k-no .v{color:#dc2626;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:12px;text-transform:uppercase;letter-spacing:.4px;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;}
  .badge.yes{background:#dcfce7;color:#15803d;} .badge.no{background:#fee2e2;color:#b91c1c;}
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
      <p>${esc(systemLabel)} &middot; Is Installed: ${esc(filterLabel)} &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-total"><span class="v">${num(totalSystems)}</span><span class="l">Total Systems</span></td>
        <td class="kpi k-yes"><span class="v">${num(installedCount)}</span><span class="l">Installed</span></td>
        <td class="kpi k-no"><span class="v">${num(notInstalledCount)}</span><span class="l">Not Installed</span></td>
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Serial Number</th><th>Is Installed</th><th>Install Req. At</th><th>Installed At</th><th>Response</th>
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

export const getInstallSystem = createAction({
    auth: zioSetAmsAuth,
    name: 'get_install_system',
    displayName: 'Get Install System',
    description: 'Gets the Windows or Mac install system list (serial number, install status, install dates and response) with an Is Installed filter. Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the list of systems where the agent is installed from the Agent Management System and returns one row for each system with Serial Number, Is Installed, ' +
            'Install Request time, Installed time and the installation Response (a short summary). ' +
            'Options: Install System Type (Windows Install System or Mac Install System), Is Installed filter (Both, True or False; default Both; True returns only installed systems and False only not installed systems), ' +
            'sort column, email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows), Excel on/off, email template on/off. ' +
            'The optional Excel file always has all rows of the chosen report. The optional HTML email body has KPI cards (always based on all rows of the chosen report) and a table, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe.',
        idempotent: true,
    },
    props: {
        systemType: Property.StaticDropdown({
            displayName: 'Install System Type',
            description: 'Which report to fetch',
            required: true,
            defaultValue: 'windows',
            options: {
                options: [
                    { label: 'Windows Install System', value: 'windows' },
                    { label: 'Mac Install System', value: 'mac' },
                ],
            },
        }),
        isInstalled: Property.StaticDropdown({
            displayName: 'Is Installed',
            description: 'Both = all systems. True = only installed systems. False = only systems where the agent is not installed.',
            required: false,
            defaultValue: 'both',
            options: {
                options: [
                    { label: 'Both', value: 'both' },
                    { label: 'True (installed only)', value: 'true' },
                    { label: 'False (not installed only)', value: 'false' },
                ],
            },
        }),
        title: Property.ShortText({
            displayName: 'Report Title',
            description: 'Leave empty to use Windows Install System Report or Mac Install System Report',
            required: false,
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the install system report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'serial',
            options: {
                options: [
                    { label: 'Serial Number', value: 'serial' },
                    { label: 'Installed At (latest first)', value: 'installedAt' },
                    { label: 'Install Req. At (latest first)', value: 'installReqAt' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in the email body. Leave empty or 0 to show all rows. The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (Sr No, Serial Number, Is Installed, Install Req. At, Installed At, Response)',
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

        const systemType = ((context.propsValue.systemType as string) || 'windows') as SystemType;
        const filter = ((context.propsValue.isInstalled as string) || 'both') as InstalledFilter;
        const sortBy = ((context.propsValue.sortBy as string) || 'serial') as SortKey;
        const topText = String(context.propsValue.emailTopText ?? '');
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const systemLabel = systemType === 'mac' ? 'Mac Install System' : 'Windows Install System';
        const filterLabel = filter === 'true' ? 'True' : filter === 'false' ? 'False' : 'Both';
        const title = String(context.propsValue.title ?? '').trim() || `${systemLabel} Report`;

        // ---- fetch ----
        let url: string;
        let queryParams: Record<string, string> | undefined;
        let countFromApi = 0;

        if (systemType === 'mac') {
            // The count API tells how many records exist, so all of them come back in one call
            let perPage = MAC_COUNT_FALLBACK;
            try {
                const c = await authGet(`${baseUrl}${API.macCount}`, token, undefined, 60000);
                const n = Number(c.body?.data);
                if (Number.isFinite(n) && n >= 0) {
                    countFromApi = n;
                    perPage = n + MAC_COUNT_BUFFER;
                }
            } catch {
                // keep the fallback; if the token is bad, the list call below shows the clear error
            }
            url = `${baseUrl}${API.macList}`;
            queryParams = { pageNo: '1', perPage: String(Math.max(perPage, 1)) };
        } else {
            url = `${baseUrl}${API.windows}`;
            queryParams = undefined;
        }

        const res = await authGet(url, token, queryParams, 180000);

        const raw = extractList(res.body);
        if (raw === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(
                `Unexpected response from ${url} (status ${res.status}). Expected a list of systems. Response starts with: ${preview(res.body)}`
            );
        }

        const isTrue = (v: any) => v === true || String(v).toLowerCase() === 'true';

        // ---- filter, sort, number ----
        const list = raw
            .filter(r => r && typeof r === 'object')
            .map(r => ({
                serial: String(r.systemSerialNo ?? '').trim(),
                installed: isTrue(r.installed),
                installReqAt: fmtDateTime(r.installReqAt),
                installedAt: fmtDateTime(r.installedAt),
                reqMs: toMs(r.installReqAt),
                installedMs: toMs(r.installedAt),
                response: summarizeResponse(r.installationResponse),
            }))
            .filter(r => (filter === 'both' ? true : filter === 'true' ? r.installed : !r.installed));

        list.sort((a, b) => {
            if (sortBy === 'installedAt') return b.installedMs - a.installedMs;
            if (sortBy === 'installReqAt') return b.reqMs - a.reqMs;
            // Serial number A to Z, empty values last
            if (!a.serial && !b.serial) return 0;
            if (!a.serial) return 1;
            if (!b.serial) return -1;
            return a.serial.localeCompare(b.serial, undefined, { numeric: true, sensitivity: 'base' });
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = list.map((r, i) => ({
            srNo: i + 1,
            serial: r.serial,
            installed: r.installed,
            installReqAt: r.installReqAt,
            installedAt: r.installedAt,
            response: r.response,
        }));

        // KPI cards use all rows of the chosen report
        const totalSystems = finalRows.length;
        const installedCount = finalRows.filter(r => r.installed).length;
        const notInstalledCount = totalSystems - installedCount;

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet(systemType === 'mac' ? 'Mac Install System' : 'Windows Install System');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Serial Number', key: 'serial', width: 24 },
                { header: 'Is Installed', key: 'installed', width: 14 },
                { header: 'Install Req. At', key: 'installReqAt', width: 22 },
                { header: 'Installed At', key: 'installedAt', width: 22 },
                { header: 'Response', key: 'response', width: FULL_RESPONSE ? 90 : 50 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => {
                const row = ws.addRow({
                    srNo: r.srNo,
                    serial: r.serial,
                    installed: r.installed ? 'True' : 'False',
                    installReqAt: r.installReqAt,
                    installedAt: r.installedAt,
                    response: r.response,
                });
                row.getCell(3).font = { color: { argb: r.installed ? 'FF15803D' : 'FFB91C1C' }, bold: true };
            });
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 6 } };
            // Serial numbers must stay text
            ws.getColumn('serial').numFmt = '@';

            const buffer = await wb.xlsx.writeBuffer();
            const fileLabel = systemType === 'mac' ? 'Mac' : 'Windows';
            excelFileName = `${fileLabel}_Install_System_Report_${dateStr}.xlsx`;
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
                systemLabel,
                filterLabel,
                hasExcel: generateExcel,
                totalSystems,
                installedCount,
                notInstalledCount,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            systemType: systemLabel,
            isInstalledFilter: filterLabel,
            countFromApi,
            apiRecordCount: raw.length,
            totalSystems,
            installedCount,
            notInstalledCount,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalSystems > 0,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFileName,
            excelFile,
        };
    },
});