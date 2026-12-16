import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// ---------------------------------------------------------------------------
const API = {
    templateCount: '/script-template/count', // returns a number, e.g. 4
    scriptCount: '/api/scripts/count', // returns a number, e.g. 38
    executionCounts: '/api/execution-results/dashboard-counts', // { success, failed, pending, total }
    osCount: '/api/sam/getAssetCount', // called as ?osType=WINDOWS (also MAC, LINUX), returns a number
    recent: '/api/script-dashboard/get-recent-executions', // list of recent executions
};
// Empty = the OS count API is on the same server as the AMS connection.
// If it runs on another server, write its address here, for example 'https://zensar.zioset.com'
const OS_COUNT_BASE_URL = '';
const OS_LIST: { label: string; value: string }[] = [
    { label: 'Windows', value: 'WINDOWS' },
    { label: 'Mac', value: 'MAC' },
    { label: 'Linux', value: 'LINUX' },
];
const RETRIES = 3; // tries for each call

// TEST MODE: a number above 0 keeps only that many recent executions (for example 10). 0 = all rows.
const TEST_LIMIT = 0;

const CELL_LIMIT = 32000; // an Excel cell can hold at most 32767 characters

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');
const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const numOrDash = (n: number | null) => (n === null ? '-' : num(n));
const txt = (v: any) => (v === null || v === undefined ? '' : String(v).trim());
const dash = (s: any) => (txt(s) === '' ? '-' : txt(s));
const r1 = (n: number) => Math.round(n * 10) / 10;

const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2026-11-26T04:42:05.006539Z" -> converted to IST -> "26-11-2026 10:12:05"
const fmtDateTime = (v: any): string => {
    const s = txt(v);
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        // keep at most 3 fraction digits, Date.parse does not like 6
        const ms = Date.parse(s.replace(/(\.\d{3})\d+/, '$1'));
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)} ${iso.slice(11, 19)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return s;
    return `${m[3]}-${m[2]}-${m[1]} ${m[4] ?? '00'}:${m[5] ?? '00'}:${m[6] ?? '00'}`;
};

const toMs = (v: any): number => {
    const s = txt(v);
    if (!s) return 0;
    const ms = Date.parse(s.replace(/(\.\d{3})\d+/, '$1'));
    return Number.isNaN(ms) ? 0 : ms;
};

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

// A plain number (38), a number as text ("38") or an object like { data: 38 }
function parseCount(body: any): number | null {
    let b = body;
    if (typeof b === 'string') {
        const t = b.trim();
        if (t === '') return null;
        const n = Number(t);
        if (Number.isFinite(n)) return Math.floor(n);
        try {
            b = JSON.parse(t);
        } catch {
            return null;
        }
    }
    if (typeof b === 'number') return Number.isFinite(b) ? Math.floor(b) : null;
    if (b && typeof b === 'object') {
        for (const k of ['data', 'count', 'total']) {
            if (b[k] !== undefined && b[k] !== null && Number.isFinite(Number(b[k]))) return Math.floor(Number(b[k]));
        }
    }
    return null;
}

// { success, failed, pending, total } as an object or as JSON text
function parseObject(body: any): any | null {
    let b = body;
    if (typeof b === 'string') {
        try {
            b = JSON.parse(b);
        } catch {
            return null;
        }
    }
    return b && typeof b === 'object' && !Array.isArray(b) ? b : null;
}

const preview = (body: any) => {
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    return String(text ?? '').slice(0, 300);
};

// GET with the Bearer token. A rejected token or a missing path gives a clear message.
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
            throw new Error(`Authorization failed (status ${status}) for ${url}. Reconnect the AMS connection and check Instance URL, username and password.`);
        }
        if (status === 404) {
            throw new Error(`API path not found (404): ${url}. Check the path at the top of the file and the Instance URL of the connection.`);
        }
        throw e;
    }
}

const sleep = (ms: number) => new Promise(r => setTimeout(r, ms));

// Same as authGet, but a failed call (for example a network or ngrok error) is tried again
async function authGetRetry(url: string, token: string, queryParams: Record<string, string> | undefined, timeout: number) {
    let last: any;
    for (let attempt = 1; attempt <= RETRIES; attempt++) {
        try {
            return await authGet(url, token, queryParams, timeout);
        } catch (e: any) {
            last = e;
            // a wrong token or a wrong path will not get better by trying again
            if (/Authorization failed|API path not found/.test(String(e?.message ?? ''))) throw e;
            if (attempt < RETRIES) await sleep(2000 * attempt);
        }
    }
    throw new Error(`Request failed after ${RETRIES} tries for ${url}: ${last?.message ?? last}`);
}

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

// Removes characters that are not allowed inside an Excel file and cuts very long text
const cleanCell = (s: string) => {
    const t = s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
    return t.length > CELL_LIMIT ? t.slice(0, CELL_LIMIT) + '... (truncated)' : t;
};

const oneLine = (s: string, max: number) => {
    const t = s.replace(/\s+/g, ' ').trim();
    return t.length > max ? t.slice(0, max) + '...' : t;
};

// A short text for the email: the error, else the "message" of the output, else the start of the output
function outputPreview(stdout: string, stderr: string): string {
    if (stderr.trim()) return 'Error: ' + oneLine(stderr, 110);
    const m = stdout.match(/"message"\s*:\s*"((?:[^"\\]|\\.)*)"/i);
    if (m) return oneLine(m[1].replace(/\\"/g, '"').replace(/\\\\/g, '\\').replace(/\\[nrt]/g, ' '), 120);
    return oneLine(stdout, 120);
}

const isSuccess = (status: string) => status.toUpperCase() === 'SUCCESS';
const statusClass = (s: string) => {
    const k = s.toUpperCase();
    return k === 'SUCCESS' ? 'st-green' : k === 'FAILED' || k === 'ERROR' || k === 'FAILURE' ? 'st-red' : 'st-amber';
};

type SortKey = 'startedAt' | 'scriptName' | 'serial' | 'status';

type Row = {
    srNo: number;
    scriptName: string;
    hostName: string;
    runId: string;
    serial: string;
    stdout: string;
    stderr: string;
    startedAt: string;
    finishedAt: string;
    returnCode: number | null;
    status: string;
    durationSec: number | null;
    scriptId: string;
};

type Dash = {
    templates: number | null;
    scripts: number | null;
    success: number | null;
    failed: number | null;
    pending: number | null;
    total: number | null;
    os: { name: string; count: number | null }[];
};

const barHtml = (p: number, label: string, color: string) =>
    `<div class="track"><div class="fill" style="width:${Math.max(0, Math.min(100, p))}%;background:${color}"></div></div><span class="pct">${esc(label)}</span>`;

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    failedSections: string[];
    d: Dash;
    finished: number | null;
    completion: number | null;
    successRate: number | null;
    recentTotal: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, failedSections, d, finished, completion, successRate, recentTotal, shownRows } = opts;

    // execution status table
    const statusLines: { name: string; count: number | null; color: string }[] = [
        { name: 'Success', count: d.success, color: '#16a34a' },
        { name: 'Failed', count: d.failed, color: '#dc2626' },
        { name: 'Pending', count: d.pending, color: '#f59e0b' },
    ];
    const hasStatus = statusLines.some(s => s.count !== null);
    const total = d.total ?? 0;
    const statusRows = statusLines
        .filter(s => s.count !== null)
        .map((s, i) => {
            const p = total > 0 ? r1(((s.count as number) / total) * 100) : 0;
            return `<tr class="${i % 2 ? 'alt' : ''}"><td class="name">${esc(s.name)}</td><td class="num">${num(s.count)}</td><td>${barHtml(p, `${p}%`, s.color)}</td></tr>`;
        })
        .join('');

    // OS distribution table
    const osKnown = d.os.filter(o => o.count !== null);
    const osSum = osKnown.reduce((s, o) => s + (o.count as number), 0);
    const osRows = osKnown
        .map((o, i) => {
            const p = osSum > 0 ? r1(((o.count as number) / osSum) * 100) : 0;
            return `<tr class="${i % 2 ? 'alt' : ''}"><td class="name">${esc(o.name)}</td><td class="num">${num(o.count)}</td><td>${barHtml(p, `${p}%`, '#0891b2')}</td></tr>`;
        })
        .join('');

    // recent executions
    const tableRows = shownRows
        .map((r, i) => {
            const out = outputPreview(r.stdout, r.stderr);
            return `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Script Name" class="name">${esc(dash(r.scriptName))}</td>
  <td data-label="Serial Number">${esc(dash(r.serial))}</td>
  <td data-label="Host Name">${esc(dash(r.hostName))}</td>
  <td data-label="Status"><span class="badge ${statusClass(r.status)}">${esc(dash(r.status))}</span></td>
  <td data-label="Result Code" class="num">${r.returnCode === null ? '-' : r.returnCode}</td>
  <td data-label="Execution Start">${esc(dash(r.startedAt))}</td>
  <td data-label="Duration" class="num">${r.durationSec === null ? '-' : r.durationSec + 's'}</td>
  <td data-label="Output">${esc(dash(out))}</td>
</tr>`;
        })
        .join('');
    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="9" style="padding:18px;text-align:center;color:#64748b;">No recent executions found.</td></tr>`
        : '';

    const notes: string[] = [];
    if (recentTotal > shownRows.length) {
        notes.push(`Showing the first ${num(shownRows.length)} of ${num(recentTotal)} recent executions.${hasExcel ? ' The complete list with the full output and error text is attached as an Excel file with this email.' : ''}`);
    } else if (hasExcel) {
        notes.push('The complete dashboard report, with the full output and error text of every execution, is attached as an Excel file with this email.');
    }
    if (failedSections.length) {
        notes.push(`Some parts could not be loaded and are missing or shown as - in this report: ${failedSections.join(', ')}.`);
    }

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
  .kpi .s{font-size:12px;color:#475569;display:block;margin-top:2px;}
  .k-tpl .v{color:#7c3aed;} .k-scr .v{color:#0369a1;} .k-fin .v{color:#16a34a;} .k-pen .v{color:#d97706;} .k-tot .v{color:#0f766e;}
  .sub{margin:22px 0 8px;font-size:12px;font-weight:700;color:#0f766e;text-transform:uppercase;letter-spacing:.5px;}
  table.mini,table.data{width:100%;border-collapse:collapse;font-size:13px;margin-bottom:6px;}
  table.mini th,table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.mini td,table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.mini tr.alt td,table.data tr.alt td{background:#f8feff;}
  th.num,td.num{text-align:right;}
  td.name{font-weight:600;}
  .track{display:inline-block;width:110px;height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden;vertical-align:middle;}
  .fill{height:8px;}
  .pct{font-size:12px;color:#475569;margin-left:6px;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .st-green{background:#dcfce7;color:#15803d;} .st-red{background:#fee2e2;color:#b91c1c;} .st-amber{background:#fef3c7;color:#b45309;}
  .note{margin-top:10px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f0f9ff;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

  @media only screen and (max-width:600px){
    .intro{font-size:14px;}
    .header{padding:22px 16px;} .content{padding:16px;}
    .kpis,.kpis tbody,.kpis tr,.kpis td{display:block;width:100%;}
    .kpis{border-spacing:0;margin:0 0 12px;}
    .kpis td{margin-bottom:10px;}
    .track{width:70px;}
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
      <p>Script Runner Dashboard &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tpl"><span class="v">${numOrDash(d.templates)}</span><span class="l">Templates</span></td>
        <td class="kpi k-scr"><span class="v">${numOrDash(d.scripts)}</span><span class="l">Scripts</span></td>
        <td class="kpi k-fin"><span class="v">${numOrDash(finished)}</span><span class="l">Finished</span><span class="s">${numOrDash(d.success)} success &middot; ${numOrDash(d.failed)} failed</span></td>
        <td class="kpi k-pen"><span class="v">${numOrDash(d.pending)}</span><span class="l">Pending</span></td>
        <td class="kpi k-tot"><span class="v">${numOrDash(d.total)}</span><span class="l">Total Executions</span><span class="s">${completion === null ? '-' : completion + '%'} completed</span></td>
      </tr></table>

      ${
          hasStatus
              ? `<p class="sub">Script execution status${successRate === null ? '' : ` &middot; ${successRate}% success rate of finished`}</p>
      <table class="mini">
        <thead><tr><th>Status</th><th class="num">Executions</th><th>Share of total</th></tr></thead>
        <tbody>${statusRows}</tbody>
      </table>`
              : ''
      }

      ${
          osKnown.length
              ? `<p class="sub">Target distribution by OS</p>
      <table class="mini">
        <thead><tr><th>Operating System</th><th class="num">Systems</th><th>Share</th></tr></thead>
        <tbody>${osRows}</tbody>
      </table>`
              : ''
      }

      <p class="sub">Recent executions</p>
      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Script Name</th><th>Serial Number</th><th>Host Name</th><th>Status</th><th class="num">Result Code</th><th>Execution Start</th><th class="num">Duration</th><th>Output</th>
        </tr></thead>
        <tbody>${tableRows}${emptyRow}</tbody>
      </table>

      ${notes.map(n => `<p class="note">${esc(n)}</p>`).join('')}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const getScriptRunnerDashboardReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_script_runner_dashboard_report',
    displayName: 'Get Script Runner Dashboard Report',
    description: 'Gets the Script Runner dashboard (templates, scripts, finished and pending executions, target systems by OS and recent executions). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the Script Runner dashboard of the Agent Management System in one call and returns: total script templates (/script-template/count), total scripts (/api/scripts/count), ' +
            'execution counts success, failed, pending and total (/api/execution-results/dashboard-counts; finished = success + failed), the target distribution (number of systems per operating system: Windows, Mac, Linux), ' +
            'and the list of recent executions (/api/script-dashboard/get-recent-executions) with Script Name, Host Name, Script Run ID, Serial Number, Standard Output, Standard Error, Execution Start, Finish Date Time, Result Code, Status, Duration and Script ID. ' +
            'Totals: completion percent (finished divided by total) and success rate (success divided by finished). ' +
            'Options: sort column for the recent executions, email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'If one of the APIs fails, the other parts are still returned and the failed part is listed in failedSections. ' +
            'The optional Excel file has the sheets Dashboard Summary, Target Distribution and Recent Executions (all rows with the full output and error text). ' +
            'The optional HTML email body shows KPI cards, the execution status, the OS distribution and a table of recent executions with a short output preview, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Execution Results report for the full list of all executions, the Get Script Management action for scripts and their target systems, and the Get Location Wise Execution Report action for counts by location.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Script Runner Dashboard Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the script runner dashboard report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            description: 'Order of the recent executions',
            required: false,
            defaultValue: 'startedAt',
            options: {
                options: [
                    { label: 'Execution Start (latest first)', value: 'startedAt' },
                    { label: 'Script Name', value: 'scriptName' },
                    { label: 'Serial Number', value: 'serial' },
                    { label: 'Status', value: 'status' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many recent executions to show in the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (sheets Dashboard Summary, Target Distribution and Recent Executions)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Script Runner Dashboard Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'startedAt') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const osBase = (OS_COUNT_BASE_URL.trim() || baseUrl).replace(/\/+$/, '');

        // ---- fetch: every call catches its own error, so one failing API does not stop the others ----
        type CallResult = { ok: true; body: any } | { ok: false; reason: string };
        const safe = (url: string, query?: Record<string, string>): Promise<CallResult> =>
            authGetRetry(url, token, query, 120000).then(
                (res): CallResult => ({ ok: true, body: res.body }),
                (e: any): CallResult => ({ ok: false, reason: String(e?.message ?? e) })
            );

        const results = await Promise.all([
            safe(`${baseUrl}${API.templateCount}`),
            safe(`${baseUrl}${API.scriptCount}`),
            safe(`${baseUrl}${API.executionCounts}`),
            safe(`${baseUrl}${API.recent}`),
            ...OS_LIST.map(o => safe(`${osBase}${API.osCount}`, { osType: o.value })),
        ]);
        const [rTemplates, rScripts, rCounts, rRecent, ...rOs] = results;

        const failedSections: string[] = [];
        const reasons: string[] = [];
        const check = (name: string, r: CallResult, ok: boolean) => {
            if (!r.ok) {
                failedSections.push(name);
                reasons.push(`${name}: ${r.reason}`);
            } else if (!ok) {
                failedSections.push(name);
                reasons.push(`${name}: unexpected response ${preview(r.body)}`);
            }
        };

        // ---- read the counts ----
        const templates = rTemplates.ok ? parseCount(rTemplates.body) : null;
        check('Templates', rTemplates, templates !== null);
        const scripts = rScripts.ok ? parseCount(rScripts.body) : null;
        check('Scripts', rScripts, scripts !== null);

        const obj = rCounts.ok ? parseObject(rCounts.body) : null;
        check('Execution Counts', rCounts, obj !== null);
        const pick = (k: string): number | null => (obj && obj[k] !== undefined && obj[k] !== null && Number.isFinite(Number(obj[k])) ? Math.floor(Number(obj[k])) : null);
        const success = pick('success');
        const failed = pick('failed');
        const pending = pick('pending');
        let total = pick('total');
        if (total === null && success !== null && failed !== null && pending !== null) total = success + failed + pending;

        const os = OS_LIST.map((o, i) => {
            const r = rOs[i];
            const c = r.ok ? parseCount(r.body) : null;
            check(`OS ${o.label}`, r, c !== null);
            return { name: o.label, count: c };
        });

        let recentList: any[] | null = null;
        if (rRecent.ok) recentList = extractList(rRecent.body);
        check('Recent Executions', rRecent, recentList !== null);

        if (results.every(r => !r.ok)) {
            throw new Error(`All dashboard APIs failed. ${reasons.join(' | ')}`);
        }

        const d: Dash = { templates, scripts, success, failed, pending, total, os };
        const finished = success !== null && failed !== null ? success + failed : null;
        const completion = finished !== null && total !== null && total > 0 ? r1((finished / total) * 100) : null;
        const successRate = success !== null && finished !== null && finished > 0 ? r1((success / finished) * 100) : null;

        // ---- recent executions ----
        let raw = recentList ?? [];
        if (TEST_LIMIT > 0 && raw.length > TEST_LIMIT) raw = raw.slice(0, TEST_LIMIT);

        const mapped = raw
            .filter(r => r && typeof r === 'object')
            .map(r => {
                const stdout = txt(r.stdout);
                const stderr = txt(r.stderr);
                const startedMs = toMs(r.startedAt);
                const finishedMs = toMs(r.finishedAt);
                const rc = txt(r.returnCode) === '' ? null : Number(r.returnCode);
                const hostFromOutput = (stdout.match(/"HostName"\s*:\s*"([^"]+)"/i) || [])[1] || '';
                return {
                    scriptName: txt(r.scriptName),
                    hostName: txt(r.hostName) || hostFromOutput.trim(),
                    runId: txt(r.runUuid),
                    serial: txt(r.systemSerialNumber),
                    stdout,
                    stderr,
                    startedAt: fmtDateTime(r.startedAt),
                    finishedAt: fmtDateTime(r.finishedAt),
                    startedMs,
                    returnCode: rc !== null && Number.isFinite(rc) ? rc : null,
                    status: txt(r.status).toUpperCase(),
                    durationSec: startedMs > 0 && finishedMs >= startedMs ? Math.round(((finishedMs - startedMs) / 1000) * 10) / 10 : null,
                    scriptId: txt(r.scriptId),
                };
            });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'scriptName':
                    return cmpText(a.scriptName, b.scriptName) || b.startedMs - a.startedMs;
                case 'serial':
                    return cmpText(a.serial, b.serial) || b.startedMs - a.startedMs;
                case 'status':
                    return cmpText(a.status, b.status) || b.startedMs - a.startedMs;
                default:
                    return b.startedMs - a.startedMs;
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map(({ startedMs, ...r }, i) => ({ srNo: i + 1, ...r }));
        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        const osKnownSum = os.reduce((s, o) => s + (o.count ?? 0), 0);
        const osDistribution = os.map(o => ({
            os: o.name,
            systems: o.count,
            sharePercent: o.count !== null && osKnownSum > 0 ? r1((o.count / osKnownSum) * 100) : 0,
        }));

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

            // 1. Dashboard Summary
            const ws0 = wb.addWorksheet('Dashboard Summary');
            ws0.columns = [
                { header: 'Metric', key: 'metric', width: 32 },
                { header: 'Value', key: 'value', width: 16 },
                { header: 'Note', key: 'note', width: 50 },
            ];
            headStyle(ws0);
            const sum: [string, number | string | null, string][] = [
                ['Total Templates', templates, ''],
                ['Total Scripts', scripts, ''],
                ['Finished Executions', finished, 'success + failed'],
                ['Success', success, ''],
                ['Failed', failed, ''],
                ['Pending Executions', pending, ''],
                ['Total Executions', total, ''],
                ['Completion %', completion, 'finished / total'],
                ['Success Rate %', successRate, 'success / finished'],
                ['Total Target Systems (by OS)', osKnownSum, 'Windows + Mac + Linux'],
            ];
            sum.forEach(([metric, value, note]) => {
                if (value !== null) ws0.addRow({ metric, value, note });
            });
            if (failedSections.length) ws0.addRow({ metric: 'Parts not loaded', value: '', note: failedSections.join(', ') });

            // 2. Target Distribution
            const ws1 = wb.addWorksheet('Target Distribution');
            ws1.columns = [
                { header: 'Operating System', key: 'os', width: 22 },
                { header: 'Systems', key: 'systems', width: 14 },
                { header: 'Share (%)', key: 'sharePercent', width: 14 },
            ];
            headStyle(ws1);
            osDistribution.forEach(o => ws1.addRow({ os: o.os, systems: o.systems === null ? '' : o.systems, sharePercent: o.systems === null ? '' : o.sharePercent }));
            const totalRow = ws1.addRow({ os: 'Total', systems: osKnownSum, sharePercent: osKnownSum > 0 ? 100 : 0 });
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFEFF' } };

            // 3. Recent Executions
            const ws2 = wb.addWorksheet('Recent Executions');
            ws2.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Script Name', key: 'scriptName', width: 42 },
                { header: 'Host Name', key: 'hostName', width: 22 },
                { header: 'Script Run ID', key: 'runId', width: 24 },
                { header: 'Serial Number', key: 'serial', width: 18 },
                { header: 'Standard Output', key: 'stdout', width: 60 },
                { header: 'Standard Error', key: 'stderr', width: 40 },
                { header: 'Execution Start', key: 'startedAt', width: 22 },
                { header: 'Finish Date & Time', key: 'finishedAt', width: 22 },
                { header: 'Result Code', key: 'returnCode', width: 13 },
                { header: 'Status', key: 'status', width: 12 },
                { header: 'Duration (sec)', key: 'durationSec', width: 15 },
                { header: 'Script ID', key: 'scriptId', width: 11 },
            ];
            headStyle(ws2);
            finalRows.forEach(r => {
                const row = ws2.addRow({
                    srNo: r.srNo,
                    scriptName: r.scriptName,
                    hostName: r.hostName,
                    runId: r.runId,
                    serial: r.serial,
                    stdout: cleanCell(r.stdout),
                    stderr: cleanCell(r.stderr),
                    startedAt: r.startedAt,
                    finishedAt: r.finishedAt,
                    returnCode: r.returnCode === null ? '' : r.returnCode,
                    status: r.status,
                    durationSec: r.durationSec === null ? '' : r.durationSec,
                    scriptId: r.scriptId,
                });
                row.getCell(11).font = { bold: true, color: { argb: isSuccess(r.status) ? 'FF15803D' : 'FFB91C1C' } };
            });
            ws2.getColumn('runId').numFmt = '@';
            ws2.getColumn('serial').numFmt = '@';
            ws2.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 13 } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Script_Runner_Dashboard_Report_${dateStr}.xlsx`;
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
                failedSections,
                d,
                finished,
                completion,
                successRate,
                recentTotal: finalRows.length,
                shownRows,
            });
        }

        const hasData = [templates, scripts, success, failed, pending, total].some(v => v !== null && v > 0) || osKnownSum > 0 || finalRows.length > 0;

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            totalTemplates: templates,
            totalScripts: scripts,
            finishedCount: finished,
            successCount: success,
            failedCount: failed,
            pendingCount: pending,
            totalExecutions: total,
            completionPercent: completion,
            successRatePercent: successRate,
            osDistribution,
            totalTargetSystems: osKnownSum,
            recentExecutionsCount: finalRows.length,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            loadedAll: failedSections.length === 0,
            failedSections,
            failureReasons: reasons.slice(0, 10),
            hasData,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});