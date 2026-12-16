import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// Flow: script list -> location wise counts (per script and status)
//       -> location wise details (per script, location and status).
// ---------------------------------------------------------------------------
const SCRIPTS_ENDPOINT = '/api/script-dashboard/targetSystems-count';
const LOCATION_ENDPOINT = '/api/execution-results/location-wise';
const DETAIL_ENDPOINT = '/api/execution-results/location-wise-data';
const ALL_STATUSES = ['SUCCESS', 'FAILED', 'PENDING'];
const PARALLEL = 5; // how many calls run together
const RETRIES = 3; // tries for each call
const OUTPUT_CAP = 3000; // characters of stdout / stderr kept in one Excel cell

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');
const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const txt = (v: any) => (v === null || v === undefined ? '' : String(v).trim());
const dash = (s: any) => (txt(s) === '' ? '-' : txt(s));
const pct = (part: number, whole: number) => (whole > 0 ? Math.round((part / whole) * 1000) / 10 : 0);
const cap = (s: string) => (s.length > OUTPUT_CAP ? s.slice(0, OUTPUT_CAP) + ' ...(cut)' : s);

const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2026-02-04T15:58:13.832869Z" -> IST -> "04-02-2026 21:28:13"
const fmtDateTime = (v: any): string => {
    const s = txt(v);
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        const ms = Date.parse(s.replace(/(\.\d{3})\d+/, '$1')); // Date.parse does not like 6 fraction digits
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)} ${iso.slice(11, 19)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return s;
    return `${m[3]}-${m[2]}-${m[1]} ${m[4] ?? '00'}:${m[5] ?? '00'}:${m[6] ?? '00'}`;
};

// "OneTimeList" -> "One Time"
const groupLabel = (k: string) =>
    k.replace(/List$/i, '').replace(/_/g, ' ').replace(/([a-z0-9])([A-Z])/g, '$1 $2').trim();

function parseBody(body: any): any {
    if (typeof body === 'string') {
        if (body.trim() === '') return [];
        try {
            return JSON.parse(body);
        } catch {
            return null;
        }
    }
    return body;
}

// A plain list, or a list inside "data" (and similar names)
function extractList(body: any): any[] | null {
    const b = parseBody(body);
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

// The script list comes as { data: { OneTimeList: [...], <other>List: [...] } }
function extractScripts(body: any): any[] | null {
    const b = parseBody(body);
    if (Array.isArray(b)) return b.map(x => ({ ...x, __group: '' }));
    if (b && typeof b === 'object') {
        const d = b.data && typeof b.data === 'object' ? b.data : b;
        if (Array.isArray(d)) return d.map((x: any) => ({ ...x, __group: '' }));
        const items: any[] = [];
        let found = false;
        for (const [k, v] of Object.entries(d)) {
            if (Array.isArray(v)) {
                found = true;
                for (const x of v) items.push({ ...x, __group: groupLabel(k) });
            }
        }
        return found ? items : null;
    }
    return null;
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
            throw new Error(`API path not found (404): ${url}. Check the paths at the top of the file and the Instance URL of the connection.`);
        }
        throw e;
    }
}

const sleep = (ms: number) => new Promise(r => setTimeout(r, ms));

// Same as authGet, but a failed call (for example a network error) is tried again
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

// Runs fn for every item, a few at a time
async function runPool<T>(items: T[], limit: number, fn: (x: T) => Promise<void>): Promise<void> {
    let next = 0;
    const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
        for (;;) {
            const i = next++;
            if (i >= items.length) return;
            await fn(items[i]);
        }
    });
    await Promise.all(workers);
}

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

const STATUS_LABEL: Record<string, string> = { all: 'All', SUCCESS: 'Success', FAILED: 'Failed', PENDING: 'Pending' };
const STATUS_RANK: Record<string, number> = { FAILED: 1, PENDING: 2, SUCCESS: 3 };
const statusClass = (s: string) => (s === 'SUCCESS' ? 'st-green' : s === 'FAILED' ? 'st-red' : s === 'PENDING' ? 'st-amber' : 'st-other');

type SortKey = 'scriptId' | 'name' | 'targets' | 'success' | 'failed' | 'pending';
type Counts = { success: number; failed: number; pending: number };

type ScriptRow = {
    srNo: number;
    scriptId: string;
    name: string;
    group: string;
    targetCount: number;
    success: number;
    failed: number;
    pending: number;
    total: number;
    successPer: number;
    completionPer: number;
};

type LocRow = { scriptId: string; scriptName: string; location: string; success: number; failed: number; pending: number };

type DetailRow = {
    scriptId: string;
    scriptName: string;
    location: string;
    status: string;
    serial: string;
    hostName: string;
    startedAt: string;
    finishedAt: string;
    returnCode: string;
    runUuid: string;
    receivedAt: string;
    stdout: string;
    stderr: string;
};

type LocTotal = { location: string; success: number; failed: number; pending: number; total: number };

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    totalScripts: number;
    totalTargets: number;
    success: number;
    failed: number;
    pending: number;
    locTotals: LocTotal[];
    shownRows: ScriptRow[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, totalScripts, totalTargets, success, failed, pending, locTotals, shownRows } = opts;

    const scriptRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Script ID">${esc(dash(r.scriptId))}</td>
  <td data-label="Script Name" class="name">${esc(dash(r.name))}</td>
  <td data-label="Targets" class="num">${num(r.targetCount)}</td>
  <td data-label="Success" class="num ok">${num(r.success)}</td>
  <td data-label="Failed" class="num bad">${num(r.failed)}</td>
  <td data-label="Pending" class="num wait">${num(r.pending)}</td>
  <td data-label="Success %" class="num">${r.successPer}%</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="8" style="padding:18px;text-align:center;color:#64748b;">No scripts found.</td></tr>`
        : '';

    const locRows = locTotals
        .map(
            (l, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Location" class="name">${esc(dash(l.location))}</td>
  <td data-label="Success" class="num ok">${num(l.success)}</td>
  <td data-label="Failed" class="num bad">${num(l.failed)}</td>
  <td data-label="Pending" class="num wait">${num(l.pending)}</td>
  <td data-label="Total" class="num">${num(l.total)}</td>
</tr>`
        )
        .join('');

    const locTable = locTotals.length
        ? `<h3 class="sec">Location Wise Summary</h3>
<table class="data">
  <colgroup><col style="width:36%"><col style="width:16%"><col style="width:16%"><col style="width:16%"><col style="width:16%"></colgroup>
  <thead><tr><th>Location</th><th class="num">Success</th><th class="num">Failed</th><th class="num">Pending</th><th class="num">Total</th></tr></thead>
  <tbody>${locRows}</tbody>
</table>`
        : '';

    const truncated = totalScripts > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalScripts)} scripts.${hasExcel ? ' The complete data is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The script wise, location wise and system wise execution details are attached as an Excel file with this email.'
        : '';

    const intro = topText.trim() !== '' ? `<div class="intro">${textToHtml(topText.trim())}</div>` : '';
    const tags = filterLabel ? `<div class="tags"><span class="tag">${esc(filterLabel)}</span></div>` : '';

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
  .tags{margin:0 0 16px;}
  .tag{display:inline-block;padding:4px 12px;margin:0 8px 6px 0;border-radius:999px;background:#ecfeff;color:#0f766e;font-size:12px;font-weight:700;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-scr .v{color:#0f766e;} .k-tar .v{color:#0369a1;} .k-ok .v{color:#16a34a;} .k-bad .v{color:#dc2626;} .k-wait .v{color:#d97706;}
  h3.sec{margin:24px 0 8px;font-size:15px;color:#0f766e;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  table.data td.ok{color:#15803d;font-weight:600;} table.data td.bad{color:#b91c1c;font-weight:600;} table.data td.wait{color:#b45309;font-weight:600;}
  .note{margin-top:18px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f0f9ff;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

  @media only screen and (max-width:600px){
    .intro{font-size:14px;}
    .header{padding:22px 16px;} .content{padding:16px;}
    .kpis,.kpis tbody,.kpis tr,.kpis td{display:block;width:100%;}
    .kpis{border-spacing:0;margin:0 0 12px;}
    .kpis td{margin-bottom:10px;}
    table.data{table-layout:auto;}
    table.data colgroup{display:none;}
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
      <p>Script Management &middot; Location Wise Execution &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-scr"><span class="v">${num(totalScripts)}</span><span class="l">Scripts</span></td>
        <td class="kpi k-tar"><span class="v">${num(totalTargets)}</span><span class="l">Target Systems</span></td>
        <td class="kpi k-ok"><span class="v">${num(success)}</span><span class="l">Success</span></td>
        <td class="kpi k-bad"><span class="v">${num(failed)}</span><span class="l">Failed</span></td>
        <td class="kpi k-wait"><span class="v">${num(pending)}</span><span class="l">Pending</span></td>
      </tr></table>

      <h3 class="sec">Script Wise Execution</h3>
      <table class="data">
        <colgroup><col style="width:6%"><col style="width:9%"><col style="width:31%"><col style="width:11%"><col style="width:11%"><col style="width:10%"><col style="width:11%"><col style="width:11%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Script ID</th><th>Script Name</th><th class="num">Targets</th><th class="num">Success</th><th class="num">Failed</th><th class="num">Pending</th><th class="num">Success %</th>
        </tr></thead>
        <tbody>${scriptRows}${emptyRow}</tbody>
      </table>

      ${locTable}

      ${note ? `<p class="note">${esc(note)}</p>` : ''}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const getLocationWiseExecutionReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_location_wise_execution_report',
    displayName: 'Get Location Wise Execution Report',
    description: 'Gets the collective Script Management execution report: for every script the success, failed and pending counts, location wise totals and system wise details. Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Builds the collective execution report of Script Management from the Agent Management System. ' +
            'Step 1 reads all scripts (/api/script-dashboard/targetSystems-count: script id, script name, target count and schedule group such as One Time). ' +
            'Step 2 reads, for every script and every status (SUCCESS, FAILED, PENDING), the location wise counts (/api/execution-results/location-wise). ' +
            'Step 3 (optional) reads, for every script, location and status, the system wise details (/api/execution-results/location-wise-data: serial number, host name, started, finished, return code, run id, received time, output). ' +
            'Returns one row for each script with Target Count, Success, Failed, Pending, Total, Success % and Completion %, plus location wise totals. ' +
            'Options: script IDs (comma separated, empty means all scripts), status filter (All, Success, Failed, Pending), include system wise details on/off, include script output (stdout and stderr) on/off, ' +
            'sort column, email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: scripts, target systems, success, failed and pending. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file has the sheets Script Summary, Location Wise, Location Total and, when details are on, Execution Details. ' +
            'The optional HTML email body has KPI cards, the script wise table and the location wise summary. ' +
            'The action returns counts and the file, not the rows. Calls that fail are listed in the output and do not stop the report. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Script Management action for the script list with approval and target systems.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Location Wise Execution Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the location wise execution report below. Leave empty to show nothing.',
            required: false,
        }),
        scriptIds: Property.ShortText({
            displayName: 'Script IDs',
            description: 'Optional. Comma separated script IDs, for example 1,3,7. Leave empty for all scripts. Good for testing with a few scripts.',
            required: false,
        }),
        statusFilter: Property.StaticDropdown({
            displayName: 'Status',
            description: 'All = Success, Failed and Pending. Or fetch only one status.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Success only', value: 'SUCCESS' },
                    { label: 'Failed only', value: 'FAILED' },
                    { label: 'Pending only', value: 'PENDING' },
                ],
            },
        }),
        includeDetails: Property.Checkbox({
            displayName: 'Include System Wise Details',
            description: 'Turn ON to call the location wise data API and add the Execution Details sheet (serial number, host name, times, return code). Turn OFF for a much faster report with only counts.',
            required: false,
            defaultValue: true,
        }),
        includeOutput: Property.Checkbox({
            displayName: 'Include Script Output In Excel',
            description: 'Turn ON to add stdout and stderr columns to the Execution Details sheet (long text is cut at 3000 characters).',
            required: false,
            defaultValue: true,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'scriptId',
            options: {
                options: [
                    { label: 'Script ID', value: 'scriptId' },
                    { label: 'Script Name', value: 'name' },
                    { label: 'Target Systems (high to low)', value: 'targets' },
                    { label: 'Success (high to low)', value: 'success' },
                    { label: 'Failed (high to low)', value: 'failed' },
                    { label: 'Pending (high to low)', value: 'pending' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many scripts to show in the email table. Leave empty or 0 to show all (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file with all the data',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Location Wise Execution Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const idFilter = String(context.propsValue.scriptIds ?? '')
            .split(/[,\s;]+/)
            .map(x => x.trim())
            .filter(Boolean);
        const statusChoice = String(context.propsValue.statusFilter || 'all');
        const includeDetails = context.propsValue.includeDetails ?? true;
        const includeOutput = context.propsValue.includeOutput ?? true;
        const sortBy = ((context.propsValue.sortBy as string) || 'scriptId') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const statuses = statusChoice === 'all' ? ALL_STATUSES : [statusChoice];
        const failures: string[] = [];

        // ---- step 1: the scripts ----
        const scriptsUrl = `${baseUrl}${SCRIPTS_ENDPOINT}`;
        const scriptsRes = await authGetRetry(scriptsUrl, token, undefined, 120000);
        const rawScripts = extractScripts(scriptsRes.body);
        if (rawScripts === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(`Unexpected response from ${scriptsUrl} (status ${scriptsRes.status}). Expected the script list. Response starts with: ${preview(scriptsRes.body)}`);
        }

        const seen = new Set<string>();
        const scripts = rawScripts
            .filter(r => r && typeof r === 'object' && txt(r.scriptId) !== '')
            .map(r => ({
                scriptId: txt(r.scriptId),
                name: txt(r.scriptName),
                group: txt(r.__group),
                targetCount: Number(r.targetCount ?? 0) || 0,
            }))
            .filter(s => {
                if (seen.has(s.scriptId)) return false; // a script that is in two lists is counted once
                seen.add(s.scriptId);
                return true;
            })
            .filter(s => (idFilter.length ? idFilter.includes(s.scriptId) : true));

        // ---- step 2: location wise counts for every script and status ----
        const counts = new Map<string, Map<string, Counts>>(); // scriptId -> location -> counts
        const countTasks: { scriptId: string; status: string }[] = [];
        for (const s of scripts) for (const st of statuses) countTasks.push({ scriptId: s.scriptId, status: st });

        await runPool(countTasks, PARALLEL, async t => {
            try {
                const res = await authGetRetry(`${baseUrl}${LOCATION_ENDPOINT}`, token, { scriptId: t.scriptId, status: t.status }, 60000);
                const list = extractList(res.body);
                if (list === null) throw new Error(`Unexpected response. Response starts with: ${preview(res.body)}`);
                let byLoc = counts.get(t.scriptId);
                if (!byLoc) {
                    byLoc = new Map();
                    counts.set(t.scriptId, byLoc);
                }
                for (const x of list) {
                    if (!x || typeof x !== 'object') continue;
                    const loc = txt(x.location) || 'Unknown';
                    const c = Number(x.count ?? 0) || 0;
                    const cur = byLoc.get(loc) ?? { success: 0, failed: 0, pending: 0 };
                    if (t.status === 'SUCCESS') cur.success += c;
                    else if (t.status === 'FAILED') cur.failed += c;
                    else cur.pending += c;
                    byLoc.set(loc, cur);
                }
            } catch (e: any) {
                failures.push(`counts script ${t.scriptId} ${t.status}: ${String(e?.message ?? e).slice(0, 150)}`);
            }
        });

        // ---- step 3: system wise details for every script, location and status ----
        const details: DetailRow[] = [];
        let detailCalls = 0;
        let detailRowsExpected = 0;
        if (includeDetails) {
            const nameOf = new Map(scripts.map(s => [s.scriptId, s.name]));
            const detailTasks: { scriptId: string; location: string; status: string; expected: number }[] = [];
            for (const s of scripts) {
                const byLoc = counts.get(s.scriptId);
                if (!byLoc) continue;
                for (const [loc, c] of byLoc) {
                    if (statuses.includes('SUCCESS') && c.success > 0) detailTasks.push({ scriptId: s.scriptId, location: loc, status: 'SUCCESS', expected: c.success });
                    if (statuses.includes('FAILED') && c.failed > 0) detailTasks.push({ scriptId: s.scriptId, location: loc, status: 'FAILED', expected: c.failed });
                    if (statuses.includes('PENDING') && c.pending > 0) detailTasks.push({ scriptId: s.scriptId, location: loc, status: 'PENDING', expected: c.pending });
                }
            }
            detailRowsExpected = detailTasks.reduce((s, t) => s + t.expected, 0);

            await runPool(detailTasks, PARALLEL, async t => {
                detailCalls++;
                try {
                    const res = await authGetRetry(
                        `${baseUrl}${DETAIL_ENDPOINT}`,
                        token,
                        { scriptId: t.scriptId, location: t.location, status: t.status },
                        180000
                    );
                    const list = extractList(res.body);
                    if (list === null) throw new Error(`Unexpected response. Response starts with: ${preview(res.body)}`);
                    for (const x of list) {
                        if (!x || typeof x !== 'object') continue;
                        details.push({
                            scriptId: t.scriptId,
                            scriptName: txt(x.scriptName) || nameOf.get(t.scriptId) || '',
                            location: t.location,
                            status: txt(x.status).toUpperCase() || t.status,
                            serial: txt(x.systemSerialNumber),
                            hostName: txt(x.hostName),
                            startedAt: fmtDateTime(x.startedAt),
                            finishedAt: fmtDateTime(x.finishedAt),
                            returnCode: txt(x.returnCode),
                            runUuid: txt(x.runUuid),
                            receivedAt: fmtDateTime(x.receivedAt),
                            stdout: cap(txt(x.stdout)),
                            stderr: cap(txt(x.stderr)),
                        });
                    }
                } catch (e: any) {
                    failures.push(`details script ${t.scriptId} ${t.location} ${t.status}: ${String(e?.message ?? e).slice(0, 150)}`);
                }
            });

            details.sort(
                (a, b) =>
                    cmpText(a.scriptId, b.scriptId) ||
                    (STATUS_RANK[a.status] ?? 9) - (STATUS_RANK[b.status] ?? 9) ||
                    cmpText(a.location, b.location) ||
                    cmpText(a.serial, b.serial)
            );
        }

        // ---- build the script rows ----
        const scriptRows = scripts.map(s => {
            const byLoc = counts.get(s.scriptId);
            let success = 0, failed = 0, pending = 0;
            if (byLoc) for (const c of byLoc.values()) { success += c.success; failed += c.failed; pending += c.pending; }
            const total = success + failed + pending;
            return {
                scriptId: s.scriptId,
                name: s.name,
                group: s.group,
                targetCount: s.targetCount,
                success,
                failed,
                pending,
                total,
                successPer: pct(success, total),
                completionPer: pct(success + failed, total),
            };
        });

        scriptRows.sort((a, b) => {
            switch (sortBy) {
                case 'name':
                    return cmpText(a.name, b.name);
                case 'targets':
                    return b.targetCount - a.targetCount;
                case 'success':
                    return b.success - a.success;
                case 'failed':
                    return b.failed - a.failed;
                case 'pending':
                    return b.pending - a.pending;
                default:
                    return cmpText(a.scriptId, b.scriptId);
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: ScriptRow[] = scriptRows.map((r, i) => ({ srNo: i + 1, ...r }));

        // ---- location wise rows and totals ----
        const locRows: LocRow[] = [];
        const locMap = new Map<string, LocTotal>();
        for (const r of finalRows) {
            const byLoc = counts.get(r.scriptId);
            if (!byLoc) continue;
            for (const [loc, c] of byLoc) {
                locRows.push({ scriptId: r.scriptId, scriptName: r.name, location: loc, success: c.success, failed: c.failed, pending: c.pending });
                const t = locMap.get(loc) ?? { location: loc, success: 0, failed: 0, pending: 0, total: 0 };
                t.success += c.success;
                t.failed += c.failed;
                t.pending += c.pending;
                t.total += c.success + c.failed + c.pending;
                locMap.set(loc, t);
            }
        }
        locRows.sort((a, b) => cmpText(a.scriptId, b.scriptId) || cmpText(a.location, b.location));
        const locTotals = [...locMap.values()].sort((a, b) => b.total - a.total || cmpText(a.location, b.location));

        // KPI cards always use all scripts
        const totalScripts = finalRows.length;
        const totalTargets = finalRows.reduce((s, r) => s + r.targetCount, 0);
        const success = finalRows.reduce((s, r) => s + r.success, 0);
        const failed = finalRows.reduce((s, r) => s + r.failed, 0);
        const pending = finalRows.reduce((s, r) => s + r.pending, 0);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();
        const parts: string[] = [];
        if (statusChoice !== 'all') parts.push(`Status: ${STATUS_LABEL[statusChoice]}`);
        if (idFilter.length) parts.push(`Scripts: ${idFilter.join(', ')}`);
        const filterLabel = parts.join(' | ');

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
            const totalStyle = (row: ExcelJS.Row) => {
                row.font = { bold: true };
                row.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFEFF' } };
            };

            // Sheet 1: script wise
            const ws1 = wb.addWorksheet('Script Summary');
            ws1.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Script ID', key: 'scriptId', width: 14 },
                { header: 'Script Name', key: 'name', width: 44 },
                { header: 'Schedule Group', key: 'group', width: 16 },
                { header: 'Target Count', key: 'targetCount', width: 14 },
                { header: 'Success', key: 'success', width: 12 },
                { header: 'Failed', key: 'failed', width: 12 },
                { header: 'Pending', key: 'pending', width: 12 },
                { header: 'Total', key: 'total', width: 12 },
                { header: 'Success %', key: 'successPer', width: 12 },
                { header: 'Completion %', key: 'completionPer', width: 14 },
            ];
            headStyle(ws1);
            finalRows.forEach(r => ws1.addRow(r));
            ws1.getColumn('scriptId').numFmt = '@';
            ['successPer', 'completionPer'].forEach(k => (ws1.getColumn(k).numFmt = '0.0'));
            const tot = ws1.addRow({
                srNo: '',
                name: 'Total',
                targetCount: totalTargets,
                success,
                failed,
                pending,
                total: success + failed + pending,
                successPer: pct(success, success + failed + pending),
                completionPer: pct(success + failed, success + failed + pending),
            });
            totalStyle(tot);
            ws1.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 11 } };

            // Sheet 2: script and location wise
            const ws2 = wb.addWorksheet('Location Wise');
            ws2.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Script ID', key: 'scriptId', width: 14 },
                { header: 'Script Name', key: 'scriptName', width: 44 },
                { header: 'Location', key: 'location', width: 22 },
                { header: 'Success', key: 'success', width: 12 },
                { header: 'Failed', key: 'failed', width: 12 },
                { header: 'Pending', key: 'pending', width: 12 },
                { header: 'Total', key: 'total', width: 12 },
            ];
            headStyle(ws2);
            locRows.forEach((r, i) => ws2.addRow({ srNo: i + 1, ...r, total: r.success + r.failed + r.pending }));
            ws2.getColumn('scriptId').numFmt = '@';
            totalStyle(ws2.addRow({ srNo: '', scriptName: 'Total', success, failed, pending, total: success + failed + pending }));
            ws2.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 8 } };

            // Sheet 3: location wise across all scripts
            const ws3 = wb.addWorksheet('Location Total');
            ws3.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Location', key: 'location', width: 26 },
                { header: 'Success', key: 'success', width: 12 },
                { header: 'Failed', key: 'failed', width: 12 },
                { header: 'Pending', key: 'pending', width: 12 },
                { header: 'Total', key: 'total', width: 12 },
                { header: 'Success %', key: 'successPer', width: 12 },
            ];
            headStyle(ws3);
            locTotals.forEach((l, i) => ws3.addRow({ srNo: i + 1, ...l, successPer: pct(l.success, l.total) }));
            ws3.getColumn('successPer').numFmt = '0.0';
            totalStyle(ws3.addRow({ srNo: '', location: 'Total', success, failed, pending, total: success + failed + pending, successPer: pct(success, success + failed + pending) }));
            ws3.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 7 } };

            // Sheet 4: system wise details
            if (includeDetails) {
                const ws4 = wb.addWorksheet('Execution Details');
                const cols: Partial<ExcelJS.Column>[] = [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Script ID', key: 'scriptId', width: 14 },
                    { header: 'Script Name', key: 'scriptName', width: 40 },
                    { header: 'Location', key: 'location', width: 20 },
                    { header: 'Status', key: 'status', width: 12 },
                    { header: 'Serial Number', key: 'serial', width: 20 },
                    { header: 'Host Name', key: 'hostName', width: 24 },
                    { header: 'Started At', key: 'startedAt', width: 22 },
                    { header: 'Finished At', key: 'finishedAt', width: 22 },
                    { header: 'Return Code', key: 'returnCode', width: 12 },
                    { header: 'Run ID', key: 'runUuid', width: 22 },
                    { header: 'Received At', key: 'receivedAt', width: 22 },
                ];
                if (includeOutput) {
                    cols.push({ header: 'Output (stdout)', key: 'stdout', width: 50 }, { header: 'Error (stderr)', key: 'stderr', width: 40 });
                }
                ws4.columns = cols;
                headStyle(ws4);
                details.forEach((d, i) => {
                    const row = ws4.addRow({ srNo: i + 1, ...d });
                    row.getCell(5).font = { bold: true, color: { argb: d.status === 'SUCCESS' ? 'FF15803D' : d.status === 'FAILED' ? 'FFB91C1C' : 'FFB45309' } };
                });
                ['scriptId', 'serial', 'runUuid'].forEach(k => (ws4.getColumn(k).numFmt = '@'));
                ws4.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
            }

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Location_Wise_Execution_Report_${dateStr}.xlsx`;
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
                filterLabel,
                hasExcel: generateExcel,
                totalScripts,
                totalTargets,
                success,
                failed,
                pending,
                locTotals,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            scriptsInApi: rawScripts.length,
            totalScripts,
            statusesFetched: statuses,
            countCalls: countTasks.length,
            locationRows: locRows.length,
            totalTargetSystems: totalTargets,
            successCount: success,
            failedCount: failed,
            pendingCount: pending,
            detailCalls,
            detailRowsExpected,
            detailRowsFetched: details.length,
            failedCallsCount: failures.length,
            failedCalls: failures.slice(0, 20),
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalScripts > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});