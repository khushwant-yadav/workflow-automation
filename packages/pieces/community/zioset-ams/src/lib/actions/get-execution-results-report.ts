import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// /api/execution-results/all returns all the data in one call, so there is no paging.
// If a paged API is used later: set PAGING = { pageNo: '1' } (pageNo and perPage are set by the loop).
// ---------------------------------------------------------------------------
const ENDPOINT = '/api/execution-results/all';
const PAGING: Record<string, string> = {}; // empty = one single call, no pageNo / perPage
const PAGE_SIZE = 500; // rows per call, only used when PAGING is not empty
const MAX_PAGES = 1000; // safety limit, only used when PAGING is not empty
const RETRIES = 3; // tries for each call

// TEST MODE: a number above 0 keeps only that many rows (for example 20). 0 = all rows.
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
const txt = (v: any) => (v === null || v === undefined ? '' : String(v).trim());
const dash = (s: any) => (txt(s) === '' ? '-' : txt(s));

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

const append = (target: any[], list: any[]) => {
    for (const x of list) target.push(x);
};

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

type StatusFilter = 'all' | 'success' | 'failed';
type SortKey = 'startedAt' | 'scriptName' | 'serial' | 'status' | 'duration';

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

type ScriptSummary = {
    scriptName: string;
    scriptId: string;
    runs: number;
    success: number;
    failed: number;
    systems: number;
    lastRun: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    totalExecutions: number;
    success: number;
    failed: number;
    successRate: number;
    totalScripts: number;
    totalSystems: number;
    summary: ScriptSummary[];
    summaryTotal: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, totalExecutions, success, failed, successRate, totalScripts, totalSystems, summary, summaryTotal, shownRows } = opts;

    const summaryRows = summary
        .map(
            (s, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Script" class="name">${esc(dash(s.scriptName))}</td>
  <td data-label="Runs" class="num">${num(s.runs)}</td>
  <td data-label="Success" class="num good">${num(s.success)}</td>
  <td data-label="Failed" class="num ${s.failed > 0 ? 'bad' : ''}">${num(s.failed)}</td>
  <td data-label="Systems" class="num">${num(s.systems)}</td>
  <td data-label="Last Run">${esc(dash(s.lastRun))}</td>
</tr>`
        )
        .join('');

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
        ? `<tr><td colspan="9" style="padding:18px;text-align:center;color:#64748b;">No execution results found for the selected filter.</td></tr>`
        : '';

    const truncated = totalExecutions > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalExecutions)} execution results.${hasExcel ? ' The complete list with the full output and error text is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The full output and error text of every execution is attached as an Excel file with this email.'
        : '';
    const summaryNote = summaryTotal > summary.length ? `<p class="note">Showing the first ${num(summary.length)} of ${num(summaryTotal)} scripts.</p>` : '';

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
  .kpi .s{font-size:12px;color:#475569;display:block;margin-top:2px;}
  .k-tot .v{color:#0f766e;} .k-ok .v{color:#16a34a;} .k-bad .v{color:#dc2626;} .k-scr .v{color:#0369a1;} .k-sys .v{color:#7c3aed;}
  .sub{margin:22px 0 8px;font-size:12px;font-weight:700;color:#0f766e;text-transform:uppercase;letter-spacing:.5px;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;margin-bottom:6px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  td.good{color:#15803d;font-weight:600;} td.bad{color:#dc2626;font-weight:600;}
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
      <p>Script Execution Results &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tot"><span class="v">${num(totalExecutions)}</span><span class="l">Executions</span></td>
        <td class="kpi k-ok"><span class="v">${num(success)}</span><span class="l">Success</span><span class="s">${successRate}% success rate</span></td>
        <td class="kpi k-bad"><span class="v">${num(failed)}</span><span class="l">Failed</span></td>
        <td class="kpi k-scr"><span class="v">${num(totalScripts)}</span><span class="l">Scripts</span></td>
        <td class="kpi k-sys"><span class="v">${num(totalSystems)}</span><span class="l">Systems</span></td>
      </tr></table>

      ${
          summary.length
              ? `<p class="sub">Script-wise summary</p>
      <table class="data">
        <thead><tr><th>Script</th><th class="num">Runs</th><th class="num">Success</th><th class="num">Failed</th><th class="num">Systems</th><th>Last Run</th></tr></thead>
        <tbody>${summaryRows}</tbody>
      </table>${summaryNote}`
              : ''
      }

      <p class="sub">Execution results</p>
      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Script Name</th><th>Serial Number</th><th>Host Name</th><th>Status</th><th class="num">Result Code</th><th>Execution Start</th><th class="num">Duration</th><th>Output</th>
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

export const getExecutionResultsReport = createAction({
    auth: zioSetAmsAuth,
    name: 'execution_results_report',
    displayName: 'Execution Results report',
    description: 'Gets the script execution results (script, system, output, error, start and finish time, result code). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads all script execution results from the Agent Management System (/api/execution-results/all, one call) and returns one row for each execution with Script Name, Host Name, Script Run ID, ' +
            'Serial Number, Standard Output, Standard Error, Execution Start, Finish Date Time, Result Code, Status, Duration and Script ID. ' +
            'The host name comes from the result, or from the HostName inside the output when the result has none. ' +
            'Options: Execution Status filter (All, Success, Failed; default All; Failed means every status other than SUCCESS), sort column, ' +
            'email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: executions, success, failed, success rate, scripts and systems. ' +
            'The optional Excel file has the sheet Execution Results (all rows of the chosen filter, with the full output and error text) and the sheet Script Summary (runs, success, failed and systems for each script). ' +
            'The optional HTML email body has KPI cards, a script-wise summary and a table with a short output preview, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'If there is no data, the report is empty and hasData is false. The action returns counts, the script summary and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Script Management action for the scripts and their target systems, and the Get Install System action for agent installation reports.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Execution Results Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the execution results report below. Leave empty to show nothing.',
            required: false,
        }),
        statusFilter: Property.StaticDropdown({
            displayName: 'Execution Status',
            description: 'All = every execution. Success = only executions with status SUCCESS. Failed = every other status.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Success', value: 'success' },
                    { label: 'Failed', value: 'failed' },
                ],
            },
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'startedAt',
            options: {
                options: [
                    { label: 'Execution Start (latest first)', value: 'startedAt' },
                    { label: 'Script Name', value: 'scriptName' },
                    { label: 'Serial Number', value: 'serial' },
                    { label: 'Status', value: 'status' },
                    { label: 'Duration (longest first)', value: 'duration' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in each table of the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (sheet Execution Results and sheet Script Summary)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Execution Results Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const statusFilter = ((context.propsValue.statusFilter as string) || 'all') as StatusFilter;
        const sortBy = ((context.propsValue.sortBy as string) || 'startedAt') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch ----
        const url = `${baseUrl}${ENDPOINT}`;
        const raw: any[] = [];
        let pagesFetched = 0;

        if (Object.keys(PAGING).length === 0) {
            // A single "all data" API: one call, no paging
            const res = await authGetRetry(url, token, undefined, 300000);
            const list = extractList(res.body);
            if (list === null) {
                throw new Error(`Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`);
            }
            append(raw, list);
            pagesFetched = 1;
        } else {
            // Page by page until a page comes back short (or empty)
            for (let page = 1; page <= MAX_PAGES; page++) {
                const res = await authGetRetry(url, token, { ...PAGING, pageNo: String(page), perPage: String(PAGE_SIZE) }, 180000);
                const list = extractList(res.body);
                if (list === null) {
                    throw new Error(`Unexpected response from ${url} page ${page} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`);
                }
                pagesFetched++;
                append(raw, list);
                if (list.length < PAGE_SIZE) break;
            }
        }

        if (TEST_LIMIT > 0 && raw.length > TEST_LIMIT) raw.length = TEST_LIMIT;

        // ---- map and filter ----
        const valid = raw.filter(r => r && typeof r === 'object');
        const skippedRows = raw.length - valid.length;

        const mapped = valid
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
            })
            .filter(r => (statusFilter === 'all' ? true : statusFilter === 'success' ? isSuccess(r.status) : !isSuccess(r.status)));

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'scriptName':
                    return cmpText(a.scriptName, b.scriptName) || b.startedMs - a.startedMs;
                case 'serial':
                    return cmpText(a.serial, b.serial) || b.startedMs - a.startedMs;
                case 'status':
                    return cmpText(a.status, b.status) || b.startedMs - a.startedMs;
                case 'duration':
                    return (b.durationSec ?? -1) - (a.durationSec ?? -1) || b.startedMs - a.startedMs;
                default:
                    return b.startedMs - a.startedMs;
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map(({ startedMs, ...r }, i) => ({ srNo: i + 1, ...r }));

        // ---- counts (always on all rows of the chosen filter) ----
        const totalExecutions = finalRows.length;
        const successCount = finalRows.filter(r => isSuccess(r.status)).length;
        const failedCount = totalExecutions - successCount;
        const successRate = totalExecutions > 0 ? Math.round((successCount / totalExecutions) * 1000) / 10 : 0;
        const systemSet = new Set<string>();
        finalRows.forEach(r => {
            if (r.serial) systemSet.add(r.serial);
        });

        // script-wise summary
        const summaryMap = new Map<string, ScriptSummary & { systemSet: Set<string> }>();
        for (const r of finalRows) {
            const key = r.scriptId || r.scriptName || '-';
            let s = summaryMap.get(key);
            if (!s) {
                s = { scriptName: r.scriptName, scriptId: r.scriptId, runs: 0, success: 0, failed: 0, systems: 0, lastRun: '', systemSet: new Set<string>() };
                summaryMap.set(key, s);
            }
            s.runs++;
            if (isSuccess(r.status)) s.success++;
            else s.failed++;
            if (r.serial) s.systemSet.add(r.serial);
            // rows are already sorted, so for the default sort the first row of a script is its latest run
            if (!s.lastRun || r.startedAt.split(' ').reverse().join(' ') > s.lastRun.split(' ').reverse().join(' ')) {
                s.lastRun = r.startedAt;
            }
        }
        const summaryAll: ScriptSummary[] = Array.from(summaryMap.values())
            .map(({ systemSet: set, ...s }) => ({ ...s, systems: set.size }))
            .sort((a, b) => b.runs - a.runs || cmpText(a.scriptName, b.scriptName));
        const totalScripts = summaryAll.length;

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const shownSummary = emailRowLimit > 0 ? summaryAll.slice(0, emailRowLimit) : summaryAll;
        const dateStr = reportDate();
        const filterLabel = statusFilter === 'all' ? '' : `Status: ${statusFilter === 'success' ? 'Success' : 'Failed'}`;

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

            const ws = wb.addWorksheet('Execution Results');
            ws.columns = [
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
            headStyle(ws);
            finalRows.forEach(r => {
                const row = ws.addRow({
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
            ws.getColumn('runId').numFmt = '@';
            ws.getColumn('serial').numFmt = '@';
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 13 } };

            const ws2 = wb.addWorksheet('Script Summary');
            ws2.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Script Name', key: 'scriptName', width: 42 },
                { header: 'Script ID', key: 'scriptId', width: 11 },
                { header: 'Runs', key: 'runs', width: 10 },
                { header: 'Success', key: 'success', width: 10 },
                { header: 'Failed', key: 'failed', width: 10 },
                { header: 'Systems', key: 'systems', width: 10 },
                { header: 'Last Run', key: 'lastRun', width: 22 },
            ];
            headStyle(ws2);
            summaryAll.forEach((s, i) => ws2.addRow({ srNo: i + 1, ...s }));
            const totalRow = ws2.addRow({ srNo: '', scriptName: 'Total', scriptId: '', runs: totalExecutions, success: successCount, failed: failedCount, systems: systemSet.size, lastRun: '' });
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFEFF' } };
            ws2.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 8 } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Execution_Results_Report_${dateStr}.xlsx`;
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
                totalExecutions,
                success: successCount,
                failed: failedCount,
                successRate,
                totalScripts,
                totalSystems: systemSet.size,
                summary: shownSummary,
                summaryTotal: summaryAll.length,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            apiRecordCount: raw.length,
            pagesFetched,
            skippedRows,
            totalExecutions,
            successCount,
            failedCount,
            successRate,
            totalScripts,
            totalSystems: systemSet.size,
            scriptSummary: summaryAll,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalExecutions > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});