import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// The script list comes in pages of PAGE_SIZE rows. For every script the target
// systems API is called (it carries the execution info "lastRunAt").
// Later, with one "all data" API: set ENDPOINT, USE_COUNT_API = false, PAGING = {}.
// ---------------------------------------------------------------------------
const ENDPOINT = '/api/scripts';
const COUNT_ENDPOINT = '/api/scripts/count'; // returns a plain number, e.g. 40
const USE_COUNT_API = false; // the count is only shown in the output, for checking
const PAGING: Record<string, string> = {}; // pageNo and perPage are set by the loop
const PAGE_SIZE = 100; // rows per call
const MAX_PAGES = 1000; // safety limit
const RETRIES = 3; // tries for each call
const TARGETS_PATH = (id: string | number) => `/api/scripts/${id}/targetSystems`;
const TARGETS_PARALLEL = 5; // how many target system calls run together

// TEST MODE: a number above 0 fetches only that many scripts (for example 5). 0 = all scripts.
const TEST_LIMIT = 0;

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

// "2026-02-05T03:10:53.436296Z" -> converted to IST -> "05-02-2026 08:40:53"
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
            throw new Error(`API path not found (404): ${url}. Check the paths at the top of the file and the Instance URL of the connection.`);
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

// Runs fn for every item, a few at a time, and keeps the order of the items
async function mapPool<T, R>(items: T[], limit: number, fn: (x: T, i: number) => Promise<R>): Promise<R[]> {
    const out: R[] = new Array(items.length);
    let next = 0;
    const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
        for (;;) {
            const i = next++;
            if (i >= items.length) return;
            out[i] = await fn(items[i], i);
        }
    });
    await Promise.all(workers);
    return out;
}

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

const approvalClass = (s: string) => {
    const k = s.toUpperCase();
    return k === 'APPROVED' ? 'st-green' : k === 'REJECTED' ? 'st-red' : k === 'PENDING' ? 'st-amber' : 'st-other';
};
const APPROVAL_LABEL: Record<string, string> = { all: 'All', APPROVED: 'Approved', REJECTED: 'Rejected', PENDING: 'Pending' };

type ApprovalFilter = 'all' | 'APPROVED' | 'REJECTED' | 'PENDING';
type ActiveFilter = 'both' | 'true' | 'false';
type SortKey = 'createdAt' | 'name' | 'scriptId' | 'approval' | 'targets';

type TargetInfo = {
    serial: string;
    hostName: string;
    assignedBy: string;
    assignedAt: string;
    lastRunAt: string;
    executed: boolean;
};

type Row = {
    srNo: number;
    id: string;
    scriptId: string;
    name: string;
    scriptType: string;
    platforms: string;
    description: string;
    scheduleType: string;
    startDateTime: string;
    repeatEvery: number;
    weekDays: string;
    monthDay: number;
    timeOfDay: string;
    approvalStatus: string;
    approvedAt: string;
    approvedBy: string;
    isActive: boolean;
    isDeleted: boolean;
    addedBy: string;
    createdAt: string;
    updatedAt: string;
    targetCount: number;
    executedCount: number;
    targets: TargetInfo[];
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    showTargets: boolean;
    totalScripts: number;
    approved: number;
    notApproved: number;
    active: number;
    totalTargets: number;
    executedTargets: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, showTargets, totalScripts, approved, notApproved, active, totalTargets, executedTargets, shownRows } = opts;

    const tableRows = shownRows
        .map((r, i) => {
            const badge = r.targetCount === 0 ? 'none' : r.executedCount >= r.targetCount ? 'yes' : r.executedCount > 0 ? 'part' : 'no';
            return `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Script ID">${esc(dash(r.scriptId))}</td>
  <td data-label="Name" class="name">${esc(dash(r.name))}</td>
  <td data-label="Type">${esc(dash(r.scriptType))}</td>
  <td data-label="Schedule">${esc(dash(r.scheduleType))}</td>
  <td data-label="Approval"><span class="badge ${approvalClass(r.approvalStatus)}">${esc(dash(r.approvalStatus))}</span></td>
  <td data-label="Active"><span class="badge ${r.isActive ? 'st-green' : 'st-other'}">${r.isActive ? 'Yes' : 'No'}</span></td>
  <td data-label="Target Systems" class="num">${num(r.targetCount)}</td>
  ${showTargets ? `<td data-label="Executed"><span class="badge ${badge}">${num(r.executedCount)} / ${num(r.targetCount)}</span></td>` : ''}
</tr>`;
        })
        .join('');

    const cols = showTargets ? 9 : 8;
    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="${cols}" style="padding:18px;text-align:center;color:#64748b;">No scripts found for the selected filters.</td></tr>`
        : '';

    const truncated = totalScripts > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalScripts)} scripts.${hasExcel ? ' The complete list with target systems is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list with target systems and execution time is attached as an Excel file with this email.'
        : '';

    const intro = topText.trim() !== '' ? `<div class="intro">${textToHtml(topText.trim())}</div>` : '';
    const tags = filterLabel ? `<div class="tags"><span class="tag">${esc(filterLabel)}</span></div>` : '';

    const kpiTargets = showTargets
        ? `<td class="kpi k-sys"><span class="v">${num(totalTargets)}</span><span class="l">Target Systems</span></td>
        <td class="kpi k-exe"><span class="v">${num(executedTargets)}</span><span class="l">Executed</span></td>`
        : '';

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
  .k-tot .v{color:#0f766e;} .k-ok .v{color:#16a34a;} .k-no .v{color:#d97706;} .k-act .v{color:#0369a1;} .k-sys .v{color:#7c3aed;} .k-exe .v{color:#16a34a;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .st-green,.badge.yes{background:#dcfce7;color:#15803d;} .st-red,.badge.no{background:#fee2e2;color:#b91c1c;}
  .st-amber,.badge.part{background:#fef3c7;color:#b45309;} .st-other,.badge.none{background:#e2e8f0;color:#475569;}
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
      <p>Script Management &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tot"><span class="v">${num(totalScripts)}</span><span class="l">Scripts</span></td>
        <td class="kpi k-ok"><span class="v">${num(approved)}</span><span class="l">Approved</span></td>
        <td class="kpi k-no"><span class="v">${num(notApproved)}</span><span class="l">Not Approved</span></td>
        <td class="kpi k-act"><span class="v">${num(active)}</span><span class="l">Active</span></td>
        ${kpiTargets}
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Script ID</th><th>Name</th><th>Type</th><th>Schedule</th><th>Approval</th><th>Active</th><th class="num">Target Systems</th>${showTargets ? '<th>Executed</th>' : ''}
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

export const getScriptManagement = createAction({
    auth: zioSetAmsAuth,
    name: 'get_script_management',
    displayName: 'Get Script Management',
    description: 'Gets the Script Management list (scripts with approval, schedule, target systems and execution time). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the Script Management data from the Agent Management System: first the list of scripts (/api/scripts/getScriptEntityByLimit, read page by page), ' +
            'then, for every script, its linked target systems with the execution info (/api/scripts/<id>/targetSystems: serial number, host name, assigned by, assigned at, last run at). ' +
            'Returns one row for each script with Script ID, Name, Script Type, Platforms, Description, Schedule Type, Start Date Time, Repeat Every, Week Days, Month Day, Time Of Day, ' +
            'Approval Status, Approved At, Approved By, Active, Deleted, Added By, Created At, Updated At, number of Target Systems and how many of them have been executed (last run time is set). ' +
            'Options: Approval Status filter (All, Approved, Rejected, Pending), Is Active filter (Both, True, False), include deleted scripts, fetch target systems on/off, sort column, ' +
            'email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: scripts, approved, not approved, active, target systems and executed target systems. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file has the sheet Scripts (all rows of the chosen filters) and, when target systems are fetched, the sheet Target Systems (every target system of every script with assigned time, last run time and Executed or Not Run). ' +
            'The optional HTML email body has KPI cards (always based on all filtered scripts) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Install System, Get Unregistered Assets, Get Agent Updates and Get Compliance Report actions for other Agent Management System reports.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Script Management Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the script management report below. Leave empty to show nothing.',
            required: false,
        }),
        approvalFilter: Property.StaticDropdown({
            displayName: 'Approval Status',
            description: 'All = every script. Or show only Approved, Rejected or Pending scripts.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Approved', value: 'APPROVED' },
                    { label: 'Rejected', value: 'REJECTED' },
                    { label: 'Pending', value: 'PENDING' },
                ],
            },
        }),
        activeFilter: Property.StaticDropdown({
            displayName: 'Is Active',
            description: 'Both = all scripts. True = only active scripts. False = only inactive scripts.',
            required: false,
            defaultValue: 'both',
            options: {
                options: [
                    { label: 'Both', value: 'both' },
                    { label: 'True (active only)', value: 'true' },
                    { label: 'False (inactive only)', value: 'false' },
                ],
            },
        }),
        includeDeleted: Property.Checkbox({
            displayName: 'Include Deleted Scripts',
            description: 'Turn OFF to leave out scripts that are marked deleted.',
            required: false,
            defaultValue: true,
        }),
        fetchTargets: Property.Checkbox({
            displayName: 'Fetch Target Systems',
            description: 'Turn ON to call the target systems API for every script (target systems count, execution time and the Target Systems Excel sheet). Turn OFF for a faster report with only the script list.',
            required: false,
            defaultValue: true,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'createdAt',
            options: {
                options: [
                    { label: 'Created At (latest first)', value: 'createdAt' },
                    { label: 'Script Name', value: 'name' },
                    { label: 'Script ID', value: 'scriptId' },
                    { label: 'Approval Status', value: 'approval' },
                    { label: 'Target Systems (high to low)', value: 'targets' },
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
            description: 'Turn ON to create the Excel file (sheet Scripts and sheet Target Systems)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Script Management Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const approvalFilter = ((context.propsValue.approvalFilter as string) || 'all') as ApprovalFilter;
        const activeFilter = ((context.propsValue.activeFilter as string) || 'both') as ActiveFilter;
        const includeDeleted = context.propsValue.includeDeleted ?? true;
        const fetchTargets = context.propsValue.fetchTargets ?? true;
        const sortBy = ((context.propsValue.sortBy as string) || 'createdAt') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch the script list ----
        let countFromApi = 0;
        const url = `${baseUrl}${ENDPOINT}`;
        const raw: any[] = [];
        let pagesFetched = 0;

        if (USE_COUNT_API && COUNT_ENDPOINT && TEST_LIMIT <= 0) {
            try {
                const c = await authGet(`${baseUrl}${COUNT_ENDPOINT}`, token, undefined, 60000);
                const body: any = c.body;
                const n = Number(typeof body === 'string' ? body.trim() : typeof body === 'object' && body ? (body.data ?? body.count ?? body.total) : body);
                if (Number.isFinite(n) && n >= 0) countFromApi = Math.floor(n);
            } catch {
                // the count is only for information
            }
        }

        if (TEST_LIMIT > 0) {
            const res = await authGetRetry(url, token, { pageNo: '1', perPage: String(TEST_LIMIT) }, 120000);
            const list = extractList(res.body);
            if (list === null) {
                throw new Error(`Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`);
            }
            raw.push(...list);
            pagesFetched = 1;
        } else if (Object.keys(PAGING).length === 0) {
            // A single "all data" API: one call, no paging
            const res = await authGetRetry(url, token, undefined, 300000);
            const list = extractList(res.body);
            if (list === null) {
                throw new Error(`Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`);
            }
            raw.push(...list);
            pagesFetched = 1;
        } else {
            // Page by page until a page comes back short (or empty)
            for (let page = 1; page <= MAX_PAGES; page++) {
                const res = await authGetRetry(url, token, { ...PAGING, pageNo: String(page), perPage: String(PAGE_SIZE) }, 180000);
                const list = extractList(res.body);
                if (list === null) {
                    // Do not return an empty report silently: show what the server really sent
                    throw new Error(`Unexpected response from ${url} page ${page} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`);
                }
                pagesFetched++;
                raw.push(...list);
                if (list.length < PAGE_SIZE) break;
            }
        }

        const isTrue = (v: any) => v === true || String(v).toLowerCase() === 'true';

        // ---- map and filter the scripts ----
        const valid = raw.filter(r => r && typeof r === 'object');
        const skippedRows = raw.length - valid.length;

        const scripts = valid
            .map(r => {
                const targetsInList: any[] = Array.isArray(r.targets) ? r.targets : [];
                return {
                    id: txt(r.id),
                    scriptId: txt(r.scriptId),
                    name: txt(r.name),
                    scriptType: txt(r.scriptType),
                    platforms: txt(r.targetPlatformsCsv).split(',').map((x: string) => x.trim()).filter(Boolean).join(', '),
                    description: txt(r.description),
                    scheduleType: txt(r.scheduleType),
                    startDateTime: fmtDateTime(r.startDateTime),
                    repeatEvery: Number(r.repeatEverySeconds ?? 0) || 0,
                    weekDays: txt(r.weekDaysCsv),
                    monthDay: Number(r.monthDay ?? 0) || 0,
                    timeOfDay: txt(r.timeOfDay),
                    approvalStatus: txt(r.approvalStatus).toUpperCase(),
                    approvedAt: fmtDateTime(r.approvedAt),
                    approvedBy: txt(r.approvedBy),
                    isActive: isTrue(r.isActive),
                    isDeleted: isTrue(r.isDeleted),
                    addedBy: txt(r.addedBy),
                    createdAt: fmtDateTime(r.createdAt),
                    createdMs: toMs(r.createdAt),
                    updatedAt: fmtDateTime(r.updatedAt),
                    listTargetCount: targetsInList.length,
                };
            })
            .filter(s => (includeDeleted ? true : !s.isDeleted))
            .filter(s => (approvalFilter === 'all' ? true : s.approvalStatus === approvalFilter))
            .filter(s => (activeFilter === 'both' ? true : activeFilter === 'true' ? s.isActive : !s.isActive));

        // ---- target systems (execution info) for every script ----
        const targetFailures: { scriptId: string; error: string }[] = [];
        let targetCalls = 0;
        const targetMap = new Map<string, TargetInfo[]>();
        if (fetchTargets) {
            await mapPool(scripts, TARGETS_PARALLEL, async s => {
                targetCalls++;
                try {
                    const res = await authGetRetry(`${baseUrl}${TARGETS_PATH(s.id)}`, token, undefined, 60000);
                    const list = extractList(res.body);
                    if (list === null) throw new Error(`Unexpected response. Response starts with: ${preview(res.body)}`);
                    targetMap.set(
                        s.id,
                        list
                            .filter(t => t && typeof t === 'object')
                            .map(t => ({
                                serial: txt(t.systemSerialNumber),
                                hostName: txt(t.hostName),
                                assignedBy: txt(t.assignedBy),
                                assignedAt: fmtDateTime(t.assignedAt),
                                lastRunAt: fmtDateTime(t.lastRunAt),
                                executed: txt(t.lastRunAt) !== '',
                            }))
                    );
                } catch (e: any) {
                    targetFailures.push({ scriptId: s.scriptId || s.id, error: String(e?.message ?? e).slice(0, 200) });
                }
            });
        }

        // ---- sort and number ----
        const withTargets = scripts.map(s => {
            const targets = targetMap.get(s.id) ?? [];
            const loaded = targetMap.has(s.id);
            return {
                ...s,
                targets,
                targetCount: loaded ? targets.length : s.listTargetCount,
                executedCount: targets.filter(t => t.executed).length,
            };
        });

        withTargets.sort((a, b) => {
            switch (sortBy) {
                case 'name':
                    return cmpText(a.name, b.name);
                case 'scriptId':
                    return cmpText(a.scriptId, b.scriptId);
                case 'approval':
                    return cmpText(a.approvalStatus, b.approvalStatus) || b.createdMs - a.createdMs;
                case 'targets':
                    return b.targetCount - a.targetCount || b.createdMs - a.createdMs;
                default:
                    return b.createdMs - a.createdMs;
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = withTargets.map(({ listTargetCount, createdMs, ...r }, i) => ({ srNo: i + 1, ...r }));

        // KPI cards always use all filtered scripts
        const totalScripts = finalRows.length;
        const approved = finalRows.filter(r => r.approvalStatus === 'APPROVED').length;
        const notApproved = totalScripts - approved;
        const active = finalRows.filter(r => r.isActive).length;
        const totalTargets = finalRows.reduce((s, r) => s + r.targetCount, 0);
        const executedTargets = finalRows.reduce((s, r) => s + r.executedCount, 0);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();
        const parts: string[] = [];
        if (approvalFilter !== 'all') parts.push(`Approval: ${APPROVAL_LABEL[approvalFilter]}`);
        if (activeFilter !== 'both') parts.push(`Active: ${activeFilter === 'true' ? 'True' : 'False'}`);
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

            const ws = wb.addWorksheet('Scripts');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Script ID', key: 'scriptId', width: 16 },
                { header: 'Script Name', key: 'name', width: 40 },
                { header: 'Script Type', key: 'scriptType', width: 16 },
                { header: 'Platforms', key: 'platforms', width: 18 },
                { header: 'Description', key: 'description', width: 36 },
                { header: 'Schedule Type', key: 'scheduleType', width: 16 },
                { header: 'Start Date Time', key: 'startDateTime', width: 22 },
                { header: 'Repeat Every (sec)', key: 'repeatEvery', width: 18 },
                { header: 'Week Days', key: 'weekDays', width: 18 },
                { header: 'Month Day', key: 'monthDay', width: 12 },
                { header: 'Time Of Day', key: 'timeOfDay', width: 14 },
                { header: 'Approval Status', key: 'approvalStatus', width: 16 },
                { header: 'Approved At', key: 'approvedAt', width: 22 },
                { header: 'Approved By', key: 'approvedBy', width: 18 },
                { header: 'Active', key: 'isActive', width: 10 },
                { header: 'Deleted', key: 'isDeleted', width: 10 },
                { header: 'Added By', key: 'addedBy', width: 16 },
                { header: 'Created At', key: 'createdAt', width: 22 },
                { header: 'Updated At', key: 'updatedAt', width: 22 },
                { header: 'Target Systems', key: 'targetCount', width: 16 },
                { header: 'Executed Systems', key: 'executedCount', width: 18 },
            ];
            headStyle(ws);
            finalRows.forEach(r => {
                const row = ws.addRow({ ...r, isActive: r.isActive ? 'Yes' : 'No', isDeleted: r.isDeleted ? 'Yes' : 'No' });
                const k = r.approvalStatus;
                row.getCell(13).font = { bold: true, color: { argb: k === 'APPROVED' ? 'FF15803D' : k === 'REJECTED' ? 'FFB91C1C' : k === 'PENDING' ? 'FFB45309' : 'FF475569' } };
            });
            ws.getColumn('scriptId').numFmt = '@';
            ws.getColumn('description').alignment = { wrapText: true, vertical: 'top' };
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 22 } };

            if (fetchTargets) {
                const ws2 = wb.addWorksheet('Target Systems');
                ws2.columns = [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Script ID', key: 'scriptId', width: 16 },
                    { header: 'Script Name', key: 'name', width: 40 },
                    { header: 'Serial Number', key: 'serial', width: 22 },
                    { header: 'Host Name', key: 'hostName', width: 24 },
                    { header: 'Assigned By', key: 'assignedBy', width: 16 },
                    { header: 'Assigned At', key: 'assignedAt', width: 22 },
                    { header: 'Last Run At', key: 'lastRunAt', width: 22 },
                    { header: 'Execution', key: 'execution', width: 14 },
                ];
                headStyle(ws2);
                let n = 0;
                for (const r of finalRows) {
                    for (const t of r.targets) {
                        n++;
                        const row = ws2.addRow({
                            srNo: n,
                            scriptId: r.scriptId,
                            name: r.name,
                            serial: t.serial,
                            hostName: t.hostName,
                            assignedBy: t.assignedBy,
                            assignedAt: t.assignedAt,
                            lastRunAt: t.lastRunAt,
                            execution: t.executed ? 'Executed' : 'Not Run',
                        });
                        row.getCell(9).font = { bold: true, color: { argb: t.executed ? 'FF15803D' : 'FFB45309' } };
                    }
                }
                ws2.getColumn('scriptId').numFmt = '@';
                ws2.getColumn('serial').numFmt = '@';
                ws2.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 9 } };
            }

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Script_Management_Report_${dateStr}.xlsx`;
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
                showTargets: fetchTargets,
                totalScripts,
                approved,
                notApproved,
                active,
                totalTargets,
                executedTargets,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            countFromApi,
            apiRecordCount: raw.length,
            pagesFetched,
            skippedRows,
            totalScripts,
            approvedCount: approved,
            notApprovedCount: notApproved,
            activeCount: active,
            targetCalls,
            targetCallFailures: targetFailures.length,
            failedScripts: targetFailures.slice(0, 20),
            totalTargetSystems: totalTargets,
            executedTargetSystems: executedTargets,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalScripts > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});