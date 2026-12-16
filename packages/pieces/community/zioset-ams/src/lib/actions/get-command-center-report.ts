import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when the single "all data" API is ready.
// Today: the data comes in pages of PAGE_SIZE rows. The count API is only shown
//        in the output, for checking.
// Later: set ENDPOINT to the new path, USE_COUNT_API = false and PAGING = {}.
// With PAGING = {} the action makes one single call and sends no paging at all.
// ---------------------------------------------------------------------------
const ENDPOINT = '/configuration/getCommandConfigurationByLimit';
const COUNT_ENDPOINT = '/configuration/getCommandConfigurationCount'; 
const USE_COUNT_API = true;
const PAGING: Record<string, string> = { pageNo: '1' }; // pageNo and perPage are set by the loop
const PAGE_SIZE = 100; // rows per call
const MAX_PAGES = 1000; // safety limit
const RETRIES = 3; // tries for each call

// TEST MODE: a number above 0 fetches only that many rows (for example 10). 0 = all rows.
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

// "2024-10-27T06:37:11.487+00:00" -> IST -> "27-10-2024 12:07:11"
const fmtDateTime = (v: any): string => {
    const s = txt(v);
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        const ms = Date.parse(s.replace(/(\.\d{3})\d+/, '$1'));
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)} ${iso.slice(11, 19)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return s;
    return `${m[3]}-${m[2]}-${m[1]} ${m[4] ?? '00'}:${m[5] ?? '00'}:${m[6] ?? '00'}`;
};

// Any value (null, text, list, object) -> readable text for one Excel cell
const flat = (v: any): string => {
    if (v === null || v === undefined) return '';
    if (Array.isArray(v)) return v.map(flat).filter(Boolean).join(', ');
    if (typeof v === 'object') return JSON.stringify(v);
    return String(v).trim();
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

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

// The API nests the whole parent chain: parrentCategory -> parrentCategory -> ...
// Returns the names from the top category down to this one, for example ["System", "Windows OS", "wmic"]
function namePath(c: any): string[] {
    if (!c || typeof c !== 'object') return [];
    const names: string[] = [txt(c.categoryname)];
    let p = c.parrentCategory; // the API spells it "parrentCategory"
    let guard = 0;
    while (p && typeof p === 'object' && guard++ < 20) {
        names.unshift(txt(p.categoryname));
        p = p.parrentCategory;
    }
    return names.filter(Boolean);
}

type SortKey = 'id' | 'action' | 'category' | 'subCategory' | 'commandId' | 'commandString';

type Row = {
    srNo: number;
    configId: string;
    action: string;
    actionId: string;
    category: string;
    subCategory: string;
    fullPath: string;
    infoType: string;
    infoDetail: string;
    commandId: string;
    commandString: string;
    schemaString: string;
    list: string;
    createdAt: string;
    updatedAt: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    totalRows: number;
    totalActions: number;
    totalCommands: number;
    totalCategories: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, totalRows, totalActions, totalCommands, totalCategories, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Action" class="name">${esc(dash(r.action))}</td>
  <td data-label="Category">${esc(dash(r.category))}</td>
  <td data-label="Sub Category">${esc(dash(r.subCategory))}</td>
  <td data-label="Command ID">${esc(dash(r.commandId))}</td>
  <td data-label="Command String">${esc(dash(r.commandString))}</td>
  <td data-label="Schema String" class="code">${esc(dash(r.schemaString))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="7" style="padding:18px;text-align:center;color:#64748b;">No commands found for the selected filter.</td></tr>`
        : '';

    const truncated = totalRows > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalRows)} command entries.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list (IDs, full path, information type and details) is attached as an Excel file with this email.'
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
  .intro{max-width:1040px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:1040px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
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
  .k-row .v{color:#0f766e;} .k-act .v{color:#0369a1;} .k-cmd .v{color:#7c3aed;} .k-cat .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  table.data td.code{font-family:Consolas,'Courier New',monospace;font-size:12px;}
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
      <p>Agent Configuration &middot; Command Center &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-row"><span class="v">${num(totalRows)}</span><span class="l">Command Entries</span></td>
        <td class="kpi k-act"><span class="v">${num(totalActions)}</span><span class="l">Actions</span></td>
        <td class="kpi k-cmd"><span class="v">${num(totalCommands)}</span><span class="l">Commands</span></td>
        <td class="kpi k-cat"><span class="v">${num(totalCategories)}</span><span class="l">Categories</span></td>
      </tr></table>

      <table class="data">
        <colgroup><col style="width:6%"><col style="width:18%"><col style="width:10%"><col style="width:9%"><col style="width:10%"><col style="width:12%"><col style="width:35%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Action</th><th>Category</th><th>Sub Category</th><th>Command ID</th><th>Command String</th><th>Schema String</th>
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

export const getCommandCenterReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_command_center_report',
    displayName: 'Get Command Center Report',
    description: 'Gets the Agent Management System command configuration (action, category, sub category, command ID, command string and schema string). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the command configuration (Command Center) from the Agent Management System (/configuration/getCommandConfigurationByLimit, read page by page; the count comes from /configuration/getCommandConfigurationCount) ' +
            'and returns one row for each command entry with Action, Category, Sub Category, Command ID, Command String and Schema String, ' +
            'plus Config ID, Action ID, Full Path (for example System > Windows OS > wmic), Information Type and Information Details of the action, and Created At, Updated At and List when they have values. ' +
            'Options: action filter (text that the action name must contain), category filter (text that the category or sub category must contain), sort column, ' +
            'email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: number of command entries, distinct actions, distinct commands (command IDs) and distinct categories. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows of the chosen filters. ' +
            'The optional HTML email body has KPI cards (always based on all filtered rows) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Action Report and Get Agent Category Report actions for the action list and the category list.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Command Center Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the command center report below. Leave empty to show nothing.',
            required: false,
        }),
        actionFilter: Property.ShortText({
            displayName: 'Action Name Contains',
            description: 'Optional. Show only commands whose action name contains this text, for example wmic. Leave empty for all actions.',
            required: false,
        }),
        categoryFilter: Property.ShortText({
            displayName: 'Category Contains',
            description: 'Optional. Show only commands whose category or sub category contains this text, for example Windows. Leave empty for all categories.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'id',
            options: {
                options: [
                    { label: 'Config ID (as in the system)', value: 'id' },
                    { label: 'Action', value: 'action' },
                    { label: 'Category', value: 'category' },
                    { label: 'Sub Category', value: 'subCategory' },
                    { label: 'Command ID', value: 'commandId' },
                    { label: 'Command String', value: 'commandString' },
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
            description: 'Turn ON to create the Excel file (Sr No, Action, Category, Sub Category, Command ID, Command String, Schema String and more)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Command Center Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const actionFilter = String(context.propsValue.actionFilter ?? '').trim().toLowerCase();
        const categoryFilter = String(context.propsValue.categoryFilter ?? '').trim().toLowerCase();
        const sortBy = ((context.propsValue.sortBy as string) || 'id') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch ----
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

        // ---- map, filter, sort, number ----
        const valid = raw.filter(r => r && typeof r === 'object');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => {
            const act = r.action && typeof r.action === 'object' ? r.action : null;
            const cat = act?.category && typeof act.category === 'object' ? act.category : null;
            const sub = act?.subCategory && typeof act.subCategory === 'object' ? act.subCategory : null;
            return {
                configId: txt(r.id),
                action: act ? txt(act.actionName) : '',
                actionId: act ? txt(act.id) : '',
                category: cat ? txt(cat.categoryname) : '',
                subCategory: sub ? txt(sub.categoryname) : '',
                fullPath: namePath(sub ?? cat).join(' > '),
                infoType: act ? txt(act.informationtype) : '',
                infoDetail: act ? txt(act.informationdetail) : '',
                commandId: txt(r.commandId),
                commandString: txt(r.commandstr),
                schemaString: txt(r.schemastr),
                list: flat(r.list),
                createdAt: fmtDateTime(r.createdAt),
                updatedAt: fmtDateTime(r.updatedAt),
            };
        });

        const filtered = mapped
            .filter(r => (actionFilter ? r.action.toLowerCase().includes(actionFilter) : true))
            .filter(r => (categoryFilter ? r.category.toLowerCase().includes(categoryFilter) || r.subCategory.toLowerCase().includes(categoryFilter) : true));

        filtered.sort((a, b) => {
            switch (sortBy) {
                case 'action':
                    return cmpText(a.action, b.action) || (Number(a.configId) || 0) - (Number(b.configId) || 0);
                case 'category':
                    return cmpText(a.category, b.category) || cmpText(a.action, b.action);
                case 'subCategory':
                    return cmpText(a.subCategory, b.subCategory) || cmpText(a.action, b.action);
                case 'commandId':
                    return cmpText(a.commandId, b.commandId) || (Number(a.configId) || 0) - (Number(b.configId) || 0);
                case 'commandString':
                    return cmpText(a.commandString, b.commandString) || cmpText(a.action, b.action);
                default:
                    return (Number(a.configId) || 0) - (Number(b.configId) || 0);
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = filtered.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards always use all filtered rows
        const distinct = (f: (r: Row) => string) => new Set(finalRows.map(f).filter(Boolean)).size;
        const totalRows = finalRows.length;
        const totalActions = distinct(r => r.actionId || r.action);
        const totalCommands = distinct(r => r.commandId);
        const totalCategories = distinct(r => r.category);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();
        const parts: string[] = [];
        if (actionFilter) parts.push(`Action: ${context.propsValue.actionFilter}`);
        if (categoryFilter) parts.push(`Category: ${context.propsValue.categoryFilter}`);
        const filterLabel = parts.join(' | ');

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Command Center');
            const columns: Partial<ExcelJS.Column>[] = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Action', key: 'action', width: 34 },
                { header: 'Category', key: 'category', width: 18 },
                { header: 'Sub Category', key: 'subCategory', width: 18 },
                { header: 'Command ID', key: 'commandId', width: 14 },
                { header: 'Command String', key: 'commandString', width: 20 },
                { header: 'Schema String', key: 'schemaString', width: 60 },
                { header: 'Full Path', key: 'fullPath', width: 32 },
                { header: 'Information Type', key: 'infoType', width: 22 },
                { header: 'Information Details', key: 'infoDetail', width: 44 },
                { header: 'Config ID', key: 'configId', width: 11 },
                { header: 'Action ID', key: 'actionId', width: 11 },
            ];
            // Optional fields: only when at least one row has a value
            const optional: { key: keyof Row; header: string; width: number }[] = [
                { key: 'list', header: 'List', width: 30 },
                { key: 'createdAt', header: 'Created At', width: 22 },
                { key: 'updatedAt', header: 'Updated At', width: 22 },
            ];
            for (const o of optional) {
                if (finalRows.some(r => r[o.key] !== '')) columns.push({ header: o.header, key: o.key, width: o.width });
            }
            ws.columns = columns;
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));
            // Command IDs must stay text, long schema text wraps
            ws.getColumn('commandId').numFmt = '@';
            ws.getColumn('schemaString').alignment = { wrapText: true, vertical: 'top' };
            ws.getColumn('infoDetail').alignment = { wrapText: true, vertical: 'top' };
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: columns.length } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Command_Center_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, filterLabel, hasExcel: generateExcel, totalRows, totalActions, totalCommands, totalCategories, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            countFromApi,
            apiRecordCount: raw.length,
            pagesFetched,
            skippedRows,
            totalCommandEntries: totalRows,
            totalActions,
            totalCommands,
            totalCategories,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalRows > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});