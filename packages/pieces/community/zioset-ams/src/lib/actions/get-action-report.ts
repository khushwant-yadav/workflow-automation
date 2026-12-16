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
const ENDPOINT = '/configuration/getActionByLimit';
const COUNT_ENDPOINT = '/configuration/getActionCount'; // returns a plain number, e.g. 12
const USE_COUNT_API = true;
const PAGING: Record<string, string> = { pageNo: '1' }; // pageNo and perPage are set by the loop
const PAGE_SIZE = 100; // rows per call
const MAX_PAGES = 1000; // safety limit
const RETRIES = 3; // tries for each call

// TEST MODE: a number above 0 fetches only that many rows (for example 5). 0 = all rows.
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

type SortKey = 'name' | 'category' | 'subCategory' | 'infoType' | 'id';

type Row = {
    srNo: number;
    actionId: string;
    name: string;
    category: string;
    categoryId: string;
    subCategory: string;
    subCategoryId: string;
    fullPath: string;
    infoType: string;
    infoDetail: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    totalActions: number;
    totalCategories: number;
    totalSubCategories: number;
    totalInfoTypes: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, totalActions, totalCategories, totalSubCategories, totalInfoTypes, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Name" class="name">${esc(dash(r.name))}</td>
  <td data-label="Category">${esc(dash(r.category))}</td>
  <td data-label="Sub Category">${esc(dash(r.subCategory))}</td>
  <td data-label="Information Type">${esc(dash(r.infoType))}</td>
  <td data-label="Information Details">${esc(dash(r.infoDetail))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="6" style="padding:18px;text-align:center;color:#64748b;">No actions found.</td></tr>`
        : '';

    const truncated = totalActions > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalActions)} actions.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list (action ID, category and sub category IDs, full path) is attached as an Excel file with this email.'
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
  .k-act .v{color:#0f766e;} .k-cat .v{color:#0369a1;} .k-sub .v{color:#7c3aed;} .k-inf .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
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
      <p>Agent Configuration &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-act"><span class="v">${num(totalActions)}</span><span class="l">Actions</span></td>
        <td class="kpi k-cat"><span class="v">${num(totalCategories)}</span><span class="l">Categories</span></td>
        <td class="kpi k-sub"><span class="v">${num(totalSubCategories)}</span><span class="l">Sub Categories</span></td>
        <td class="kpi k-inf"><span class="v">${num(totalInfoTypes)}</span><span class="l">Information Types</span></td>
      </tr></table>

      <table class="data">
        <colgroup><col style="width:6%"><col style="width:22%"><col style="width:14%"><col style="width:12%"><col style="width:16%"><col style="width:30%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Name</th><th>Category</th><th>Sub Category</th><th>Information Type</th><th>Information Details</th>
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

export const getActionReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_action_report',
    displayName: 'Get Action Report',
    description: 'Gets the Agent Management System action list (name, category, sub category, information type and details). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the action list from the Agent Management System (/configuration/getActionByLimit, read page by page; the count comes from /configuration/getActionCount) ' +
            'and returns one row for each action with Name, Category, Sub Category, Information Type and Information Details, plus Action ID, Category ID, Sub Category ID and Full Path (for example System > Windows OS > wmic). ' +
            'Options: sort column (Name, Category, Sub Category, Information Type, Action ID), ' +
            'email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: number of actions, distinct categories, distinct sub categories and distinct information types. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows (Sr No, Name, Category, Sub Category, Information Type, Information Details, Full Path, Action ID, Category ID, Sub Category ID). ' +
            'The optional HTML email body has KPI cards (always based on all rows) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Agent Category Report action for the category list and the other Get actions for other Agent Management System reports.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Action Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the action report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'id',
            options: {
                options: [
                    { label: 'Action ID (as in the system)', value: 'id' },
                    { label: 'Name', value: 'name' },
                    { label: 'Category', value: 'category' },
                    { label: 'Sub Category', value: 'subCategory' },
                    { label: 'Information Type', value: 'infoType' },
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
            description: 'Turn ON to create the Excel file (Sr No, Name, Category, Sub Category, Information Type, Information Details and more)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Action Report';
        const topText = String(context.propsValue.emailTopText ?? '');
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

        // ---- map, sort, number ----
        const valid = raw.filter(r => r && typeof r === 'object' && txt(r.actionName) !== '');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => {
            const cat = r.category && typeof r.category === 'object' ? r.category : null;
            const sub = r.subCategory && typeof r.subCategory === 'object' ? r.subCategory : null;
            // Full path from the deepest category the action has
            const path = namePath(sub ?? cat);
            return {
                actionId: txt(r.id),
                name: txt(r.actionName),
                category: cat ? txt(cat.categoryname) : '',
                categoryId: cat ? txt(cat.id) : '',
                subCategory: sub ? txt(sub.categoryname) : '',
                subCategoryId: sub ? txt(sub.id) : '',
                fullPath: path.join(' > '),
                infoType: txt(r.informationtype),
                infoDetail: txt(r.informationdetail),
            };
        });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'name':
                    return cmpText(a.name, b.name);
                case 'category':
                    return cmpText(a.category, b.category) || cmpText(a.name, b.name);
                case 'subCategory':
                    return cmpText(a.subCategory, b.subCategory) || cmpText(a.name, b.name);
                case 'infoType':
                    return cmpText(a.infoType, b.infoType) || cmpText(a.name, b.name);
                default:
                    return (Number(a.actionId) || 0) - (Number(b.actionId) || 0);
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards always use all rows
        const distinct = (f: (r: Row) => string) => new Set(finalRows.map(f).filter(Boolean)).size;
        const totalActions = finalRows.length;
        const totalCategories = distinct(r => r.category);
        const totalSubCategories = distinct(r => r.subCategory);
        const totalInfoTypes = distinct(r => r.infoType);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Actions');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Name', key: 'name', width: 34 },
                { header: 'Category', key: 'category', width: 18 },
                { header: 'Sub Category', key: 'subCategory', width: 18 },
                { header: 'Information Type', key: 'infoType', width: 22 },
                { header: 'Information Details', key: 'infoDetail', width: 50 },
                { header: 'Full Path', key: 'fullPath', width: 34 },
                { header: 'Action ID', key: 'actionId', width: 11 },
                { header: 'Category ID', key: 'categoryId', width: 13 },
                { header: 'Sub Category ID', key: 'subCategoryId', width: 16 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));
            ws.getColumn('infoDetail').alignment = { wrapText: true, vertical: 'top' };
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 10 } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Action_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, hasExcel: generateExcel, totalActions, totalCategories, totalSubCategories, totalInfoTypes, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            countFromApi,
            apiRecordCount: raw.length,
            pagesFetched,
            skippedRows,
            totalActions,
            totalCategories,
            totalSubCategories,
            totalInformationTypes: totalInfoTypes,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalActions > 0,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});