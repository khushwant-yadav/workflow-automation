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
const ENDPOINT = '/configuration/getCategoryByLimit';
const COUNT_ENDPOINT = '/configuration/getCategoryCount'; // returns a plain number, e.g. 15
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

// "2024-10-27T06:37:11.487+00:00" -> IST -> "27-10-2024" (date only)
const fmtDate = (v: any): string => {
    const s = txt(v);
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        const ms = Date.parse(s);
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : s;
};

const toMs = (v: any): number => {
    const s = txt(v);
    if (!s) return 0;
    const ms = HAS_TZ.test(s) ? Date.parse(s) : Date.parse(s.replace(' ', 'T') + 'Z');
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
function namePath(r: any): string[] {
    const names: string[] = [txt(r?.categoryname)];
    let p = r?.parrentCategory; // the API spells it "parrentCategory"
    let guard = 0;
    while (p && typeof p === 'object' && guard++ < 20) {
        names.unshift(txt(p.categoryname));
        p = p.parrentCategory;
    }
    return names.filter(Boolean);
}

type TypeFilter = 'all' | 'main' | 'sub';
type SortKey = 'hierarchy' | 'name' | 'createdDate' | 'id';

type Row = {
    srNo: number;
    categoryId: string;
    category: string;
    parent: string;
    parentId: string;
    fullPath: string;
    level: number;
    createdDate: string;
    createdMs: number;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    totalCategories: number;
    mainCount: number;
    subCount: number;
    maxLevel: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, totalCategories, mainCount, subCount, maxLevel, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Category" class="name">${esc(dash(r.category))}</td>
  <td data-label="Parent Category">${esc(dash(r.parent))}</td>
  <td data-label="Full Path">${esc(dash(r.fullPath))}</td>
  <td data-label="Level"><span class="badge lv${Math.min(r.level, 3)}">Level ${r.level}</span></td>
  <td data-label="Created Date">${esc(dash(r.createdDate))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="6" style="padding:18px;text-align:center;color:#64748b;">No categories found.</td></tr>`
        : '';

    const truncated = totalCategories > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalCategories)} categories.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list (category ID, parent ID, full path, level) is attached as an Excel file with this email.'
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
  .intro{max-width:960px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:960px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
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
  .k-tot .v{color:#0f766e;} .k-main .v{color:#0369a1;} .k-sub .v{color:#7c3aed;} .k-lvl .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .lv1{background:#e0f2fe;color:#0369a1;} .lv2{background:#ede9fe;color:#6d28d9;} .lv3{background:#fef3c7;color:#b45309;}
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
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tot"><span class="v">${num(totalCategories)}</span><span class="l">Categories</span></td>
        <td class="kpi k-main"><span class="v">${num(mainCount)}</span><span class="l">Main</span></td>
        <td class="kpi k-sub"><span class="v">${num(subCount)}</span><span class="l">Sub</span></td>
        <td class="kpi k-lvl"><span class="v">${num(maxLevel)}</span><span class="l">Levels</span></td>
      </tr></table>

      <table class="data">
        <colgroup><col style="width:7%"><col style="width:20%"><col style="width:18%"><col style="width:28%"><col style="width:12%"><col style="width:15%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Category</th><th>Parent Category</th><th>Full Path</th><th>Level</th><th>Created Date</th>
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

export const getAgentCategoryReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_agent_category_report',
    displayName: 'Get Agent Category Report',
    description: 'Gets the Agent Management System category list (category, parent category, level and created date). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the category list from the Agent Management System (/configuration/getCategoryByLimit, read page by page; the count comes from /configuration/getCategoryCount) ' +
            'and returns one row for each category with Category, Parent Category, Full Path (for example System > Windows OS > wmic), Level (1 = main, 2 = sub, 3 = sub of a sub), Category ID, Parent ID and Created Date (IST, dd-mm-yyyy). ' +
            'Options: category type filter (All, Main categories only, Sub categories only), sort column (Hierarchy, Category name, Created date, Category ID), ' +
            'email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows, which is the default), Excel on/off, email template on/off. ' +
            'Totals: number of categories, main categories, sub categories and the deepest level. If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows of the chosen filter (Sr No, Category, Parent Category, Created Date, Full Path, Level, Category ID, Parent ID). ' +
            'The optional HTML email body has KPI cards (always based on all filtered rows) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Install System, Get Unregistered Assets, Get Agent Updates, Get Compliance Report, Get Script Management and Get Location Wise Execution Report actions for other Agent Management System reports.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Agent Category Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the agent category report below. Leave empty to show nothing.',
            required: false,
        }),
        typeFilter: Property.StaticDropdown({
            displayName: 'Category Type',
            description: 'All = every category. Main = only top level categories (no parent). Sub = only categories that have a parent.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Main categories only', value: 'main' },
                    { label: 'Sub categories only', value: 'sub' },
                ],
            },
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'hierarchy',
            options: {
                options: [
                    { label: 'Hierarchy (parent then child)', value: 'hierarchy' },
                    { label: 'Category Name', value: 'name' },
                    { label: 'Created Date (latest first)', value: 'createdDate' },
                    { label: 'Category ID', value: 'id' },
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
            description: 'Turn ON to create the Excel file (Sr No, Category, Parent Category, Created Date and more)',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Agent Category Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const typeFilter = ((context.propsValue.typeFilter as string) || 'all') as TypeFilter;
        const sortBy = ((context.propsValue.sortBy as string) || 'hierarchy') as SortKey;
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
        const valid = raw.filter(r => r && typeof r === 'object' && txt(r.categoryname) !== '');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => {
            const path = namePath(r);
            const parent = r.parrentCategory && typeof r.parrentCategory === 'object' ? r.parrentCategory : null;
            return {
                categoryId: txt(r.id),
                category: txt(r.categoryname),
                parent: parent ? txt(parent.categoryname) : '',
                parentId: parent ? txt(parent.id) : '',
                fullPath: path.join(' > '),
                level: path.length,
                createdDate: fmtDate(r.createdDate),
                createdMs: toMs(r.createdDate),
            };
        });

        const filtered = mapped.filter(r => (typeFilter === 'main' ? r.level === 1 : typeFilter === 'sub' ? r.level > 1 : true));

        filtered.sort((a, b) => {
            switch (sortBy) {
                case 'name':
                    return cmpText(a.category, b.category);
                case 'createdDate':
                    return b.createdMs - a.createdMs;
                case 'id':
                    return (Number(a.categoryId) || 0) - (Number(b.categoryId) || 0);
                default:
                    // Full path A to Z puts every child right after its parent
                    return cmpText(a.fullPath, b.fullPath);
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = filtered.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards always use all filtered rows
        const totalCategories = finalRows.length;
        const mainCount = finalRows.filter(r => r.level === 1).length;
        const subCount = totalCategories - mainCount;
        const maxLevel = finalRows.reduce((m, r) => Math.max(m, r.level), 0);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();
        const filterLabel = typeFilter === 'main' ? 'Main categories' : typeFilter === 'sub' ? 'Sub categories' : '';

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Agent Categories');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Category', key: 'category', width: 28 },
                { header: 'Parent Category', key: 'parent', width: 26 },
                { header: 'Created Date', key: 'createdDate', width: 16 },
                { header: 'Full Path', key: 'fullPath', width: 44 },
                { header: 'Level', key: 'level', width: 8 },
                { header: 'Category ID', key: 'categoryId', width: 13 },
                { header: 'Parent ID', key: 'parentId', width: 12 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r =>
                ws.addRow({
                    srNo: r.srNo,
                    category: r.category,
                    parent: r.parent,
                    createdDate: r.createdDate,
                    fullPath: r.fullPath,
                    level: r.level,
                    categoryId: r.categoryId,
                    parentId: r.parentId,
                })
            );
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 8 } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Agent_Category_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, filterLabel, hasExcel: generateExcel, totalCategories, mainCount, subCount, maxLevel, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            testMode: TEST_LIMIT > 0,
            countFromApi,
            apiRecordCount: raw.length,
            pagesFetched,
            skippedRows,
            totalCategories,
            mainCategories: mainCount,
            subCategories: subCount,
            deepestLevel: maxLevel,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalCategories > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});