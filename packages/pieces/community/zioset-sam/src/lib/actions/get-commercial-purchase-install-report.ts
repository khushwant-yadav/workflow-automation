import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// Page: Commercial Purchase Install List
// API settings: the only place to change if an endpoint path changes.
// None of these APIs has pagination, so there is no paging query.
// ---------------------------------------------------------------------------
const PAGE_NAME = 'Commercial Purchase Install List';
const VENDOR_BASE = '/cioNewDashboard';
const VENDORS: Record<string, string> = {
    adobe: 'Adobe',
    microsoft: 'Microsoft',
    jetbrains: 'JetBrains',
    docker: 'Docker',
    postman: 'Postman',
    prohance: 'ProHance',
    visualstudio: 'Visual Studio',
};
const ORACLE_ENDPOINT = '/oracle/getOrcaleFusionDatas';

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
const pctOf = (part: number, whole: number) => (whole > 0 ? Math.round((part / whole) * 1000) / 10 : 0);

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

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

type Col = {
    key: string;
    header: string;
    width: number;
    kind: 'text' | 'int' | 'pct';
    total?: boolean;   // summed in the Total row
    email?: boolean;   // shown in the email table
    onlyAll?: boolean; // only for "All Vendors"
};

type Cfg = {
    label: string;
    item: string;
    sheet: string;
    file: string;
    cols: Col[];
    kpis: { key: string; label: string }[];
};

const VENDOR_COLS: Col[] = [
    { key: 'vendor', header: 'Vendor', width: 16, kind: 'text', email: true, onlyAll: true },
    { key: 'name', header: 'Product Name', width: 40, kind: 'text', email: true },
    { key: 'total', header: 'Purchase Count', width: 16, kind: 'int', total: true, email: true },
    { key: 'assigned', header: 'Assigned Count', width: 16, kind: 'int', total: true, email: true },
    { key: 'available', header: 'Available (Purchase - Assigned)', width: 30, kind: 'int', total: true },
    { key: 'install', header: 'Install Count', width: 14, kind: 'int', total: true, email: true },
    { key: 'diff', header: 'Difference Count', width: 18, kind: 'int', total: true, email: true },
    { key: 'ideal', header: 'Ideal Count', width: 14, kind: 'int', total: true, email: true },
    { key: 'utilPer', header: 'Assigned %', width: 12, kind: 'pct' },
];

const ORACLE_COLS: Col[] = [
    { key: 'id', header: 'ID', width: 8, kind: 'text' },
    { key: 'name', header: 'Application Name', width: 80, kind: 'text', email: true },
    { key: 'module', header: 'Module', width: 24, kind: 'text', email: true },
    { key: 'total', header: 'Total Count', width: 14, kind: 'int', total: true, email: true },
    { key: 'assigned', header: 'Allocated Count', width: 16, kind: 'int', total: true, email: true },
    { key: 'available', header: 'Available (Total - Allocated)', width: 28, kind: 'int', total: true, email: true },
    { key: 'utilPer', header: 'Allocated %', width: 12, kind: 'pct', email: true },
];

const VENDOR_KPIS = [
    { key: 'total', label: 'Purchased' },
    { key: 'assigned', label: 'Assigned' },
    { key: 'install', label: 'Installed' },
];
const ORACLE_KPIS = [
    { key: 'total', label: 'Total' },
    { key: 'assigned', label: 'Allocated' },
    { key: 'available', label: 'Available' },
];

function getCfg(reportType: string): Cfg {
    if (reportType === 'oracle') {
        return { label: 'Oracle Fusion', item: 'Application', sheet: 'Oracle Fusion', file: 'Oracle_Fusion', cols: ORACLE_COLS, kpis: ORACLE_KPIS };
    }
    if (reportType === 'all') {
        return { label: 'All Vendors', item: 'Product', sheet: 'All Vendors', file: 'All_Vendors', cols: VENDOR_COLS, kpis: VENDOR_KPIS };
    }
    const v = VENDORS[reportType] ?? 'Adobe';
    return { label: v, item: 'Product', sheet: v, file: v.replace(/\s+/g, '_'), cols: VENDOR_COLS, kpis: VENDOR_KPIS };
}

type SortKey = 'total' | 'name' | 'assigned' | 'install';

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    cfg: Cfg;
    emailCols: Col[];
    totalItems: number;
    totals: Record<string, number>;
    shownRows: Record<string, any>[];
}): string {
    const { title, dateStr, topText, hasExcel, cfg, emailCols, totalItems, totals, shownRows } = opts;

    const cell = (c: Col, r: Record<string, any>, first: boolean) => {
        const v = r[c.key];
        const text = c.kind === 'int' ? num(v) : c.kind === 'pct' ? `${v}%` : dash(v);
        const cls = [c.kind !== 'text' ? 'num' : '', first ? 'name' : '', c.key === 'diff' && Number(v) < 0 ? 'bad' : ''].filter(Boolean).join(' ');
        return `<td data-label="${esc(c.header)}" class="${cls}">${esc(text)}</td>`;
    };

    const head = emailCols.map(c => `<th class="${c.kind !== 'text' ? 'num' : ''}">${esc(c.header)}</th>`).join('');
    const body = shownRows
        .map((r, i) => `<tr class="${i % 2 ? 'alt' : ''}"><td data-label="Sr No" class="num">${r['srNo']}</td>${emailCols.map((c, ci) => cell(c, r, ci === 0)).join('')}</tr>`)
        .join('');
    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="${emailCols.length + 1}" style="padding:18px;text-align:center;color:#64748b;">No data found.</td></tr>`
        : '';

    const kpiColors = ['k-b', 'k-c', 'k-d'];
    const kpiCells = [
        `<td class="kpi k-a"><span class="v">${num(totalItems)}</span><span class="l">${esc(cfg.item)}s</span></td>`,
        ...cfg.kpis.map((k, i) => `<td class="kpi ${kpiColors[i]}"><span class="v">${num(totals[k.key])}</span><span class="l">${esc(k.label)}</span></td>`),
    ].join('');

    const truncated = totalItems > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalItems)} rows.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed data is attached as an Excel file with this email.'
        : '';

    const intro = topText.trim() !== '' ? `<div class="intro">${textToHtml(topText.trim())}</div>` : '';

    return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>${esc(title)}</title>
<style>
  body{margin:0;padding:0;background:#f1f5f9;font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;}
  .wrap{width:100%;padding:24px 12px;box-sizing:border-box;}
  .intro{max-width:980px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:980px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.9;}
  .content{padding:22px 24px;}
  .tags{margin:0 0 16px;}
  .tag{display:inline-block;padding:4px 12px;margin:0 8px 6px 0;border-radius:999px;background:#eef2ff;color:#3730a3;font-size:12px;font-weight:700;}
  .kpis{width:100%;border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-a .v{color:#7c3aed;} .k-b .v{color:#1d4ed8;} .k-c .v{color:#16a34a;} .k-d .v{color:#d97706;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 8px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;}
  table.data td{padding:9px 8px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  td.num,th.num{text-align:right;}
  td.name{font-weight:600;}
  td.bad{color:#b91c1c;font-weight:600;}
  .note{margin-top:18px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f1f5f9;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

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
    td.name{order:-1;background:#eef2ff;color:#3730a3;font-size:15px;justify-content:flex-start;}
    td.name:before{content:'';margin:0;}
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
      <div class="tags"><span class="tag">${esc(cfg.label)}</span></div>
      <table class="kpis" role="presentation"><tr>${kpiCells}</tr></table>

      <table class="data">
        <thead><tr><th class="num">Sr No</th>${head}</tr></thead>
        <tbody>${body}${emptyRow}</tbody>
      </table>

      ${note ? `<p class="note">${esc(note)}</p>` : ''}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const commercialPurchaseInstallReport = createAction({
    auth: zioSetAuth,
    name: 'commercial_purchase_install_report',
    displayName: 'Commercial Purchase Install Report',
    description: 'Gets the Commercial Purchase Install Report (purchase, assigned and install counts for Adobe, Microsoft, JetBrains, Docker, Postman, ProHance, Visual Studio and Oracle Fusion). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the Commercial Purchase Install Report from ZioSet for the chosen Vendor / Report: Adobe, Microsoft, JetBrains, Docker, Postman, ProHance, Visual Studio, All Vendors together, or Oracle Fusion. ' +
            'For the vendors it returns one row for each product with Purchase Count, Assigned Count, Install Count, Difference Count and Ideal Count, plus Available (purchase minus assigned) and Assigned % (assigned divided by purchase). ' +
            'All Vendors runs the seven vendor APIs one after another and adds a Vendor column. ' +
            'For Oracle Fusion it returns one row for each application with ID, Application Name, Module, Total Count and Allocated Count, plus Available (total minus allocated) and Allocated %. ' +
            'Totals: number of rows and the sum of every count column. If there is no data, the report is empty and hasData is false. ' +
            'The action uses all data returned by the API and applies no record limit. ' +
            'Options: vendor / report, sort column, rows in email (empty or 0 means all rows, which is the default), email top text (optional message shown at the very top of the email, above the report), Excel on/off, email template on/off. ' +
            'The optional Excel file always has all rows and all fields with a Total row. The optional HTML email body has KPI cards (always based on all rows) and a table, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the SaasDashboardReport action for SaaS publisher and application data.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: PAGE_NAME,
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the Commercial Purchase Install List below. Leave empty to show nothing.',
            required: false,
        }),
        reportType: Property.StaticDropdown({
            displayName: 'Vendor / Report',
            required: true,
            defaultValue: 'adobe',
            options: {
                options: [
                    { label: 'Adobe', value: 'adobe' },
                    { label: 'Microsoft', value: 'microsoft' },
                    { label: 'JetBrains', value: 'jetbrains' },
                    { label: 'Docker', value: 'docker' },
                    { label: 'Postman', value: 'postman' },
                    { label: 'ProHance', value: 'prohance' },
                    { label: 'Visual Studio', value: 'visualstudio' },
                    { label: 'All Vendors', value: 'all' },
                    { label: 'Oracle Fusion', value: 'oracle' },
                ],
            },
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'total',
            options: {
                options: [
                    { label: 'Purchase / Total Count (high to low)', value: 'total' },
                    { label: 'Name', value: 'name' },
                    { label: 'Assigned / Allocated Count (high to low)', value: 'assigned' },
                    { label: 'Install Count (high to low, vendors only)', value: 'install' },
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
        const baseUrl = String(context.auth.props.baseUrl ?? '').replace(/\/+$/, '');
        const title = context.propsValue.title || PAGE_NAME;
        const topText = String(context.propsValue.emailTopText ?? '');
        const reportType = String(context.propsValue.reportType || 'adobe');
        const sortBy = ((context.propsValue.sortBy as string) || 'total') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const isOracle = reportType === 'oracle';
        const isAll = reportType === 'all';
        const cfg = getCfg(reportType);
        const headers = { authorization: `Bearer ${context.auth.access_token}` };

        // Which APIs to call
        const calls: { vendor: string; path: string }[] = isOracle
            ? [{ vendor: '', path: ORACLE_ENDPOINT }]
            : isAll
            ? Object.keys(VENDORS).map(k => ({ vendor: VENDORS[k], path: `${VENDOR_BASE}/${k}` }))
            : [{ vendor: VENDORS[reportType] ?? 'Adobe', path: `${VENDOR_BASE}/${VENDORS[reportType] ? reportType : 'adobe'}` }];

        const raw: any[] = [];
        for (const call of calls) {
            const url = `${baseUrl}${call.path}`;
            const res = await httpClient.sendRequest<any>({
                method: HttpMethod.GET,
                url,
                headers,
                timeout: 120000,
            });
            const list = extractList(res.body);
            if (list === null) {
                // Do not return an empty report silently: show what the server really sent
                throw new Error(
                    `Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`
                );
            }
            raw.push(...list.map(x => ({ ...x, __vendor: call.vendor })));
        }

        const nameOf = (r: any) => txt(isOracle ? r.applicationName : r.productName);
        const valid = raw.filter(r => r && typeof r === 'object' && nameOf(r) !== '');
        const skippedRows = raw.length - valid.length;

        const mapped: Record<string, any>[] = valid.map(r => {
            const total = Number(isOracle ? r.totalCount : r.purchaseCount) || 0;
            const assigned = Number(isOracle ? r.allocatedCount : r.assignedCount) || 0;
            return {
                id: isOracle ? txt(r.id) : '',
                vendor: r.__vendor,
                name: nameOf(r),
                module: txt(r.module),
                total,
                assigned,
                available: total - assigned,
                install: Number(r.intsallCount ?? 0) || 0, // the API spells it "intsallCount"
                diff: Number(r.diffCount ?? 0) || 0,
                ideal: Number(r.idealCount ?? 0) || 0,
                utilPer: pctOf(assigned, total),
            };
        });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'name':
                    return cmpText(a['name'], b['name']);
                case 'assigned':
                    return b['assigned'] - a['assigned'];
                case 'install':
                    return isOracle ? b['total'] - a['total'] : b['install'] - a['install'];
                default:
                    return b['total'] - a['total'];
            }
        });

        // Sr. No. is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Record<string, any>[] = mapped.map((r, i) => ({ srNo: i + 1, ...r }));

        const cols = cfg.cols.filter(c => !c.onlyAll || isAll);
        const emailCols = cols.filter(c => c.email);

        // KPI cards and the Total row always use all rows
        const totals: Record<string, number> = {};
        for (const c of cols) {
            if (c.total) totals[c.key] = finalRows.reduce((s, r) => s + Number(r[c.key] ?? 0), 0);
        }
        const totalItems = finalRows.length;
        const totalPct = pctOf(totals['assigned'] ?? 0, totals['total'] ?? 0);

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet(cfg.sheet);
            ws.columns = [
                { header: 'Sr. No.', key: 'srNo', width: 8 },
                ...cols.map(c => ({ header: c.header, key: c.key, width: c.width })),
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));

            const totalValues: Record<string, any> = { srNo: '', name: 'Total', ...totals, utilPer: totalPct };
            const totalRow = ws.addRow(totalValues);
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };
            ws.getColumn('utilPer').numFmt = '0.0';

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Commercial_Purchase_Install_List_${cfg.file}_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, hasExcel: generateExcel, cfg, emailCols, totalItems, totals, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            report: reportType,
            apiCalls: calls.length,
            apiRecordCount: raw.length,
            skippedRows,
            totalItems,
            totals,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            rows: finalRows,
            hasData: finalRows.length > 0,
            subject: `${title} (${cfg.label}) - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});