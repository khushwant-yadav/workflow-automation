import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API settings: the only place to change if the endpoint path changes.
// The API returns a CSV file (not JSON) with all rows, no pagination.
// ---------------------------------------------------------------------------
const ENDPOINT = '/licence/export';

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

// "2026-10-13" -> "13-10-2026" (anything else is returned as it is)
const fmtDate = (v: any): string => {
    const s = txt(v);
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}-${m[2]}-${m[1]}${s.length > 10 ? s.slice(10) : ''}` : s;
};
const dateKey = (v: any): string => {
    const m = txt(v).match(/^(\d{4}-\d{2}-\d{2})/);
    return m ? m[1] : '';
};

// Body from httpClient (string, Buffer or ArrayBuffer) -> text
function bodyToText(body: any): string {
    if (typeof body === 'string') return body;
    if (body instanceof ArrayBuffer) return Buffer.from(body).toString('utf8');
    if (Buffer.isBuffer(body)) return body.toString('utf8');
    if (body && typeof body === 'object' && body.type === 'Buffer' && Array.isArray(body.data)) return Buffer.from(body.data).toString('utf8');
    return String(body ?? '');
}

// Small CSV parser: handles quoted fields, "" escapes, commas and new lines inside quotes
function parseCsv(input: string): string[][] {
    const text = input.replace(/^\uFEFF/, '');
    const rows: string[][] = [];
    let row: string[] = [];
    let field = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        if (inQuotes) {
            if (ch === '"') {
                if (text[i + 1] === '"') {
                    field += '"';
                    i++;
                } else {
                    inQuotes = false;
                }
            } else {
                field += ch;
            }
        } else if (ch === '"') {
            inQuotes = true;
        } else if (ch === ',') {
            row.push(field);
            field = '';
        } else if (ch === '\n' || ch === '\r') {
            if (ch === '\r' && text[i + 1] === '\n') i++;
            row.push(field);
            field = '';
            if (row.length > 1 || row[0] !== '') rows.push(row);
            row = [];
        } else {
            field += ch;
        }
    }
    if (field !== '' || row.length > 0) {
        row.push(field);
        if (row.length > 1 || row[0] !== '') rows.push(row);
    }
    return rows;
}

const preview = (body: any) => String(typeof body === 'string' ? body : JSON.stringify(body) ?? '').slice(0, 300);

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

// CSV header -> field key (header names are matched without spaces and case)
const HEADER_KEYS: Record<string, string> = {
    sno: 'srNo',
    category: 'category',
    product: 'product',
    publisher: 'publisher',
    version: 'version',
    edition: 'edition',
    installdate: 'installDate',
    detecteddate: 'detectedDate',
    computername: 'computerName',
    employeename: 'employeeName',
    employeeno: 'employeeNo',
    email: 'email',
    projectname: 'projectName',
    model: 'model',
    serialno: 'serialNo',
    assetid: 'assetId',
};

type SortKey = 'product' | 'publisher' | 'category' | 'computerName' | 'employeeName' | 'installDate';
type Row = Record<string, any>;

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    totalRows: number;
    totalProducts: number;
    totalComputers: number;
    totalEmployees: number;
    topProducts: { name: string; count: number; share: number }[];
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, totalRows, totalProducts, totalComputers, totalEmployees, topProducts, shownRows } = opts;

    const topHtml = topProducts.length
        ? `<h3 class="sec">Top Products by Installs</h3>
<table class="data">
  <colgroup><col style="width:50%"><col style="width:18%"><col style="width:32%"></colgroup>
  <thead><tr><th>Product</th><th class="num">Installs</th><th class="share">Share</th></tr></thead>
  <tbody>${topProducts
      .map(
          (p, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Product" class="name">${esc(p.name)}</td>
  <td data-label="Installs" class="num">${num(p.count)}</td>
  <td data-label="Share" class="share"><div class="sharebox"><div class="track"><div class="fill" style="width:${Math.min(100, p.share)}%"></div></div><span class="pct">${p.share}%</span></div></td>
</tr>`
      )
      .join('')}</tbody>
</table>`
        : '';

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r['srNo']}</td>
  <td data-label="Product" class="name">${esc(dash(r['product']))}</td>
  <td data-label="Publisher">${esc(dash(r['publisher']))}</td>
  <td data-label="Version">${esc(dash(r['version']))}</td>
  <td data-label="Computer">${esc(dash(r['computerName']))}</td>
  <td data-label="Employee">${esc(dash(r['employeeName']))}</td>
  <td data-label="Install Date">${esc(dash(r['installDate']))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="7" style="padding:18px;text-align:center;color:#64748b;">No data found.</td></tr>`
        : '';

    const truncated = totalRows > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalRows)} records.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed data (category, edition, email, project, model, serial no, asset ID) is attached as an Excel file with this email.'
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
  .intro{max-width:1000px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:1000px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.9;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-a .v{color:#1d4ed8;} .k-b .v{color:#7c3aed;} .k-c .v{color:#16a34a;} .k-d .v{color:#d97706;}
  h3.sec{margin:22px 0 8px;font-size:15px;color:#3730a3;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 12px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 12px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data th.share,table.data td.share{padding-left:28px;text-align:left;}
  table.data td.name{font-weight:600;}
  .sharebox{display:flex;align-items:center;}
  .track{flex:0 0 90px;width:90px;height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden;}
  .fill{height:8px;background:linear-gradient(90deg,#6366f1,#4f46e5);}
  .pct{font-size:12px;color:#475569;margin-left:8px;white-space:nowrap;}
  .note{margin-top:18px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f1f5f9;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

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
    table.data td.share{padding-left:12px;}
    table.data td:last-child{border-bottom:none;}
    table.data td:before{content:attr(data-label);font-weight:600;color:#64748b;text-align:left;font-size:12px;text-transform:uppercase;margin-right:12px;}
    table.data td.name{order:-1;background:#eef2ff;color:#3730a3;font-size:15px;justify-content:flex-start;}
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
      <p>As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-a"><span class="v">${num(totalRows)}</span><span class="l">Installs</span></td>
        <td class="kpi k-b"><span class="v">${num(totalProducts)}</span><span class="l">Products</span></td>
        <td class="kpi k-c"><span class="v">${num(totalComputers)}</span><span class="l">Computers</span></td>
        <td class="kpi k-d"><span class="v">${num(totalEmployees)}</span><span class="l">Employees</span></td>
      </tr></table>

      ${topHtml}

      <h3 class="sec">Install List</h3>
      <table class="data">
        <colgroup><col style="width:7%"><col style="width:22%"><col style="width:17%"><col style="width:10%"><col style="width:16%"><col style="width:16%"><col style="width:12%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Product</th><th>Publisher</th><th>Version</th><th>Computer</th><th>Employee</th><th>Install Date</th>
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

export const licenseInventorySummaryReport = createAction({
    auth: zioSetAuth,
    name: 'license_inventory_summary_report',
    displayName: 'LicenseInventorySummaryReport',
    description: 'Gets the license inventory summary report with product, publisher, version, edition, install date and asset details. Builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the license inventory summary report (CSV file from /license/export) from ZioSet and returns one row for each installed application on an allocated asset. ' +
            'The backend already filters: operation type ADDED, normalized MAIN_APPLICATION products, allocated assets and rows with an event date. ' +
            'Each row has Category, Product, Publisher, Version, Edition, Install Date, Detected Date, Computer Name, Employee Name, Employee No, Email, Project Name, Model, Serial No and Asset ID. ' +
            'Totals: number of installs, number of distinct products, computers and employees, plus the top products by installs. ' +
            'If there is no data, the report is empty and hasData is false. ' +
            'The action uses all data returned by the API and applies no record limit. ' +
            'Options: sort column, rows in email (empty or 0 means all rows, which is the default; for very large data set a limit because the email can get very big), top products in email, ' +
            'email top text (optional message shown at the very top of the email, above the report), Excel on/off, email template on/off. ' +
            'The optional Excel file always has all rows and all 16 columns. The optional HTML email body has KPI cards, a top products table and the install list, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Publisher And Product List action for install counts by publisher or product.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'License Inventory Summary Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the install license stock report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'api',
            options: {
                options: [
                    { label: 'Same order as ZioSet', value: 'api' },
                    { label: 'Product', value: 'product' },
                    { label: 'Publisher', value: 'publisher' },
                    { label: 'Category', value: 'category' },
                    { label: 'Computer Name', value: 'computerName' },
                    { label: 'Employee Name', value: 'employeeName' },
                    { label: 'Install Date (latest first)', value: 'installDate' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in the install list of the email. Leave empty or 0 to show all rows (default). The Excel file always has all rows. This file can have lakhs of rows, so set a limit (for example 100) if the email gets too big.',
            required: false,
        }),
        topProductsCount: Property.Number({
            displayName: 'Top Products In Email',
            description: 'How many top products to show in the summary table of the email. Default 10. Use 0 to hide the table.',
            required: false,
            defaultValue: 10,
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
        const title = context.propsValue.title || 'License Inventory Summary Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = String(context.propsValue.sortBy || 'api');
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const topN = context.propsValue.topProductsCount === undefined || context.propsValue.topProductsCount === null
            ? 10
            : Math.max(0, Math.floor(Number(context.propsValue.topProductsCount)));
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const url = `${baseUrl}${ENDPOINT}`;
        const res = await httpClient.sendRequest<any>({
            method: HttpMethod.GET,
            url,
            headers: { authorization: `Bearer ${context.auth.access_token}` },
            timeout: 600000,
        });

        const csvText = bodyToText(res.body);
        const parsed = parseCsv(csvText);
        if (parsed.length === 0) {
            if (csvText.trim() === '') {
                // empty body: treated as an empty report
            } else {
                throw new Error(`Unexpected response from ${url} (status ${res.status}). Expected CSV. Response starts with: ${preview(csvText)}`);
            }
        }

        const headerRow = parsed[0] ?? [];
        const keys = headerRow.map(h => HEADER_KEYS[h.replace(/[\s_]+/g, '').toLowerCase()] ?? '');
        if (parsed.length > 0 && !keys.includes('product')) {
            // Not the CSV we expect (for example an HTML login page)
            throw new Error(`Unexpected response from ${url} (status ${res.status}). CSV header not found. Response starts with: ${preview(csvText)}`);
        }

        const dataRows = parsed.slice(1);
        const mapped: Row[] = dataRows.map(cols => {
            const o: Row = {};
            keys.forEach((k, i) => {
                if (k) o[k] = txt(cols[i]);
            });
            return o;
        });

        const valid = mapped.filter(r => txt(r['product']) !== '' || txt(r['computerName']) !== '');
        const skippedRows = mapped.length - valid.length;

        // Optional sort ("api" keeps the order of ZioSet)
        if (sortBy !== 'api') {
            const k = sortBy as SortKey;
            valid.sort((a, b) =>
                k === 'installDate'
                    ? dateKey(b['installDate']).localeCompare(dateKey(a['installDate']))
                    : cmpText(txt(a[k]), txt(b[k]))
            );
        }

        // Sr. No. is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = valid.map((r, i) => ({ ...r, srNo: i + 1, installDate: fmtDate(r['installDate']), detectedDate: fmtDate(r['detectedDate']) }));

        // KPI cards always use all rows
        const totalRows = finalRows.length;
        const distinct = (key: string) => new Set(finalRows.map(r => txt(r[key])).filter(Boolean)).size;
        const totalProducts = distinct('product');
        const totalComputers = distinct('computerName');
        const totalEmployees = distinct('employeeNo') || distinct('employeeName');

        const productCounts = new Map<string, number>();
        for (const r of finalRows) {
            const p = txt(r['product']);
            if (p) productCounts.set(p, (productCounts.get(p) ?? 0) + 1);
        }
        const topProducts = topN > 0
            ? [...productCounts.entries()]
                  .sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]))
                  .slice(0, topN)
                  .map(([name, count]) => ({ name, count, share: totalRows > 0 ? Math.round((count / totalRows) * 1000) / 10 : 0 }))
            : [];

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Install Licence Stock');
            ws.columns = [
                { header: 'Sr. No.', key: 'srNo', width: 9 },
                { header: 'Category', key: 'category', width: 22 },
                { header: 'Product', key: 'product', width: 40 },
                { header: 'Publisher', key: 'publisher', width: 30 },
                { header: 'Version', key: 'version', width: 16 },
                { header: 'Edition', key: 'edition', width: 16 },
                { header: 'Install Date', key: 'installDate', width: 14 },
                { header: 'Detected Date', key: 'detectedDate', width: 14 },
                { header: 'Computer Name', key: 'computerName', width: 22 },
                { header: 'Employee Name', key: 'employeeName', width: 28 },
                { header: 'Employee No', key: 'employeeNo', width: 14 },
                { header: 'Email', key: 'email', width: 34 },
                { header: 'Project Name', key: 'projectName', width: 28 },
                { header: 'Model', key: 'model', width: 22 },
                { header: 'Serial No', key: 'serialNo', width: 16 },
                { header: 'Asset ID', key: 'assetId', width: 22 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));
            // Versions, employee numbers and serial numbers must stay text
            ['version', 'employeeNo', 'serialNo'].forEach(k => {
                ws.getColumn(k).numFmt = '@';
            });

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Install_Licence_Stock_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({
                title,
                dateStr,
                topText,
                hasExcel: generateExcel,
                totalRows,
                totalProducts,
                totalComputers,
                totalEmployees,
                topProducts,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            csvRows: dataRows.length,
            skippedRows,
            totalInstalls: totalRows,
            totalProducts,
            totalComputers,
            totalEmployees,
            topProducts,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: totalRows > 0,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});