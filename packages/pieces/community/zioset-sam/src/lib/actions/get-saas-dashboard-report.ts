import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API settings: the only place to change if an endpoint path changes.
// Both APIs return the full list (no pagination), so there is no paging query.
// ---------------------------------------------------------------------------
const REPORTS: Record<string, { endpoint: string; label: string; item: string; sheet: string; file: string }> = {
    publisher: {
        endpoint: '/saasDashboardNew/getPublisherWiseData',
        label: 'Publisher Wise',
        item: 'Publisher',
        sheet: 'SaaS Publisher Wise',
        file: 'Publisher_Wise',
    },
    application: {
        endpoint: '/saasDashboardNew/getApplicationWiseData',
        label: 'Application Wise',
        item: 'Application',
        sheet: 'SaaS Application Wise',
        file: 'Application_Wise',
    },
};

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');
const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const money = (n: any) => Number(n ?? 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const round2 = (n: number) => Math.round(n * 100) / 100;
const txt = (v: any) => (v === null || v === undefined ? '' : String(v).trim());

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

type SortKey = 'totalCount' | 'name' | 'active' | 'inactive' | 'cost';

type Row = {
    srNo: number;
    name: string;
    remark: string;
    totalCount: number;
    activeCount: number;
    inactiveCount: number;
    activePer: number;
    count: number;
    assignedCount: number;
    diffCount: number;
    installCount: number;
    cost: number;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    reportLabel: string;
    item: string;
    totalItems: number;
    totalAll: number;
    totalActive: number;
    totalInactive: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, reportLabel, item, totalItems, totalAll, totalActive, totalInactive, shownRows } = opts;

    const tableRows = shownRows
        .map((r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="S No" class="num">${r.srNo}</td>
  <td data-label="Name" class="name">${esc(r.name)}</td>
  <td data-label="Total" class="num">${num(r.totalCount)}</td>
  <td data-label="Active" class="num ok">${num(r.activeCount)}</td>
  <td data-label="Inactive" class="num bad">${num(r.inactiveCount)}</td>
  <td data-label="Active %">
    <div class="track"><div class="fill" style="width:${Math.min(100, r.activePer)}%"></div></div>
    <span class="pct">${r.activePer}%</span>
  </td>
  <td data-label="Cost" class="num">${money(r.cost)}</td>
</tr>`)
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="7" style="padding:18px;text-align:center;color:#64748b;">No data found.</td></tr>`
        : '';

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
  .k-it .v{color:#7c3aed;} .k-tot .v{color:#1d4ed8;} .k-ok .v{color:#16a34a;} .k-bad .v{color:#dc2626;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 8px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;}
  table.data td{padding:9px 8px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  td.num,th.num{text-align:right;}
  td.name{font-weight:600;}
  td.ok{color:#15803d;font-weight:600;} td.bad{color:#b91c1c;font-weight:600;}
  .track{display:inline-block;width:70px;height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden;vertical-align:middle;}
  .fill{height:8px;background:linear-gradient(90deg,#6366f1,#4f46e5);}
  .pct{font-size:12px;color:#475569;margin-left:6px;}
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
      <div class="tags"><span class="tag">${esc(reportLabel)}</span></div>
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-it"><span class="v">${num(totalItems)}</span><span class="l">${esc(item)}s</span></td>
        <td class="kpi k-tot"><span class="v">${num(totalAll)}</span><span class="l">Total</span></td>
        <td class="kpi k-ok"><span class="v">${num(totalActive)}</span><span class="l">Active</span></td>
        <td class="kpi k-bad"><span class="v">${num(totalInactive)}</span><span class="l">Inactive</span></td>
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">S No</th><th>${esc(item)}</th><th class="num">Total</th><th class="num">Active</th>
          <th class="num">Inactive</th><th>Active %</th><th class="num">Cost</th>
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

export const saasDashboardReport = createAction({
    auth: zioSetAuth,
    name: 'saas_dashboard_report',
    displayName: 'SaasDashboardReport',
    description: 'Gets the SaaS dashboard publisher wise or application wise data (total, active, inactive, cost). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the SaaS dashboard data from ZioSet for the chosen Report Type: Publisher Wise (for example Atlassian, Cisco) or Application Wise (for example SAM -Software Asset Management). ' +
            'Returns one row for each publisher or application with Total Count, Active Count, Inactive Count, Active % (active divided by total), ' +
            'and the other API fields (remark, count, assigned count, difference count, install count and cost). ' +
            'Totals: number of rows, total, active and inactive counts and total cost. ' +
            'If there is no data, the report is empty and hasData is false. ' +
            'The action uses all data returned by the API and applies no record limit. ' +
            'Options: report type, sort column, rows in email (empty or 0 means all rows, which is the default), email top text (optional message shown at the very top of the email, above the report), Excel on/off, email template on/off. ' +
            'The optional Excel file always has all rows and all fields with a Total row. The optional HTML email body has KPI cards (always based on all rows) and a table with an active share bar, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Publisher And Product List action for installed software counts.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'SaaS Dashboard Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the SaaS report below. Leave empty to show nothing.',
            required: false,
        }),
        reportType: Property.StaticDropdown({
            displayName: 'Report Type',
            required: true,
            defaultValue: 'publisher',
            options: {
                options: [
                    { label: 'Publisher Wise', value: 'publisher' },
                    { label: 'Application Wise', value: 'application' },
                ],
            },
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'totalCount',
            options: {
                options: [
                    { label: 'Total Count (high to low)', value: 'totalCount' },
                    { label: 'Name', value: 'name' },
                    { label: 'Active (high to low)', value: 'active' },
                    { label: 'Inactive (high to low)', value: 'inactive' },
                    { label: 'Cost (high to low)', value: 'cost' },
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
        const title = context.propsValue.title || 'SaaS Dashboard Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const reportType = String(context.propsValue.reportType || 'publisher');
        const sortBy = ((context.propsValue.sortBy as string) || 'totalCount') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const cfg = REPORTS[reportType] ?? REPORTS['publisher'];

        const url = `${baseUrl}${cfg.endpoint}`;
        const res = await httpClient.sendRequest<any>({
            method: HttpMethod.GET,
            url,
            headers: { authorization: `Bearer ${context.auth.access_token}` },
            timeout: 120000,
        });

        const raw = extractList(res.body);
        if (raw === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(
                `Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`
            );
        }

        const valid = raw.filter(r => r && txt(r.name) !== '');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => {
            const totalCount = Number(r.totalCount ?? 0);
            const activeCount = Number(r.activeCount ?? 0);
            return {
                name: txt(r.name),
                remark: txt(r.remark),
                totalCount,
                activeCount,
                inactiveCount: Number(r.inactiveCount ?? 0),
                activePer: totalCount > 0 ? Math.round((activeCount / totalCount) * 1000) / 10 : 0,
                count: Number(r.count ?? 0),
                assignedCount: Number(r.assinegCount ?? 0), // spelled "assinegCount" by the API
                diffCount: Number(r.diffCount ?? 0),
                installCount: Number(r.installCount ?? 0),
                cost: Number(r.cost ?? 0),
            };
        });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'name': {
                    if (!a.name && !b.name) return 0;
                    if (!a.name) return 1;
                    if (!b.name) return -1;
                    return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
                }
                case 'active':
                    return b.activeCount - a.activeCount;
                case 'inactive':
                    return b.inactiveCount - a.inactiveCount;
                case 'cost':
                    return b.cost - a.cost;
                default:
                    return b.totalCount - a.totalCount;
            }
        });

        // S No. is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards and the Total row always use all rows
        const sum = (f: (r: Row) => number) => finalRows.reduce((s, r) => s + f(r), 0);
        const totalItems = finalRows.length;
        const totalAll = sum(r => r.totalCount);
        const totalActive = sum(r => r.activeCount);
        const totalInactive = sum(r => r.inactiveCount);
        const totalCost = round2(sum(r => r.cost));

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet(cfg.sheet);
            ws.columns = [
                { header: 'S No', key: 'srNo', width: 8 },
                { header: `${cfg.item} Name`, key: 'name', width: 44 },
                { header: 'Total Count', key: 'totalCount', width: 14 },
                { header: 'Active Count', key: 'activeCount', width: 14 },
                { header: 'Inactive Count', key: 'inactiveCount', width: 16 },
                { header: 'Active %', key: 'activePer', width: 12 },
                { header: 'Count', key: 'count', width: 10 },
                { header: 'Assigned Count', key: 'assignedCount', width: 16 },
                { header: 'Difference Count', key: 'diffCount', width: 18 },
                { header: 'Install Count', key: 'installCount', width: 14 },
                { header: 'Cost', key: 'cost', width: 14 },
                { header: 'Remark', key: 'remark', width: 30 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));
            ws.getColumn('cost').numFmt = '#,##0.00';

            const totalRow = ws.addRow({
                srNo: '',
                name: 'Total',
                totalCount: totalAll,
                activeCount: totalActive,
                inactiveCount: totalInactive,
                activePer: totalAll > 0 ? Math.round((totalActive / totalAll) * 1000) / 10 : 0,
                count: sum(r => r.count),
                assignedCount: sum(r => r.assignedCount),
                diffCount: sum(r => r.diffCount),
                installCount: sum(r => r.installCount),
                cost: totalCost,
            });
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `SaaS_Report_${cfg.file}_${dateStr}.xlsx`;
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
                reportLabel: cfg.label,
                item: cfg.item,
                totalItems,
                totalAll,
                totalActive,
                totalInactive,
                shownRows,
            });
        }

        return {
            title,
            reportDate: dateStr,
            reportType,
            apiRecordCount: raw.length,
            skippedRows,
            totalItems,
            totalCount: totalAll,
            totalActive,
            totalInactive,
            totalCost,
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