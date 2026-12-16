import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API settings: the only place to change when the single "all data" API is ready.
// Today: the paginated API with one big perPage, so every record comes in one call.
// If the SAM server has its own count API, put its path in COUNT_ENDPOINT and
// set USE_COUNT_API = true (the count then becomes perPage).
// Later: set ENDPOINT to the new path, USE_COUNT_API = false and PAGING = {}.
// ---------------------------------------------------------------------------
const ENDPOINT = '/convenience/getSccmDataByLimit';
const COUNT_ENDPOINT = 'zioset-sam-proxy/sccm-data/count'; // example: '/convenience/getSccmDataCount'
const USE_COUNT_API = false;
const COUNT_BUFFER = 100; // extra records asked for, in case systems are added between the two calls
const FALLBACK_PER_PAGE = 100000;
const PAGING: Record<string, string> = { pageNo: '1' }; // perPage is added automatically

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

const cmpText = (x: string, y: string) => {
    if (!x && !y) return 0;
    if (!x) return 1; // empty values always at the end
    if (!y) return -1;
    return x.localeCompare(y, undefined, { numeric: true, sensitivity: 'base' });
};

// Compliance text from the API ("Yes", "No", ...) -> one of 3 groups
type Status = 'Compliant' | 'Non Compliant' | 'Unknown';
const normStatus = (v: any): Status => {
    const s = txt(v).toLowerCase();
    if (!s) return 'Unknown';
    if (s === 'yes' || s === 'true' || s === 'y' || s === 'compliant' || s === 'complaint' || s === 'complied') return 'Compliant';
    if (s === 'no' || s === 'false' || s === 'n' || s.startsWith('non') || s.startsWith('not')) return 'Non Compliant';
    return 'Unknown';
};
const statusClass = (s: Status) => (s === 'Compliant' ? 'st-green' : s === 'Non Compliant' ? 'st-red' : 'st-other');
const STATUS_RANK: Record<Status, number> = { 'Non Compliant': 3, Unknown: 2, Compliant: 1 };

type StatusFilter = 'all' | 'compliant' | 'nonCompliant' | 'unknown';
type SortKey = 'status' | 'hostName' | 'osType' | 'osPatch';

type Row = {
    srNo: number;
    compliance: Status;
    hostName: string;
    osType: string;
    osPatch: string;
    osPatchTitle: string;
    osPatchKb: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    filterLabel: string;
    hasExcel: boolean;
    total: number;
    compliant: number;
    nonCompliant: number;
    unknown: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, filterLabel, hasExcel, total, compliant, nonCompliant, unknown, shownRows } = opts;

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Compliance"><span class="badge ${statusClass(r.compliance)}">${esc(r.compliance)}</span></td>
  <td data-label="Host Name" class="name">${esc(dash(r.hostName))}</td>
  <td data-label="OS Type">${esc(dash(r.osType))}</td>
  <td data-label="OS Patch">${esc(dash(r.osPatch))}</td>
  <td data-label="OS Patch Title">${esc(dash(r.osPatchTitle))}</td>
  <td data-label="OS Patch KB">${esc(dash(r.osPatchKb))}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="7" style="padding:18px;text-align:center;color:#64748b;">No systems found for the selected filter.</td></tr>`
        : '';

    const truncated = total > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(total)} systems.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed list is attached as an Excel file with this email.'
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
  body{margin:0;padding:0;background:#f1f5f9;font-family:'Segoe UI',Arial,sans-serif;color:#1e293b;}
  .wrap{width:100%;padding:24px 12px;box-sizing:border-box;}
  .intro{max-width:1000px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:1000px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.9;}
  .content{padding:22px 24px;}
  .tags{margin:0 0 16px;}
  .tag{display:inline-block;padding:4px 12px;margin:0 8px 6px 0;border-radius:999px;background:#eef2ff;color:#3730a3;font-size:12px;font-weight:700;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-tot .v{color:#1d4ed8;} .k-ok .v{color:#16a34a;} .k-bad .v{color:#dc2626;} .k-na .v{color:#64748b;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 10px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .st-green{background:#dcfce7;color:#15803d;} .st-red{background:#fee2e2;color:#b91c1c;} .st-other{background:#e2e8f0;color:#475569;}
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
      ${tags}
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tot"><span class="v">${num(total)}</span><span class="l">Systems</span></td>
        <td class="kpi k-ok"><span class="v">${num(compliant)}</span><span class="l">Compliant</span></td>
        <td class="kpi k-bad"><span class="v">${num(nonCompliant)}</span><span class="l">Non Compliant</span></td>
        <td class="kpi k-na"><span class="v">${num(unknown)}</span><span class="l">Unknown</span></td>
      </tr></table>

      <table class="data">
        <thead><tr>
          <th class="num">Sr No</th><th>Compliance</th><th>Host Name</th><th>OS Type</th><th>OS Patch</th><th>OS Patch Title</th><th>OS Patch KB</th>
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

export const getComplianceReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_compliance_report',
    displayName: 'Get Compliance Report',
    description: 'Gets the SCCM compliance report (compliance, host name, OS type, OS patch, patch title and KB). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the SCCM data from ZioSet (/convenience/getSccmDataByLimit) and returns one row for each system with Compliance (Compliant, Non Compliant or Unknown), ' +
            'Host Name, OS Type, OS Patch, OS Patch Title and OS Patch KB. ' +
            'The action asks for all records in one call. ' +
            'Options: compliance filter (All, Compliant, Non Compliant or Unknown; default All), sort column, email top text (optional message shown at the very top of the email), ' +
            'rows in email (empty or 0 means all rows, which is the default; for thousands of systems set a limit because the email can get very big), Excel on/off, email template on/off. ' +
            'Totals: number of systems and how many are Compliant, Non Compliant and Unknown (counted on the filtered list). If there is no data, the report is empty and hasData is false. ' +
            'The optional Excel file always has all rows of the chosen filter (Sr No, Compliance, Host Name, Os Type, Os Patch, Os Patch Title, Os Patch Kb). ' +
            'The optional HTML email body has KPI cards (always based on all filtered rows) and a table, limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the OsWiseComplianceReport and ComplianceApplicationReport actions for OS wise and application wise compliance.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Compliance Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the compliance report below. Leave empty to show nothing.',
            required: false,
        }),
        statusFilter: Property.StaticDropdown({
            displayName: 'Compliance',
            description: 'All = every system. Or show only Compliant, Non Compliant or Unknown systems.',
            required: false,
            defaultValue: 'all',
            options: {
                options: [
                    { label: 'All', value: 'all' },
                    { label: 'Compliant only', value: 'compliant' },
                    { label: 'Non Compliant only', value: 'nonCompliant' },
                    { label: 'Unknown only', value: 'unknown' },
                ],
            },
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'status',
            options: {
                options: [
                    { label: 'Compliance (Non Compliant first)', value: 'status' },
                    { label: 'Host Name', value: 'hostName' },
                    { label: 'OS Type', value: 'osType' },
                    { label: 'OS Patch', value: 'osPatch' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows. With thousands of systems, set a limit (for example 100).',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file (Sr No, Compliance, Host Name, Os Type, Os Patch, Os Patch Title, Os Patch Kb)',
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
        const title = context.propsValue.title || 'Compliance Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const statusFilter = ((context.propsValue.statusFilter as string) || 'all') as StatusFilter;
        const sortBy = ((context.propsValue.sortBy as string) || 'status') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const headers = { authorization: `Bearer ${token}` };
        // ---- fetch ----
        const query: Record<string, string> = { ...PAGING };
        let countFromApi = 0;
        let perPage = FALLBACK_PER_PAGE;
        if (USE_COUNT_API && COUNT_ENDPOINT) {
            try {
                const c = await httpClient.sendRequest<any>({
                    method: HttpMethod.GET,
                    url: `${baseUrl}${COUNT_ENDPOINT}`,
                    headers,
                    timeout: 60000,
                });
                const body: any = c.body;
                const n = Number(typeof body === 'string' ? body.trim() : typeof body === 'object' && body ? (body.data ?? body.count ?? body.total) : body);
                if (Number.isFinite(n) && n >= 0) {
                    countFromApi = Math.floor(n);
                    perPage = countFromApi + COUNT_BUFFER;
                }
            } catch {
                // keep the fallback
            }
        }
        if (Object.keys(PAGING).length > 0) query['perPage'] = String(Math.max(perPage, 1));

        const url = `${baseUrl}${ENDPOINT}`;
        const res = await httpClient.sendRequest<any>({
            method: HttpMethod.GET,
            url,
            headers,
            queryParams: Object.keys(query).length ? query : undefined,
            timeout: 300000,
        });

        const raw = extractList(res.body);
        if (raw === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(
                `Unexpected response from ${url} (status ${res.status}). Expected a list. Response starts with: ${preview(res.body)}`
            );
        }

        // ---- map, filter, sort, number ----
        const valid = raw.filter(r => r && typeof r === 'object');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => ({
            compliance: normStatus(r.complaince), // the API spells it "complaince"
            hostName: txt(r.name) || txt(r.asset?.computerName),
            osType: txt(r.osType),
            osPatch: txt(r.osPatch),
            osPatchTitle: txt(r.osPatchTitle),
            osPatchKb: txt(r.osPatchKb),
        }));

        const filtered = mapped.filter(r =>
            statusFilter === 'compliant' ? r.compliance === 'Compliant'
            : statusFilter === 'nonCompliant' ? r.compliance === 'Non Compliant'
            : statusFilter === 'unknown' ? r.compliance === 'Unknown'
            : true
        );

        filtered.sort((a, b) => {
            switch (sortBy) {
                case 'hostName':
                    return cmpText(a.hostName, b.hostName);
                case 'osType':
                    return cmpText(a.osType, b.osType) || cmpText(a.hostName, b.hostName);
                case 'osPatch':
                    return cmpText(a.osPatch, b.osPatch) || cmpText(a.hostName, b.hostName);
                default:
                    return STATUS_RANK[b.compliance] - STATUS_RANK[a.compliance] || cmpText(a.hostName, b.hostName);
            }
        });

        // Sr No is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = filtered.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards always use all filtered rows
        const total = finalRows.length;
        const compliant = finalRows.filter(r => r.compliance === 'Compliant').length;
        const nonCompliant = finalRows.filter(r => r.compliance === 'Non Compliant').length;
        const unknown = total - compliant - nonCompliant;

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();
        const filterLabel =
            statusFilter === 'compliant' ? 'Compliant systems'
            : statusFilter === 'nonCompliant' ? 'Non Compliant systems'
            : statusFilter === 'unknown' ? 'Unknown systems'
            : '';

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Compliance Report');
            ws.columns = [
                { header: 'Sr No', key: 'srNo', width: 8 },
                { header: 'Compliance', key: 'compliance', width: 16 },
                { header: 'Host Name', key: 'hostName', width: 26 },
                { header: 'Os Type', key: 'osType', width: 18 },
                { header: 'Os Patch', key: 'osPatch', width: 24 },
                { header: 'Os Patch Title', key: 'osPatchTitle', width: 50 },
                { header: 'Os Patch Kb', key: 'osPatchKb', width: 16 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => {
                const row = ws.addRow(r);
                row.getCell(2).font = {
                    bold: true,
                    color: { argb: r.compliance === 'Compliant' ? 'FF15803D' : r.compliance === 'Non Compliant' ? 'FFB91C1C' : 'FF475569' },
                };
            });
            ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: 7 } };
            // KB numbers must stay text
            ws.getColumn('osPatchKb').numFmt = '@';

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Compliance_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, filterLabel, hasExcel: generateExcel, total, compliant, nonCompliant, unknown, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            complianceFilter: statusFilter,
            countFromApi,
            apiRecordCount: raw.length,
            skippedRows,
            totalSystems: total,
            compliantCount: compliant,
            nonCompliantCount: nonCompliant,
            unknownCount: unknown,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            hasData: total > 0,
            subject: `${title}${filterLabel ? ` (${filterLabel})` : ''} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});