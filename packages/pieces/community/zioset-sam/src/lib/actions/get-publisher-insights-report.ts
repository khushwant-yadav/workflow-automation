import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API settings: the only place to change if the endpoint path changes.
// This API returns the full list (no pagination), so there is no paging query.
// ---------------------------------------------------------------------------
const ENDPOINT = '/applicationTransaction/getPublisherWiseData';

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

// Any value (null, text, array, object) -> readable text for one Excel cell
const flat = (v: any): string => {
    if (v === null || v === undefined) return '';
    if (Array.isArray(v)) return v.map(flat).filter(Boolean).join(', ');
    if (typeof v === 'object') {
        if ('name' in v) return `${flat(v.name)}${'count' in v ? ` (${flat(v.count)})` : ''}`;
        return JSON.stringify(v);
    }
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

type SortKey = 'count' | 'name';

type Row = {
    srNo: number;
    name: string;
    count: number;
    share: number;
    edition: string;
    version: string;
    editions: string;
    versions: string;
    others: string;
};

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    totalItems: number;
    totalCount: number;
    topName: string;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, totalItems, totalCount, topName, shownRows } = opts;

    const tableRows = shownRows
        .map((r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="S No" class="num">${r.srNo}</td>
  <td data-label="Publisher" class="name">${esc(r.name)}</td>
  <td data-label="Count" class="num">${num(r.count)}</td>
  <td data-label="Share" class="share">
    <div class="sharebox">
      <div class="track"><div class="fill" style="width:${Math.min(100, r.share)}%"></div></div>
      <span class="pct">${r.share}%</span>
    </div>
  </td>
</tr>`)
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="4" style="padding:18px;text-align:center;color:#64748b;">No data found.</td></tr>`
        : '';

    const truncated = totalItems > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalItems)} publishers.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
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
  .intro{max-width:860px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:860px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.9;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;word-break:break-word;}
  .kpi .v.small{font-size:16px;line-height:1.5;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-cnt .v{color:#1d4ed8;} .k-item .v{color:#16a34a;} .k-top .v{color:#7c3aed;}
  table.data{width:100%;border-collapse:collapse;font-size:14px;table-layout:fixed;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 12px;font-size:12px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:10px 12px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  /* same or higher specificity than "table.data th", so numeric headers really align right */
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
        <td class="kpi k-cnt"><span class="v">${num(totalCount)}</span><span class="l">Total Count</span></td>
        <td class="kpi k-item"><span class="v">${num(totalItems)}</span><span class="l">Publishers</span></td>
        <td class="kpi k-top"><span class="v small">${esc(dash(topName))}</span><span class="l">Highest</span></td>
      </tr></table>

      <table class="data">
        <colgroup><col style="width:10%"><col style="width:42%"><col style="width:18%"><col style="width:30%"></colgroup>
        <thead><tr>
          <th class="num">S No</th><th>Publisher</th><th class="num">Count</th><th class="share">Share</th>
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

export const publisherInsightsReport = createAction({
    auth: zioSetAuth,
    name: 'publisher_insights_report',
    displayName: 'Publisher Insights Report',
    description: 'Gets the publisher insights data (publisher, count, edition, version). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the publisher wise application data from ZioSet (/applicationTransaction/getPublisherWiseData) and returns one row for each publisher (for example Microsoft Corporation, Apple Inc.) ' +
            'with Count, Share % (the share of that publisher in the total count) and the other API fields: Edition, Version, Editions, Versions and Others. ' +
            'Edition, Version, Editions, Versions and Others columns are added to the Excel only when at least one row has a value. ' +
            'Totals: number of publishers, total count and the highest publisher. If there is no data, the report is empty and hasData is false. ' +
            'The action uses all data returned by the API and applies no record limit. ' +
            'Options: sort column, rows in email (empty or 0 means all rows, which is the default), email top text (optional message shown at the very top of the email, above the report), Excel on/off, email template on/off. ' +
            'The optional Excel file always has all rows with a Total row for Count. The optional HTML email body has KPI cards (always based on all rows) and a table with a share bar, ' +
            'limited to the first N rows of the chosen sort order when Rows In Email is set. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Publisher And Product List action for publisher wise or product wise install counts.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Publisher Insights Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the publisher insights report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'count',
            options: {
                options: [
                    { label: 'Count (high to low)', value: 'count' },
                    { label: 'Publisher Name', value: 'name' },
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
        const title = context.propsValue.title || 'Publisher Insights Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'count') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const url = `${baseUrl}${ENDPOINT}`;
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

        const valid = raw.filter(r => r && typeof r === 'object' && txt(r.name) !== '');
        const skippedRows = raw.length - valid.length;

        const mapped = valid.map(r => ({
            name: txt(r.name),
            count: Number(r.count ?? 0),
            edition: flat(r.edition),
            version: flat(r.version),
            editions: flat(r.editions),
            versions: flat(r.versions),
            others: flat(r.others),
        }));

        mapped.sort((a, b) => {
            if (sortBy === 'name') return a.name.localeCompare(b.name, undefined, { numeric: true, sensitivity: 'base' });
            return b.count - a.count;
        });

        // KPI cards and the Total row always use all rows
        const totalItems = mapped.length;
        const totalCount = mapped.reduce((s, r) => s + r.count, 0);
        const share = (c: number) => (totalCount > 0 ? Math.round((c / totalCount) * 1000) / 10 : 0);

        // S No. is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map((r, i) => ({ srNo: i + 1, share: share(r.count), ...r }));

        const topRow = finalRows.reduce<Row | null>((best, r) => (!best || r.count > best.count ? r : best), null);
        const topName = topRow ? topRow.name : '';

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Publisher Wise');
            const columns: Partial<ExcelJS.Column>[] = [
                { header: 'Sr. No.', key: 'srNo', width: 8 },
                { header: 'Publisher Name', key: 'name', width: 44 },
                { header: 'Count', key: 'count', width: 14 },
                { header: 'Share (%)', key: 'share', width: 12 },
            ];
            // Optional API fields: only when at least one row has a value
            const optional: { key: keyof Row; header: string; width: number }[] = [
                { key: 'edition', header: 'Edition', width: 20 },
                { key: 'version', header: 'Version', width: 20 },
                { key: 'editions', header: 'Editions', width: 30 },
                { key: 'versions', header: 'Versions', width: 30 },
                { key: 'others', header: 'Others', width: 40 },
            ];
            for (const o of optional) {
                if (finalRows.some(r => r[o.key] !== '')) columns.push({ header: o.header, key: o.key, width: o.width });
            }
            ws.columns = columns;
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));

            const totalRow = ws.addRow({ srNo: '', name: 'Total', count: totalCount, share: totalCount > 0 ? 100 : 0 });
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Publisher_Wise_Application_Report_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, hasExcel: generateExcel, totalItems, totalCount, topName, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            apiRecordCount: raw.length,
            skippedRows,
            totalPublishers: totalItems,
            totalCount,
            topPublisher: topName,
            rowsInEmail: generateEmailTemplate ? shownRows.length : 0,
            rows: finalRows,
            hasData: finalRows.length > 0,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});