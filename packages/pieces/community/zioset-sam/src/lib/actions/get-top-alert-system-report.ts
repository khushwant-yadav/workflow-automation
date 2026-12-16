import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API settings: the only place to change if the endpoint path changes.
// This API has no pagination. TOP_KEY is the response field used for the Excel.
// ---------------------------------------------------------------------------
const ENDPOINT = '/alert/getAlertDashboard';
const TOP_KEY = 'topAlertSystem';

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

// "topAlertSystem" -> "Top Alert System", "severities" -> "Severities"
const prettyKey = (k: string) =>
    k.replace(/_/g, ' ').replace(/([a-z0-9])([A-Z])/g, '$1 $2').trim().replace(/\b\w/g, c => c.toUpperCase());

function extractObject(body: any): Record<string, any> | null {
    let b = body;
    if (typeof b === 'string') {
        if (b.trim() === '') return {};
        try {
            b = JSON.parse(b);
        } catch {
            return null;
        }
    }
    if (b && typeof b === 'object' && !Array.isArray(b)) {
        // Some APIs wrap the object: { data: { ... } }
        if (!(TOP_KEY in b) && b.data && typeof b.data === 'object' && !Array.isArray(b.data)) return b.data;
        return b;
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

const sevClass = (s: string) => {
    const k = s.toUpperCase();
    return k === 'CRITICAL' || k === 'HIGH' ? 'sev-high' : k === 'MEDIUM' ? 'sev-med' : k === 'LOW' ? 'sev-low' : 'sev-other';
};

type SortKey = 'alertCount' | 'hostName' | 'employeeName';

type Row = {
    srNo: number;
    employeeNo: string;
    employeeName: string;
    projectName: string;
    serialNo: string;
    hostName: string;
    make: string;
    model: string;
    assetId: string;
    osType: string;
    alertCount: number;
};

type SummaryItem = { name: string; count: number; percentage: number };
type Section = { key: string; title: string; items: SummaryItem[]; total: number };

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    sections: Section[];
    totalAlerts: number;
    totalSystems: number;
    shownRows: Row[];
}): string {
    const { title, dateStr, topText, hasExcel, sections, totalAlerts, totalSystems, shownRows } = opts;

    const sectionHtml = sections
        .map(sec => {
            const isSev = sec.key.toLowerCase().includes('severit');
            const rows = sec.items
                .map(
                    (it, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Name" class="name">${isSev ? `<span class="badge ${sevClass(it.name)}">${esc(it.name)}</span>` : esc(dash(it.name))}</td>
  <td data-label="Count" class="num">${num(it.count)}</td>
  <td data-label="Share" class="share">
    <div class="sharebox">
      <div class="track"><div class="fill" style="width:${Math.min(100, it.percentage)}%"></div></div>
      <span class="pct">${it.percentage}%</span>
    </div>
  </td>
</tr>`
                )
                .join('');
            return `
<h3 class="sec">${esc(sec.title)}</h3>
<table class="data small">
  <colgroup><col style="width:48%"><col style="width:16%"><col style="width:36%"></colgroup>
  <thead><tr><th>Name</th><th class="num">Count</th><th class="share">Share</th></tr></thead>
  <tbody>${rows}</tbody>
</table>`;
        })
        .join('');

    const tableRows = shownRows
        .map(
            (r, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Sr No" class="num">${r.srNo}</td>
  <td data-label="Host Name" class="name">${esc(dash(r.hostName))}</td>
  <td data-label="Asset ID">${esc(dash(r.assetId))}</td>
  <td data-label="Employee">${esc(dash(r.employeeName))}</td>
  <td data-label="Model">${esc(dash(r.model))}</td>
  <td data-label="Alerts" class="num">${num(r.alertCount)}</td>
</tr>`
        )
        .join('');

    const emptyRow = shownRows.length === 0
        ? `<tr><td colspan="6" style="padding:18px;text-align:center;color:#64748b;">No alert systems found.</td></tr>`
        : '';

    const truncated = totalSystems > shownRows.length;
    const note = truncated
        ? `Showing the first ${num(shownRows.length)} of ${num(totalSystems)} systems.${hasExcel ? ' The complete list is attached as an Excel file with this email.' : ''}`
        : hasExcel && shownRows.length > 0
        ? 'The detailed top alert systems data is attached as an Excel file with this email.'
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
  .intro{max-width:960px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:960px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#1d4ed8,#4f46e5);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.9;}
  .content{padding:22px 24px;}
  .kpis{width:100%;border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-a .v{color:#dc2626;} .k-s .v{color:#1d4ed8;}
  h3.sec{margin:22px 0 8px;font-size:15px;color:#3730a3;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:10px 12px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 12px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#fafbff;}
  /* FIX: same or higher specificity than "table.data th", so numeric headers really align right */
  table.data th.num,table.data td.num{text-align:right;}
  table.data th.share,table.data td.share{padding-left:28px;text-align:left;}
  table.data td.name{font-weight:600;}
  .badge{display:inline-block;padding:3px 9px;border-radius:999px;font-size:11px;font-weight:700;}
  .sev-high{background:#fee2e2;color:#b91c1c;} .sev-med{background:#fef3c7;color:#b45309;}
  .sev-low{background:#dcfce7;color:#15803d;} .sev-other{background:#e2e8f0;color:#475569;}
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
    table.data:not(.small) td.name{order:-1;background:#eef2ff;color:#3730a3;font-size:15px;justify-content:flex-start;}
    table.data:not(.small) td.name:before{content:'';margin:0;}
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
        <td class="kpi k-a"><span class="v">${num(totalAlerts)}</span><span class="l">Alerts</span></td>
        <td class="kpi k-s"><span class="v">${num(totalSystems)}</span><span class="l">Top Alert Systems</span></td>
      </tr></table>

      ${sectionHtml}

      <h3 class="sec">Top Alert Systems</h3>
      <table class="data">
        <colgroup><col style="width:8%"><col style="width:24%"><col style="width:24%"><col style="width:20%"><col style="width:16%"><col style="width:8%"></colgroup>
        <thead><tr>
          <th class="num">Sr No</th><th>Host Name</th><th>Asset ID</th><th>Employee</th><th>Model</th><th class="num">Alerts</th>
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

export const topAlertSystemReport = createAction({
    auth: zioSetAuth,
    name: 'top_alert_system_report',
    displayName: 'Top Alert Systems Report',
    description: 'Gets the top alert systems report. The Excel has the top alert systems. Optionally builds a responsive email body',
    aiMetadata: {
        description:
            'Reads the alert dashboard from ZioSet. The response has summary lists (for example severities and alert types, each with name, count and percentage) and the topAlertSystem list ' +
            '(systems with the most alerts: employee, host name, serial no, model, asset ID and alert count). ' +
            'Returns the summary sections, one row for each top alert system, total alerts and number of top alert systems. ' +
            'If there is no top alert system data, the table is empty and hasData is false. ' +
            'The action uses all data returned by the API and applies no record limit. ' +
            'Options: sort column, rows in email (empty or 0 means all rows, which is the default), email top text (optional message shown at the very top of the email, above the report), Excel on/off, email template on/off. ' +
            'The optional Excel file has only the top alert systems (Sr. No., Employee No, Employee Name, Project Name, Serial No, Host Name, Make, Model, Asset ID, OS Type, Alert Count) with a Total row. ' +
            'The optional HTML email body has KPI cards, one summary table for each summary list (severities with colored badges, types and so on) and the top alert systems table. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the ComplianceApplicationReport action for device wise application compliance.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Top Alert Systems Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the alert dashboard report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            required: false,
            defaultValue: 'alertCount',
            options: {
                options: [
                    { label: 'Alert Count (high to low)', value: 'alertCount' },
                    { label: 'Host Name', value: 'hostName' },
                    { label: 'Employee Name', value: 'employeeName' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many top alert systems to show in the email body. Leave empty or 0 to show all (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file with the top alert systems',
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
        const title = context.propsValue.title || 'Top Alert Systems Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'alertCount') as SortKey;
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

        const data = extractObject(res.body);
        if (data === null) {
            // Do not return an empty report silently: show what the server really sent
            throw new Error(
                `Unexpected response from ${url} (status ${res.status}). Expected an object. Response starts with: ${preview(res.body)}`
            );
        }

        // Summary sections: every list of { name, count } except the top alert systems
        const sections: Section[] = [];
        for (const [key, value] of Object.entries(data)) {
            if (key === TOP_KEY || !Array.isArray(value)) continue;
            const items: SummaryItem[] = value
                .filter((x: any) => x && typeof x === 'object' && 'name' in x && 'count' in x)
                .map((x: any) => ({ name: txt(x.name), count: Number(x.count ?? 0), percentage: Number(x.percentage ?? 0) }));
            if (items.length > 0) {
                sections.push({ key, title: prettyKey(key), items, total: items.reduce((s, i) => s + i.count, 0) });
            }
        }

        // Top alert systems
        const rawTop: any[] = Array.isArray(data[TOP_KEY]) ? data[TOP_KEY] : [];
        const valid = rawTop.filter(r => r && typeof r === 'object');
        const skippedRows = rawTop.length - valid.length;

        const mapped = valid.map(r => {
            const a = r.asset ?? {};
            return {
                employeeNo: txt(a.employeeNo),
                employeeName: txt(a.employeeName),
                projectName: txt(a.projectName),
                serialNo: txt(a.serialNo),
                hostName: txt(a.hostName),
                make: txt(a.make),
                model: txt(a.model),
                assetId: txt(a.assetId),
                osType: txt(a.osType),
                alertCount: Number(r.count ?? 0),
            };
        });

        mapped.sort((a, b) => {
            switch (sortBy) {
                case 'hostName':
                    return cmpText(a.hostName, b.hostName);
                case 'employeeName':
                    return cmpText(a.employeeName, b.employeeName);
                default:
                    return b.alertCount - a.alertCount || cmpText(a.hostName, b.hostName);
            }
        });

        // Sr. No. is assigned after sorting so it always runs 1..N in the shown order
        const finalRows: Row[] = mapped.map((r, i) => ({ srNo: i + 1, ...r }));

        // KPI cards use all rows. Total alerts come from the severity list (every alert has a severity)
        const sevSection = sections.find(s => s.key.toLowerCase().includes('severit'));
        const totalSystems = finalRows.length;
        const topAlertSum = finalRows.reduce((s, r) => s + r.alertCount, 0);
        const totalAlerts = sevSection ? sevSection.total : topAlertSum;

        const shownRows = emailRowLimit > 0 ? finalRows.slice(0, emailRowLimit) : finalRows;
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();
            const ws = wb.addWorksheet('Top Alert Systems');
            ws.columns = [
                { header: 'Sr. No.', key: 'srNo', width: 8 },
                { header: 'Employee No', key: 'employeeNo', width: 14 },
                { header: 'Employee Name', key: 'employeeName', width: 28 },
                { header: 'Project Name', key: 'projectName', width: 28 },
                { header: 'Serial No', key: 'serialNo', width: 16 },
                { header: 'Host Name', key: 'hostName', width: 22 },
                { header: 'Make', key: 'make', width: 14 },
                { header: 'Model', key: 'model', width: 22 },
                { header: 'Asset ID', key: 'assetId', width: 22 },
                { header: 'OS Type', key: 'osType', width: 14 },
                { header: 'Alert Count', key: 'alertCount', width: 14 },
            ];
            const head = ws.getRow(1);
            head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
            head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF3730A3' } };
            ws.views = [{ state: 'frozen', ySplit: 1 }];
            finalRows.forEach(r => ws.addRow(r));
            // Employee numbers and serial numbers must stay text
            ws.getColumn('employeeNo').numFmt = '@';
            ws.getColumn('serialNo').numFmt = '@';

            const totalRow = ws.addRow({ srNo: '', employeeName: 'Total', alertCount: topAlertSum });
            totalRow.font = { bold: true };
            totalRow.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF2FF' } };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Alert_Dashboard_Top_Alert_Systems_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, hasExcel: generateExcel, sections, totalAlerts, totalSystems, shownRows });
        }

        return {
            title,
            reportDate: dateStr,
            responseFields: Object.keys(data),
            skippedRows,
            totalAlerts,
            totalTopAlertSystems: totalSystems,
            summary: sections.map(s => ({ section: s.title, items: s.items })),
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