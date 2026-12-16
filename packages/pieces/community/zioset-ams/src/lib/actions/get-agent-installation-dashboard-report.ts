import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// None of these dashboard APIs has pagination or needs a count API.
// ---------------------------------------------------------------------------
const API = {
    overall: '/agent-dashboard/overall-count',
    osCount: '/agent-dashboard/count',
    recentUpdates: '/agent-dashboard/recent-agent-updates',
    recentInstalls: '/agent-dashboard/recent-agent-installation-systems',
    last7Days: '/agent-dashboard/agent-last7days-count',
};
const RETRIES = 3; // tries for each call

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
const pct = (part: number, whole: number) => (whole > 0 ? Math.round((part / whole) * 1000) / 10 : 0);

const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2026-11-26T05:21:05" or "2026-05-18 22:59:55" (no time zone) is only reformatted.
// With a time zone it is converted to IST. Result: dd-mm-yyyy hh:mm:ss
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

// "2026-11-27" -> "27-11-2026" (date only)
const fmtDate = (v: any): string => {
    const m = txt(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
    return m ? `${m[3]}-${m[2]}-${m[1]}` : txt(v);
};

// Moment in time as a sortable text, "2026-11-26 05:21:05" (empty = oldest)
const sortKey = (v: any): string => {
    const m = txt(v).match(/^(\d{4}-\d{2}-\d{2})(?:[T ](\d{2}:\d{2}:\d{2}))?/);
    return m ? `${m[1]} ${m[2] ?? '00:00:00'}` : '';
};

// The dashboard APIs answer { data: ..., message: ... }. This returns the "data" part.
function unwrap(body: any): any {
    let b = body;
    if (typeof b === 'string') {
        if (b.trim() === '') return null;
        try {
            b = JSON.parse(b);
        } catch {
            return null;
        }
    }
    if (b && typeof b === 'object' && !Array.isArray(b) && 'data' in b) return b.data;
    return b;
}

function toList(v: any): any[] {
    return Array.isArray(v) ? v.filter(x => x && typeof x === 'object') : [];
}

const preview = (body: any) => {
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    return String(text ?? '').slice(0, 300);
};

// GET with the Bearer token. A rejected token or a missing path gives a clear message.
async function authGet(url: string, token: string, timeout: number) {
    try {
        return await httpClient.sendRequest<any>({
            method: HttpMethod.GET,
            url,
            headers: { authorization: `Bearer ${token}` },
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
async function authGetRetry(url: string, token: string, timeout: number) {
    let last: any;
    for (let attempt = 1; attempt <= RETRIES; attempt++) {
        try {
            return await authGet(url, token, timeout);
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

// "WINDOWS" / "Window" -> "Windows"
const osLabel = (s: string) => {
    const k = s.toLowerCase();
    if (/mac|darwin/.test(k)) return 'Mac';
    if (/win/.test(k)) return 'Windows';
    if (/linux|ubuntu|debian|centos|red\s?hat|rhel/.test(k)) return 'Linux';
    return s;
};

type SortKey = 'system' | 'latest' | 'serial';

type OsRow = { os: string; count: number; share: number };
type StatusRow = { status: string; count: number; share: number };
type DayRow = { date: string; success: number; failed: number; pending: number; total: number; successPer: number };
type InstallRow = { serial: string; hostName: string; os: string; installedAt: string; key: string };
type UpdateRow = { updateId: string; serial: string; hostName: string; updated: boolean; updatedAt: string; createdAt: string; key: string };

// ---- email building blocks ----
type Col = { h: string; num?: boolean; share?: boolean; w: number };

function table(cols: Col[], rows: string[][], emptyText: string): string {
    const colgroup = `<colgroup>${cols.map(c => `<col style="width:${c.w}%">`).join('')}</colgroup>`;
    const head = cols.map(c => `<th class="${c.num ? 'num' : c.share ? 'share' : ''}">${esc(c.h)}</th>`).join('');
    const body = rows
        .map(
            (cells, i) =>
                `<tr class="${i % 2 ? 'alt' : ''}">${cells
                    .map((html, ci) => {
                        const c = cols[ci];
                        const cls = [ci === 0 ? 'name' : '', c.num ? 'num' : '', c.share ? 'share' : ''].filter(Boolean).join(' ');
                        return `<td data-label="${esc(c.h)}" class="${cls}">${html}</td>`;
                    })
                    .join('')}</tr>`
        )
        .join('');
    const empty = rows.length === 0 ? `<tr><td colspan="${cols.length}" style="padding:16px;text-align:center;color:#64748b;">${esc(emptyText)}</td></tr>` : '';
    return `<table class="data">${colgroup}<thead><tr>${head}</tr></thead><tbody>${body}${empty}</tbody></table>`;
}

const bar = (p: number, cls = '') =>
    `<div class="sharebox"><div class="track"><div class="fill ${cls}" style="width:${Math.min(100, p)}%"></div></div><span class="pct">${p}%</span></div>`;

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    total: number;
    success: number;
    pending: number;
    failed: number;
    statusRows: StatusRow[];
    osRows: OsRow[];
    days: DayRow[];
    installs: InstallRow[];
    updates: UpdateRow[];
    updatedCount: number;
    totalInstalls: number;
    totalUpdates: number;
    limited: boolean;
    warnings: string[];
}): string {
    const { title, dateStr, topText, hasExcel, total, success, pending, failed, statusRows, osRows, days, installs, updates, updatedCount, totalInstalls, totalUpdates, limited, warnings } = opts;

    const sStatus = table(
        [{ h: 'Status', w: 34 }, { h: 'Count', num: true, w: 20 }, { h: 'Share', share: true, w: 46 }],
        statusRows.map(r => [
            `<span class="badge ${r.status === 'Success' ? 'yes' : r.status === 'Failed' ? 'no' : 'part'}">${esc(r.status)}</span>`,
            num(r.count),
            bar(r.share),
        ]),
        'No overall status data.'
    );
    const sOs = table(
        [{ h: 'Operating System', w: 34 }, { h: 'Agents', num: true, w: 20 }, { h: 'Share', share: true, w: 46 }],
        osRows.map(r => [esc(r.os), num(r.count), bar(r.share)]),
        'No operating system data.'
    );
    const sDays = table(
        [{ h: 'Date', w: 26 }, { h: 'Success', num: true, w: 18 }, { h: 'Failed', num: true, w: 18 }, { h: 'Pending', num: true, w: 18 }, { h: 'Total', num: true, w: 20 }],
        days.map(r => [esc(r.date), `<span class="ok">${num(r.success)}</span>`, `<span class="bad">${num(r.failed)}</span>`, `<span class="wait">${num(r.pending)}</span>`, num(r.total)]),
        'No data for the last 7 days.'
    );
    const sInst = table(
        [{ h: 'Serial Number', w: 28 }, { h: 'Host Name', w: 28 }, { h: 'OS', w: 16 }, { h: 'Installed At', w: 28 }],
        installs.map(r => [esc(dash(r.serial)), esc(dash(r.hostName)), esc(dash(r.os)), esc(dash(r.installedAt))]),
        'No recent installations.'
    );
    const sUpd = table(
        [{ h: 'Serial Number', w: 28 }, { h: 'Host Name', w: 24 }, { h: 'Status', w: 16 }, { h: 'Updated At', w: 32 }],
        updates.map(r => [
            esc(dash(r.serial)),
            esc(dash(r.hostName)),
            `<span class="badge ${r.updated ? 'yes' : 'part'}">${r.updated ? 'Updated' : 'Pending'}</span>`,
            esc(dash(r.updatedAt)),
        ]),
        'No recent updates.'
    );

    const note = limited
        ? `The recent lists are cut to the first rows chosen in Rows In Email.${hasExcel ? ' The complete data is attached as an Excel file with this email.' : ''}`
        : hasExcel
        ? 'The complete dashboard data (all sections and details) is attached as an Excel file with this email.'
        : '';
    const warn = warnings.length ? `<p class="warn">Some sections could not be loaded: ${esc(warnings.join('; '))}</p>` : '';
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
  .intro{max-width:960px;margin:0 auto 18px;padding:0 4px;font-size:15px;line-height:1.7;color:#1e293b;word-break:break-word;}
  .card{max-width:960px;margin:0 auto;background:#ffffff;border-radius:14px;overflow:hidden;box-shadow:0 4px 16px rgba(15,23,42,.10);}
  .header{background:linear-gradient(135deg,#0f766e,#0891b2);color:#fff;padding:28px 24px;}
  .header h1{margin:0;font-size:22px;font-weight:700;}
  .header p{margin:6px 0 0;font-size:13px;opacity:.92;}
  .content{padding:22px 24px;}
  .kpis{width:calc(100% + 20px);border-collapse:separate;border-spacing:10px 0;margin:0 -10px 20px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v{font-size:24px;font-weight:700;display:block;}
  .kpi .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;}
  .k-tot .v{color:#0f766e;} .k-ok .v{color:#16a34a;} .k-wait .v{color:#d97706;} .k-bad .v{color:#dc2626;}
  h3.sec{margin:24px 0 8px;font-size:15px;color:#0f766e;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 12px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 12px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data th.share,table.data td.share{padding-left:28px;text-align:left;}
  table.data td.name{font-weight:600;}
  .ok{color:#15803d;font-weight:600;} .bad{color:#b91c1c;font-weight:600;} .wait{color:#b45309;font-weight:600;}
  .badge{display:inline-block;padding:2px 10px;border-radius:999px;font-size:12px;font-weight:600;white-space:nowrap;}
  .badge.yes{background:#dcfce7;color:#15803d;} .badge.no{background:#fee2e2;color:#b91c1c;} .badge.part{background:#fef3c7;color:#b45309;}
  .sharebox{display:flex;align-items:center;}
  .track{flex:0 0 90px;width:90px;height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden;}
  .fill{height:8px;background:linear-gradient(90deg,#14b8a6,#0891b2);}
  .pct{font-size:12px;color:#475569;margin-left:8px;white-space:nowrap;}
  .note{margin-top:18px;font-size:13px;color:#475569;line-height:1.5;}
  .warn{margin-top:14px;font-size:13px;color:#b45309;line-height:1.5;}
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
    table.data td.share{padding-left:12px;}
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
      <p>Agent Installation Dashboard &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-tot"><span class="v">${num(total)}</span><span class="l">Total</span></td>
        <td class="kpi k-ok"><span class="v">${num(success)}</span><span class="l">Success</span></td>
        <td class="kpi k-wait"><span class="v">${num(pending)}</span><span class="l">Pending</span></td>
        <td class="kpi k-bad"><span class="v">${num(failed)}</span><span class="l">Failed</span></td>
      </tr></table>

      <h3 class="sec">Overall Installation Status</h3>
      ${sStatus}

      <h3 class="sec">Agents By Operating System</h3>
      ${sOs}

      <h3 class="sec">Last 7 Days</h3>
      ${sDays}

      <h3 class="sec">Recent Agent Installations (${num(totalInstalls)})</h3>
      ${sInst}

      <h3 class="sec">Recent Agent Updates (${num(totalUpdates)}, Updated ${num(updatedCount)})</h3>
      ${sUpd}

      ${note ? `<p class="note">${esc(note)}</p>` : ''}
      ${warn}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const getAgentInstallationDashboard = createAction({
    auth: zioSetAmsAuth,
    name: 'get_agent_installation_dashboard',
    displayName: 'Get Agent Installation Dashboard',
    description: 'Gets the complete Agent Installation dashboard (overall success, pending and failed counts, agents by OS, last 7 days, recent installations and recent updates). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Builds the complete Agent Installation dashboard report from the Agent Management System. It reads five dashboard APIs: ' +
            'the overall installation status (/agent-dashboard/overall-count: total, success, pending, failed), ' +
            'the agent count by operating system (/agent-dashboard/count: Windows, Mac, Linux), ' +
            'the last 7 days (agent-last7days-count: success, failed, pending for each date), ' +
            'the recent agent installations (recent-agent-installation-systems: serial number, host name, OS, installed time) ' +
            'and the recent agent updates (recent-agent-updates: serial number, host name, updated or not, updated time). ' +
            'Options: sort for the recent lists (Same order as the system, Latest first, Serial number), email top text (optional message shown at the very top of the email), ' +
            'rows in email (empty or 0 means all rows of every table, which is the default), Excel on/off, email template on/off. ' +
            'A section that fails to load does not stop the report; it is listed in the output and in the email. ' +
            'If every section is empty, hasData is false. ' +
            'The optional Excel file has the sheets Summary, Overall Status, Agents By OS, Last 7 Days, Recent Installations and Recent Updates, each with all rows and a Total row where it makes sense. ' +
            'The optional HTML email body has KPI cards (Total, Success, Pending, Failed) and one table for every section. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Install System, Get Unregistered Assets and Get Agent Updates actions for the full lists behind these counts.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Agent Installation Dashboard',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the agent installation dashboard below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort Recent Lists By',
            description: 'Order of the recent installations and recent updates lists.',
            required: false,
            defaultValue: 'system',
            options: {
                options: [
                    { label: 'Same order as the system', value: 'system' },
                    { label: 'Latest first', value: 'latest' },
                    { label: 'Serial Number', value: 'serial' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in each recent list of the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file with one sheet for every section',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Agent Installation Dashboard';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'system') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch the five sections (a failed section does not stop the report) ----
        const warnings: string[] = [];
        const load = async (label: string, path: string): Promise<any> => {
            try {
                const res = await authGetRetry(`${baseUrl}${path}`, token, 120000);
                const data = unwrap(res.body);
                if (data === null || data === undefined) {
                    throw new Error(`Unexpected response. Response starts with: ${preview(res.body)}`);
                }
                return data;
            } catch (e: any) {
                // a rejected token stops everything, any other problem only skips this section
                if (/Authorization failed/.test(String(e?.message ?? ''))) throw e;
                warnings.push(`${label}: ${String(e?.message ?? e).slice(0, 160)}`);
                return null;
            }
        };

        const [rawOverall, rawOs, rawUpdates, rawInstalls, rawDays] = await Promise.all([
            load('Overall status', API.overall),
            load('Agents by OS', API.osCount),
            load('Recent updates', API.recentUpdates),
            load('Recent installations', API.recentInstalls),
            load('Last 7 days', API.last7Days),
        ]);

        // ---- overall status ----
        const o = rawOverall && typeof rawOverall === 'object' && !Array.isArray(rawOverall) ? rawOverall : {};
        const pick = (k: string) => Number(o[k] ?? o[k.toLowerCase()] ?? 0) || 0;
        const success = pick('SUCCESS');
        const pending = pick('PENDING');
        const failed = pick('FAILED');
        const total = pick('TOTAL') || success + pending + failed;
        const statusRows: StatusRow[] = [
            { status: 'Success', count: success, share: pct(success, total) },
            { status: 'Pending', count: pending, share: pct(pending, total) },
            { status: 'Failed', count: failed, share: pct(failed, total) },
        ];

        // ---- agents by OS ({ Window: 9357, Mac: 424, Linux: 0 }) ----
        const osObj = rawOs && typeof rawOs === 'object' && !Array.isArray(rawOs) ? rawOs : {};
        const osTotal = Object.values(osObj).reduce((s: number, v: any) => s + (Number(v) || 0), 0);
        let osRows: OsRow[] = Object.entries(osObj).map(([k, v]) => ({
            os: osLabel(k),
            count: Number(v) || 0,
            share: pct(Number(v) || 0, osTotal),
        }));
        osRows = osRows.sort((a, b) => b.count - a.count || cmpText(a.os, b.os));

        // ---- last 7 days ----
        const days: DayRow[] = toList(rawDays)
            .map(r => {
                const s = Number(r.success ?? 0) || 0;
                const f = Number(r.failed ?? 0) || 0;
                const p = Number(r.pending ?? 0) || 0;
                return { key: txt(r.date), date: fmtDate(r.date), success: s, failed: f, pending: p, total: s + f + p, successPer: pct(s, s + f + p) };
            })
            .sort((a, b) => a.key.localeCompare(b.key))
            .map(({ key, ...r }) => r);

        // ---- recent installations ----
        let installs: InstallRow[] = toList(rawInstalls).map(r => ({
            serial: txt(r.systemSerialNo),
            hostName: txt(r.hostName),
            os: osLabel(txt(r.osType)),
            installedAt: fmtDateTime(r.installedAt),
            key: sortKey(r.installedAt),
        }));

        // ---- recent updates ----
        const isTrue = (v: any) => v === true || String(v).toLowerCase() === 'true';
        let updates: UpdateRow[] = toList(rawUpdates).map(r => ({
            updateId: txt(r.id),
            serial: txt(r.systemSerialNumber),
            hostName: txt(r.hostName),
            updated: isTrue(r.updated),
            updatedAt: fmtDateTime(r.updatedAt),
            createdAt: fmtDateTime(r.createdAt),
            key: sortKey(r.updatedAt),
        }));

        // ---- sort the recent lists ----
        if (sortBy === 'latest') {
            installs = [...installs].sort((a, b) => b.key.localeCompare(a.key));
            updates = [...updates].sort((a, b) => b.key.localeCompare(a.key));
        } else if (sortBy === 'serial') {
            installs = [...installs].sort((a, b) => cmpText(a.serial, b.serial));
            updates = [...updates].sort((a, b) => cmpText(a.serial, b.serial));
        }

        // KPI numbers always use all rows
        const updatedCount = updates.filter(u => u.updated).length;
        const dayTotals = days.reduce(
            (t, d) => ({ success: t.success + d.success, failed: t.failed + d.failed, pending: t.pending + d.pending }),
            { success: 0, failed: 0, pending: 0 }
        );

        const dateStr = reportDate();
        const hasData = total + osTotal > 0 || days.length + installs.length + updates.length > 0;

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();

            const addSheet = (name: string, columns: { header: string; key: string; width: number }[], rows: Record<string, any>[], totalRow?: Record<string, any>) => {
                const ws = wb.addWorksheet(name);
                ws.columns = columns;
                const head = ws.getRow(1);
                head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
                head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
                ws.views = [{ state: 'frozen', ySplit: 1 }];
                rows.forEach(r => ws.addRow(r));
                if (totalRow) {
                    const t = ws.addRow(totalRow);
                    t.font = { bold: true };
                    t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFEFF' } };
                }
                ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: columns.length } };
                return ws;
            };

            // Sheet 1: summary
            const summary: Record<string, any>[] = [
                { item: 'Report Date', value: dateStr },
                { item: 'Total', value: total },
                { item: 'Success', value: success },
                { item: 'Pending', value: pending },
                { item: 'Failed', value: failed },
                { item: 'Success %', value: pct(success, total) },
                ...osRows.map(r => ({ item: `Agents - ${r.os}`, value: r.count })),
                { item: 'Recent Installations (rows)', value: installs.length },
                { item: 'Recent Updates (rows)', value: updates.length },
                { item: 'Recent Updates (Updated)', value: updatedCount },
            ];
            if (warnings.length) summary.push({ item: 'Sections not loaded', value: warnings.join('; ') });
            addSheet('Summary', [{ header: 'Item', key: 'item', width: 36 }, { header: 'Value', key: 'value', width: 26 }], summary).getColumn('value').alignment = { horizontal: 'left' };

            addSheet(
                'Overall Status',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Status', key: 'status', width: 16 },
                    { header: 'Count', key: 'count', width: 14 },
                    { header: 'Share (%)', key: 'share', width: 12 },
                ],
                statusRows.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', status: 'Total', count: total, share: total > 0 ? 100 : 0 }
            ).getColumn('share').numFmt = '0.0';

            addSheet(
                'Agents By OS',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Operating System', key: 'os', width: 22 },
                    { header: 'Agents', key: 'count', width: 12 },
                    { header: 'Share (%)', key: 'share', width: 12 },
                ],
                osRows.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', os: 'Total', count: osTotal, share: osTotal > 0 ? 100 : 0 }
            ).getColumn('share').numFmt = '0.0';

            addSheet(
                'Last 7 Days',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Date', key: 'date', width: 14 },
                    { header: 'Success', key: 'success', width: 12 },
                    { header: 'Failed', key: 'failed', width: 12 },
                    { header: 'Pending', key: 'pending', width: 12 },
                    { header: 'Total', key: 'total', width: 12 },
                    { header: 'Success %', key: 'successPer', width: 12 },
                ],
                days.map((r, i) => ({ srNo: i + 1, ...r })),
                {
                    srNo: '',
                    date: 'Total',
                    success: dayTotals.success,
                    failed: dayTotals.failed,
                    pending: dayTotals.pending,
                    total: dayTotals.success + dayTotals.failed + dayTotals.pending,
                    successPer: pct(dayTotals.success, dayTotals.success + dayTotals.failed + dayTotals.pending),
                }
            ).getColumn('successPer').numFmt = '0.0';

            const wsI = addSheet(
                'Recent Installations',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Serial Number', key: 'serial', width: 22 },
                    { header: 'Host Name', key: 'hostName', width: 26 },
                    { header: 'OS', key: 'os', width: 14 },
                    { header: 'Installed At', key: 'installedAt', width: 22 },
                ],
                installs.map((r, i) => ({ srNo: i + 1, ...r }))
            );
            wsI.getColumn('serial').numFmt = '@';

            const wsU = addSheet(
                'Recent Updates',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Update ID', key: 'updateId', width: 12 },
                    { header: 'Serial Number', key: 'serial', width: 22 },
                    { header: 'Host Name', key: 'hostName', width: 26 },
                    { header: 'Updated', key: 'updated', width: 12 },
                    { header: 'Updated At', key: 'updatedAt', width: 22 },
                    { header: 'Created At', key: 'createdAt', width: 22 },
                ],
                updates.map((r, i) => ({ srNo: i + 1, ...r, updated: r.updated ? 'Yes' : 'No' }))
            );
            wsU.getColumn('serial').numFmt = '@';

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Agent_Installation_Dashboard_${dateStr}.xlsx`;
            excelFile = await context.files.write({
                fileName: excelFileName,
                data: Buffer.from(buffer as ArrayBuffer),
            });
        }

        // ---- email ----
        let htmlBody: string | null = null;
        let limited = false;
        if (generateEmailTemplate) {
            const cut = <T,>(list: T[]): T[] => {
                if (emailRowLimit > 0 && list.length > emailRowLimit) {
                    limited = true;
                    return list.slice(0, emailRowLimit);
                }
                return list;
            };
            htmlBody = buildHtml({
                title,
                dateStr,
                topText,
                hasExcel: generateExcel,
                total,
                success,
                pending,
                failed,
                statusRows,
                osRows,
                days,
                installs: cut(installs),
                updates: cut(updates),
                updatedCount,
                totalInstalls: installs.length,
                totalUpdates: updates.length,
                limited,
                warnings,
            });
        }

        return {
            title,
            reportDate: dateStr,
            total,
            successCount: success,
            pendingCount: pending,
            failedCount: failed,
            successPercent: pct(success, total),
            agentsByOs: osRows.map(r => ({ os: r.os, count: r.count })),
            rows: {
                last7Days: days.length,
                recentInstallations: installs.length,
                recentUpdates: updates.length,
            },
            last7DaysTotal: dayTotals,
            recentUpdatesUpdated: updatedCount,
            failedSectionsCount: warnings.length,
            failedSections: warnings,
            hasData,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFile,
            excelFileName,
        };
    },
});