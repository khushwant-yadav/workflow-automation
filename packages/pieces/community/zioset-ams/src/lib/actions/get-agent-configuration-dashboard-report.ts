import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import ExcelJS from 'exceljs';
import { zioSetAmsAuth, getAmsToken } from '../common/auth';

// ---------------------------------------------------------------------------
// API settings: the only place to change when an API path changes.
// None of these dashboard APIs has pagination or needs a count API.
// ---------------------------------------------------------------------------
const API = {
    counts: '/agent-config-dashboard/count',
    standalone: '/agent-config-dashboard/standAlone-count',
    latestCommands: '/agent-config-dashboard/get-latest-commands',
    commandsPerAction: '/agent-config-dashboard/get-command-count-per-action',
    actionsPerCategory: '/agent-config-dashboard/action-count-per-category',
    actionsPerSubCategory: '/agent-config-dashboard/action-count-per-category-subcategory',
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
const toList = (v: any): any[] => (Array.isArray(v) ? v.filter(x => x && typeof x === 'object') : []);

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

// The API nests the whole parent chain: parrentCategory -> parrentCategory -> ...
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

type SortKey = 'system' | 'count' | 'name';

type StandaloneRow = { os: string; active: number; inactive: number; total: number };
type CmdPerAction = { actionId: string; action: string; commands: number; share: number };
type ActPerCat = { categoryId: string; category: string; actions: number };
type ActPerSub = { categoryId: string; category: string; subCategory: string; actions: number };
type LatestCmd = {
    configId: string;
    action: string;
    category: string;
    subCategory: string;
    fullPath: string;
    commandId: string;
    commandString: string;
    schemaString: string;
};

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

const bar = (p: number) =>
    `<div class="sharebox"><div class="track"><div class="fill" style="width:${Math.min(100, p)}%"></div></div><span class="pct">${p}%</span></div>`;

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    categories: number;
    actions: number;
    commands: number;
    standaloneTotal: number;
    standaloneActive: number;
    standaloneInactive: number;
    standalone: StandaloneRow[];
    cmdPerAction: CmdPerAction[];
    actPerCat: ActPerCat[];
    actPerSub: ActPerSub[];
    latest: LatestCmd[];
    limited: boolean;
    warnings: string[];
}): string {
    const { title, dateStr, topText, hasExcel, categories, actions, commands, standaloneTotal, standaloneActive, standaloneInactive, standalone, cmdPerAction, actPerCat, actPerSub, latest, limited, warnings } = opts;

    const sA = table(
        [{ h: 'Operating System', w: 40 }, { h: 'Active', num: true, w: 20 }, { h: 'Inactive', num: true, w: 20 }, { h: 'Total', num: true, w: 20 }],
        standalone.map(r => [esc(r.os), `<span class="ok">${num(r.active)}</span>`, `<span class="bad">${num(r.inactive)}</span>`, num(r.total)]),
        'No standalone application data.'
    );
    const sB = table(
        [{ h: 'Action', w: 46 }, { h: 'Commands', num: true, w: 18 }, { h: 'Share', share: true, w: 36 }],
        cmdPerAction.map(r => [esc(dash(r.action)), num(r.commands), bar(r.share)]),
        'No command data.'
    );
    const sC = table(
        [{ h: 'Category', w: 60 }, { h: 'Actions', num: true, w: 40 }],
        actPerCat.map(r => [esc(dash(r.category)), num(r.actions)]),
        'No category data.'
    );
    const sD = table(
        [{ h: 'Category', w: 40 }, { h: 'Sub Category', w: 40 }, { h: 'Actions', num: true, w: 20 }],
        actPerSub.map(r => [esc(dash(r.category)), esc(dash(r.subCategory)), num(r.actions)]),
        'No sub category data.'
    );
    const sE = table(
        [{ h: 'Action', w: 28 }, { h: 'Category', w: 14 }, { h: 'Sub Category', w: 12 }, { h: 'Command ID', w: 14 }, { h: 'Schema String', w: 32 }],
        latest.map(r => [esc(dash(r.action)), esc(dash(r.category)), esc(dash(r.subCategory)), esc(dash(r.commandId)), `<span class="code">${esc(dash(r.schemaString))}</span>`]),
        'No latest commands.'
    );

    const note = limited
        ? `Some tables are cut to the first rows chosen in Rows In Email.${hasExcel ? ' The complete data is attached as an Excel file with this email.' : ''}`
        : hasExcel
        ? 'The complete dashboard data (all sections and details) is attached as an Excel file with this email.'
        : '';
    const warn = warnings.length
        ? `<p class="warn">Some sections could not be loaded: ${esc(warnings.join('; '))}</p>`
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
  .k-cat .v{color:#0369a1;} .k-act .v{color:#0f766e;} .k-cmd .v{color:#7c3aed;} .k-app .v{color:#d97706;}
  h3.sec{margin:24px 0 8px;font-size:15px;color:#0f766e;}
  table.data{width:100%;border-collapse:collapse;font-size:13px;table-layout:fixed;}
  table.data th{background:#ecfeff;color:#0f766e;text-align:left;padding:10px 12px;font-size:11px;text-transform:uppercase;letter-spacing:.4px;vertical-align:middle;}
  table.data td{padding:9px 12px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.data tr.alt td{background:#f8feff;}
  table.data th.num,table.data td.num{text-align:right;}
  table.data th.share,table.data td.share{padding-left:28px;text-align:left;}
  table.data td.name{font-weight:600;}
  .ok{color:#15803d;font-weight:600;} .bad{color:#b91c1c;font-weight:600;}
  .code{font-family:Consolas,'Courier New',monospace;font-size:12px;}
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
      <p>Agent Configuration Dashboard &middot; As on ${esc(dateStr)}</p>
    </div>
    <div class="content">
      <table class="kpis" role="presentation"><tr>
        <td class="kpi k-cat"><span class="v">${num(categories)}</span><span class="l">Categories</span></td>
        <td class="kpi k-act"><span class="v">${num(actions)}</span><span class="l">Actions</span></td>
        <td class="kpi k-cmd"><span class="v">${num(commands)}</span><span class="l">Commands</span></td>
        <td class="kpi k-app"><span class="v">${num(standaloneTotal)}</span><span class="l">Standalone Apps</span></td>
      </tr></table>

      <h3 class="sec">Standalone Applications (Active ${num(standaloneActive)} / Inactive ${num(standaloneInactive)})</h3>
      ${sA}

      <h3 class="sec">Commands Per Action</h3>
      ${sB}

      <h3 class="sec">Actions Per Category</h3>
      ${sC}

      <h3 class="sec">Actions Per Category And Sub Category</h3>
      ${sD}

      <h3 class="sec">Latest Commands</h3>
      ${sE}

      ${note ? `<p class="note">${esc(note)}</p>` : ''}
      ${warn}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

export const getAgentConfigurationDashboardReport = createAction({
    auth: zioSetAmsAuth,
    name: 'get_agent_configuration_dashboard_report',
    displayName: 'Get Agent Configuration Dashboard Report',
    description: 'Gets the complete Agent Configuration dashboard (category, action and command counts, standalone applications by OS, commands per action, actions per category and sub category, latest commands). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Builds the complete Agent Configuration dashboard report from the Agent Management System. It reads six dashboard APIs: ' +
            'the summary counts (/agent-config-dashboard/count: number of categories, commands and actions), ' +
            'standalone applications by operating system (standAlone-count: active, inactive, total for Linux, Mac, Windows), ' +
            'the latest commands (get-latest-commands: action, category, sub category, command ID, command string, schema string), ' +
            'commands per action, actions per category and actions per category and sub category. ' +
            'Options: sort column for the count tables (As in the system, Count high to low, Name), email top text (optional message shown at the very top of the email), ' +
            'rows in email (empty or 0 means all rows of every table, which is the default), Excel on/off, email template on/off. ' +
            'A section that fails to load does not stop the report; it is listed in the output and in the email. ' +
            'If every section is empty, hasData is false. ' +
            'The optional Excel file has the sheets Summary, Standalone Applications, Commands Per Action, Actions Per Category, Actions Per Sub Category and Latest Commands, each with all rows and a Total row where it makes sense. ' +
            'The optional HTML email body has KPI cards (Categories, Actions, Commands, Standalone Apps) and one table for every section. ' +
            'The action returns counts and the file, not the rows. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Get Agent Category Report, Get Action Report, Get Command Center Report and Get Standalone Application Report actions for the full lists behind these counts.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Agent Configuration Dashboard Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the agent configuration dashboard report below. Leave empty to show nothing.',
            required: false,
        }),
        sortBy: Property.StaticDropdown({
            displayName: 'Sort By',
            description: 'Order of the count tables (standalone, commands per action, actions per category and sub category). Latest Commands always stay in the order of the system.',
            required: false,
            defaultValue: 'system',
            options: {
                options: [
                    { label: 'Same order as the system', value: 'system' },
                    { label: 'Count (high to low)', value: 'count' },
                    { label: 'Name', value: 'name' },
                ],
            },
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in each table of the email body. Leave empty or 0 to show all rows (default). The Excel file always has all rows.',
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
        const title = String(context.propsValue.title ?? '').trim() || 'Agent Configuration Dashboard Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const sortBy = ((context.propsValue.sortBy as string) || 'system') as SortKey;
        const emailRowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        // ---- fetch the six sections (a failed section does not stop the report) ----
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

        const [rawCounts, rawStandalone, rawLatest, rawCmdPerAction, rawActPerCat, rawActPerSub] = await Promise.all([
            load('Counts', API.counts),
            load('Standalone', API.standalone),
            load('Latest commands', API.latestCommands),
            load('Commands per action', API.commandsPerAction),
            load('Actions per category', API.actionsPerCategory),
            load('Actions per sub category', API.actionsPerSubCategory),
        ]);

        // ---- map the sections ----
        const c = rawCounts && typeof rawCounts === 'object' && !Array.isArray(rawCounts) ? rawCounts : {};
        const categories = Number(c.Category ?? c.category ?? 0) || 0;
        const commands = Number(c.Command ?? c.command ?? 0) || 0;
        const actions = Number(c.Action ?? c.action ?? 0) || 0;

        let standalone: StandaloneRow[] = toList(rawStandalone).map(r => {
            const active = Number(r.active ?? 0) || 0;
            const inactive = Number(r.inActive ?? r.inactive ?? 0) || 0;
            return { os: txt(r.os), active, inactive, total: Number(r.total ?? active + inactive) || 0 };
        });

        const totalCommandsInList = toList(rawCmdPerAction).reduce((s, r) => s + (Number(r.commandCount ?? 0) || 0), 0);
        let cmdPerAction: CmdPerAction[] = toList(rawCmdPerAction).map(r => {
            const n = Number(r.commandCount ?? 0) || 0;
            return { actionId: txt(r.actionId), action: txt(r.actionName), commands: n, share: pct(n, totalCommandsInList) };
        });

        let actPerCat: ActPerCat[] = toList(rawActPerCat).map(r => ({
            categoryId: txt(r.categoryId),
            category: txt(r.categoryName),
            actions: Number(r.actionCount ?? 0) || 0,
        }));

        let actPerSub: ActPerSub[] = toList(rawActPerSub).map(r => ({
            categoryId: txt(r.categoryId),
            category: txt(r.categoryName),
            subCategory: txt(r.subCategoryName),
            actions: Number(r.actionCount ?? 0) || 0,
        }));

        const latest: LatestCmd[] = toList(rawLatest).map(r => {
            const act = r.action && typeof r.action === 'object' ? r.action : null;
            const cat = act?.category && typeof act.category === 'object' ? act.category : null;
            const sub = act?.subCategory && typeof act.subCategory === 'object' ? act.subCategory : null;
            return {
                configId: txt(r.id),
                action: act ? txt(act.actionName) : '',
                category: cat ? txt(cat.categoryname) : '',
                subCategory: sub ? txt(sub.categoryname) : '',
                fullPath: namePath(sub ?? cat).join(' > '),
                commandId: txt(r.commandId),
                commandString: txt(r.commandstr),
                schemaString: txt(r.schemastr),
            };
        });

        // ---- sort the count tables ----
        const sortList = <T,>(list: T[], count: (x: T) => number, name: (x: T) => string): T[] => {
            if (sortBy === 'count') return [...list].sort((a, b) => count(b) - count(a) || cmpText(name(a), name(b)));
            if (sortBy === 'name') return [...list].sort((a, b) => cmpText(name(a), name(b)));
            return list;
        };
        standalone = sortList(standalone, x => x.total, x => x.os);
        cmdPerAction = sortList(cmdPerAction, x => x.commands, x => x.action);
        actPerCat = sortList(actPerCat, x => x.actions, x => x.category);
        actPerSub = sortList(actPerSub, x => x.actions, x => `${x.category} ${x.subCategory}`);

        // KPI numbers always use all rows
        const standaloneActive = standalone.reduce((s, r) => s + r.active, 0);
        const standaloneInactive = standalone.reduce((s, r) => s + r.inactive, 0);
        const standaloneTotal = standalone.reduce((s, r) => s + r.total, 0);

        const dateStr = reportDate();
        const hasData =
            categories + commands + actions > 0 ||
            standalone.length + cmdPerAction.length + actPerCat.length + actPerSub.length + latest.length > 0;

        // ---- excel ----
        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = new ExcelJS.Workbook();

            const addSheet = (name: string, columns: { header: string; key: string; width: number }[], rows: Record<string, any>[], total?: Record<string, any>) => {
                const ws = wb.addWorksheet(name);
                ws.columns = columns;
                const head = ws.getRow(1);
                head.font = { bold: true, color: { argb: 'FFFFFFFF' } };
                head.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F766E' } };
                ws.views = [{ state: 'frozen', ySplit: 1 }];
                rows.forEach(r => ws.addRow(r));
                if (total) {
                    const t = ws.addRow(total);
                    t.font = { bold: true };
                    t.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFECFEFF' } };
                }
                ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: columns.length } };
                return ws;
            };

            // Sheet 1: summary
            const summary: Record<string, any>[] = [
                { item: 'Report Date', value: dateStr },
                { item: 'Categories', value: categories },
                { item: 'Actions', value: actions },
                { item: 'Commands', value: commands },
                { item: 'Standalone Applications (Total)', value: standaloneTotal },
                { item: 'Standalone Applications (Active)', value: standaloneActive },
                { item: 'Standalone Applications (Inactive)', value: standaloneInactive },
            ];
            if (warnings.length) summary.push({ item: 'Sections not loaded', value: warnings.join('; ') });
            const wsS = addSheet('Summary', [{ header: 'Item', key: 'item', width: 38 }, { header: 'Value', key: 'value', width: 24 }], summary);
            wsS.getColumn('value').alignment = { horizontal: 'left' };

            addSheet(
                'Standalone Applications',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Operating System', key: 'os', width: 22 },
                    { header: 'Active', key: 'active', width: 12 },
                    { header: 'Inactive', key: 'inactive', width: 12 },
                    { header: 'Total', key: 'total', width: 12 },
                ],
                standalone.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', os: 'Total', active: standaloneActive, inactive: standaloneInactive, total: standaloneTotal }
            );

            addSheet(
                'Commands Per Action',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Action ID', key: 'actionId', width: 12 },
                    { header: 'Action', key: 'action', width: 40 },
                    { header: 'Commands', key: 'commands', width: 12 },
                    { header: 'Share (%)', key: 'share', width: 12 },
                ],
                cmdPerAction.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', action: 'Total', commands: totalCommandsInList, share: totalCommandsInList > 0 ? 100 : 0 }
            ).getColumn('share').numFmt = '0.0';

            addSheet(
                'Actions Per Category',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Category ID', key: 'categoryId', width: 13 },
                    { header: 'Category', key: 'category', width: 30 },
                    { header: 'Actions', key: 'actions', width: 12 },
                ],
                actPerCat.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', category: 'Total', actions: actPerCat.reduce((s, r) => s + r.actions, 0) }
            );

            addSheet(
                'Actions Per Sub Category',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Category ID', key: 'categoryId', width: 13 },
                    { header: 'Category', key: 'category', width: 26 },
                    { header: 'Sub Category', key: 'subCategory', width: 26 },
                    { header: 'Actions', key: 'actions', width: 12 },
                ],
                actPerSub.map((r, i) => ({ srNo: i + 1, ...r })),
                { srNo: '', category: 'Total', actions: actPerSub.reduce((s, r) => s + r.actions, 0) }
            );

            const wsL = addSheet(
                'Latest Commands',
                [
                    { header: 'Sr No', key: 'srNo', width: 8 },
                    { header: 'Action', key: 'action', width: 34 },
                    { header: 'Category', key: 'category', width: 18 },
                    { header: 'Sub Category', key: 'subCategory', width: 18 },
                    { header: 'Command ID', key: 'commandId', width: 14 },
                    { header: 'Command String', key: 'commandString', width: 20 },
                    { header: 'Schema String', key: 'schemaString', width: 60 },
                    { header: 'Full Path', key: 'fullPath', width: 32 },
                    { header: 'Config ID', key: 'configId', width: 11 },
                ],
                latest.map((r, i) => ({ srNo: i + 1, ...r }))
            );
            wsL.getColumn('commandId').numFmt = '@';
            wsL.getColumn('schemaString').alignment = { wrapText: true, vertical: 'top' };

            const buffer = await wb.xlsx.writeBuffer();
            excelFileName = `Agent_Configuration_Dashboard_Report_${dateStr}.xlsx`;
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
                categories,
                actions,
                commands,
                standaloneTotal,
                standaloneActive,
                standaloneInactive,
                standalone: cut(standalone),
                cmdPerAction: cut(cmdPerAction),
                actPerCat: cut(actPerCat),
                actPerSub: cut(actPerSub),
                latest: cut(latest),
                limited,
                warnings,
            });
        }

        return {
            title,
            reportDate: dateStr,
            categories,
            actions,
            commands,
            standaloneTotal,
            standaloneActive,
            standaloneInactive,
            rows: {
                standalone: standalone.length,
                commandsPerAction: cmdPerAction.length,
                actionsPerCategory: actPerCat.length,
                actionsPerSubCategory: actPerSub.length,
                latestCommands: latest.length,
            },
            commandsInPerActionList: totalCommandsInList,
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