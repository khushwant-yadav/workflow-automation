import { createAction, Property } from '@activepieces/pieces-framework';
import { httpClient, HttpMethod } from '@activepieces/pieces-common';
import { zioSetAuth } from '../common/auth';
import ExcelJS from 'exceljs';

// ---------------------------------------------------------------------------
// API paths: the only place to change if a dashboard API moves.
// ---------------------------------------------------------------------------
const API = {
    health: '/healthOrganization/dashboard',
    disk: '/dashboard/getDiskUtilization',
    sam: '/organization/sam/dashboard',
    alerts: '/alert/getTypeWiseData',
};
const SECTION_NAMES = ['Asset Health', 'Disk Utilization', 'SAM Dashboard', 'Alerts'];

const esc = (s: any) =>
    String(s ?? '')
        .replace(/&/g, '&amp;')
        .replace(/</g, '&lt;')
        .replace(/>/g, '&gt;')
        .replace(/"/g, '&quot;');

// Plain text from the user -> safe HTML, keeping line breaks
const textToHtml = (s: string) => esc(s).replace(/\r?\n/g, '<br>');

const num = (n: any) => Number(n ?? 0).toLocaleString('en-IN');
const r1 = (n: number) => Math.round(n * 10) / 10;
const clampPct = (p: number) => Math.max(0, Math.min(100, p));

// Report date in IST, so the value is correct even if the server runs in UTC
const reportDate = () =>
    new Date().toLocaleDateString('en-GB', { timeZone: 'Asia/Kolkata' }).replace(/\//g, '-');

const HAS_TZ = /(Z|[+-]\d{2}:?\d{2})$/i;

// "2026-10-12T08:21:23.731Z" (with Z) is converted to IST. Without Z it is taken as IST.
// Result: dd-mm-yyyy hh:mm:ss
const fmtDateTime = (v: any): string => {
    const s = String(v ?? '').trim();
    if (!s) return '';
    if (HAS_TZ.test(s)) {
        const ms = Date.parse(s);
        if (Number.isNaN(ms)) return s;
        const iso = new Date(ms + 330 * 60 * 1000).toISOString();
        return `${iso.slice(8, 10)}-${iso.slice(5, 7)}-${iso.slice(0, 4)} ${iso.slice(11, 19)}`;
    }
    const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return s;
    return `${m[3]}-${m[2]}-${m[1]} ${m[4] ?? '00'}:${m[5] ?? '00'}:${m[6] ?? '00'}`;
};

const preview = (body: any) => {
    const text = typeof body === 'string' ? body : JSON.stringify(body);
    return String(text ?? '').slice(0, 300);
};

// ------------------------------- data model --------------------------------
type Item = { name: string; count: number; percentage: number };
type Card = Item & { color: string };
type Metric = { name: string; value: number };
type Device = { serial: string; name: string; state: string; charge: number; health: number; updatedAt: string };
type Trend = { date: string; avgHealth: number; avgCharge: number };

type Model = {
    cards: Card[]; // Total, Allocated, Compliance, Excellent, Good, Warning, Critical
    averages: Metric[];
    warranty: Item[];
    disk?: { total: number; good: number; warning: number; critical: number; buckets: Item[] };
    battery?: { avgHealth: number; avgCharge: number; cards: Card[]; devices: Device[]; trend: Trend[] };
    sam?: {
        os: Item[];
        types: Item[];
        locations: Item[];
        licenceTypes: Item[];
        compliance: { total: number; full: number; partial: number; non: number; products: Item[] };
        products: { detected: number; removed: number; list: Item[] };
    };
    alerts: Item[];
};

// Same name can appear twice (for example "Hyderabad" and " Hyderabad"). Names are trimmed and merged.
function items(arr: any): Item[] {
    if (!Array.isArray(arr)) return [];
    const map = new Map<string, Item>();
    for (const x of arr) {
        const name = String(x?.name ?? '').trim();
        if (!name) continue;
        const prev = map.get(name);
        const count = Number(x.count ?? 0);
        const pct = Number(x.percentage ?? 0);
        if (prev) {
            prev.count += count;
            prev.percentage = r1(prev.percentage + pct);
        } else {
            map.set(name, { name, count, percentage: pct });
        }
    }
    return Array.from(map.values());
}

function cards(arr: any): Card[] {
    if (!Array.isArray(arr)) return [];
    return arr
        .filter(x => x && String(x.name ?? '').trim() !== '')
        .map(x => ({
            name: String(x.name).trim(),
            count: Number(x.count ?? 0),
            percentage: Number(x.percentage ?? 0),
            color: /^#[0-9a-fA-F]{6}$/.test(String(x.colur_code ?? '')) ? String(x.colur_code) : '',
        }));
}

// Share of the listed items (used where the API percentage is not a share, for example 14335%)
const withShare = (list: Item[]): Item[] => {
    const sum = list.reduce((s, x) => s + x.count, 0);
    return list.map(x => ({ ...x, percentage: sum > 0 ? r1((x.count / sum) * 100) : 0 }));
};

function buildModel(health: any, diskBody: any, samBody: any, alertBody: any): Model {
    const m: Model = { cards: [], averages: [], warranty: [], alerts: [] };

    if (health) {
        m.cards = cards(health.cards);
        if (Array.isArray(health.average)) {
            for (const o of health.average) {
                for (const [k, v] of Object.entries(o ?? {})) m.averages.push({ name: k, value: Number(v) });
            }
        }
        m.warranty = items(health.warranties);

        const b = health.batteryDahsbaord ?? health.batteryDashboard;
        if (b) {
            m.battery = {
                avgHealth: Number(b.avgHealth ?? 0),
                avgCharge: Number(b.avgCharge ?? 0),
                cards: cards(b.cards),
                devices: (Array.isArray(b.topCriticalDevices) ? b.topCriticalDevices : []).map((d: any) => ({
                    serial: String(d.serial ?? '').trim(),
                    name: String(d.name ?? '').trim(),
                    state: String(d.state ?? '').trim(),
                    charge: Number(d.chargePercent ?? 0),
                    health: Number(d.healthPercent ?? 0),
                    updatedAt: fmtDateTime(d.updatedAt),
                })),
                trend: (Array.isArray(b.graph) ? b.graph : []).map((g: any) => ({
                    date: String(g.date ?? ''),
                    avgHealth: Number(g.avgHealth ?? 0),
                    avgCharge: Number(g.avgCharge ?? 0),
                })),
            };
        }
    }

    // Disk: the dedicated API first, the copy inside the health dashboard as a fallback
    const d = diskBody ?? health?.diskUtilization;
    if (d) {
        m.disk = {
            total: Number(d.total ?? 0),
            good: Number(d.good ?? 0),
            warning: Number(d.warning ?? 0),
            critical: Number(d.critical ?? 0),
            buckets: items(d.utilizations),
        };
    }

    if (samBody) {
        if (m.cards.length === 0) m.cards = cards(samBody.cards);
        if (m.warranty.length === 0) m.warranty = items(samBody.warrantyData);
        const c = samBody.complianceData ?? {};
        const p = samBody.productData ?? {};
        m.sam = {
            os: items(samBody.osData),
            types: items(samBody.typeData),
            locations: items(samBody.locationData),
            licenceTypes: items(samBody.licenceTypeData),
            compliance: {
                total: Number(c.total ?? 0),
                full: Number(c.fullCompliance ?? 0),
                partial: Number(c.partialCompliance ?? 0),
                non: Number(c.nonCompliance ?? 0),
                products: items(c.data),
            },
            products: {
                detected: Number(p.detectedCount ?? 0),
                removed: Number(p.removedCount ?? 0),
                list: items(p.data),
            },
        };
    }

    m.alerts = items(alertBody);
    return m;
}

const findCard = (list: Card[], name: string) => list.find(c => c.name.toLowerCase() === name.toLowerCase());

const STATUS_COLORS: Record<string, string> = {
    excellent: '#28A745',
    good: '#007BFF',
    warning: '#FFC107',
    critical: '#DC3545',
};
const statusColor = (c: Card) => c.color || STATUS_COLORS[c.name.toLowerCase()] || '#64748b';

// ------------------------------- email html --------------------------------
type Kpi = { label: string; value: string | number; sub?: string; color: string };

const kpiRow = (list: Kpi[]) =>
    `<table class="kpis" role="presentation"><tr>${list
        .map(
            k =>
                `<td class="kpi"><span class="v" style="color:${k.color}">${typeof k.value === 'number' ? num(k.value) : esc(k.value)}</span><span class="l">${esc(k.label)}</span>${
                    k.sub ? `<span class="s">${esc(k.sub)}</span>` : ''
                }</td>`
        )
        .join('')}</tr></table>`;

const bar = (p: number, label: string, color = '#4f46e5') =>
    `<div class="track"><div class="fill" style="width:${clampPct(p)}%;background:${color}"></div></div><span class="pct">${esc(label)}</span>`;

const section = (title: string, inner: string) => `<div class="sec"><h2>${esc(title)}</h2>${inner}</div>`;

const mini = (headers: string[], rows: string[]) =>
    `<table class="mini"><thead><tr>${headers
        .map((h, i) => `<th${i === 1 ? ' class="num"' : ''}>${esc(h)}</th>`)
        .join('')}</tr></thead><tbody>${rows.join('')}</tbody></table>`;

const miniRow = (name: string, value: string, barHtml: string, i: number) =>
    `<tr class="${i % 2 ? 'alt' : ''}"><td class="name">${esc(name)}</td><td class="num">${esc(value)}</td><td>${barHtml}</td></tr>`;

const cutNote = (shown: number, total: number) =>
    total > shown ? `<p class="note">Showing the first ${num(shown)} of ${num(total)}.</p>` : '';

function buildHtml(opts: {
    title: string;
    dateStr: string;
    topText: string;
    hasExcel: boolean;
    failed: { section: string; reason: string }[];
    rowLimit: number; // 0 = all rows
    m: Model;
}): string {
    const { title, dateStr, topText, hasExcel, failed, rowLimit, m } = opts;

    function cut<T>(list: T[]): T[] {
        return rowLimit > 0 ? list.slice(0, rowLimit) : list;
    }

    const parts: string[] = [];

    // 1. Main cards
    const total = findCard(m.cards, 'Total');
    const allocated = findCard(m.cards, 'Allocated');
    const compliance = findCard(m.cards, 'Compliance');
    const kp: Kpi[] = [];
    if (total) kp.push({ label: 'Total Assets', value: total.count, color: '#1d4ed8' });
    if (allocated) kp.push({ label: 'Allocated', value: allocated.count, color: '#7c3aed' });
    if (compliance) kp.push({ label: 'Compliance', value: compliance.count, sub: `${compliance.percentage}% of assets`, color: '#16a34a' });
    if (kp.length) parts.push(kpiRow(kp));

    // 2. System health
    const healthCards = ['Excellent', 'Good', 'Warning', 'Critical']
        .map(n => findCard(m.cards, n))
        .filter((c): c is Card => !!c);
    if (healthCards.length) {
        parts.push(
            section(
                'System Health',
                `<table class="chips" role="presentation"><tr>${healthCards
                    .map(
                        c =>
                            `<td class="chip" style="border-top:4px solid ${statusColor(c)}"><span class="v" style="color:${statusColor(c)}">${num(c.count)}</span><span class="l">${esc(c.name)}</span><span class="s">${c.percentage}%</span></td>`
                    )
                    .join('')}</tr></table>`
            )
        );
    }

    // 3. Average usage
    if (m.averages.length) {
        parts.push(
            section(
                'Average Usage',
                mini(
                    ['Metric', 'Average', 'Level'],
                    m.averages.map((a, i) => {
                        const color = a.value >= 80 ? '#dc2626' : a.value >= 60 ? '#f59e0b' : '#16a34a';
                        return miniRow(a.name, `${r1(a.value)}%`, bar(a.value, `${r1(a.value)}%`, color), i);
                    })
                )
            )
        );
    }

    // 4. Disk utilization
    if (m.disk) {
        const d = m.disk;
        parts.push(
            section(
                'Disk Utilization',
                kpiRow([
                    { label: 'Total Disks', value: d.total, color: '#1d4ed8' },
                    { label: 'Good', value: d.good, color: '#16a34a' },
                    { label: 'Warning', value: d.warning, color: '#f59e0b' },
                    { label: 'Critical', value: d.critical, color: '#dc2626' },
                ]) +
                    (d.buckets.length
                        ? mini(
                              ['Used Range (%)', 'Disks', 'Share'],
                              d.buckets.map((b, i) => miniRow(b.name, num(b.count), bar(b.percentage, `${b.percentage}%`), i))
                          )
                        : '')
            )
        );
    }

    // 5. Warranty
    if (m.warranty.length) {
        const pctSum = m.warranty.reduce((s, w) => s + w.percentage, 0);
        parts.push(
            section(
                'Warranty',
                mini(
                    ['Status', 'Assets', '% of Assets'],
                    m.warranty.map((w, i) =>
                        miniRow(w.name, num(w.count), bar(w.percentage, `${w.percentage}%`, w.name.toLowerCase().includes('expired') ? '#dc2626' : '#16a34a'), i)
                    )
                ) + (pctSum > 100.5 ? '<p class="note">An asset can be counted in more than one row, so the percentages can add up to more than 100.</p>' : '')
            )
        );
    }

    // 6. Battery
    if (m.battery) {
        const b = m.battery;
        const devices = cut(b.devices);
        const chips = b.cards.length
            ? `<table class="chips" role="presentation"><tr>${b.cards
                  .map(
                      c =>
                          `<td class="chip" style="border-top:4px solid ${statusColor(c)}"><span class="v" style="color:${statusColor(c)}">${num(c.count)}</span><span class="l">${esc(c.name)}</span><span class="s">${r1(c.percentage)}%</span></td>`
                  )
                  .join('')}</tr></table>`
            : '';
        const deviceRows = devices
            .map(
                (d, i) => `
<tr class="${i % 2 ? 'alt' : ''}">
  <td data-label="Serial" class="name">${esc(d.serial || '-')}</td>
  <td data-label="Battery">${esc(d.name || '-')}</td>
  <td data-label="State">${esc(d.state || '-')}</td>
  <td data-label="Charge" class="num">${r1(d.charge)}%</td>
  <td data-label="Health" class="num bad">${r1(d.health)}%</td>
  <td data-label="Updated At">${esc(d.updatedAt || '-')}</td>
</tr>`
            )
            .join('');
        parts.push(
            section(
                'Battery',
                kpiRow([
                    { label: 'Average Health', value: `${r1(b.avgHealth)}%`, color: '#16a34a' },
                    { label: 'Average Charge', value: `${r1(b.avgCharge)}%`, color: '#1d4ed8' },
                ]) +
                    chips +
                    (devices.length
                        ? `<p class="sub">Top critical batteries</p><table class="data"><thead><tr><th>Serial</th><th>Battery</th><th>State</th><th class="num">Charge</th><th class="num">Health</th><th>Updated At</th></tr></thead><tbody>${deviceRows}</tbody></table>${cutNote(devices.length, b.devices.length)}`
                        : '')
            )
        );
    }

    // 7. SAM sections
    if (m.sam) {
        const s = m.sam;
        const c = s.compliance;
        const compShown = cut(c.products);

        parts.push(
            section(
                'Compliance',
                kpiRow([
                    { label: 'Total', value: c.total, color: '#1d4ed8' },
                    { label: 'Full', value: c.full, color: '#16a34a' },
                    { label: 'Partial', value: c.partial, color: '#f59e0b' },
                    { label: 'Non-Compliant', value: c.non, color: '#dc2626' },
                ]) +
                    (c.products.length
                        ? mini(
                              ['Agent / Product', 'Assets', '% of Assets'],
                              compShown.map((p, i) => miniRow(p.name, num(p.count), bar(p.percentage, `${p.percentage}%`, '#16a34a'), i))
                          ) + cutNote(compShown.length, c.products.length)
                        : '')
            )
        );

        const shareSection = (heading: string, firstCol: string, list: Item[], countLabel: string) => {
            if (!list.length) return;
            const shown = cut(withShare(list));
            parts.push(
                section(
                    heading,
                    mini(
                        [firstCol, countLabel, 'Share'],
                        shown.map((x, i) => miniRow(x.name, num(x.count), bar(x.percentage, `${x.percentage}%`), i))
                    ) + cutNote(shown.length, list.length)
                )
            );
        };
        shareSection('Operating System', 'OS', s.os, 'Assets');
        shareSection('Device Type', 'Type', s.types, 'Assets');
        shareSection('Location', 'Location', s.locations, 'Assets');
        shareSection('Licence Type', 'Type', s.licenceTypes, 'Records');

        if (s.products.list.length || s.products.detected || s.products.removed) {
            const list = cut(s.products.list);
            const max = Math.max(1, ...s.products.list.map(x => x.count));
            parts.push(
                section(
                    'Top Products',
                    kpiRow([
                        { label: 'Detected', value: s.products.detected, color: '#1d4ed8' },
                        { label: 'Removed', value: s.products.removed, color: '#dc2626' },
                    ]) +
                        (list.length
                            ? mini(
                                  ['Product', 'Records', 'Relative'],
                                  list.map((p, i) => miniRow(p.name, num(p.count), bar((p.count / max) * 100, `${Math.round((p.count / max) * 100)}%`), i))
                              ) + cutNote(list.length, s.products.list.length)
                            : '')
                )
            );
        }
    }

    // 8. Alerts
    if (m.alerts.length) {
        parts.push(
            section(
                'Alerts',
                mini(
                    ['Alert Type', 'Count', 'Share'],
                    m.alerts.map((a, i) => miniRow(a.name, num(a.count), bar(a.percentage, `${a.percentage}%`, '#dc2626'), i))
                )
            )
        );
    }

    const notes: string[] = [];
    if (failed.length) {
        notes.push(`Some sections could not be loaded and are missing from this report: ${failed.map(f => f.section).join(', ')}.`);
    }
    if (hasExcel) notes.push('The detailed data of every section is attached as an Excel file with this email.');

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
  .sec h2{margin:26px 0 10px;padding-bottom:6px;border-bottom:2px solid #eef2ff;font-size:14px;color:#3730a3;text-transform:uppercase;letter-spacing:.5px;}
  .sub{margin:14px 0 6px;font-size:12px;font-weight:600;color:#64748b;text-transform:uppercase;letter-spacing:.4px;}
  .kpis{width:100%;border-collapse:separate;border-spacing:10px 0;margin:0 -10px 14px;}
  .kpi{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:14px 10px;text-align:center;}
  .kpi .v,.chip .v{font-size:22px;font-weight:700;display:block;}
  .kpi .l,.chip .l{font-size:12px;color:#64748b;text-transform:uppercase;letter-spacing:.5px;display:block;}
  .kpi .s,.chip .s{font-size:12px;color:#475569;display:block;margin-top:2px;}
  .chips{width:100%;border-collapse:separate;border-spacing:8px 0;margin:0 -8px 12px;}
  .chip{background:#f8fafc;border:1px solid #e2e8f0;border-radius:10px;padding:12px 8px;text-align:center;}
  table.mini,table.data{width:100%;border-collapse:collapse;font-size:13px;margin-bottom:6px;}
  table.mini th,table.data th{background:#eef2ff;color:#3730a3;text-align:left;padding:9px 10px;font-size:12px;text-transform:uppercase;letter-spacing:.4px;}
  table.mini td,table.data td{padding:9px 10px;border-bottom:1px solid #e2e8f0;vertical-align:middle;word-break:break-word;}
  table.mini tr.alt td,table.data tr.alt td{background:#fafbff;}
  td.num,th.num{text-align:right;}
  td.name{font-weight:600;}
  td.bad{color:#dc2626;font-weight:600;}
  .track{display:inline-block;width:90px;height:8px;background:#e2e8f0;border-radius:6px;overflow:hidden;vertical-align:middle;}
  .fill{height:8px;}
  .pct{font-size:12px;color:#475569;margin-left:6px;}
  .note{margin:8px 0 0;font-size:12px;color:#64748b;line-height:1.5;}
  .foot{margin-top:22px;font-size:13px;color:#475569;line-height:1.5;}
  .footer{background:#f1f5f9;text-align:center;padding:16px;font-size:12px;color:#94a3b8;}

  @media only screen and (max-width:600px){
    .intro{font-size:14px;}
    .header{padding:22px 16px;} .content{padding:16px;}
    .kpis,.kpis tbody,.kpis tr,.kpis td{display:block;width:100%;}
    .kpis{border-spacing:0;margin:0 0 12px;}
    .kpis td{margin-bottom:10px;}
    .chips,.chips tbody,.chips tr{display:block;width:100%;}
    .chips{border-spacing:0;margin:0 0 12px;}
    .chips td{display:inline-block;width:46%;margin:0 2% 8px;box-sizing:border-box;}
    .track{width:70px;}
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
      ${parts.join('\n')}
      ${notes.map(n => `<p class="foot">${esc(n)}</p>`).join('')}
    </div>
    <div class="footer">This is an automated report. Please do not reply to this email.</div>
  </div>
</div>
</body>
</html>`;
}

// --------------------------------- excel -----------------------------------
const PURPLE = 'FF3730A3';

function addTable(ws: ExcelJS.Worksheet, title: string, headers: string[], rows: (string | number)[][]) {
    if (ws.rowCount > 0) ws.addRow([]);
    const t = ws.addRow([title]);
    t.font = { bold: true, size: 12, color: { argb: PURPLE } };
    const h = ws.addRow(headers);
    h.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PURPLE } };
    // Only the cells that have a header get the purple colour
    h.eachCell(cell => {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: PURPLE } };
    });
    rows.forEach(r => ws.addRow(r));
}

function newSheet(wb: ExcelJS.Workbook, name: string, widths: number[]) {
    const ws = wb.addWorksheet(name);
    ws.columns = widths.map(width => ({ width }));
    return ws;
}

function buildWorkbook(m: Model): ExcelJS.Workbook {
    const wb = new ExcelJS.Workbook();
    const itemRows = (list: Item[]) => list.map(x => [x.name, x.count, x.percentage]);

    // Health Summary
    if (m.cards.length || m.averages.length || m.warranty.length) {
        const ws = newSheet(wb, 'Health Summary', [34, 16, 16]);
        if (m.cards.length) addTable(ws, 'Summary Cards', ['Name', 'Count', 'Percentage (%)'], m.cards.map(c => [c.name, c.count, c.percentage]));
        if (m.averages.length) addTable(ws, 'Average Usage', ['Metric', 'Average (%)'], m.averages.map(a => [a.name, r1(a.value)]));
        if (m.warranty.length) addTable(ws, 'Warranty', ['Status', 'Count', '% of Assets'], itemRows(m.warranty));
    }

    // Disk Utilization
    if (m.disk) {
        const ws = newSheet(wb, 'Disk Utilization', [34, 16, 16]);
        addTable(ws, 'Disk Summary', ['Name', 'Count'], [
            ['Total', m.disk.total],
            ['Good', m.disk.good],
            ['Warning', m.disk.warning],
            ['Critical', m.disk.critical],
        ]);
        addTable(ws, 'Utilization (% used)', ['Range', 'Count', 'Percentage (%)'], itemRows(m.disk.buckets));
    }

    // Battery
    if (m.battery) {
        const b = m.battery;
        const ws = newSheet(wb, 'Battery', [22, 18, 18, 16, 16, 24]);
        addTable(ws, 'Battery Summary', ['Name', 'Value (%)'], [
            ['Average Health', r1(b.avgHealth)],
            ['Average Charge', r1(b.avgCharge)],
        ]);
        if (b.cards.length) addTable(ws, 'Battery Health', ['Name', 'Count', 'Percentage (%)'], b.cards.map(c => [c.name, c.count, r1(c.percentage)]));
        if (b.devices.length) {
            addTable(
                ws,
                'Top Critical Batteries',
                ['Serial', 'Battery', 'State', 'Charge (%)', 'Health (%)', 'Updated At'],
                b.devices.map(d => [d.serial, d.name, d.state, r1(d.charge), r1(d.health), d.updatedAt])
            );
        }
        if (b.trend.length) addTable(ws, 'Trend', ['Date', 'Average Health (%)', 'Average Charge (%)'], b.trend.map(t => [t.date, r1(t.avgHealth), r1(t.avgCharge)]));
    }

    // SAM
    if (m.sam) {
        const s = m.sam;
        const ws = newSheet(wb, 'SAM Summary', [34, 16, 16]);
        addTable(ws, 'Operating System', ['Name', 'Assets', 'Share (%)'], itemRows(withShare(s.os)));
        addTable(ws, 'Device Type', ['Name', 'Assets', 'Share (%)'], itemRows(withShare(s.types)));
        addTable(ws, 'Licence Type', ['Name', 'Records', 'Share (%)'], itemRows(withShare(s.licenceTypes)));

        const wc = newSheet(wb, 'Compliance', [34, 16, 16]);
        addTable(wc, 'Compliance Summary', ['Name', 'Count'], [
            ['Total', s.compliance.total],
            ['Full Compliance', s.compliance.full],
            ['Partial Compliance', s.compliance.partial],
            ['Non Compliance', s.compliance.non],
        ]);
        addTable(wc, 'Agent / Product Coverage', ['Name', 'Assets', '% of Assets'], itemRows(s.compliance.products));

        const wl = newSheet(wb, 'Location', [34, 16, 16]);
        addTable(wl, 'Location', ['Name', 'Assets', 'Share (%)'], itemRows(withShare(s.locations)));

        const wp = newSheet(wb, 'Top Products', [52, 16, 16]);
        addTable(wp, 'Product Summary', ['Name', 'Count'], [
            ['Detected', s.products.detected],
            ['Removed', s.products.removed],
        ]);
        addTable(wp, 'Top Products', ['Product', 'Records'], s.products.list.map(p => [p.name, p.count]));
    }

    // Alerts
    if (m.alerts.length) {
        const ws = newSheet(wb, 'Alerts', [40, 16, 16]);
        addTable(ws, 'Alerts', ['Alert Type', 'Count', 'Percentage (%)'], itemRows(m.alerts));
    }

    return wb;
}

// --------------------------------- action ----------------------------------
export const assetHealthReport = createAction({
    auth: zioSetAuth,
    name: 'asset_health_report',
    displayName: 'Asset Health Report',
    description: 'Gets all details of the asset health report (health, disk, battery, warranty, compliance, location, products, alerts). Optionally builds an Excel file and a responsive email body',
    aiMetadata: {
        description:
            'Reads the ZioSet asset health and SAM dashboards in one call and returns every section: total, allocated and compliant assets; system health (Excellent, Good, Warning, Critical); ' +
            'average CPU, RAM, disk and system usage; disk utilization; warranty status; battery health with the top critical batteries; compliance per agent (full, partial and non compliance); ' +
            'operating system, device type, location and licence type counts; top detected products; and alert counts by type. ' +
            'Options: email top text (optional message shown at the very top of the email), rows in email (empty or 0 means all rows of each list), Excel on/off, email template on/off. ' +
            'The optional Excel file has one sheet per area with all details. The optional HTML email body shows the whole dashboard with cards, tables and bars. ' +
            'If one of the dashboard APIs fails, the other sections are still returned and the failed section is listed in failedSections. ' +
            'It only reads data and builds report files, so repeating the call with the same input is safe. ' +
            'Use the Compliance Report or the Stock Status Report for a single detailed list instead of the whole dashboard.',
        idempotent: true,
    },
    props: {
        title: Property.ShortText({
            displayName: 'Report Title',
            required: false,
            defaultValue: 'Asset Health Report',
        }),
        emailTopText: Property.LongText({
            displayName: 'Email Top Text',
            description: 'Optional message shown at the very top of the email, above the report. Example: Dear Sir, please find the asset health report below. Leave empty to show nothing.',
            required: false,
        }),
        emailRowLimit: Property.Number({
            displayName: 'Rows In Email',
            description: 'How many rows to show in each long list of the email (locations, device types, products, compliance agents, critical batteries). Leave empty or 0 to show all rows. The Excel file always has all rows.',
            required: false,
        }),
        generateExcel: Property.Checkbox({
            displayName: 'Generate Excel',
            description: 'Turn ON to create the Excel file with one sheet for each area of the dashboard',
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
        const title = context.propsValue.title || 'Asset Health Report';
        const topText = String(context.propsValue.emailTopText ?? '');
        const rowLimit = Number(context.propsValue.emailRowLimit) > 0 ? Math.floor(Number(context.propsValue.emailRowLimit)) : 0; // 0 = all rows
        const generateExcel = context.propsValue.generateExcel ?? true;
        const generateEmailTemplate = context.propsValue.generateEmailTemplate ?? true;

        const call = async (path: string): Promise<any> => {
            const res = await httpClient.sendRequest<any>({
                method: HttpMethod.GET,
                url: `${baseUrl}${path}`,
                headers: { authorization: `Bearer ${context.auth.access_token}` },
                timeout: 120000,
            });
            let b: any = res.body;
            if (typeof b === 'string') {
                try {
                    b = JSON.parse(b);
                } catch {
                    throw new Error(`Unexpected response from ${path} (status ${res.status}): ${preview(b)}`);
                }
            }
            if (b === null || typeof b !== 'object') {
                throw new Error(`Unexpected response from ${path} (status ${res.status}): ${preview(b)}`);
            }
            return b;
        };

        // Each call catches its own error, so one failing API does not stop the others
        type CallResult = { ok: true; value: any } | { ok: false; reason: string };
        const safeCall = (path: string): Promise<CallResult> =>
            call(path).then(
                (value): CallResult => ({ ok: true, value }),
                (err: any): CallResult => ({ ok: false, reason: String(err?.message ?? err) })
            );

        const results = await Promise.all([safeCall(API.health), safeCall(API.disk), safeCall(API.sam), safeCall(API.alerts)]);

        const failed: { section: string; reason: string }[] = [];
        const loaded: string[] = [];
        const values: any[] = results.map((r, i) => {
            if (r.ok) {
                loaded.push(SECTION_NAMES[i]);
                return r.value;
            }
            failed.push({ section: SECTION_NAMES[i], reason: r.reason });
            return undefined;
        });

        if (loaded.length === 0) {
            throw new Error(`All dashboard APIs failed. ${failed.map(f => `${f.section}: ${f.reason}`).join(' | ')}`);
        }

        const m = buildModel(values[0], values[1], values[2], values[3]);
        const dateStr = reportDate();

        let excelFile: string | null = null;
        let excelFileName: string | null = null;
        if (generateExcel) {
            const wb = buildWorkbook(m);
            if (wb.worksheets.length > 0) {
                const buffer = await wb.xlsx.writeBuffer();
                excelFileName = `Asset_Health_Report_${dateStr}.xlsx`;
                excelFile = await context.files.write({
                    fileName: excelFileName,
                    data: Buffer.from(buffer as ArrayBuffer),
                });
            }
        }

        let htmlBody: string | null = null;
        if (generateEmailTemplate) {
            htmlBody = buildHtml({ title, dateStr, topText, hasExcel: excelFile !== null, failed, rowLimit, m });
        }

        const total = findCard(m.cards, 'Total');
        const allocated = findCard(m.cards, 'Allocated');
        const compliance = findCard(m.cards, 'Compliance');

        const averageUsage: Record<string, number> = {};
        m.averages.forEach(a => {
            averageUsage[a.name] = r1(a.value);
        });

        // True only when at least one section really has data
        const hasData =
            m.cards.length > 0 ||
            m.averages.length > 0 ||
            m.warranty.length > 0 ||
            !!m.disk ||
            !!m.battery ||
            !!m.sam ||
            m.alerts.length > 0;

        return {
            title,
            reportDate: dateStr,
            loadedSections: loaded,
            failedSections: failed,
            totalAssets: total?.count ?? 0,
            allocatedAssets: allocated?.count ?? 0,
            compliantAssets: compliance?.count ?? 0,
            compliancePercent: compliance?.percentage ?? 0,
            healthCounts: {
                excellent: findCard(m.cards, 'Excellent')?.count ?? 0,
                good: findCard(m.cards, 'Good')?.count ?? 0,
                warning: findCard(m.cards, 'Warning')?.count ?? 0,
                critical: findCard(m.cards, 'Critical')?.count ?? 0,
            },
            averageUsage,
            alertCount: m.alerts.reduce((s, a) => s + a.count, 0),
            data: m,
            hasData,
            subject: `${title} - ${dateStr}`,
            htmlBody,
            excelFileName,
            excelFile,
        };
    },
});