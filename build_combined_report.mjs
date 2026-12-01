import fs from 'node:fs/promises';
import path from 'node:path';
import { SpreadsheetFile, Workbook } from '@oai/artifact-tool';

const root = process.cwd();
const sampleDir = path.join(root, 'Sample Files');
const outputDir = path.join(root, 'outputs');

function parseCsvText(text) {
  const lines = text.replace(/^\uFEFF/, '').split(/\r?\n/).filter(Boolean);
  const rows = lines.map(line => {
    const out = []; let cur = ''; let quoted = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (quoted && line[i + 1] === '"') { cur += '"'; i++; }
        else quoted = !quoted;
      } else if (ch === ',' && !quoted) { out.push(cur); cur = ''; }
      else cur += ch;
    }
    out.push(cur);
    return out;
  });
  return rows;
}

function parseLeadHtml(text) {
  const table = text.match(/<table[\s\S]*?<\/table>/i)?.[0] || text;
  const rowMatches = [...table.matchAll(/<tr[\s\S]*?<\/tr>/gi)];
  return rowMatches.map(m => [...m[0].matchAll(/<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi)].map(x =>
    x[1].replace(/<br\s*\/?>(?=.)/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').trim()
  ));
}

const num = value => {
  const n = Number(String(value ?? '').replace(/^"|"$/g, '').replace(/,/g, '').trim());
  return Number.isFinite(n) ? n : 0;
};
const norm = value => String(value ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const key = value => norm(value).replace(/[^a-z0-9]+/g, '');
const accountFromProgram = value => ({
  'vit-mba': 'VIT - Online MBA',
  'vit-data science': 'VIT - Online MS.c.DS',
  'vit-mca': 'VIT - Online MCA',
}[norm(value)] || 'Unmapped account');
const fmt = n => Number(n || 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

async function readInputs() {
  const files = await fs.readdir(sampleDir);
  const csvName = files.find(x => x.toLowerCase().endsWith('.csv'));
  const xlsName = files.find(x => x.toLowerCase().endsWith('.xls'));
  const csvRaw = await fs.readFile(path.join(sampleDir, csvName));
  const csvText = csvRaw.toString('utf16le').replace(/^\uFEFF/, '');
  const csvRows = csvText.split(/\r?\n/).filter(Boolean).map(line => line.split('\t'));
  const campaignHeaders = csvRows[2];
  const campaignRows = csvRows.slice(3).filter(r => r.length > 1).map(r => Object.fromEntries(campaignHeaders.map((h, i) => [h, r[i] ?? ''])));
  const xlsText = (await fs.readFile(path.join(sampleDir, xlsName))).toString('utf8');
  const leadRows = parseLeadHtml(xlsText);
  const leadHeaders = leadRows[0];
  const leads = leadRows.slice(1).map(r => Object.fromEntries(leadHeaders.map((h, i) => [h, r[i] ?? ''])));
  return { campaignRows, leads, csvName, xlsName, period: csvRows[1]?.[0] || '' };
}

function buildModel({ campaignRows, leads, period }) {
  const campaignMap = new Map();
  for (const r of campaignRows) {
    const campaign = r['Campaign'] || 'Unnamed campaign';
    const k = key(campaign);
    const item = campaignMap.get(k) || { campaign, account: r['Account name'] || 'Unmapped account', adGroups: new Set(), spend: 0, impressions: 0, clicks: 0, currency: r['Currency code'] || 'INR' };
    item.adGroups.add(r['Ad group'] || ''); item.spend += num(r['Cost']); item.impressions += num(r['Impr.']); item.clicks += num(r['Clicks']); campaignMap.set(k, item);
  }
  const leadMap = new Map();
  for (const l of leads) {
    const campaign = l['Utm Campaign'] || '';
    const k = key(campaign);
    const item = leadMap.get(k) || { count: 0, workable: 0, followups: 0, calls: 0, applications: 0, registrations: 0, programs: new Set(), sources: new Set(), regions: new Set(), statuses: new Set(), account: accountFromProgram(l['Program: Program Abbreviation']) };
    item.count++; item.workable += num(l['Is Workable']); item.followups += num(l['Number of Follow-ups']); item.calls += num(l['Total Calls Attempted']); item.applications += num(l['Application Submit']); item.registrations += num(l['Registration']);
    if (l['Program: Program Abbreviation']) item.programs.add(l['Program: Program Abbreviation']); if (l['Utm Source']) item.sources.add(l['Utm Source']); if (l['Region']) item.regions.add(l['Region']); if (l['Lead Status']) item.statuses.add(l['Lead Status']); leadMap.set(k, item);
  }
  const keys = new Set([...campaignMap.keys(), ...leadMap.keys()]);
  const rows = [...keys].map(k => {
    const c = campaignMap.get(k) || { campaign: [...leadMap.get(k).programs][0] ? `Unmatched lead campaign: ${[...leadMap.get(k).programs][0]}` : 'Unmatched lead campaign', account: leadMap.get(k).account, adGroups: new Set(), spend: 0, impressions: 0, clicks: 0, currency: 'INR' };
    const l = leadMap.get(k) || { count: 0, workable: 0, followups: 0, calls: 0, applications: 0, registrations: 0, programs: new Set(), sources: new Set(), regions: new Set(), statuses: new Set(), account: c.account };
    const matched = campaignMap.has(k) && leadMap.has(k);
    return [c.account, [...l.programs].join(', ') || '', c.campaign, matched ? 'Matched' : (campaignMap.has(k) ? 'Spend only' : 'Lead only'), c.currency, c.spend, c.impressions, c.clicks, c.clicks / (c.impressions || 1), c.spend / (c.clicks || 1), l.count, l.workable, l.followups, l.calls, l.applications, l.registrations, [...l.sources].join(', '), [...l.regions].join(', '), [...l.statuses].slice(0, 3).join('; '), [...c.adGroups].filter(Boolean).join(', ')];
  }).sort((a, b) => b[5] - a[5] || String(a[2]).localeCompare(String(b[2])));
  const totals = rows.reduce((a, r) => { a.spend += r[5]; a.impressions += r[6]; a.clicks += r[7]; a.leads += r[10]; a.workable += r[11]; a.followups += r[12]; a.calls += r[13]; return a; }, { spend: 0, impressions: 0, clicks: 0, leads: 0, workable: 0, followups: 0, calls: 0 });
  const accountMap = new Map();
  for (const r of rows) { const a = accountMap.get(r[0]) || [r[0], 0, 0, 0, 0, 0]; a[1] += r[5]; a[2] += r[6]; a[3] += r[7]; a[4] += r[10]; a[5] += r[11]; accountMap.set(r[0], a); }
  return { rows, totals, accounts: [...accountMap.values()].sort((a, b) => b[1] - a[1]), period };
}

async function buildWorkbook(model) {
  const wb = Workbook.create(); const sheet = wb.worksheets.add('Combined Report'); sheet.showGridLines = false; sheet.tabColor = '#0B8F52';
  const navy = '#0B2342', green = '#008F52', pale = '#F2F5F8', line = '#D7DEE8', gold = '#FFF4D6';
  sheet.getRange('A1:T1').merge(); sheet.getRange('A1').values = [['Emeritus | Campaign Spend and Lead Consolidated Report']]; sheet.getRange('A1:T1').format = { font: { name: 'Arial', size: 16, bold: true, color: navy }, rowHeight: 30 };
  sheet.getRange('A2:T2').merge(); sheet.getRange('A2').values = [[`Reporting period: ${model.period} | Full source rows processed`]]; sheet.getRange('A2:T2').format = { font: { name: 'Arial', size: 10, italic: true, color: '#5C6B7A' }, rowHeight: 20 };
  sheet.getRange('A4:F4').values = [['Overall spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads']]; sheet.getRange('A4:F4').format = { fill: green, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' };
  sheet.getRange('A5:F5').values = [[model.totals.spend, model.totals.impressions, model.totals.clicks, model.totals.clicks / (model.totals.impressions || 1), model.totals.spend / (model.totals.clicks || 1), model.totals.leads]]; sheet.getRange('A5:F5').format = { fill: '#E7F7EF', font: { name: 'Arial', size: 13, bold: true, color: navy }, horizontalAlignment: 'center', borders: { preset: 'outside', style: 'thin', color: line } };
  sheet.getRange('A5').format.numberFormat = 'â‚¹#,##0.00'; sheet.getRange('B5:C5').format.numberFormat = '#,##0'; sheet.getRange('D5').format.numberFormat = '0.00%'; sheet.getRange('E5').format.numberFormat = 'â‚¹#,##0.00'; sheet.getRange('F5').format.numberFormat = '#,##0';
  sheet.getRange('A8:F8').values = [['Account', 'Total spend', 'Impressions', 'Clicks', 'Leads', 'Workable leads']]; sheet.getRange('A8:F8').format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' };
  sheet.getRange(`A9:F${8 + model.accounts.length}`).values = model.accounts; sheet.getRange(`A9:F${8 + model.accounts.length}`).format = { font: { name: 'Arial', size: 10, color: '#172B4D' }, borders: { preset: 'all', style: 'thin', color: line } }; sheet.getRange(`B9:B${8 + model.accounts.length}`).format.numberFormat = 'â‚¹#,##0.00'; sheet.getRange(`C9:F${8 + model.accounts.length}`).format.numberFormat = '#,##0';
  const start = 11 + model.accounts.length; sheet.getRange(`A${start}:T${start}`).values = [['Account', 'Program', 'Campaign', 'Match status', 'Currency', 'Spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads', 'Workable leads', 'Follow-ups', 'Calls', 'Applications', 'Registrations', 'UTM source', 'Region', 'Lead status', 'Ad groups']]; sheet.getRange(`A${start}:T${start}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center', wrapText: true };
  const end = start + model.rows.length; sheet.getRange(`A${start + 1}:T${end}`).values = model.rows; sheet.getRange(`A${start + 1}:T${end}`).format = { font: { name: 'Arial', size: 9, color: '#172B4D' }, borders: { preset: 'all', style: 'thin', color: line }, verticalAlignment: 'center' }; sheet.getRange(`F${start + 1}:F${end}`).format.numberFormat = 'â‚¹#,##0.00'; sheet.getRange(`G${start + 1}:H${end}`).format.numberFormat = '#,##0'; sheet.getRange(`I${start + 1}:I${end}`).format.numberFormat = '0.00%'; sheet.getRange(`J${start + 1}:J${end}`).format.numberFormat = 'â‚¹#,##0.00'; sheet.getRange(`K${start + 1}:P${end}`).format.numberFormat = '#,##0';
  sheet.getRange(`D${start + 1}:D${end}`).conditionalFormats.add('containsText', { text: 'Matched', format: { fill: '#E7F7EF', font: { color: '#087443', bold: true } } }); sheet.getRange(`D${start + 1}:D${end}`).conditionalFormats.add('containsText', { text: 'only', format: { fill: gold, font: { color: '#8A5A00', bold: true } } });
  sheet.tables.add(`A${start}:T${end}`, true, 'CombinedCampaignTable'); sheet.getRange(`A1:T${end}`).format.font.name = 'Arial'; sheet.freezePanes.freezeRows(start); sheet.freezePanes.freezeColumns(3);
  const widths = [20, 20, 44, 15, 10, 14, 14, 12, 10, 12, 10, 14, 12, 10, 13, 14, 16, 12, 28, 28]; widths.forEach((w, i) => sheet.getRangeByIndexes(0, i, end, 1).format.columnWidth = w);
  sheet.getRange(`A${start}:T${end}`).format.rowHeight = 22; sheet.getRange(`A${start}:T${end}`).format.wrapText = false;
  wb.recalculate(); return wb;
}

const inputs = await readInputs(); const model = buildModel(inputs); const wb = await buildWorkbook(model); await fs.mkdir(outputDir, { recursive: true });
const xlsx = await SpreadsheetFile.exportXlsx(wb); await xlsx.save(path.join(outputDir, 'combined_marketing_report.xlsx'));
const preview = await wb.render({ sheetName: 'Combined Report', autoCrop: 'all', scale: 1, format: 'png' }); await fs.writeFile(path.join(outputDir, 'combined_marketing_report_preview.png'), new Uint8Array(await preview.arrayBuffer()));
await fs.writeFile(path.join(outputDir, 'combined_marketing_report_model.json'), JSON.stringify(model, null, 2), 'utf8');
console.log(JSON.stringify({ rows: model.rows.length, accounts: model.accounts.length, spend: model.totals.spend, leads: model.totals.leads, output: path.join(outputDir, 'combined_marketing_report.xlsx') }));

