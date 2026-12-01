import fs from 'node:fs/promises';
import path from 'node:path';
import { SpreadsheetFile, Workbook } from '@oai/artifact-tool';

const root = process.cwd();
const sampleDir = path.join(root, 'Sample Files');
const outputDir = path.join(root, 'outputs');
const num = value => { const n = Number(String(value ?? '').replace(/^"|"$/g, '').replace(/,/g, '').trim()); return Number.isFinite(n) ? n : 0; };
const norm = value => String(value ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const key = value => norm(value).replace(/[^a-z0-9]+/g, '');
const accountFromProgram = value => ({ 'vit-mba': 'VIT - Online MBA', 'vit-data science': 'VIT - Online MS.c.DS', 'vit-mca': 'VIT - Online MCA' }[norm(value)] || 'Unmapped account');
const joinSet = set => [...set].filter(Boolean).join(', ');

class TableParser { constructor() { this.tables = []; this.inTable = false; this.inRow = false; this.inCell = false; this.table = []; this.row = []; this.cell = []; }
  start(tag) { tag = tag.toLowerCase(); if (tag === 'table') { this.inTable = true; this.table = []; } else if (this.inTable && tag === 'tr') { this.inRow = true; this.row = []; } else if (this.inRow && (tag === 'td' || tag === 'th')) { this.inCell = true; this.cell = []; } }
  data(value) { if (this.inCell) this.cell.push(value); }
  end(tag) { tag = tag.toLowerCase(); if ((tag === 'td' || tag === 'th') && this.inCell) { this.row.push(this.cell.join('').replace(/\s+/g, ' ').trim()); this.inCell = false; } else if (tag === 'tr' && this.inRow) { if (this.row.length) this.table.push(this.row); this.inRow = false; } else if (tag === 'table' && this.inTable) { this.tables.push(this.table); this.inTable = false; } }
}
function parseHtmlTable(text) { const p = new TableParser(); const re = /<\/?(table|tr|td|th)(?:\s[^>]*)?>|[^<]+/gi; let m; while ((m = re.exec(text))) { if (m[0][0] === '<') { const close = m[0][1] === '/'; const tag = m[1]; if (close) p.end(tag); else p.start(tag); } else p.data(m[0]); } return p.tables[0] || []; }
function parseTsv(text) { return text.split(/\r?\n/).filter(Boolean).map(line => line.split('\t')); }

async function readSources() {
  const files = await fs.readdir(sampleDir); const csvName = files.find(x => x.toLowerCase().endsWith('.csv')); const xlsName = files.find(x => x.toLowerCase().endsWith('.xls'));
  const csvText = (await fs.readFile(path.join(sampleDir, csvName))).toString('utf16le').replace(/^\uFEFF/, ''); const csvRows = parseTsv(csvText); const ch = csvRows[2]; const spend = csvRows.slice(3).filter(r => r.length > 1).map(r => Object.fromEntries(ch.map((h, i) => [h, r[i] ?? ''])));
  const html = (await fs.readFile(path.join(sampleDir, xlsName))).toString('utf8'); const lr = parseHtmlTable(html); const lh = lr[0]; const leads = lr.slice(1).map(r => Object.fromEntries(lh.map((h, i) => [h, r[i] ?? ''])));
  return { spend, leads, period: csvRows[1]?.[0] || '' };
}

function blankLeadAgg(account = 'Unmapped account') { return { account, program: new Set(), count: 0, workable: 0, followups: 0, calls: 0, applications: 0, registrations: 0, sources: new Set(), regions: new Set(), statuses: new Set(), contents: new Set() }; }
function addLead(agg, l) { agg.count++; agg.workable += num(l['Is Workable']); agg.followups += num(l['Number of Follow-ups']); agg.calls += num(l['Total Calls Attempted']); agg.applications += num(l['Application Submit']); agg.registrations += num(l['Registration']); if (l['Program: Program Abbreviation']) agg.program.add(l['Program: Program Abbreviation']); if (l['Utm Source']) agg.sources.add(l['Utm Source']); if (l['Region']) agg.regions.add(l['Region']); if (l['Lead Status']) agg.statuses.add(l['Lead Status']); if (l['Utm Content']) agg.contents.add(l['Utm Content']); }

function buildModel({ spend, leads, period }) {
  const spendByContent = new Map(); const spendByCampaign = new Map();
  for (const r of spend) {
    const campaign = r['Campaign'] || 'Unnamed campaign'; const content = r['Ad group'] || '(content not provided)'; const ck = key(campaign); const dk = `${ck}||${key(content)}`;
    const detail = spendByContent.get(dk) || { account: r['Account name'] || 'Unmapped account', campaign, content, currency: r['Currency code'] || 'INR', spend: 0, impressions: 0, clicks: 0 };
    detail.spend += num(r['Cost']); detail.impressions += num(r['Impr.']); detail.clicks += num(r['Clicks']); spendByContent.set(dk, detail);
    const summary = spendByCampaign.get(ck) || { account: detail.account, campaign, currency: detail.currency, spend: 0, impressions: 0, clicks: 0, contents: new Set() };
    summary.spend += num(r['Cost']); summary.impressions += num(r['Impr.']); summary.clicks += num(r['Clicks']); summary.contents.add(content); spendByCampaign.set(ck, summary);
  }
  const leadsByCampaignContent = new Map(); const leadsByCampaign = new Map(); const leadsByAccount = new Map();
  for (const l of leads) {
    const campaign = l['Utm Campaign'] || ''; const content = l['Utm Content'] || ''; const ck = key(campaign); const lk = `${ck}||${key(content)}`;
    const la = leadsByCampaignContent.get(lk) || blankLeadAgg(accountFromProgram(l['Program: Program Abbreviation'])); addLead(la, l); leadsByCampaignContent.set(lk, la);
    const ca = leadsByCampaign.get(ck) || blankLeadAgg(accountFromProgram(l['Program: Program Abbreviation'])); addLead(ca, l); leadsByCampaign.set(ck, ca);
    const ak = ca.account; const aa = leadsByAccount.get(ak) || blankLeadAgg(ak); addLead(aa, l); leadsByAccount.set(ak, aa);
  }
  const detailRows = [];
  for (const [dk, d] of spendByContent) {
    const [ck] = dk.split('||'); const l = leadsByCampaignContent.get(dk); const campaignAgg = leadsByCampaign.get(ck); const campaignLeadCount = campaignAgg?.count || 0;
    detailRows.push([d.account, campaignAgg ? joinSet(campaignAgg.program) : '', d.campaign, d.content, l ? 'Matched campaign + content' : 'Spend only', d.currency, d.spend, d.impressions, d.clicks, d.clicks / (d.impressions || 1), d.spend / (d.clicks || 1), l?.count || 0, l?.workable || 0, l?.followups || 0, l?.calls || 0, l?.applications || 0, l?.registrations || 0, l ? joinSet(l.sources) : '', l ? joinSet(l.regions) : '', l ? joinSet(l.statuses) : '', campaignLeadCount, campaignAgg && !l ? 'Campaign matched; content did not match or was blank' : '']);
  }
  for (const [lk, l] of leadsByCampaignContent) {
    const [ck, contentKey] = lk.split('||'); if (spendByContent.has(lk)) continue; const campaignName = [...leads].find(x => key(x['Utm Campaign'] || '') === ck && key(x['Utm Content'] || '') === contentKey)?.['Utm Campaign'] || (ck ? 'Campaign not found in spend file' : '(UTM campaign not provided)'); const contentName = [...leads].find(x => key(x['Utm Campaign'] || '') === ck && key(x['Utm Content'] || '') === contentKey)?.['Utm Content'] || '(content not provided)'; const campaignAgg = leadsByCampaign.get(ck);
    detailRows.push([l.account, joinSet(l.program), campaignName, contentName, ck ? 'Lead only / no matching spend row' : 'Lead only / campaign missing', 'INR', 0, 0, 0, 0, 0, l.count, l.workable, l.followups, l.calls, l.applications, l.registrations, joinSet(l.sources), joinSet(l.regions), joinSet(l.statuses), campaignAgg?.count || l.count, '']);
  }
  detailRows.sort((a, b) => b[6] - a[6] || String(a[2]).localeCompare(String(b[2])) || String(a[3]).localeCompare(String(b[3])));
  const campaignRows = [...new Set([...spendByCampaign.keys(), ...leadsByCampaign.keys()])].map(ck => { const s = spendByCampaign.get(ck); const l = leadsByCampaign.get(ck); const account = s?.account || l.account; const exact = [...leadsByCampaignContent.keys()].filter(k => k.startsWith(`${ck}||`) && spendByContent.has(k)).reduce((sum, k) => sum + leadsByCampaignContent.get(k).count, 0); return [account, l ? joinSet(l.program) : '', s?.campaign || [...leads].find(x => key(x['Utm Campaign'] || '') === ck)?.['Utm Campaign'] || '(UTM campaign not provided)', s?.currency || 'INR', s?.spend || 0, s?.impressions || 0, s?.clicks || 0, (s?.clicks || 0) / ((s?.impressions || 0) || 1), (s?.spend || 0) / ((s?.clicks || 0) || 1), l?.count || 0, exact, (l?.count || 0) - exact, l?.workable || 0, l?.followups || 0, l?.calls || 0, l?.applications || 0, l?.registrations || 0, s && l ? 'Campaign matched' : (s ? 'Spend only' : 'Lead only'), s ? joinSet(s.contents) : '', l ? joinSet(l.sources) : '']; }).sort((a, b) => b[4] - a[4] || String(a[2]).localeCompare(String(b[2])));
  const accountMap = new Map(); for (const [account, l] of leadsByAccount) { const row = accountMap.get(account) || [account, 0, 0, 0, 0, 0, 0]; row[4] = l.count; row[5] = l.workable; row[6] = l.followups; accountMap.set(account, row); } for (const s of spendByCampaign.values()) { const row = accountMap.get(s.account) || [s.account, 0, 0, 0, 0, 0, 0]; row[1] += s.spend; row[2] += s.impressions; row[3] += s.clicks; accountMap.set(s.account, row); }
  const totals = { spend: spend.reduce((a, r) => a + num(r['Cost']), 0), impressions: spend.reduce((a, r) => a + num(r['Impr.']), 0), clicks: spend.reduce((a, r) => a + num(r['Clicks']), 0), leads: leads.length, exactContentLeads: [...leadsByCampaignContent.entries()].filter(([k]) => spendByContent.has(k)).reduce((a, [, v]) => a + v.count, 0) };
  return { period, totals, accounts: [...accountMap.values()].sort((a, b) => b[1] - a[1]), campaignRows, detailRows };
}

async function buildWorkbook(model) {
  const wb = Workbook.create(); const sh = wb.worksheets.add('Campaign Report'); sh.showGridLines = false; sh.tabColor = '#008F52'; const navy = '#0B2342', green = '#008F52', line = '#D7DEE8';
  sh.getRange('A1:R1').merge(); sh.getRange('A1').values = [['Emeritus | Campaign Spend and Lead Report']]; sh.getRange('A1:R1').format = { font: { name: 'Arial', size: 16, bold: true, color: navy }, rowHeight: 30 };
  sh.getRange('A2:R2').merge(); sh.getRange('A2').values = [[`Reporting period: ${model.period} | One row per campaign. Spend is summed across every ad group; leads are summed from the matching UTM Campaign.`]]; sh.getRange('A2:R2').format = { font: { name: 'Arial', size: 10, italic: true, color: '#5C6B7A' }, rowHeight: 20 };
  sh.getRange('A4:F4').values = [['Total spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads']]; sh.getRange('A4:F4').format = { fill: green, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' }; sh.getRange('A5:F5').values = [[model.totals.spend, model.totals.impressions, model.totals.clicks, model.totals.clicks / (model.totals.impressions || 1), model.totals.spend / (model.totals.clicks || 1), model.totals.leads]]; sh.getRange('A5:F5').format = { fill: '#E7F7EF', font: { name: 'Arial', size: 13, bold: true, color: navy }, horizontalAlignment: 'center', borders: { preset: 'outside', style: 'thin', color: line } }; sh.getRange('A5').setNumberFormat('#,##0.00'); sh.getRange('B5:C5').setNumberFormat('#,##0'); sh.getRange('D5').setNumberFormat('0.00%'); sh.getRange('E5').setNumberFormat('#,##0.00'); sh.getRange('F5').setNumberFormat('#,##0');
  let row = 8; const accountHeaders = ['Account', 'Total spend', 'Impressions', 'Clicks', 'Leads', 'Workable leads', 'Follow-ups']; sh.getRange(`A${row}:G${row}`).values = [accountHeaders]; sh.getRange(`A${row}:G${row}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' }; sh.getRange(`A${row + 1}:G${row + model.accounts.length}`).values = model.accounts; sh.getRange(`A${row + 1}:G${row + model.accounts.length}`).format = { font: { name: 'Arial', size: 10, color: navy }, borders: { preset: 'all', style: 'thin', color: line } }; sh.getRange(`B${row + 1}:B${row + model.accounts.length}`).setNumberFormat('#,##0.00'); sh.getRange(`C${row + 1}:G${row + model.accounts.length}`).setNumberFormat('#,##0'); row += model.accounts.length + 3;
  const campaignHeaders = ['Account', 'Program', 'Campaign', 'Currency', 'Spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads', 'Workable leads', 'Follow-ups', 'Calls', 'Applications', 'Registrations', 'Mapping status', 'UTM sources']; const campaignRows = model.campaignRows.map(r => [r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[12], r[13], r[14], r[15], r[16], r[17], r[19]]); sh.getRange(`A${row}:Q${row}`).values = [campaignHeaders]; sh.getRange(`A${row}:Q${row}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center', wrapText: true }; const start = row + 1; row += campaignRows.length; sh.getRange(`A${start}:Q${row}`).values = campaignRows; sh.getRange(`A${start}:Q${row}`).format = { font: { name: 'Arial', size: 9, color: navy }, borders: { preset: 'all', style: 'thin', color: line } }; sh.getRange(`E${start}:E${row}`).setNumberFormat('#,##0.00'); sh.getRange(`F${start}:G${row}`).setNumberFormat('#,##0'); sh.getRange(`H${start}:H${row}`).setNumberFormat('0.00%'); sh.getRange(`I${start}:I${row}`).setNumberFormat('#,##0.00'); sh.getRange(`J${start}:O${row}`).setNumberFormat('#,##0');
  sh.tables.add(`A${start - 1}:Q${row}`, true, 'CampaignReport'); sh.freezePanes.freezeRows(start - 1); sh.freezePanes.freezeColumns(3); const widths = [20, 18, 46, 10, 14, 14, 12, 10, 12, 10, 14, 12, 10, 13, 14, 28, 18]; widths.forEach((w, i) => sh.getRangeByIndexes(0, i, row, 1).format.columnWidth = w); sh.getRange(`A1:Q${row}`).format.font.name = 'Arial'; sh.getRange(`A${start - 1}:Q${row}`).format.rowHeight = 22; wb.recalculate(); return wb;
}

const model = buildModel(await readSources()); await fs.mkdir(outputDir, { recursive: true }); const wb = await buildWorkbook(model); const out = await SpreadsheetFile.exportXlsx(wb); await out.save(path.join(outputDir, 'combined_marketing_report.xlsx')); const preview = await wb.render({ sheetName: 'Campaign Report', autoCrop: 'all', scale: 1, format: 'png' }); await fs.writeFile(path.join(outputDir, 'combined_marketing_report_preview.png'), new Uint8Array(await preview.arrayBuffer())); await fs.writeFile(path.join(outputDir, 'combined_marketing_report_model.json'), JSON.stringify(model, null, 2)); console.log(JSON.stringify({ output: path.join(outputDir, 'combined_marketing_report.xlsx'), campaigns: model.campaignRows.length, detailRows: model.detailRows.length, leads: model.totals.leads, spend: model.totals.spend, exactContentLeads: model.totals.exactContentLeads }));

