import fs from 'node:fs/promises';
import path from 'node:path';
import { SpreadsheetFile, Workbook } from '@oai/artifact-tool';

const root = process.cwd();
const sampleDir = path.join(root, 'Sample Files');
const outputDir = path.join(root, 'outputs');
const num = v => { const n = Number(String(v ?? '').replace(/^"|"$/g, '').replace(/,/g, '').trim()); return Number.isFinite(n) ? n : 0; };
const norm = v => String(v ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const key = v => norm(v).replace(/[^a-z0-9]+/g, '');
const dateFromLead = value => { const m = String(value ?? '').match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/); return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : 'Date not provided'; };
const accountFromProgram = value => ({ 'vit-mba': 'VIT - Online MBA', 'vit-data science': 'VIT - Online MS.c.DS', 'vit-mca': 'VIT - Online MCA' }[norm(value)] || 'Unmapped account');
const safeDivide = (numerator, denominator) => denominator ? numerator / denominator : null;
const setText = set => [...set].filter(Boolean).join(', ');
const statusText = counter => [...counter.entries()].sort((a, b) => b[1] - a[1]).map(([name, count]) => `${name} (${count})`).join('; ');

function parseHtmlTable(text) {
  const table = text.match(/<table[\s\S]*?<\/table>/i)?.[0] || text;
  return [...table.matchAll(/<tr[\s\S]*?<\/tr>/gi)].map(row => [...row[0].matchAll(/<t[dh][^>]*>([\s\S]*?)<\/t[dh]>/gi)].map(cell => cell[1].replace(/<br\s*\/?>(?=.)/gi, ' ').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim()));
}

async function readSources() {
  const files = await fs.readdir(sampleDir);
  const csvName = files.find(name => name.toLowerCase().endsWith('.csv'));
  const xlsName = files.find(name => name.toLowerCase().endsWith('.xls'));
  const csvText = (await fs.readFile(path.join(sampleDir, csvName))).toString('utf16le').replace(/^\uFEFF/, '');
  const csvRows = csvText.split(/\r?\n/).filter(Boolean).map(line => line.split('\t'));
  const campaignHeaderIndex = csvRows.findIndex(row => row.some(cell => norm(cell) === 'campaign'));
  const campaignHeaders = csvRows[campaignHeaderIndex];
  const spendRows = csvRows.slice(campaignHeaderIndex + 1).filter(row => row.length > 1).map(row => Object.fromEntries(campaignHeaders.map((header, index) => [header, row[index] ?? ''])));
  const leadRows = parseHtmlTable((await fs.readFile(path.join(sampleDir, xlsName))).toString('utf8'));
  const leadHeaderIndex = leadRows.findIndex(row => row.some(cell => norm(cell) === 'utm campaign'));
  const leadHeaders = leadRows[leadHeaderIndex];
  const leads = leadRows.slice(leadHeaderIndex + 1).filter(row => row.length > 1).map(row => Object.fromEntries(leadHeaders.map((header, index) => [header, row[index] ?? ''])));
  return { spendRows, leads, period: csvRows[1]?.[0] || '' };
}

function emptyLeadGroup(account) {
  return { account, count: 0, workable: 0, applications: 0, registrations: 0, confirmed: 0, webinarRegistered: 0, webinarAttended: 0, followups: 0, calls: 0, contactTotal: 0, contactCount: 0, stages: Array(7).fill(0), programs: new Set(), sources: new Set(), regions: new Set(), statuses: new Map() };
}

function addLead(group, lead) {
  group.count += 1; group.workable += num(lead['Is Workable']); group.applications += num(lead['Application Submit']); group.registrations += num(lead['Registration']); group.confirmed += num(lead['Confirmed']); group.webinarRegistered += num(lead['Is Registered for Webinar']); group.webinarAttended += num(lead['Has Attended Webinar']); group.followups += num(lead['Number of Follow-ups']); group.calls += num(lead['Total Calls Attempted']);
  const contact = Number(String(lead['Time Taken to Contact'] ?? '').trim()); if (Number.isFinite(contact)) { group.contactTotal += contact; group.contactCount += 1; }
  for (let i = 1; i <= 7; i++) if (String(lead[`Lead Stage ${i}`] ?? '').trim()) group.stages[i - 1] += 1;
  if (lead['Program: Program Abbreviation']) group.programs.add(lead['Program: Program Abbreviation']); if (lead['Utm Source']) group.sources.add(lead['Utm Source']); if (lead['Region']) group.regions.add(lead['Region']); const status = String(lead['Lead Status'] ?? '').trim(); if (status) group.statuses.set(status, (group.statuses.get(status) || 0) + 1);
}

function buildModel({ spendRows, leads, period }) {
  const spendMap = new Map(); const leadMap = new Map(); const accounts = new Map();
  for (const spend of spendRows) {
    const date = String(spend['Day'] || 'Date not provided').trim(); const campaign = String(spend['Campaign'] || 'Unnamed campaign').trim(); const groupKey = `${date}|${key(campaign)}`;
    const group = spendMap.get(groupKey) || { date, account: spend['Account name'] || 'Unmapped account', campaign, currency: spend['Currency code'] || 'INR', spend: 0, impressions: 0, clicks: 0 };
    group.spend += num(spend['Cost']); group.impressions += num(spend['Impr.']); group.clicks += num(spend['Clicks']); spendMap.set(groupKey, group);
  }
  for (const lead of leads) {
    const date = dateFromLead(lead['Original Lead Created Date/Time']); const campaign = String(lead['Utm Campaign'] || '(UTM campaign not provided)').trim(); const groupKey = `${date}|${key(campaign)}`; const account = accountFromProgram(lead['Program: Program Abbreviation']); const group = leadMap.get(groupKey) || emptyLeadGroup(account); addLead(group, lead); leadMap.set(groupKey, group);
  }
  const performanceRows = []; const funnelRows = [];
  for (const groupKey of new Set([...spendMap.keys(), ...leadMap.keys()])) {
    const spend = spendMap.get(groupKey); const lead = leadMap.get(groupKey); const [date] = groupKey.split('|'); const campaign = spend?.campaign || [...leads].find(item => `${dateFromLead(item['Original Lead Created Date/Time'])}|${key(item['Utm Campaign'] || '(UTM campaign not provided)')}` === groupKey)?.['Utm Campaign'] || '(UTM campaign not provided)';
    const account = spend?.account || lead?.account || 'Unmapped account'; const totalSpend = spend?.spend || 0; const impressions = spend?.impressions || 0; const clicks = spend?.clicks || 0; const leadCount = lead?.count || 0; const status = spend && lead ? 'Campaign matched' : spend ? 'Spend only' : 'Lead only';
    performanceRows.push([date, account, lead ? setText(lead.programs) : '', campaign, status, spend?.currency || 'INR', totalSpend, impressions, clicks, safeDivide(clicks, impressions), safeDivide(totalSpend, clicks), leadCount, lead?.workable || 0, lead?.applications || 0, lead?.registrations || 0, lead?.confirmed || 0, safeDivide(totalSpend, leadCount), safeDivide(totalSpend, lead?.workable || 0), safeDivide(totalSpend, lead?.applications || 0), safeDivide(totalSpend, lead?.registrations || 0), lead ? setText(lead.sources) : '']);
    funnelRows.push([date, account, campaign, leadCount, ...(lead?.stages || Array(7).fill(0)), lead?.workable || 0, lead?.webinarRegistered || 0, lead?.webinarAttended || 0, safeDivide(lead?.calls || 0, leadCount), safeDivide(lead?.followups || 0, leadCount), lead?.contactCount ? lead.contactTotal / lead.contactCount : null, lead ? statusText(lead.statuses) : '', lead ? setText(lead.regions) : '']);
  }
  performanceRows.sort((a, b) => String(a[0]).localeCompare(String(b[0])) || b[6] - a[6] || String(a[3]).localeCompare(String(b[3]))); funnelRows.sort((a, b) => String(a[0]).localeCompare(String(b[0])) || String(a[2]).localeCompare(String(b[2])));
  for (const row of performanceRows) { const account = accounts.get(row[1]) || [row[1], 0, 0, 0, 0, 0, 0]; account[1] += row[6]; account[2] += row[7]; account[3] += row[8]; account[4] += row[11]; account[5] += row[12]; account[6] += row[13]; accounts.set(row[1], account); }
  return { period, performanceRows, funnelRows, accounts: [...accounts.values()].sort((a, b) => b[1] - a[1]), totals: { spend: spendRows.reduce((sum, row) => sum + num(row['Cost']), 0), impressions: spendRows.reduce((sum, row) => sum + num(row['Impr.']), 0), clicks: spendRows.reduce((sum, row) => sum + num(row['Clicks']), 0), leads: leads.length, workable: leads.reduce((sum, row) => sum + num(row['Is Workable']), 0), applications: leads.reduce((sum, row) => sum + num(row['Application Submit']), 0), registrations: leads.reduce((sum, row) => sum + num(row['Registration']), 0) } };
}

async function buildWorkbook(model) {
  const wb = Workbook.create(); const sh = wb.worksheets.add('Daily Campaign Report'); sh.showGridLines = false; sh.tabColor = '#008F52'; const navy = '#0B2342', green = '#008F52', line = '#D7DEE8';
  sh.getRange('A1:U1').merge(); sh.getRange('A1').values = [['Emeritus | Daily Campaign Spend and Lead Report']]; sh.getRange('A1:U1').format = { font: { name: 'Arial', size: 16, bold: true, color: navy }, rowHeight: 30 };
  sh.getRange('A2:U2').merge(); sh.getRange('A2').values = [[`Reporting period: ${model.period} | Daily bucket: spend Day and lead Original Lead Created Date/Time | One row per date and campaign`]]; sh.getRange('A2:U2').format = { font: { name: 'Arial', size: 10, italic: true, color: '#5C6B7A' }, rowHeight: 20 };
  sh.getRange('A4:H4').values = [['Total spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads', 'Workable leads', 'Registrations']]; sh.getRange('A4:H4').format = { fill: green, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' }; sh.getRange('A5:H5').values = [[model.totals.spend, model.totals.impressions, model.totals.clicks, safeDivide(model.totals.clicks, model.totals.impressions), safeDivide(model.totals.spend, model.totals.clicks), model.totals.leads, model.totals.workable, model.totals.registrations]]; sh.getRange('A5:H5').format = { fill: '#E7F7EF', font: { name: 'Arial', size: 13, bold: true, color: navy }, horizontalAlignment: 'center', borders: { preset: 'outside', style: 'thin', color: line } }; sh.getRange('A5').setNumberFormat('#,##0.00'); sh.getRange('B5:C5').setNumberFormat('#,##0'); sh.getRange('D5').setNumberFormat('0.00%'); sh.getRange('E5').setNumberFormat('#,##0.00'); sh.getRange('F5:H5').setNumberFormat('#,##0');
  let row = 8; const accountHeaders = ['Account', 'Spend', 'Impressions', 'Clicks', 'Leads', 'Workable leads', 'Applications']; sh.getRange(`A${row}:G${row}`).values = [accountHeaders]; sh.getRange(`A${row}:G${row}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' }; sh.getRange(`A${row + 1}:G${row + model.accounts.length}`).values = model.accounts; sh.getRange(`A${row + 1}:G${row + model.accounts.length}`).format = { font: { name: 'Arial', size: 10, color: navy }, borders: { preset: 'all', style: 'thin', color: line } }; sh.getRange(`B${row + 1}:B${row + model.accounts.length}`).setNumberFormat('#,##0.00'); sh.getRange(`C${row + 1}:G${row + model.accounts.length}`).setNumberFormat('#,##0');
  row += model.accounts.length + 3; const performanceHeaders = ['Date', 'Account', 'Program', 'Campaign', 'Mapping status', 'Currency', 'Spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads created', 'Workable leads', 'Applications', 'Registrations', 'Confirmed', 'Cost per lead', 'Cost per workable lead', 'Cost per application', 'Cost per registration', 'UTM sources']; sh.getRange(`A${row}:U${row}`).values = [performanceHeaders]; sh.getRange(`A${row}:U${row}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center', wrapText: true }; const performanceStart = row + 1; row += model.performanceRows.length; sh.getRange(`A${performanceStart}:U${row}`).values = model.performanceRows; sh.getRange(`A${performanceStart}:U${row}`).format = { font: { name: 'Arial', size: 9, color: navy }, borders: { preset: 'all', style: 'thin', color: line } }; sh.getRange(`G${performanceStart}:G${row}`).setNumberFormat('#,##0.00'); sh.getRange(`H${performanceStart}:I${row}`).setNumberFormat('#,##0'); sh.getRange(`J${performanceStart}:J${row}`).setNumberFormat('0.00%'); sh.getRange(`K${performanceStart}:K${row}`).setNumberFormat('#,##0.00'); sh.getRange(`L${performanceStart}:P${row}`).setNumberFormat('#,##0'); sh.getRange(`Q${performanceStart}:T${row}`).setNumberFormat('#,##0.00');
  row += 3; const funnelHeaders = ['Date', 'Account', 'Campaign', 'Leads created', 'Stage 1', 'Stage 2', 'Stage 3', 'Stage 4', 'Stage 5', 'Stage 6', 'Stage 7', 'Workable leads', 'Webinar registered', 'Webinar attended', 'Avg calls', 'Avg follow-ups', 'Avg time to contact', 'Lead status mix', 'Regions']; sh.getRange(`A${row}:S${row}`).values = [funnelHeaders]; sh.getRange(`A${row}:S${row}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center', wrapText: true }; const funnelStart = row + 1; row += model.funnelRows.length; sh.getRange(`A${funnelStart}:S${row}`).values = model.funnelRows; sh.getRange(`A${funnelStart}:S${row}`).format = { font: { name: 'Arial', size: 9, color: navy }, borders: { preset: 'all', style: 'thin', color: line } }; sh.getRange(`D${funnelStart}:N${row}`).setNumberFormat('#,##0'); sh.getRange(`O${funnelStart}:Q${row}`).setNumberFormat('0.00');
  sh.tables.add(`A${performanceStart - 1}:U${performanceStart + model.performanceRows.length - 1}`, true, 'DailyCampaignPerformance'); sh.freezePanes.freezeRows(performanceStart - 1); sh.freezePanes.freezeColumns(4); const widths = [13, 20, 18, 44, 18, 10, 13, 14, 12, 10, 12, 13, 14, 12, 13, 12, 14, 20, 17, 17, 18]; widths.forEach((width, index) => sh.getRangeByIndexes(0, index, row, 1).format.columnWidth = width); sh.getRange(`A1:U${row}`).format.font.name = 'Arial'; sh.getRange(`A${performanceStart - 1}:U${row}`).format.rowHeight = 22; wb.recalculate(); return wb;
}

const model = buildModel(await readSources()); await fs.mkdir(outputDir, { recursive: true }); const wb = await buildWorkbook(model); const xlsx = await SpreadsheetFile.exportXlsx(wb); await xlsx.save(path.join(outputDir, 'daily_campaign_report.xlsx')); const preview = await wb.render({ sheetName: 'Daily Campaign Report', autoCrop: 'all', scale: 1, format: 'png' }); await fs.writeFile(path.join(outputDir, 'daily_campaign_report_preview.png'), new Uint8Array(await preview.arrayBuffer())); await fs.writeFile(path.join(outputDir, 'daily_campaign_report_model.json'), JSON.stringify(model, null, 2)); console.log(JSON.stringify({ performanceRows: model.performanceRows.length, funnelRows: model.funnelRows.length, totals: model.totals }));
