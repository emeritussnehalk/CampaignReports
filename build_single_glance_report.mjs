import fs from 'node:fs/promises';
import path from 'node:path';
import { SpreadsheetFile, Workbook } from '@oai/artifact-tool';

const root = process.cwd();
const outputDir = path.join(root, 'outputs');
const model = JSON.parse(await fs.readFile(path.join(outputDir, 'daily_campaign_report_model.json'), 'utf8'));
const funnelByKey = new Map(model.funnelRows.map(row => [`${row[0]}|${row[2]}`, row]));
const headers = ['Date', 'Account', 'Program', 'Campaign', 'Mapping status', 'Currency', 'Spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads created', 'Workable leads', 'Stage 1', 'Stage 2', 'Stage 3', 'Stage 4', 'Stage 5', 'Stage 6', 'Stage 7', 'Applications', 'Registrations', 'Confirmed', 'Webinar registered', 'Webinar attended', 'Avg calls', 'Avg follow-ups', 'Avg time to contact', 'Cost per lead', 'Cost per workable lead', 'Cost per application', 'Cost per registration', 'Lead status mix', 'UTM sources', 'Regions'];
const rows = model.performanceRows.map(performance => {
  const funnel = funnelByKey.get(`${performance[0]}|${performance[3]}`) || [];
  return [performance[0], performance[1], performance[2], performance[3], performance[4], performance[5], performance[6], performance[7], performance[8], performance[9], performance[10], performance[11], performance[12], ...(funnel.length ? funnel.slice(4, 11) : Array(7).fill(0)), performance[13], performance[14], performance[15], funnel[12] || 0, funnel[13] || 0, funnel[14] ?? null, funnel[15] ?? null, funnel[16] ?? null, performance[16], performance[17], performance[18], performance[19], funnel[17] || '', performance[20], funnel[18] || ''];
});

const wb = Workbook.create();
const sh = wb.worksheets.add('Daily Campaign Report');
sh.showGridLines = false; sh.tabColor = '#008F52';
const navy = '#0B2342', green = '#008F52', line = '#D7DEE8';
sh.getRange('A1:AI1').merge(); sh.getRange('A1').values = [['Emeritus | Daily Campaign Spend and Lead Report']]; sh.getRange('A1:AI1').format = { font: { name: 'Arial', size: 16, bold: true, color: navy }, rowHeight: 30 };
sh.getRange('A2:AI2').merge(); sh.getRange('A2').values = [[`Reporting period: ${model.period} | One row per day and campaign. Spend, conversion, stages, and operations are shown together.`]]; sh.getRange('A2:AI2').format = { font: { name: 'Arial', size: 10, italic: true, color: '#5C6B7A' }, rowHeight: 20 };
sh.getRange('A4:H4').values = [['Total spend', 'Impressions', 'Clicks', 'CTR', 'CPC', 'Leads', 'Workable leads', 'Registrations']]; sh.getRange('A4:H4').format = { fill: green, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center' }; sh.getRange('A5:H5').values = [[model.totals.spend, model.totals.impressions, model.totals.clicks, model.totals.clicks / (model.totals.impressions || 1), model.totals.spend / (model.totals.clicks || 1), model.totals.leads, model.totals.workable, model.totals.registrations]]; sh.getRange('A5:H5').format = { fill: '#E7F7EF', font: { name: 'Arial', size: 13, bold: true, color: navy }, horizontalAlignment: 'center', borders: { preset: 'outside', style: 'thin', color: line } }; sh.getRange('A5').setNumberFormat('#,##0.00'); sh.getRange('B5:C5').setNumberFormat('#,##0'); sh.getRange('D5').setNumberFormat('0.00%'); sh.getRange('E5').setNumberFormat('#,##0.00'); sh.getRange('F5:H5').setNumberFormat('#,##0');
const start = 8; const end = start + rows.length; sh.getRange(`A${start}:AI${start}`).values = [headers]; sh.getRange(`A${start}:AI${start}`).format = { fill: navy, font: { name: 'Arial', size: 10, bold: true, color: '#FFFFFF' }, horizontalAlignment: 'center', wrapText: true }; sh.getRange(`A${start + 1}:AI${end}`).values = rows; sh.getRange(`A${start + 1}:AI${end}`).format = { font: { name: 'Arial', size: 9, color: navy }, borders: { preset: 'all', style: 'thin', color: line } };
sh.getRange(`G${start + 1}:G${end}`).setNumberFormat('#,##0.00'); sh.getRange(`H${start + 1}:I${end}`).setNumberFormat('#,##0'); sh.getRange(`J${start + 1}:J${end}`).setNumberFormat('0.00%'); sh.getRange(`K${start + 1}:K${end}`).setNumberFormat('#,##0.00'); sh.getRange(`L${start + 1}:Y${end}`).setNumberFormat('#,##0'); sh.getRange(`Z${start + 1}:AB${end}`).setNumberFormat('0.00'); sh.getRange(`AC${start + 1}:AF${end}`).setNumberFormat('#,##0.00');
sh.tables.add(`A${start}:AI${end}`, true, 'DailyCampaignGlance'); sh.freezePanes.freezeRows(start); sh.freezePanes.freezeColumns(4);
const widths = [13,20,18,44,18,10,13,14,12,10,12,13,14,10,10,10,10,10,10,10,12,13,11,15,15,11,13,16,14,20,17,17,42,18,16]; widths.forEach((width,index) => sh.getRangeByIndexes(0,index,end,1).format.columnWidth = width); sh.getRange(`A1:AI${end}`).format.font.name = 'Arial'; sh.getRange(`A${start}:AI${end}`).format.rowHeight = 22;
wb.recalculate(); const output = await SpreadsheetFile.exportXlsx(wb); await output.save(path.join(outputDir, 'daily_campaign_report.xlsx')); const preview = await wb.render({ sheetName: 'Daily Campaign Report', autoCrop: 'all', scale: 1, format: 'png' }); await fs.writeFile(path.join(outputDir, 'daily_campaign_report_preview.png'), new Uint8Array(await preview.arrayBuffer()));
console.log(JSON.stringify({ rows: rows.length, spend: model.totals.spend, output: path.join(outputDir, 'daily_campaign_report.xlsx') }));
