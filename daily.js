const $ = id => document.getElementById(id);
const canonicalHeaders = ['Date','Account','Program','Campaign','Mapping status','Currency','Spend','Impressions','Clicks','CTR','CPC','Unique leads created','Workable leads','Reached Stage 1','Reached Stage 2','Reached Stage 3','Reached Stage 4','Reached Stage 5','Reached Stage 6','Reached Stage 7','Applications','Registrations','Confirmed','Webinar registered','Webinar attended','Avg calls','Avg follow-ups','Avg time to contact','Cost per lead','Cost per workable lead','Cost per application','Cost per registration','Lead status mix','UTM sources','Regions','Lead records (raw)','Duplicate lead records'];
const reportColumnOrder = [0,1,2,3,4,6,5,7,8,9,10,11,35,36,12,20,21,22,28,29,30,31,13,14,15,16,17,18,19,23,24,25,26,27,32,33,34];
const performanceHeaders = reportColumnOrder.map(index => canonicalHeaders[index]);
const funnelHeaders = ['Date','Account','Campaign','Leads created','Stage 1','Stage 2','Stage 3','Stage 4','Stage 5','Stage 6','Stage 7','Workable leads','Webinar registered','Webinar attended','Avg calls','Avg follow-ups','Avg time to contact','Lead status mix','Regions'];
let latestModel = null;
let allRows = [];
let drilldown = null;
let reportPage = 1;
const multiFilterOptions = { accountFilter:[], programFilter:[], mappingFilter:[] };
const multiFilterValues = { accountFilter:new Set(), programFilter:new Set(), mappingFilter:new Set() };
const AGING_THRESHOLD_DAYS = 3;
const norm = value => String(value ?? '').trim().toLowerCase().replace(/\s+/g, ' ');
const key = value => norm(value).replace(/[^a-z0-9]+/g, '');
const num = value => { const parsed = Number(String(value ?? '').replace(/^"|"$/g, '').replace(/,/g, '').trim()); return Number.isFinite(parsed) ? parsed : 0; };
const safeDivide = (numerator, denominator) => denominator ? numerator / denominator : null;
const valueFrom = (record, fields) => { for (const field of fields) if (record[field] !== undefined && String(record[field]).trim() !== '') return record[field]; return ''; };
const canonicalProgram = value => ({ 'vit-mba':'VIT-MBA', 'vit-mca':'VIT-MCA', 'vit-msds':'VIT-Data Science', 'vit-data science':'VIT-Data Science' }[norm(value)] || String(value ?? '').trim());
const programFromLead = lead => canonicalProgram(valueFrom(lead, ['Program: Program Abbreviation','Program Name']));
const accountFromProgram = value => ({ 'vit-mba':'VIT - Online MBA', 'vit-data science':'VIT - Online MS.c.DS', 'vit-msds':'VIT - Online MS.c.DS', 'vit-mca':'VIT - Online MCA' }[norm(value)] || 'Unmapped account');
const isIsoDate = value => /^\d{4}-\d{2}-\d{2}$/.test(String(value ?? ''));
const dateToLocal = value => isIsoDate(value) ? new Date(`${value}T00:00:00`) : null;
const isoDate = value => `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2,'0')}-${String(value.getDate()).padStart(2,'0')}`;
function normalizeDate(value) {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return value.toISOString().slice(0,10);
  const text = String(value ?? '').trim();
  if (!text) return 'Date not provided';
  const isoMatch = text.match(/^(\d{4}-\d{2}-\d{2})/);
  if (isoMatch) return isoMatch[1];
  const dayFirstMatch = text.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (dayFirstMatch) return `${dayFirstMatch[3]}-${dayFirstMatch[2].padStart(2,'0')}-${dayFirstMatch[1].padStart(2,'0')}`;
  const serial = Number(text);
  if (Number.isFinite(serial) && serial > 0 && serial < 100000) return new Date(Date.UTC(1899,11,30) + Math.floor(serial) * 86400000).toISOString().slice(0,10);
  const parsed = new Date(text);
  return Number.isNaN(parsed.getTime()) ? 'Date not provided' : parsed.toISOString().slice(0,10);
}
const dateFromLead = value => normalizeDate(value);
const dateFromSpend = value => normalizeDate(value);
const textFromSet = set => [...set].filter(Boolean).join(', ');
const escapeXml = value => String(value ?? '').replace(/[&<>"']/g, char => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&apos;'}[char]));

function parseDelimited(text, delimiter) {
  return text.split(/\r?\n/).filter(Boolean).map(line => {
    const cells = []; let cell = ''; let quoted = false;
    for (let index = 0; index < line.length; index++) {
      const char = line[index];
      if (char === '"') { if (quoted && line[index + 1] === '"') { cell += '"'; index++; } else quoted = !quoted; }
      else if (char === delimiter && !quoted) { cells.push(cell); cell = ''; } else cell += char;
    }
    cells.push(cell); return cells;
  });
}

async function textFromFile(file) {
  const buffer = await file.arrayBuffer(); const bytes = new Uint8Array(buffer);
  const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8';
  return new TextDecoder(encoding).decode(buffer).replace(/^\uFEFF/, '');
}

async function parseFile(file) {
  if (file.name.toLowerCase().endsWith('.xlsx') && window.XLSX) {
    const workbook = XLSX.read(await file.arrayBuffer(), { type:'array' });
    return XLSX.utils.sheet_to_json(workbook.Sheets[workbook.SheetNames[0]], { header:1, defval:'' });
  }
  const text = await textFromFile(file);
  if (file.name.toLowerCase().endsWith('.xls') || text.includes('<table')) {
    const table = new DOMParser().parseFromString(text, 'text/html').querySelector('table');
    return [...(table?.querySelectorAll('tr') || [])].map(row => [...row.querySelectorAll('th,td')].map(cell => cell.textContent.trim()));
  }
  const lines = text.split(/\r?\n/);
  return parseDelimited(text, lines.find(line => line.includes('\t')) ? '\t' : ',');
}

function newLeadGroup(account) {
  return { account, count:0, rawRecords:0, workable:0, applications:0, registrations:0, confirmed:0, webinarRegistered:0, webinarAttended:0, calls:0, followups:0, contactTotal:0, contactCount:0, stages:Array(7).fill(0), latestStages:Array(7).fill(0), programs:new Set(), sources:new Set(), regions:new Set(), statuses:new Map(), leadStates:new Map() };
}

function addUniqueFlag(group, state, stateKey, groupKey, value) {
  if (num(value) > 0 && !state[stateKey]) { state[stateKey] = true; group[groupKey]++; }
}

function addLead(group, lead) {
  group.rawRecords++;
  const referenceNumber = String(lead['Reference Number'] ?? '').trim();
  const leadKey = referenceNumber ? `reference:${referenceNumber}` : `raw-record:${group.rawRecords}`;
  let state = group.leadStates.get(leadKey);
  if (!state) {
    state = { workable:false, applications:false, registrations:false, confirmed:false, webinarRegistered:false, webinarAttended:false, calls:0, followups:0, contactTime:null, stages:Array(7).fill(false), latestStage:0, status:'' };
    group.leadStates.set(leadKey, state); group.count++;
  }
  addUniqueFlag(group, state, 'workable', 'workable', lead['Is Workable']);
  addUniqueFlag(group, state, 'applications', 'applications', lead['Application Submit']);
  addUniqueFlag(group, state, 'registrations', 'registrations', lead['Registration']);
  addUniqueFlag(group, state, 'confirmed', 'confirmed', lead['Confirmed']);
  addUniqueFlag(group, state, 'webinarRegistered', 'webinarRegistered', lead['Is Registered for Webinar']);
  addUniqueFlag(group, state, 'webinarAttended', 'webinarAttended', lead['Has Attended Webinar']);
  const calls = num(lead['Total Calls Attempted']); if (calls > state.calls) { group.calls += calls - state.calls; state.calls = calls; }
  const followups = num(lead['Number of Follow-ups']); if (followups > state.followups) { group.followups += followups - state.followups; state.followups = followups; }
  const contactText = String(lead['Time Taken to Contact'] ?? '').trim(); const contactTime = Number(contactText);
  if (contactText && Number.isFinite(contactTime) && (state.contactTime === null || contactTime < state.contactTime)) { if (state.contactTime === null) group.contactCount++; else group.contactTotal -= state.contactTime; group.contactTotal += contactTime; state.contactTime = contactTime; }
  let latestStage = 0;
  for (let stage = 1; stage <= 7; stage++) if (String(lead[`Lead Stage ${stage}`] ?? '').trim()) { if (!state.stages[stage - 1]) { state.stages[stage - 1] = true; group.stages[stage - 1]++; } latestStage = stage; }
  if (latestStage > state.latestStage) { if (state.latestStage) group.latestStages[state.latestStage - 1]--; group.latestStages[latestStage - 1]++; state.latestStage = latestStage; }
  const program = programFromLead(lead); if (program) group.programs.add(program); if (lead['Utm Source']) group.sources.add(lead['Utm Source']); if (lead['Region']) group.regions.add(lead['Region']); const status = String(lead['Lead Status'] ?? '').trim(); if (status && !state.status) { state.status = status; group.statuses.set(status, (group.statuses.get(status) || 0) + 1); }
}

function makeModel(spendRows, leadRows) {
  const spendHeaderIndex = spendRows.findIndex(row => row.some(cell => norm(cell) === 'campaign'));
  const leadHeaderIndex = leadRows.findIndex(row => row.some(cell => norm(cell) === 'utm campaign'));
  if (spendHeaderIndex < 0 || leadHeaderIndex < 0) throw new Error('Required campaign or lead headers were not found.');
  const spendHeaders = spendRows[spendHeaderIndex]; const spendData = spendRows.slice(spendHeaderIndex + 1).filter(row => row.length > 1).map(row => Object.fromEntries(spendHeaders.map((header, index) => [header, row[index] ?? ''])));
  const leadHeaders = leadRows[leadHeaderIndex]; const leads = leadRows.slice(leadHeaderIndex + 1).filter(row => row.length > 1).map(row => Object.fromEntries(leadHeaders.map((header, index) => [header, row[index] ?? ''])));
  const spendMap = new Map(); const leadMap = new Map(); const leadAgingMap = new Map(); const spendRecords = []; const salesLeadMap = new Map();
  for (const spend of spendData) {
    const date = dateFromSpend(spend['Day']); const campaign = String(spend['Campaign'] || 'Unnamed campaign').trim(); const groupKey = `${date}|${key(campaign)}`;
    const program = canonicalProgram(spend['Program']); const account = String(spend['Account name'] || accountFromProgram(program)).trim(); const platform = String(spend['Platform'] || '').trim(); const agency = String(spend['Agency'] || '').trim(); const adGroup = String(spend['Ad group'] || '').trim();
    spendRecords.push({ groupKey, date, campaign, account, program, platform, agency, adGroup, currency:spend['Currency code'] || 'INR', spend:num(spend['Cost']), impressions:num(spend['Impr.']), clicks:num(spend['Clicks']) });
    const group = spendMap.get(groupKey) || { date, account, program, campaign, currency:spend['Currency code'] || 'INR', spend:0, impressions:0, clicks:0 };
    group.spend += num(spend['Cost']); group.impressions += num(spend['Impr.']); group.clicks += num(spend['Clicks']); spendMap.set(groupKey, group);
  }
  for (const [leadIndex, lead] of leads.entries()) {
    const date = dateFromLead(lead['Original Lead Created Date/Time']); const campaign = String(lead['Utm Campaign'] || '(UTM campaign not provided)').trim(); const groupKey = `${date}|${key(campaign)}`;
    const program = String(programFromLead(lead) || '').trim(); const account = accountFromProgram(program); const group = leadMap.get(groupKey) || newLeadGroup(account); addLead(group, lead); leadMap.set(groupKey, group);
    const referenceNumber = String(lead['Reference Number'] ?? '').trim(); const identity = referenceNumber ? `reference:${referenceNumber}` : `raw:${leadIndex}`; const agingKey = `${groupKey}|${identity}`;
    const aging = leadAgingMap.get(agingKey) || { groupKey, date, campaign, account, calls:0, followups:0, hasContact:false, latestStage:0 };
    aging.calls = Math.max(aging.calls, num(lead['Total Calls Attempted'])); aging.followups = Math.max(aging.followups, num(lead['Number of Follow-ups'])); aging.hasContact ||= aging.calls > 0 || Boolean(String(lead['Time Taken to Contact'] ?? '').trim());
    for (let stage = 1; stage <= 7; stage++) if (String(lead[`Lead Stage ${stage}`] ?? '').trim()) aging.latestStage = Math.max(aging.latestStage, stage);
    leadAgingMap.set(agingKey, aging);
    const salesLead = salesLeadMap.get(agingKey) || { groupKey, date, campaign, account, program, platform:String(lead['Platform'] || '').trim(), agency:String(lead['Utm Agency'] || '').trim(), owner:String(valueFrom(lead,['Lead Owner','First Assigned R.O','First Assigned S.P']) || '').trim(), regionalOffice:String(lead['Regional Office'] || '').trim(), region:String(lead['Region'] || '').trim(), source:String(lead['Utm Source'] || '').trim(), content:String(lead['Utm Content'] || '').trim(), placement:String(lead['Utm Placement'] || '').trim(), status:String(lead['Lead Status'] || '').trim(), subStatus:String(lead['Lead Sub-Status'] || '').trim(), admissionStatus:String(lead['Converted Account: Admission Status'] || '').trim(), documentStatus:String(lead['Converted Account: Document Status'] || '').trim(), paymentStatus:String(lead['Converted Account: Admission Payment Status'] || '').trim(), churned:norm(lead['Churned or Not']) === 'churned', workable:false, application:false, registered:false, confirmed:false, calls:0, followups:0, firstWorkableDate:'', registrationDate:'', latestStage:0 };
    salesLead.workable ||= num(lead['Is Workable']) > 0; salesLead.application ||= num(lead['Application Submit']) > 0; salesLead.registered ||= num(lead['Registration']) > 0; salesLead.confirmed ||= num(lead['Confirmed']) > 0; salesLead.calls = Math.max(salesLead.calls, num(lead['Total Calls Attempted'])); salesLead.followups = Math.max(salesLead.followups, num(lead['Number of Follow-ups'])); salesLead.firstWorkableDate ||= dateFromLead(lead['First Workble Date/Time']); salesLead.registrationDate ||= dateFromLead(lead['Registration Date']);
    for (let stage = 1; stage <= 7; stage++) if (String(lead[`Lead Stage ${stage}`] ?? '').trim()) salesLead.latestStage = Math.max(salesLead.latestStage, stage);
    salesLeadMap.set(agingKey, salesLead);
  }
  const performanceRows = []; const funnelRows = [];
  for (const groupKey of new Set([...spendMap.keys(), ...leadMap.keys()])) {
    const spend = spendMap.get(groupKey); const lead = leadMap.get(groupKey); const [date] = groupKey.split('|'); const campaign = spend?.campaign || [...leads].find(item => `${dateFromLead(item['Original Lead Created Date/Time'])}|${key(item['Utm Campaign'] || '(UTM campaign not provided)')}` === groupKey)?.['Utm Campaign'] || '(UTM campaign not provided)'; const spendValue = spend?.spend || 0; const impressions = spend?.impressions || 0; const clicks = spend?.clicks || 0; const leadCount = lead?.count || 0; const mapping = spend && lead ? 'Campaign matched' : spend ? 'Spend only' : 'Lead only';
    performanceRows.push([date, spend?.account || lead?.account || 'Unmapped account', lead ? textFromSet(lead.programs) : spend?.program || '', campaign, mapping, spend?.currency || 'INR', spendValue, impressions, clicks, safeDivide(clicks, impressions), safeDivide(spendValue, clicks), leadCount, lead?.workable || 0, lead?.applications || 0, lead?.registrations || 0, lead?.confirmed || 0, safeDivide(spendValue, leadCount), safeDivide(spendValue, lead?.workable || 0), safeDivide(spendValue, lead?.applications || 0), safeDivide(spendValue, lead?.registrations || 0), lead ? textFromSet(lead.sources) : '', lead?.rawRecords || 0, Math.max(0, (lead?.rawRecords || 0) - leadCount)]);
    const statusMix = lead ? [...lead.statuses.entries()].sort((a,b)=>b[1]-a[1]).map(([status,count]) => `${status} (${count})`).join('; ') : '';
    funnelRows.push([date, spend?.account || lead?.account || 'Unmapped account', campaign, leadCount, ...(lead?.stages || Array(7).fill(0)), lead?.workable || 0, lead?.webinarRegistered || 0, lead?.webinarAttended || 0, safeDivide(lead?.calls || 0, leadCount), safeDivide(lead?.followups || 0, leadCount), lead?.contactCount ? lead.contactTotal / lead.contactCount : null, statusMix, lead ? textFromSet(lead.regions) : '', ...(lead?.latestStages || Array(7).fill(0))]);
  }
  performanceRows.sort((a,b)=>String(a[0]).localeCompare(String(b[0])) || b[6]-a[6] || String(a[3]).localeCompare(String(b[3]))); funnelRows.sort((a,b)=>String(a[0]).localeCompare(String(b[0])) || String(a[2]).localeCompare(String(b[2])));
  const referenceDates = [...spendData.map(row => dateFromSpend(row['Day'])), ...leads.map(lead => dateFromLead(lead['Original Lead Created Date/Time']))].filter(isIsoDate).sort(); const agingReferenceDate = referenceDates.at(-1) || '';
  const agingRows = [...leadAgingMap.values()].map(aging => { const ageDays = agingReferenceDate && isIsoDate(aging.date) ? Math.max(0, Math.floor((dateToLocal(agingReferenceDate) - dateToLocal(aging.date)) / 86400000)) : 0; return { ...aging, ageDays, firstContactPending:ageDays >= AGING_THRESHOLD_DAYS && !aging.hasContact, followupPending:ageDays >= AGING_THRESHOLD_DAYS && aging.hasContact && aging.followups === 0, stageMovementPending:ageDays >= AGING_THRESHOLD_DAYS && aging.latestStage <= 1 }; });
  const uniqueLeadCount = new Set(leads.map((lead,index) => { const reference = String(lead['Reference Number'] ?? '').trim(); return reference ? `reference:${reference}` : `raw:${index}`; })).size;
  const totals = { spend:spendData.reduce((sum,row)=>sum+num(row['Cost']),0), impressions:spendData.reduce((sum,row)=>sum+num(row['Impr.']),0), clicks:spendData.reduce((sum,row)=>sum+num(row['Clicks']),0), leads:performanceRows.reduce((sum,row)=>sum + num(row[11]),0), rawLeadRecords:performanceRows.reduce((sum,row)=>sum + num(row[21]),0), duplicateLeadRecords:performanceRows.reduce((sum,row)=>sum + num(row[22]),0), workable:performanceRows.reduce((sum,row)=>sum + num(row[12]),0), registrations:performanceRows.reduce((sum,row)=>sum + num(row[14]),0) };
  return { performanceRows, funnelRows, totals, spendRowCount:spendData.length, leadRowCount:leads.length, uniqueLeadCount, duplicateLeadCount:Math.max(0, leads.length - uniqueLeadCount), agingRows, agingReferenceDate, analytics:{ spendRecords, salesLeads:[...salesLeadMap.values()] } };
}

function singleGlanceRows(model) {
  const funnelByKey = new Map(model.funnelRows.map(row => [`${row[0]}|${row[2]}`, row]));
  return model.performanceRows.map(performance => {
    const funnel = funnelByKey.get(`${performance[0]}|${performance[3]}`) || [];
    return [performance[0], performance[1], performance[2], performance[3], performance[4], performance[5], performance[6], performance[7], performance[8], performance[9], performance[10], performance[11], performance[12], ...(funnel.length ? funnel.slice(4,11) : Array(7).fill(0)), performance[13], performance[14], performance[15], funnel[12] || 0, funnel[13] || 0, funnel[14] ?? null, funnel[15] ?? null, funnel[16] ?? null, performance[16], performance[17], performance[18], performance[19], funnel[17] || '', performance[20], funnel[18] || '', performance[21] || 0, performance[22] || 0];
  });
}

function display(value, index, table) {
  if (value === null || value === undefined) return '';
  const currencyColumns = table === 'performance' ? [6,10,28,29,30,31] : [];
  const percentColumns = table === 'performance' ? [9] : [];
  const decimalColumns = table === 'performance' ? [25,26,27] : [];
  if (percentColumns.includes(index)) return `${(Number(value) * 100).toFixed(2)}%`;
  if (currencyColumns.includes(index)) return `INR ${Number(value).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2})}`;
  if (decimalColumns.includes(index)) return Number(value).toFixed(2);
  if (typeof value === 'number') return Number(value).toLocaleString('en-IN');
  return value;
}

function multiFilterLabel(id) {
  const selected = multiFilterValues[id] || new Set(); const options = multiFilterOptions[id] || []; const label = $(id)?.dataset.placeholder || 'All';
  if (!selected.size || (options.length && selected.size === options.length)) return label;
  return `${selected.size.toLocaleString('en-IN')} selected`;
}

function syncMultiSelect(id) {
  const root = $(id); if (!root) return;
  const selected = multiFilterValues[id] || new Set(); const options = multiFilterOptions[id] || [];
  const allSelected = options.length && selected.size === options.length;
  root.classList.toggle('has-selection', Boolean(selected.size) && !allSelected);
  const value = root.querySelector('.multi-select-value'); if (value) value.textContent = multiFilterLabel(id);
  root.querySelectorAll('.multi-select-option input').forEach(input => { input.checked = selected.has(input.value); });
}

function populateMultiSelect(id, label, values) {
  const root = $(id); const options = [...new Set(values.filter(Boolean).map(value => String(value)))].sort((a,b) => a.localeCompare(b));
  multiFilterOptions[id] = options; multiFilterValues[id] = new Set(); root.dataset.placeholder = label;
  root.innerHTML = `<button class="multi-select-toggle" type="button" aria-label="${escapeXml(label)}" aria-haspopup="listbox" aria-expanded="false"><span class="multi-select-value">${escapeXml(label)}</span></button><div class="multi-select-menu" hidden><input class="multi-select-search" type="search" placeholder="Search options" aria-label="Search ${escapeXml(label)}" /><div class="multi-select-actions"><button type="button" data-multi-action="all">Select all</button><button type="button" data-multi-action="clear">Clear</button></div><div class="multi-select-options" role="listbox" aria-multiselectable="true">${options.map(value => `<label class="multi-select-option"><input type="checkbox" value="${escapeXml(value)}" /><span>${escapeXml(value)}</span></label>`).join('')}</div></div>`;
}

function closeMultiSelects(except = null) {
  document.querySelectorAll('.multi-select.is-open').forEach(root => { if (root !== except) { root.classList.remove('is-open'); root.querySelector('.multi-select-toggle')?.setAttribute('aria-expanded','false'); const menu = root.querySelector('.multi-select-menu'); if (menu) menu.hidden = true; } });
}

function populateFilters() {
  const dates = allRows.map(row => row[0]).filter(isIsoDate).sort();
  $('dateFromFilter').min = dates[0] || ''; $('dateFromFilter').max = dates.at(-1) || ''; $('dateFromFilter').value = '';
  $('dateToFilter').min = dates[0] || ''; $('dateToFilter').max = dates.at(-1) || ''; $('dateToFilter').value = '';
  $('granularityFilter').value = 'day';
  populateMultiSelect('accountFilter', 'All accounts', allRows.map(row => row[1]));
  populateMultiSelect('programFilter', 'All programs', allRows.flatMap(row => String(row[2] || '').split(',').map(value => value.trim())));
  populateMultiSelect('mappingFilter', 'All mapping statuses', allRows.map(row => row[4]));
  $('campaignFilter').value = '';
  drilldown = null;
}

function periodFor(date, granularity) {
  if (granularity === 'day' || !isIsoDate(date)) return date;
  if (granularity === 'month') return date.slice(0,7);
  const weekStart = dateToLocal(date); weekStart.setDate(weekStart.getDate() - ((weekStart.getDay() + 6) % 7)); return `Week of ${isoDate(weekStart)}`;
}

function aggregateRows(rows, granularity) {
  if (granularity === 'day') return rows;
  const groups = new Map(); const additiveIndexes = [6,7,8,11,12,13,14,15,16,17,18,19,20,21,22,23,24,35,36];
  for (const row of rows) {
    const period = periodFor(row[0], granularity); const groupKey = `${period}|${row[1]}|${row[3]}|${row[5]}`;
    const group = groups.get(groupKey) || { row:[...row], programs:new Set(), mappingStatuses:new Set(), statuses:new Set(), sources:new Set(), regions:new Set(), calls:0, followups:0, contactTotal:0, contactWeight:0 };
    if (groups.has(groupKey)) additiveIndexes.forEach(index => { group.row[index] += num(row[index]); });
    group.row[0] = period; String(row[2] || '').split(',').filter(Boolean).forEach(value => group.programs.add(value.trim())); group.mappingStatuses.add(row[4]); String(row[32] || '').split(';').filter(Boolean).forEach(value => group.statuses.add(value.trim())); String(row[33] || '').split(',').filter(Boolean).forEach(value => group.sources.add(value.trim())); String(row[34] || '').split(',').filter(Boolean).forEach(value => group.regions.add(value.trim()));
    const leadCount = num(row[11]); group.calls += num(row[25]) * leadCount; group.followups += num(row[26]) * leadCount; if (row[27] !== null && row[27] !== undefined && row[27] !== '') { group.contactTotal += num(row[27]) * leadCount; group.contactWeight += leadCount; }
    groups.set(groupKey, group);
  }
  return [...groups.values()].map(group => { const row = group.row; row[2] = [...group.programs].join(', '); row[4] = group.mappingStatuses.size === 1 ? [...group.mappingStatuses][0] : 'Partially mapped'; row[9] = safeDivide(num(row[8]),num(row[7])); row[10] = safeDivide(num(row[6]),num(row[8])); row[25] = safeDivide(group.calls,num(row[11])); row[26] = safeDivide(group.followups,num(row[11])); row[27] = safeDivide(group.contactTotal,group.contactWeight); row[28] = safeDivide(num(row[6]),num(row[11])); row[29] = safeDivide(num(row[6]),num(row[12])); row[30] = safeDivide(num(row[6]),num(row[20])); row[31] = safeDivide(num(row[6]),num(row[21])); row[32] = group.statuses.size > 1 ? 'Multiple statuses' : [...group.statuses].join(''); row[33] = [...group.sources].join(', '); row[34] = [...group.regions].join(', '); return row; }).sort((a,b) => String(a[0]).localeCompare(String(b[0])) || num(b[6]) - num(a[6]) || String(a[3]).localeCompare(String(b[3])));
}

function agingKeySet(type) {
  const property = { 'aging-contact':'firstContactPending', 'aging-followup':'followupPending', 'aging-stage':'stageMovementPending' }[type];
  return new Set((latestModel?.agingRows || []).filter(row => property && row[property]).map(row => row.groupKey));
}

function drillLabel() {
  if (drilldown?.startsWith('stage-')) return `campaigns with leads that reached Stage ${drilldown.slice(6)}`;
  return ({ spend:'campaigns with spend', impressions:'campaigns with impressions', clicks:'campaigns with clicks', ctr:'campaigns with delivery', cpc:'campaigns with clicks', leads:'campaigns with leads', workable:'campaigns with workable leads', applications:'campaigns with applications', registrations:'campaigns with registrations', confirmed:'campaigns with confirmed leads', 'aging-contact':`leads with no first contact after ${AGING_THRESHOLD_DAYS}+ days`, 'aging-followup':`contacted leads with no follow-up after ${AGING_THRESHOLD_DAYS}+ days`, 'aging-stage':`leads still at Stage 1 or without a stage update after ${AGING_THRESHOLD_DAYS}+ days` }[drilldown] || 'selected drill-down');
}

function matchesDrilldown(row) {
  if (!drilldown) return true;
  if (drilldown.startsWith('aging-')) return agingKeySet(drilldown).has(`${row[0]}|${key(row[3])}`);
  if (drilldown.startsWith('stage-')) return num(row[12 + num(drilldown.slice(6))]) > 0;
  return ({ spend:num(row[6]) > 0, impressions:num(row[7]) > 0, clicks:num(row[8]) > 0, ctr:num(row[7]) > 0 && num(row[8]) > 0, cpc:num(row[8]) > 0, leads:num(row[11]) > 0, workable:num(row[12]) > 0, applications:num(row[20]) > 0, registrations:num(row[21]) > 0, confirmed:num(row[22]) > 0 }[drilldown]) || false;
}

function filteredDailyRows() {
  const dateFrom = $('dateFromFilter').value;
  const dateTo = $('dateToFilter').value;
  const accounts = multiFilterValues.accountFilter;
  const programs = multiFilterValues.programFilter;
  const mappings = multiFilterValues.mappingFilter;
  const campaign = norm($('campaignFilter').value);
  return allRows.filter(row =>
    (!dateFrom || (isIsoDate(row[0]) && row[0] >= dateFrom)) &&
    (!dateTo || (isIsoDate(row[0]) && row[0] <= dateTo)) &&
    (!accounts.size || accounts.has(row[1])) &&
    (!programs.size || String(row[2] || '').split(',').map(value => value.trim()).some(program => programs.has(program))) &&
    (!mappings.size || mappings.has(row[4])) &&
    (!campaign || norm(row[3]).includes(campaign)) &&
    matchesDrilldown(row)
  );
}

function filteredRows() { return aggregateRows(filteredDailyRows(), $('granularityFilter').value); }

function totalsFor(rows) {
  return rows.reduce((totals, row) => ({
    spend: totals.spend + num(row[6]), impressions: totals.impressions + num(row[7]), clicks: totals.clicks + num(row[8]),
    leads: totals.leads + num(row[11]), rawLeadRecords: totals.rawLeadRecords + num(row[35]), duplicateLeadRecords: totals.duplicateLeadRecords + num(row[36]), workable: totals.workable + num(row[12]), registrations: totals.registrations + num(row[21])
  }), { spend:0, impressions:0, clicks:0, leads:0, rawLeadRecords:0, duplicateLeadRecords:0, workable:0, registrations:0 });
}

function currency(value) { return `INR ${num(value).toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2})}`; }
function percentage(value) { return value === null ? '—' : `${(value * 100).toFixed(1)}%`; }

function aggregateCampaigns(rows) {
  const campaigns = new Map();
  for (const row of rows) {
    const campaign = row[3] || 'Unnamed campaign';
    const group = campaigns.get(campaign) || { campaign, accounts:new Set(), programs:new Set(), spend:0, impressions:0, clicks:0, leads:0, workable:0, applications:0, registrations:0, confirmed:0, rawLeadRecords:0, duplicateLeadRecords:0 };
    group.accounts.add(row[1]);
    String(row[2] || '').split(',').map(value => value.trim()).filter(Boolean).forEach(value => group.programs.add(value));
    group.spend += num(row[6]); group.impressions += num(row[7]); group.clicks += num(row[8]); group.leads += num(row[11]); group.workable += num(row[12]); group.applications += num(row[20]); group.registrations += num(row[21]); group.confirmed += num(row[22]); group.rawLeadRecords += num(row[35]); group.duplicateLeadRecords += num(row[36]); campaigns.set(campaign, group);
  }
  return [...campaigns.values()].sort((a,b) => b.registrations - a.registrations || b.confirmed - a.confirmed || b.leads - a.leads || b.spend - a.spend);
}

function aggregateDates(rows) {
  const dates = new Map();
  for (const row of rows) {
    const date = row[0] || 'Date not provided';
    const group = dates.get(date) || { date, spend:0, leads:0, workable:0, registrations:0, confirmed:0 };
    group.spend += num(row[6]); group.leads += num(row[11]); group.workable += num(row[12]); group.registrations += num(row[21]); group.confirmed += num(row[22]); dates.set(date, group);
  }
  return [...dates.values()].sort((a,b) => String(a.date).localeCompare(String(b.date)));
}

function chartBuckets(rows, granularity) {
  if (granularity !== 'day' || rows.length <= 90) return { rows, label:granularity, adapted:false };
  const buckets = new Map();
  for (const row of rows) {
    const date = periodFor(row.date, 'week');
    const bucket = buckets.get(date) || { date, spend:0, leads:0, workable:0, registrations:0, confirmed:0 };
    bucket.spend += num(row.spend); bucket.leads += num(row.leads); bucket.workable += num(row.workable); bucket.registrations += num(row.registrations); bucket.confirmed += num(row.confirmed); buckets.set(date, bucket);
  }
  return { rows:[...buckets.values()].sort((a,b) => a.date.localeCompare(b.date)), label:'week', adapted:true };
}

function latestStageTotals(dailyRows) {
  const selected = new Set(dailyRows.map(row => `${row[0]}|${key(row[3])}`));
  const stages = Array(7).fill(0);
  for (const row of latestModel?.funnelRows || []) {
    if (!selected.has(`${row[0]}|${key(row[2])}`)) continue;
    for (let index = 0; index < 7; index++) stages[index] += num(row[19 + index]);
  }
  return stages;
}

function agingForRows(dailyRows) {
  const selected = new Set(dailyRows.map(row => `${row[0]}|${key(row[3])}`));
  const rows = (latestModel?.agingRows || []).filter(row => selected.has(row.groupKey));
  return {
    total: rows.length,
    firstContact: rows.filter(row => row.firstContactPending).length,
    followup: rows.filter(row => row.followupPending).length,
    stageMovement: rows.filter(row => row.stageMovementPending).length,
    oldest: rows.reduce((maximum,row) => Math.max(maximum,num(row.ageDays)),0),
    referenceDate: latestModel?.agingReferenceDate || ''
  };
}

function topLabels(records, field, limit = 3) {
  const labels = new Map();
  for (const record of records) { const label = String(record[field] || '').trim(); if (label) labels.set(label, (labels.get(label) || 0) + 1); }
  return [...labels.entries()].sort((a,b) => b[1] - a[1] || a[0].localeCompare(b[0])).slice(0,limit);
}

function readableChurnReason(label) {
  return String(label || 'No sub-status recorded').replace(/\s*\(comments required\)/i, ' (details need review)');
}

function sourceAnalytics(dailyRows) {
  const keys = new Set(dailyRows.map(row => `${row[0]}|${key(row[3])}`));
  const spendRecords = (latestModel?.analytics?.spendRecords || []).filter(record => keys.has(record.groupKey));
  const leads = (latestModel?.analytics?.salesLeads || []).filter(record => keys.has(record.groupKey));
  const delivery = new Map();
  for (const record of spendRecords) {
    const platform = record.platform || 'Unspecified platform'; const agency = record.agency || 'Unspecified agency'; const groupKey = `${platform}|${agency}`;
    const group = delivery.get(groupKey) || { platform, agency, spend:0, impressions:0, clicks:0 };
    group.spend += record.spend; group.impressions += record.impressions; group.clicks += record.clicks; delivery.set(groupKey, group);
  }
  const owners = new Map();
  for (const lead of leads) {
    const owner = lead.owner || 'Unassigned'; const group = owners.get(owner) || { owner, leads:0, workable:0, registrations:0, confirmed:0, calls:0, followups:0 };
    group.leads++; group.workable += lead.workable ? 1 : 0; group.registrations += lead.registered ? 1 : 0; group.confirmed += lead.confirmed ? 1 : 0; group.calls += lead.calls; group.followups += lead.followups; owners.set(owner, group);
  }
  const churned = leads.filter(lead => lead.churned);
  const registered = leads.filter(lead => lead.registered);
  const enrollmentLabels = field => topLabels(registered, field, 4);
  return {
    spendRecords,
    leads,
    delivery:[...delivery.values()].sort((a,b) => b.spend - a.spend).slice(0,5),
    owners:[...owners.values()].sort((a,b) => b.confirmed - a.confirmed || b.registrations - a.registrations || b.workable - a.workable || b.leads - a.leads).slice(0,5),
    churned,
    churnReasons:topLabels(churned, 'subStatus', 3),
    churnCommentsRequired:churned.filter(lead => /comments required/i.test(lead.subStatus)).length,
    statusMix:topLabels(leads, 'status', 3),
    registered,
    confirmed:leads.filter(lead => lead.confirmed),
    admission:enrollmentLabels('admissionStatus'),
    documents:enrollmentLabels('documentStatus'),
    payments:enrollmentLabels('paymentStatus')
  };
}

function sparkline(points, color) {
  if (!points.length) return '<svg viewBox="0 0 240 58" role="img" aria-label="No data"><text x="8" y="32" fill="#5d718c" font-size="12">No data in this selection</text></svg>';
  const values = points.map(point => num(point)); const max = Math.max(...values, 1); const width = 240; const height = 58; const padding = 6;
  const coordinates = values.map((value,index) => `${values.length === 1 ? width / 2 : padding + index * ((width - padding * 2) / (values.length - 1))},${height - padding - (value / max) * (height - padding * 2)}`).join(' ');
  const lastX = values.length === 1 ? width / 2 : width - padding; const lastY = height - padding - (values.at(-1) / max) * (height - padding * 2);
  return `<svg viewBox="0 0 ${width} ${height}" role="img" aria-label="Trend chart"><polyline fill="none" stroke="${color}" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" points="${coordinates}"/><circle cx="${lastX}" cy="${lastY}" r="4" fill="${color}"/></svg>`;
}

function multiSparkline(series, label) {
  const hasData = series.some(item => item.points.some(point => num(point) > 0));
  if (!hasData) return '<svg class="trend-chart" viewBox="0 0 240 58" role="img" aria-label="No data"><text x="8" y="32" fill="#5d718c" font-size="12">No data in this selection</text></svg>';
  const activeSeries = series;
  const values = activeSeries.flatMap(item => item.points.map(point => num(point)));
  const max = Math.max(...values, 1); const width = 240; const height = 58; const padding = 6;
  const lineFor = item => {
    const points = item.points.map((value,index) => `${item.points.length === 1 ? width / 2 : padding + index * ((width - padding * 2) / (item.points.length - 1))},${height - padding - (num(value) / max) * (height - padding * 2)}`).join(' ');
    const finalValue = num(item.points.at(-1)); const finalX = item.points.length === 1 ? width / 2 : width - padding; const finalY = height - padding - (finalValue / max) * (height - padding * 2);
    return `<polyline fill="none" stroke="${item.color}" stroke-width="3" stroke-linecap="round" stroke-linejoin="round" points="${points}"/><circle cx="${finalX}" cy="${finalY}" r="3.5" fill="${item.color}"/>`;
  };
  return `<svg class="trend-chart" viewBox="0 0 ${width} ${height}" role="img" aria-label="${escapeXml(label)}">${activeSeries.map(lineFor).join('')}</svg>`;
}

function renderDashboard(rows, total, scopedDailyRows) {
  const granularity = $('granularityFilter').value;
  const granularityLabel = ({ day:'Daily', week:'Weekly', month:'Monthly' }[granularity] || 'Daily');
  const campaignData = aggregateCampaigns(rows);
  const campaignRows = campaignData.filter(campaign => campaign.spend > 0).sort((a,b) => b.registrations - a.registrations || b.leads - a.leads || b.spend - a.spend).slice(0,5);
  const periodRows = aggregateDates(rows);
  const selectedDates = aggregateDates(scopedDailyRows);
  const latestStages = latestStageTotals(scopedDailyRows);
  const aging = agingForRows(scopedDailyRows);
  const sourceData = sourceAnalytics(scopedDailyRows);
  const stageMaximum = Math.max(...latestStages, 1);
  const mapping = {
    matched: scopedDailyRows.filter(row => row[4] === 'Campaign matched'),
    spendOnly: scopedDailyRows.filter(row => row[4] === 'Spend only'),
    leadOnly: scopedDailyRows.filter(row => row[4] === 'Lead only')
  };
  const applications = rows.reduce((sum,row) => sum + num(row[20]),0);
  const confirmed = rows.reduce((sum,row) => sum + num(row[22]),0);
  const averageCalls = safeDivide(rows.reduce((sum,row) => sum + num(row[25]) * num(row[11]),0), total.leads);
  const averageFollowups = safeDivide(rows.reduce((sum,row) => sum + num(row[26]) * num(row[11]),0), total.leads);
  const dateRange = selectedDates.length ? `${selectedDates[0].date}${selectedDates.length > 1 ? ` to ${selectedDates.at(-1).date}` : ''}` : 'No dates in this selection';
  const mappingRate = percentage(safeDivide(mapping.matched.length, scopedDailyRows.length));
  const unmatchedSpend = mapping.spendOnly.reduce((sum,row) => sum + num(row[6]),0);
  const leadOnlyLeads = mapping.leadOnly.reduce((sum,row) => sum + num(row[11]),0);
  const pipeline = [['Unique leads',total.leads,'leads'],['Workable leads',total.workable,'workable'],['Applications',applications,'applications'],['Registrations',total.registrations,'registrations'],['Confirmed',confirmed,'confirmed']];
  const chartData = chartBuckets(periodRows, granularity); const chartRows = chartData.rows;
  const periodName = ({ day:'daily', week:'weekly', month:'monthly' }[chartData.label] || 'daily');
  const trendExplanation = chartData.adapted ? `The selected range is long, so daily activity is grouped into weekly buckets for a readable trend.` : `Each point represents one ${periodName} bucket.`;
  const cplTrend = chartRows.map(row => row.leads ? row.spend / row.leads : 0);
  const workableRates = chartRows.map(row => safeDivide(row.workable,row.leads) || 0);
  const registrationRates = chartRows.map(row => safeDivide(row.registrations,row.leads) || 0);
  const confirmationRates = chartRows.map(row => safeDivide(row.confirmed,row.leads) || 0);
  const ranking = campaignRows.length ? campaignRows.map((campaign,index) => `<tr><td><button type="button" class="rank-campaign drillable" data-campaign="${escapeXml(campaign.campaign)}" title="Open this campaign in the report">${index + 1}. ${escapeXml(campaign.campaign)}</button><span class="rank-meta">${escapeXml([...campaign.accounts].join(', '))}</span></td><td>${currency(campaign.spend)}</td><td>${campaign.leads.toLocaleString('en-IN')}</td><td>${campaign.workable.toLocaleString('en-IN')}</td><td>${campaign.registrations.toLocaleString('en-IN')}</td><td>${campaign.leads ? currency(campaign.spend / campaign.leads) : '-'}</td></tr>`).join('') : '<tr><td colspan="6">No paid campaign rows match the current filters.</td></tr>';
  const delivery = sourceData.delivery.length ? sourceData.delivery.map(row => `<tr><td>${escapeXml(row.platform)}<span class="rank-meta">${escapeXml(row.agency)}</span></td><td>${currency(row.spend)}</td><td>${row.clicks.toLocaleString('en-IN')}</td><td>${percentage(safeDivide(row.clicks,row.impressions))}</td><td>${row.clicks ? currency(row.spend / row.clicks) : '-'}</td></tr>`).join('') : '<tr><td colspan="5">No platform delivery rows match the current filters.</td></tr>';
  const ownerList = sourceData.owners.length ? sourceData.owners.map(row => `<div class="insight-list-row"><span><b>${escapeXml(row.owner)}</b><small>${row.leads.toLocaleString('en-IN')} leads · ${row.workable.toLocaleString('en-IN')} workable · ${row.registrations.toLocaleString('en-IN')} registrations</small></span><strong>${row.confirmed.toLocaleString('en-IN')}</strong></div>`).join('') : '<p class="note">No owner data is available in this view.</p>';
  const churnReasons = sourceData.churnReasons.length ? sourceData.churnReasons.map(([label,count]) => `<div class="insight-list-row"><span><b>${escapeXml(readableChurnReason(label))}</b><small>CRM lead sub-status</small></span><strong>${count.toLocaleString('en-IN')}</strong></div>`).join('') : '<p class="note">No churn sub-statuses are available in this view.</p>';
  const churnReview = sourceData.churnCommentsRequired ? `<div class="churn-review"><span><b>Reason details need review</b><small>${sourceData.churnCommentsRequired.toLocaleString('en-IN')} churned leads are tagged “comments required.” This is a CRM instruction to add a written explanation, not a specific churn reason in this report.</small></span><strong>${sourceData.churnCommentsRequired.toLocaleString('en-IN')}</strong></div>` : '';
  const enrollmentGroups = [['Admission',sourceData.admission],['Documents',sourceData.documents],['Payment',sourceData.payments]].filter(([,entries]) => entries.length);
  const enrollmentList = enrollmentGroups.length ? enrollmentGroups.map(([label,entries]) => `<div class="insight-list-row"><span><b>${escapeXml(label)}</b><small>${entries.map(([entry,count]) => `${escapeXml(entry)} (${count.toLocaleString('en-IN')})`).join(', ')}</small></span><strong>${entries.reduce((sum,[,count]) => sum + count,0).toLocaleString('en-IN')}</strong></div>`).join('') : '<p class="note">Admission, document, and payment statuses are not available for registrations in this view.</p>';
  const agingReference = aging.referenceDate ? `Older leads that may need a sales action. Included when created at least ${AGING_THRESHOLD_DAYS} days before ${aging.referenceDate}. Stage status shows the latest Salesforce update.` : `Older leads that may need a sales action.`;
  $('dashboardContent').innerHTML = `
    <section class="dashboard-context">
      <p><strong>${granularityLabel} scope:</strong> ${escapeXml(dateRange)}. Click a KPI, lead stage, or campaign to open the filtered Campaign report.</p>
      <div class="context-pills"><span class="context-pill">${total.leads.toLocaleString('en-IN')} unique leads</span><span class="context-pill good">${mappingRate} UTM matched</span><span class="context-pill">${total.duplicateLeadRecords.toLocaleString('en-IN')} duplicates removed</span></div>
    </section>
    <div class="dashboard-column primary">
      <article class="insight-card">
        <h3>Lead conversion</h3><p>How unique leads progress through the enrolled-student journey.</p>
        <div class="funnel">${pipeline.map(([label,value,drill]) => `<button type="button" class="funnel-row drillable" data-drill="${drill}" aria-label="Show ${escapeXml(label)} in the Campaign report"><span>${label}</span><span class="funnel-track"><i class="funnel-fill" style="width:${total.leads ? Math.max(0,(value / total.leads) * 100) : 0}%"></i></span><strong>${num(value).toLocaleString('en-IN')}</strong><em>${percentage(safeDivide(value,total.leads))}</em></button>`).join('')}</div>
      </article>
      <article class="insight-card">
        <h3>Platform and agency delivery</h3><p>Spend delivery only. Lead outcomes remain at campaign level to prevent duplicate attribution across ad groups.</p>
        <div class="table-wrap"><table class="ranking"><thead><tr><th>Platform / agency</th><th>Spend</th><th>Clicks</th><th>CTR</th><th>CPC</th></tr></thead><tbody>${delivery}</tbody></table></div>
      </article>
      <article class="insight-card">
        <h3>Paid campaign performance</h3><p>Click a campaign to inspect its selected date range and source metrics.</p>
        <div class="table-wrap"><table class="ranking"><thead><tr><th>Campaign</th><th>Spend</th><th>Unique leads</th><th>Workable</th><th>Registrations</th><th>CPL</th></tr></thead><tbody>${ranking}</tbody></table></div>
      </article>
      <article class="insight-card">
        <h3>Performance trends</h3><p>${escapeXml(dateRange)}. ${trendExplanation}</p>
        <div class="trend-grid">
          <div class="trend"><label>Lead volume and qualification</label><strong>${total.leads.toLocaleString('en-IN')} <small>leads · ${total.workable.toLocaleString('en-IN')} workable</small></strong><div class="trend-legend"><span class="blue">All leads</span><span class="green">Workable leads</span></div>${multiSparkline([{ points:chartRows.map(row => row.leads), color:'#376da5' },{ points:chartRows.map(row => row.workable), color:'#008f52' }], 'Lead volume and workable-lead trend')}<p class="trend-caption">${percentage(safeDivide(total.workable,total.leads))} of acquired leads are workable.</p></div>
          <div class="trend"><label>Cost efficiency</label><strong>${total.leads ? currency(total.spend / total.leads) : '—'}</strong><div class="trend-legend"><span class="amber">Cost per acquired lead</span></div>${multiSparkline([{ points:cplTrend, color:'#b56a00' }], 'Cost per lead trend')}<p class="trend-caption">Lower is better. CPL equals spend ÷ unique leads in each ${periodName} bucket.</p></div>
          <div class="trend"><label>Downstream conversions</label><strong>${total.registrations.toLocaleString('en-IN')} <small>registered · ${confirmed.toLocaleString('en-IN')} confirmed</small></strong><div class="trend-legend"><span class="green">Registered</span><span class="purple">Confirmed</span></div>${multiSparkline([{ points:chartRows.map(row => row.registrations), color:'#008f52' },{ points:chartRows.map(row => row.confirmed), color:'#7654a6' }], 'Registrations and confirmed leads trend')}<p class="trend-caption">Shows how many acquired leads progressed beyond the initial enquiry.</p></div>
          <div class="trend"><label>Lead-to-outcome rates</label><strong>${percentage(safeDivide(total.workable,total.leads))} <small>workable rate</small></strong><div class="trend-legend"><span class="green">Workable</span><span class="blue">Registered</span><span class="purple">Confirmed</span></div>${multiSparkline([{ points:workableRates, color:'#008f52' },{ points:registrationRates, color:'#376da5' },{ points:confirmationRates, color:'#7654a6' }], 'Workable, registration, and confirmed conversion-rate trend')}<p class="trend-caption">Each rate uses unique leads in the same ${periodName} bucket as its denominator.</p></div>
        </div>
      </article>
    </div>
    <div class="dashboard-column secondary">
      <article class="insight-card">
        <h3>Lead quality and cost</h3><p>Acquisition efficiency and engagement across the selected lead set.</p>
        <div class="metric-list">
          <div><span>Workable rate</span><strong>${percentage(safeDivide(total.workable,total.leads))}</strong></div>
          <div><span>Registration rate</span><strong>${percentage(safeDivide(total.registrations,total.leads))}</strong></div>
          <div><span>Avg calls / lead</span><strong>${averageCalls === null ? '-' : averageCalls.toFixed(1)}</strong></div>
          <div><span>Avg follow-ups / lead</span><strong>${averageFollowups === null ? '-' : averageFollowups.toFixed(1)}</strong></div>
          <div><span>Cost per lead</span><strong>${total.leads ? currency(total.spend / total.leads) : '-'}</strong></div>
          <div><span>Cost per workable</span><strong>${total.workable ? currency(total.spend / total.workable) : '-'}</strong></div>
        </div>
      </article>
      <article class="insight-card">
        <h3>Sales conversion and ownership</h3><p>Top owners ranked by confirmed, registrations, workable leads, and volume. The number at right is confirmed leads.</p>
        <div class="insight-list">${ownerList}</div>
      </article>
      <article class="insight-card">
        <h3>Why leads were marked as churned</h3><p>${sourceData.churned.length.toLocaleString('en-IN')} leads (${percentage(safeDivide(sourceData.churned.length,sourceData.leads.length))}) are marked Churned. The list shows the most common CRM lead sub-statuses.</p>
        <div class="insight-list">${churnReview}${churnReasons}</div>
      </article>
      <article class="insight-card">
        <h3>Enrollment readiness</h3><p>${sourceData.registered.length.toLocaleString('en-IN')} registered leads and ${sourceData.confirmed.length.toLocaleString('en-IN')} confirmed leads. Statuses are shown only for registered leads.</p>
        <div class="insight-list">${enrollmentList}</div>
      </article>
      <article class="insight-card">
        <h3>Leads needing attention</h3><p>${escapeXml(agingReference)}</p>
        <div class="attention-list">
          <button type="button" class="attention-item drillable" data-drill="aging-contact"><span>No first contact</span><strong>${aging.firstContact.toLocaleString('en-IN')}</strong></button>
          <button type="button" class="attention-item drillable" data-drill="aging-followup"><span>No follow-up after contact</span><strong>${aging.followup.toLocaleString('en-IN')}</strong></button>
          <button type="button" class="attention-item drillable" data-drill="aging-stage"><span>Still at Stage 1 / no update</span><strong>${aging.stageMovement.toLocaleString('en-IN')}</strong></button>
        </div>
      </article>
      <article class="insight-card">
        <h3>Latest recorded lead stage</h3><p>Each unique lead is counted once at its furthest populated stage.</p>
        <div class="stage-bars">${latestStages.map((count,index) => `<button type="button" class="stage-row drillable" data-drill="stage-${index + 1}" aria-label="Show leads that reached Stage ${index + 1}"><span>Stage ${index + 1}</span><span class="stage-track"><i class="stage-fill" style="width:${(count / stageMaximum) * 100}%"></i></span><strong>${count}</strong></button>`).join('')}</div>
      </article>
      <article class="insight-card">
        <h3>Mapping health</h3><p>Whether campaign spend and UTM campaign leads are joined successfully.</p>
        <div class="mapping-grid"><div class="mapping-stat good"><strong>${mapping.matched.length}</strong><span>Matched periods</span></div><div class="mapping-stat warn"><strong>${currency(unmatchedSpend)}</strong><span>Spend only</span></div><div class="mapping-stat warn"><strong>${leadOnlyLeads.toLocaleString('en-IN')}</strong><span>Lead-only leads</span></div></div>
      </article>
    </div>`;
}

function renderRows(rows) {
  $('thead').innerHTML = `<tr>${performanceHeaders.map(header => `<th>${header}</th>`).join('')}</tr>`;
  const showAll = $('pageSize').value === 'all';
  const pageSize = showAll ? Math.max(rows.length, 1) : Number($('pageSize').value) || 25;
  const totalPages = Math.max(1, Math.ceil(rows.length / pageSize));
  reportPage = Math.min(Math.max(reportPage, 1), totalPages);
  const start = (reportPage - 1) * pageSize;
  const visibleRows = rows.slice(start, start + pageSize);
  $('tbody').innerHTML = visibleRows.map(row => `<tr>${reportColumnOrder.map(index => { const value = row[index]; return `<td>${index===4 ? `<span class="pill ${value==='Campaign matched'?'matched':'only'}">${escapeXml(value)}</span>` : escapeXml(display(value,index,'performance'))}</td>`; }).join('')}</tr>`).join('');
  const from = rows.length ? start + 1 : 0; const to = Math.min(start + pageSize, rows.length);
  $('pageInfo').textContent = showAll ? `${rows.length.toLocaleString('en-IN')} rows shown` : `${from.toLocaleString('en-IN')}-${to.toLocaleString('en-IN')} of ${rows.length.toLocaleString('en-IN')}`;
  $('pagination').classList.toggle('hidden', rows.length === 0);
  $('firstPageBtn').disabled = showAll || reportPage === 1;
  $('prevPageBtn').disabled = showAll || reportPage === 1;
  $('nextPageBtn').disabled = showAll || reportPage === totalPages;
  $('lastPageBtn').disabled = showAll || reportPage === totalPages;
}

function updatePreview() {
  reportPage = 1;
  const dailyRows = filteredDailyRows();
  const rows = filteredRows();
  const total = totalsFor(rows);
  const ctr = safeDivide(total.clicks, total.impressions);
  const cpc = safeDivide(total.spend, total.clicks);
  const cards = [
    ['Total Spend (INR)', total.spend.toLocaleString('en-IN',{minimumFractionDigits:2,maximumFractionDigits:2}), 'spend'],
    ['Impressions', total.impressions.toLocaleString('en-IN'), 'impressions'],
    ['Clicks', total.clicks.toLocaleString('en-IN'), 'clicks'],
    ['CTR', ctr === null ? '-' : `${(ctr * 100).toFixed(2)}%`, 'ctr'],
    ['CPC', cpc === null ? '-' : currency(cpc), 'cpc'],
    ['Unique leads', total.leads.toLocaleString('en-IN'), 'leads']
  ];
  $('kpis').innerHTML = cards.map(([label,value,drill]) => `<button type="button" class="kpi drillable" data-drill="${drill}" aria-label="Show ${label} in the Campaign report"><label>${label}</label><strong>${value}</strong></button>`).join('');
  const matched = dailyRows.filter(row => row[4] === 'Campaign matched').length;
  const activeFilters = ['dateFromFilter','dateToFilter','campaignFilter'].filter(id => $(id).value).length + Object.entries(multiFilterValues).filter(([id,values]) => values.size && values.size < multiFilterOptions[id].length).length;
  const drillText = drilldown ? ` Drill-down: ${drillLabel()}.` : '';
  $('matchNote').textContent = `${matched} of ${dailyRows.length} visible day-and-campaign records are directly matched using spend Day and lead creation date. Reached Stage columns are cumulative: one unique lead can be represented in multiple stages reached.${drillText}`;
  const granularity = $('granularityFilter').value;
  const availableRows = aggregateRows(allRows, granularity).length;
  const recordLabel = granularity === 'day' ? 'date-and-campaign records' : 'campaign-period records';
  $('filterSummary').textContent = `${rows.length} of ${availableRows} ${recordLabel} shown${activeFilters ? ` - ${activeFilters} filter${activeFilters === 1 ? '' : 's'} applied` : ''}${drilldown ? ' - drill-down active' : ''}. KPIs and every download use this view.`;
  $('viewBadge').textContent = `${({ day:'Daily', week:'Weekly', month:'Monthly' }[$('granularityFilter').value] || 'Daily')} view`;
  renderRows(rows);
  renderDashboard(rows, total, dailyRows);
}

function render(model) {
  latestModel = model; allRows = singleGlanceRows(model); $('results').classList.remove('hidden');
  const matched = model.performanceRows.filter(row => row[4] === 'Campaign matched').length;
  $('processingSummary').textContent = `Processed ${model.spendRowCount.toLocaleString('en-IN')} spend rows, ${model.leadRowCount.toLocaleString('en-IN')} lead records, ${model.uniqueLeadCount.toLocaleString('en-IN')} unique leads, ${model.duplicateLeadCount.toLocaleString('en-IN')} duplicate records removed, and ${matched.toLocaleString('en-IN')} matched campaign periods.`;
  $('processingSummary').classList.remove('hidden');
  populateFilters(); setDownloadNote(); updatePreview(); selectTab('dashboard');
}

function selectTab(view) {
  ['dashboard','report','guide'].forEach(name => {
    const selected = name === view;
    $(`${name}Panel`).classList.toggle('hidden', !selected);
    $(`${name}Tab`).setAttribute('aria-selected', String(selected));
  });
}

function xmlCell(value) { return `<Cell><Data ss:Type="${typeof value === 'number' ? 'Number' : 'String'}">${escapeXml(value ?? '')}</Data></Cell>`; }

function summaryCells(total) {
  return [total.spend,total.impressions,total.clicks,total.leads,total.rawLeadRecords,total.duplicateLeadRecords,total.workable,total.registrations];
}

function downloadWorkbook({ sheetName, title, headers, rows, filename, total }) {
  let xml = `<?xml version="1.0"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="${escapeXml(sheetName.slice(0,31))}"><Table>`;
  xml += `<Row><Cell><Data ss:Type="String">${escapeXml(title)}</Data></Cell></Row>`;
  if (total) {
    xml += `<Row>${['Total spend','Impressions','Clicks','Unique leads','Lead records (raw)','Duplicate lead records','Workable leads','Registrations'].map(xmlCell).join('')}</Row>`;
    xml += `<Row>${summaryCells(total).map(xmlCell).join('')}</Row><Row></Row>`;
  }
  xml += `<Row>${headers.map(xmlCell).join('')}</Row>`;
  for (const row of rows) xml += `<Row>${row.map(xmlCell).join('')}</Row>`;
  xml += '</Table></Worksheet></Workbook>';
  const link = document.createElement('a');
  link.href = URL.createObjectURL(new Blob([xml], {type:'application/vnd.ms-excel'}));
  link.download = filename;
  link.click();
  URL.revokeObjectURL(link.href);
}

function campaignSummaryRows(rows) {
  return aggregateCampaigns(rows).map(campaign => [
    [...campaign.accounts].join(', '), [...campaign.programs].join(', '), campaign.campaign,
    campaign.spend, campaign.impressions, campaign.clicks, safeDivide(campaign.clicks,campaign.impressions), safeDivide(campaign.spend,campaign.clicks),
    campaign.leads, campaign.workable, campaign.applications, campaign.registrations, campaign.confirmed,
    safeDivide(campaign.spend,campaign.leads), safeDivide(campaign.spend,campaign.registrations), campaign.rawLeadRecords, campaign.duplicateLeadRecords
  ]);
}

function funnelDetailRows(rows) {
  return rows.map(row => [row[0],row[1],row[2],row[3],row[11],row[12],row[13],row[14],row[15],row[16],row[17],row[18],row[19],row[20],row[21],row[22],row[23],row[24],row[25],row[26],row[27],row[35],row[36]]);
}

function setDownloadNote() {
  const notes = {
    current:'Exports the current filtered report.',
    entire:'Exports every processed day-and-campaign record, ignoring the current filters.'
  };
  $('downloadNote').textContent = notes[$('downloadChoice').value] || notes.current;
}

function download() {
  const choice = $('downloadChoice').value;
  const rows = choice === 'entire' ? allRows : aggregateRows(filteredDailyRows(), $('granularityFilter').value);
  const title = choice === 'entire' ? 'Campaign spend and lead report (entire uploaded data)' : 'Campaign spend and lead report (current filtered view)';
  const filename = choice === 'entire' ? 'entire_uploaded_campaign_report.xls' : 'current_filtered_campaign_report.xls';
  downloadWorkbook({ sheetName:'Campaign report', title, headers:performanceHeaders, rows:rows.map(row => reportColumnOrder.map(index => row[index])), filename, total:totalsFor(rows) });
}

function setUploadCollapsed(collapsed) {
  $('uploadCard').classList.toggle('is-collapsed', collapsed);
  $('uploadDetails').hidden = collapsed;
  $('uploadSummaryBar').classList.toggle('hidden', !collapsed);
  $('toggleUploadBtn').setAttribute('aria-expanded', String(!collapsed));
}

function setReady() {
  const ready = $('spendFile').files[0] && $('leadFile').files[0];
  $('processBtn').disabled = !ready;
  $('status').textContent = ready ? 'Both files selected. Ready to process every row.' : 'Choose both files to begin.';
  $('processingSummary').classList.add('hidden');
}
$('spendFile').addEventListener('change', setReady); $('leadFile').addEventListener('change', setReady);
$('processBtn').addEventListener('click', async () => { try { $('status').textContent = 'Processing all rows…'; const [spend, leads] = await Promise.all([parseFile($('spendFile').files[0]), parseFile($('leadFile').files[0])]); render(makeModel(spend, leads)); $('status').textContent = 'Processing complete.'; setUploadCollapsed(true); } catch (error) { console.error(error); $('status').textContent = 'Could not read the selected files. Confirm that the campaign and lead exports are correct.'; } });
$('toggleUploadBtn').addEventListener('click', () => setUploadCollapsed(false));
$('downloadBtn').addEventListener('click', download);
$('downloadChoice').addEventListener('change', setDownloadNote);
$('pageSize').addEventListener('change', () => { reportPage = 1; renderRows(filteredRows()); });
$('firstPageBtn').addEventListener('click', () => { reportPage = 1; renderRows(filteredRows()); });
$('prevPageBtn').addEventListener('click', () => { reportPage--; renderRows(filteredRows()); });
$('nextPageBtn').addEventListener('click', () => { reportPage++; renderRows(filteredRows()); });
$('lastPageBtn').addEventListener('click', () => { reportPage = Number.MAX_SAFE_INTEGER; renderRows(filteredRows()); });
['dateFromFilter','dateToFilter','granularityFilter','campaignFilter'].forEach(id => $(id).addEventListener(id === 'campaignFilter' ? 'input' : 'change', () => { drilldown = null; updatePreview(); }));
document.addEventListener('click', event => {
  const root = event.target.closest ? event.target.closest('.multi-select') : null;
  if (!root) { closeMultiSelects(); return; }
  const id = root.id;
  if (event.target.closest('.multi-select-toggle')) {
    const willOpen = !root.classList.contains('is-open'); closeMultiSelects(root); root.classList.toggle('is-open', willOpen); root.querySelector('.multi-select-toggle').setAttribute('aria-expanded', String(willOpen)); root.querySelector('.multi-select-menu').hidden = !willOpen; return;
  }
  const action = event.target.closest('[data-multi-action]')?.dataset.multiAction;
  if (!action) { closeMultiSelects(root); return; }
  event.preventDefault();
  multiFilterValues[id] = action === 'all' ? new Set(multiFilterOptions[id]) : new Set();
  syncMultiSelect(id); drilldown = null; updatePreview();
});
document.addEventListener('change', event => {
  const checkbox = event.target.closest ? event.target.closest('.multi-select-option input') : null;
  if (!checkbox) return;
  const root = checkbox.closest('.multi-select'); const selected = multiFilterValues[root.id];
  if (checkbox.checked) selected.add(checkbox.value); else selected.delete(checkbox.value);
  syncMultiSelect(root.id); drilldown = null; updatePreview();
});
document.addEventListener('input', event => {
  const search = event.target.closest ? event.target.closest('.multi-select-search') : null;
  if (!search) return;
  const query = norm(search.value); search.closest('.multi-select').querySelectorAll('.multi-select-option').forEach(option => { option.hidden = query && !norm(option.textContent).includes(query); });
});
document.addEventListener('keydown', event => { if (event.key === 'Escape') closeMultiSelects(); });
$('clearFiltersBtn').addEventListener('click', () => {
  $('dateFromFilter').value = '';
  $('dateToFilter').value = '';
  $('granularityFilter').value = 'day';
  Object.keys(multiFilterValues).forEach(id => { multiFilterValues[id] = new Set(); syncMultiSelect(id); });
  $('campaignFilter').value = '';
  drilldown = null;
  updatePreview();
});

function showReport() {
  selectTab('report');
  if (typeof $('reportPanel').scrollIntoView === 'function') $('reportPanel').scrollIntoView({behavior:'smooth',block:'start'});
}

function applyDrilldown(type) {
  drilldown = type;
  updatePreview();
  showReport();
}

function applyCampaignDrilldown(campaign) {
  $('campaignFilter').value = campaign;
  drilldown = null;
  updatePreview();
  showReport();
}

function dashboardClick(event) {
  const drillTarget = event.target.closest ? event.target.closest('[data-drill]') : null;
  if (drillTarget) { applyDrilldown(drillTarget.dataset.drill); return; }
  const campaignTarget = event.target.closest ? event.target.closest('[data-campaign]') : null;
  if (campaignTarget) applyCampaignDrilldown(campaignTarget.dataset.campaign);
}

$('kpis').addEventListener('click', dashboardClick);
$('dashboardContent').addEventListener('click', dashboardClick);
$('dashboardTab').addEventListener('click', () => selectTab('dashboard'));
$('reportTab').addEventListener('click', () => selectTab('report'));
$('guideTab').addEventListener('click', () => selectTab('guide'));
