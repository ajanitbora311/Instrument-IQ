const BOE_HEADERS = ['Sl. No.', 'Item Code', 'Item Description', 'QTY', 'UOM',
  'Offered Rate', 'Amount', 'Basis of Estimate'];

function readMaterialTakeoff(workbook, filename) {
  const inputHeaders = BOE_HEADERS.slice(0, 5).map(header);
  const required = inputHeaders.filter(key => key !== 'itemcode');
  const records = [];
  let found = false;
  for (const name of workbook.SheetNames) {
    const sheet = workbook.Sheets[name];
    if (!sheet['!ref']) continue;
    const end = XLSX.utils.decode_range(sheet['!ref']).e;
    if (end.r > 100000 || end.c > 300) throw new Error(filename + ' has a sheet exceeding 100,001 rows or 301 columns.');
    const rows = XLSX.utils.sheet_to_json(sheet, {header:1, raw:true, defval:'', blankrows:true, range:0});
    const start = rows.findIndex((row, i) => i < 100 && required.every(key => row.map(header).includes(key)));
    if (start < 0) continue;
    found = true;
    const columns = rows[start].map(header);
    const index = inputHeaders.map(key => columns.indexOf(key));
    const basisIndex = columns.indexOf(header('Basis of Estimate'));
    for (let i = start + 1; i < rows.length; i++) {
      const row = rows[i];
      const displayed = column => {
        if (column < 0) return '';
        const cell = sheet[XLSX.utils.encode_cell({r:i, c:column})];
        return cell ? XLSX.utils.format_cell(cell) : '';
      };
      const serial = displayed(index[0]);
      const itemCode = displayed(index[1]).trim();
      const description = String(row[index[2]] ?? '');
      const quantity = row[index[3]];
      const unit = row[index[4]];
      if (![serial,itemCode,description,quantity,unit].some(present)) continue;
      if (!present(itemCode) && !present(unit) && /^(grand total|sub[ -]?total|total|subtotal of calculated costs)$/i
        .test(String(description || serial).trim())) continue;
      const title = description.split(/\r?\n/).find(present) || '';
      records.push({
        name:filename, sheet:name, row:i + 1, itemCode,
        boe:{description, basis:basisIndex < 0 ? '' : row[basisIndex]},
        input:[serial, title, description, unit, quantity]
      });
    }
  }
  if (!found) throw new Error('Use the Material BOE template. It needs Sl. No., Item Description, QTY and UOM headers. Item Code is optional.');
  if (!records.length) throw new Error('The BOE template has no material rows. Enter at least one item and upload it again.');
  return records;
}

const directServiceRules = new Set([
  'Pressure transmitter - direct', 'Pressure gauge - direct', 'Temperature gauge - direct',
  'Pressure switch - direct', 'RTD sensor', 'Thermocouple', 'I/P converter', 'Temperature switch',
  'Proximity or vibration probe', 'Temperature transmitter', 'Vibration transmitter',
  'Rotameter - direct', 'Tank radar level transmitter', 'Tank servo level transmitter'
]);

function crosswalkKey(value) {
  return norm(value).replace(/^(?:supply of|supply)\s+/, '');
}

function suggestedService(row, links) {
  const [, short, long] = row.input;
  const source = row.source;
  const trustedPart = source && row.method !== 'First related PO rate';
  const name = crosswalkKey(short || long);
  const scope = norm([short, long].join(' '));
  const materialScope = norm(trustedPart ? source.description : '');
  const combined = scope + ' ' + materialScope;
  const find = label => links.rules.find(rule => rule.label === label);
  const special = /(?:remote[ -]?seal|diaphragm|capillary)/.test(scope);
  if (special) {
    if (/pressure gauge/.test(scope)) return find('Pressure gauge - remote seal');
    if (/pressure switch/.test(scope)) return find('Pressure switch - remote seal');
    if (/pressure transmitter/.test(scope)) return find('Pressure transmitter - remote seal');
  }
  if (/ladder/.test(scope) && /\b750\s*(?:mm\b|×|x)/.test(scope)) {
    return find('750 mm ladder tray - supply and install');
  }
  if (/(?:cable\s*tray|ladder tray)/.test(scope) && /existing support/.test(scope)) {
    const width = scope.match(/\b(\d{1,3})\s*mm\b/);
    const n = width ? Number(width[1]) : 0;
    if (n > 0 && n <= 60) return find('GI/FRP tray - up to 60 mm');
    if (n > 60 && n <= 100) return find('GI/FRP tray - over 60 to 100 mm');
    if (n >= 150 && n <= 300) return find('GI/FRP tray - 150 to 300 mm');
  }
  const keyed = links.rules.find(rule => crosswalkKey(rule.label) === name);
  if (keyed) return keyed;
  const alias = links.aliases.get(name);
  if (alias) return links.byId.get(alias);
  if (trustedPart && links.poHints[source.reference]) return links.byId.get(links.poHints[source.reference]);

  for (const [pattern, label] of [
    [/pressure transmitter/, 'Pressure transmitter - direct'],
    [/pressure gauge/, 'Pressure gauge - direct'],
    [/pressure switch/, 'Pressure switch - direct'],
    [/temperature gauge/, 'Temperature gauge - direct'],
    [/temperature switch/, 'Temperature switch'],
    [/solenoid valve/, 'Solenoid valve - 1/4 to 1 inch'],
    [/\bi\s*\/?\s*p converter\b/, 'I/P converter'],
    [/thermocouple/, 'Thermocouple'],
    [/\brtd\b(?!\s+(?:input|module|card))/, 'RTD sensor'],
    [/limit switch/, 'Limit switch'],
    [/position transmitter/, 'Position transmitter'],
    [/vibration transmitter/, 'Vibration transmitter'],
    [/(?:proximity|vibration) probe/, 'Proximity or vibration probe'],
    [/(?:temperature|temp\.) transmitter/, 'Temperature transmitter'],
    [/speed probe/, 'Speed probe'],
    [/rotameter/, 'Rotameter - direct'],
    [/flow transmitter/, 'Flow transmitter - analogous'],
    [/flow gauge/, 'Flow gauge - direct'],
    [/displacer/, 'Displacer level transmitter'],
    [/tank.*radar.*level transmitter|radar.*level transmitter.*tank/, 'Tank radar level transmitter'],
    [/tank.*servo.*level transmitter|servo.*level transmitter.*tank/, 'Tank servo level transmitter'],
    [/level switch/, 'Level switch'],
    [/control valve/, 'Control valve - up to 2 inch 300#'],
    [/junction box|\bjb\b/, 'Junction box - installation']
  ]) if (pattern.test(combined)) return find(label);
}

function crosswalkCanApply(rule, material, serviceQty) {
  if (!rule || !directServiceRules.has(rule.label) || serviceQty === null) return false;
  const [, short, long] = material.input;
  const source = material.source;
  const text = norm([short, long, material.method !== 'First related PO rate' && source?.description || ''].join(' '));
  if (/\b(?:remote[ -]?seal|diaphragm|capillary|overhaul|repair|module|amplifier|trim set|kit)\b/.test(text)) return false;
  if (rule.label.endsWith(' - direct') && rule.label !== 'Rotameter - direct') {
    return /\bdirect\b/.test(text);
  }
  if (rule.label === 'Rotameter - direct') return !/\btransmitter\b/.test(text);
  if (rule.label.startsWith('Tank ')) return /\btank\b/.test(norm(short + ' ' + long));
  return true;
}

function serviceQuantityFor(input, unit) {
  const quantity = numeric(input[4]);
  const factor = conversion(unit, input[3]);
  return quantity !== null && quantity >= 0 && factor !== null
    ? Number((quantity * factor).toPrecision(12)) : null;
}

function createServicePoLookup(records) {
  const sources = records.filter(source => /^43\d+\s*\/\s*[^/]+\s*\/\s*[^/]+$/.test(source.reference)
    && source.kind === 'po' && Number.isFinite(source.rate) && source.rate >= 0
    && ['inr','₹'].includes(norm(source.currency)) && present(source.unit));
  const byReference = new Map();
  const descriptions = new Map();
  for (const source of sources) {
    const ref = itemKey(source.reference);
    if (!byReference.has(ref)) byReference.set(ref, source);
    const keys = new Set([source.short, source.description].flatMap(text => [norm(text), semanticKey(text), reviewDescriptionKey(text)]));
    for (const key of keys) {
      if (!key) continue;
      if (!descriptions.has(key)) descriptions.set(key, []);
      descriptions.get(key).push(source);
    }
  }
  let related;
  function exact(input) {
    const [, short, long] = input;
    for (const text of new Set([short, long])) {
      const key = norm(text);
      if (!key) continue;
      const hits = descriptions.get(key) || descriptions.get(semanticKey(text)) || descriptions.get(reviewDescriptionKey(text));
      if (hits?.length) return hits;
    }
    return [];
  }
  function candidates(input, rule) {
    const [, short, long, materialUnit] = input;
    if (!present(short) && !present(long)) return [];
    const exactHits = exact(input);
    const relatedHits = exactHits.length >= 5 ? [] : (() => {
      related ??= createCandidateSearch(sources);
      const queries = [...new Set([short, long, rule?.label].filter(present))];
      const serviceUnit = rule?.unit ?? materialUnit;
      const search = unit => queries.flatMap(text => related(text, unit, () => true));
      const compatible = search(serviceUnit);
      return (exactHits.length || compatible.length ? compatible : search(null))
        .sort((a, b) => b.score - a.score || a.position - b.position).map(hit => hit.source);
    })();
    return [...new Set([...exactHits, ...relatedHits])].slice(0, 5);
  }
  return {exact, candidates, find:reference => byReference.get(itemKey(reference))};
}

function servicePoRule(source) {
  const scope = source.description || source.short;
  const title = norm((source.short || '') + ' ' + (scope || '').slice(0, 170));
  const bundled = /\bsupply\s*(?:and|&|,)\s*(?:complete\s+)?install(?:ation|ing)?\b/.test(title);
  return {id:'po:' + source.reference, label:source.short || 'Service PO', reference:source.reference,
    relationship:'Service PO', treatment:bundled ? 'Bundled' : 'Separate',
    scope, overlap:'Check the PO scope and whether its rate already includes material.'};
}

function selectServicePo(line, source) {
  line.rule = servicePoRule(source);
  line.source = source;
  line.quantity = serviceQuantityFor(line.material.input, source.unit);
  line.materialOnly = line.confirmed = line.automatic = false;
  line.poIncludesMaterial = line.rule.treatment === 'Bundled';
}

function serviceSourceLocation(source) {
  if (!source) return '';
  return source.kind === 'po' ? source.sheet + ' · line ' + source.row : source.sheet + '!T' + source.row;
}

function materialServiceRow(row, links) {
  const rule = suggestedService(row, links);
  const source = rule && links.sources.get(rule.reference);
  const quantity = source ? serviceQuantityFor(row.input, source.unit) : null;
  const automatic = crosswalkCanApply(rule, row, quantity);
  const line = {material:row, rule, source, quantity, materialOnly:false, confirmed:automatic, automatic};
  if (!automatic) {
    const [exact] = links.servicePo.exact(row.input);
    const [fallback] = !exact && !source ? links.servicePo.candidates(row.input) : [];
    if (exact || fallback) selectServicePo(line, exact || fallback);
  }
  return line;
}

function createMaterialEstimate(takeoff, catalog, crosswalk, name) {
  const links = {
    rules:crosswalk.rules, byId:new Map(crosswalk.rules.map(rule => [rule.id, rule])),
    aliases:new Map(Object.entries(crosswalk.aliases).map(([key, id]) => [crosswalkKey(key), id])),
    sources:new Map(catalog.analysis.map(source => [source.reference, source])),
    poHints:crosswalk.poHints, servicePo:createServicePoLookup(catalog.po)
  };
  // BOE can carry project item IDs as well as catalog references.
  const catalogCodes = new Set(catalog.material.flatMap(source => [...sourceItemKeys(source)]));
  const catalogInput = takeoff.map(row => ({
    ...row, itemCode:catalogCodes.has(itemKey(row.itemCode)) ? row.itemCode : ''
  }));
  const materials = priceRows(catalogInput, [], [], [], catalog.material, catalog.exchangeRates);
  materials.forEach((row, i) => { row.itemCode = takeoff[i].itemCode; });
  return {mode:'material', name, links, rows:materials.map(row => materialServiceRow(row, links))};
}

function materialLineCosts(line) {
  const {material, rule, source, quantity, confirmed, materialOnly} = line;
  const validService = !materialOnly && source && confirmed && quantity !== null;
  const service = validService ? money(source.rate * quantity) : undefined;
  const bundled = source?.kind === 'po' ? line.poIncludesMaterial : rule?.treatment === 'Bundled';
  const included = validService && (bundled || rule.treatment === 'Service only');
  const waitForBundle = !materialOnly && bundled && !validService && material.method === 'First related PO rate';
  const serviceOnly = !materialOnly && source?.kind === 'po' && material.method === 'First related PO rate'
    && (includesServiceWork(...material.input.slice(1, 3))
      || /\bscope of work includes\b/.test(norm(material.input[2])));
  const purchase = included || waitForBundle || serviceOnly ? undefined : material.amount;
  const total = purchase === undefined && service === undefined ? undefined : money((purchase ?? 0) + (service ?? 0));
  const pending = [];
  if (!included && !waitForBundle && !serviceOnly && purchase === undefined) pending.push(material.rate === undefined ? 'Material rate unavailable' : 'Enter material quantity in Excel');
  if (!included && !waitForBundle && !serviceOnly && material.rate !== undefined) pending.push(
    material.method === 'First related PO rate' ? 'Review related material PO' : 'Review material PO rate');
  if (!materialOnly && !source) pending.push('Choose a service rule');
  if (!materialOnly && source && !confirmed) pending.push('Confirm service scope');
  if (!materialOnly && source && confirmed && quantity === null) pending.push('Enter service quantity');
  const billing = included
    ? (bundled ? 'Material included in service rate' : 'Service-only scope')
    : waitForBundle ? 'Material subtotal awaits bundled scope confirmation'
      : serviceOnly ? 'Service scope. Related material benchmark excluded.' : undefined;
  return {purchase, service, total, included, pending, billing};
}

function materialTotals(rows) {
  const total = {material:0, service:0, review:0};
  for (const row of rows) {
    const cost = materialLineCosts(row);
    total.material += cost.purchase ?? 0;
    total.service += cost.service ?? 0;
    if (cost.pending.length) total.review++;
  }
  total.material = money(total.material);
  total.service = money(total.service);
  total.combined = money(total.material + total.service);
  return total;
}

function exportMaterialEstimate(estimate) {
  const workbook = XLSX.utils.book_new();
  const headers = [...BOE_HEADERS, 'Material PO / item', 'Material PO file', 'Original material rate',
    'Original currency', 'Original material UOM', 'Material unit factor', 'Material FX rate', 'Material FX audit',
    'Service rule', 'Service reference', 'Service source file', 'Service source location', 'Service UOM',
    'Service quantity', 'Service rate (₹)', 'Service amount (₹)', 'Combined amount (₹)', 'Service scope basis',
    'Review notes', 'Input sheet', 'Input row', 'Input basis of estimate', 'Service rate source', 'Service PO date'];
  const lines = estimate.rows.map(line => {
    const {material, source, rule} = line;
    const cost = materialLineCosts(line);
    const [serial, short, long, unit, quantity] = material.input;
    const po = material.source;
    const sourceCell = serviceSourceLocation(source);
    const basis = [
      cost.billing || (po ? 'Material PO ' + po.reference : 'Material PO unavailable'),
      source ? 'Service ' + source.reference + ' · ' + sourceCell + (cost.service === undefined ? ' (pending)' : '') : ''
    ].filter(Boolean).join(' | ');
    return [serial, material.itemCode, material.boe?.description ?? (long || short),
      cost.purchase !== undefined ? numeric(quantity) : quantity, unit,
      cost.included ? undefined : material.rate, cost.purchase, basis, po?.reference, po?.name,
      po?.rate, po?.currency, po?.unit, material.unitFactor, material.fxRate, material.exchangeAudit,
      rule?.label, source?.reference, source?.name, sourceCell, source?.unit, line.quantity, source?.rate,
      cost.service, cost.total, line.materialOnly ? 'Material only' : line.automatic ? 'Automatic scope match'
        : line.confirmed ? 'Confirmed in dashboard' : source ? 'Awaiting confirmation' : '',
      cost.pending.join(' · '), material.sheet, material.row, material.boe?.basis,
      source ? (source.kind === 'po' ? 'Service PO (43 series)' : 'Rate Analysis') : '',
      source?.kind === 'po' ? source.date : undefined];
  });
  const sheet = XLSX.utils.aoa_to_sheet([
    [], ['Material and service estimate'], ['Offered Rate and Amount are the material component in INR.'],
    [], headers, ...lines
  ]);
  sheet['!merges'] = [XLSX.utils.decode_range('A2:H2'), XLSX.utils.decode_range('A3:H3')];
  sheet['!cols'] = [10,24,55,12,11,16,17,54,26,31,17,15,15,15,14,43,36,20,38,22,12,13,17,18,19,27,50,20,12,40,23,16].map(wch => ({wch}));
  sheet['!autofilter'] = {ref:'A5:AF' + (lines.length + 5)};
  for (let row = 6; row <= lines.length + 5; row++) {
    const set = (col, formula) => {
      const cell = sheet[col + row];
      if (cell?.t === 'n') { cell.f = formula; cell.z = '#,##0.00######'; }
    };
    set('F', sheet['O' + row]?.t === 'n' ? `ROUND(K${row}*N${row}*O${row},2)` : `K${row}*N${row}`);
    set('G', `ROUND(D${row}*F${row},2)`);
    set('X', `ROUND(V${row}*W${row},2)`);
    set('Y', `SUM(G${row},X${row})`);
  }
  const footer = lines.length + 6;
  const totals = materialTotals(estimate.rows);
  XLSX.utils.sheet_add_aoa(sheet, [['Subtotal of calculated costs']], {origin:'A' + footer});
  sheet['!merges'].push(XLSX.utils.decode_range('A' + footer + ':F' + footer));
  for (const [col, value] of [['G', totals.material], ['X', totals.service], ['Y', totals.combined]]) {
    XLSX.utils.sheet_add_aoa(sheet, [[value]], {origin:col + footer});
    sheet[col + footer].f = `SUM(${col}6:${col}${footer - 1})`;
    sheet[col + footer].z = '#,##0.00';
  }
  XLSX.utils.book_append_sheet(workbook, sheet, 'Material and service BOE');
  return workbook;
}

let materialDashboardState;

function showMaterialDashboard(estimate) {
  if (materialDashboardState?.estimate !== estimate) materialDashboardState = {estimate, page:0};
  renderMaterialDashboard();
  const dashboard = dashboardId('material-dashboard');
  dashboard.hidden = false;
  dashboardId('material-title').focus();
  dashboard.scrollIntoView({block:'start'});
}

function renderMaterialSummary(rows) {
  const totals = materialTotals(rows);
  dashboardId('material-cost').textContent = inr.format(totals.material);
  dashboardId('service-cost').textContent = inr.format(totals.service);
  dashboardId('combined-cost').textContent = inr.format(totals.combined);
  dashboardId('material-review-count').textContent = totals.review + ' of ' + rows.length + ' rows need review';
  const pie = dashboardId('cost-pie');
  pie.style.setProperty('--material-share', (totals.combined ? totals.material / totals.combined * 100 : 0) + '%');
  pie.classList.toggle('pie-empty', !totals.combined);
  pie.setAttribute('aria-label', 'Cost breakdown: material ' + inr.format(totals.material) + ', service ' + inr.format(totals.service));
  dashboardId('material-percent').textContent = totals.combined ? (totals.material / totals.combined * 100).toFixed(1) + '%' : '—';
  dashboardId('service-percent').textContent = totals.combined ? (totals.service / totals.combined * 100).toFixed(1) + '%' : '—';
}

function renderMaterialDashboard() {
  const {estimate, page} = materialDashboardState;
  const {rows, links, name} = estimate;
  dashboardId('material-estimate-name').textContent = name;
  renderMaterialSummary(rows);
  const body = dashboardId('material-rows');
  body.replaceChildren();
  const pages = Math.max(1, Math.ceil(rows.length / pageSize));
  dashboardId('material-page').textContent = (page + 1) + ' of ' + pages;
  dashboardId('material-prev').disabled = page === 0;
  dashboardId('material-next').disabled = page + 1 >= pages;
  for (const line of rows.slice(page * pageSize, (page + 1) * pageSize)) {
    const {material, rule, source} = line;
    const [serial, short, long, unit, quantity] = material.input;
    const tr = appendText(body, 'tr');
    appendText(tr, 'td', serial);
    const item = appendText(tr, 'td', short || long);
    appendText(item, 'p', quantity + ' ' + unit);
    if (long && short && long !== short) {
      const detail = appendText(item, 'details');
      appendText(detail, 'summary', 'Take-off description');
      appendText(detail, 'p', long);
    }
    const purchase = appendText(tr, 'td');
    const purchaseAmount = appendText(purchase, 'strong', '');
    if (material.rate !== undefined) appendText(purchase, 'p', '₹' + rateDisplay.format(material.rate) + ' / ' + unit);
    else if (material.source) appendText(purchase, 'p', sourceRateDisplay(material.source) + ' / ' + material.source.unit);
    if (material.source) appendText(purchase, 'small', material.source.reference + ' · ' + material.source.name);
    if (material.exchangeAudit) appendText(purchase, 'p', material.exchangeAudit);
    const billing = appendText(purchase, 'p', '');
    const settings = appendText(tr, 'td');
    const choose = appendText(settings, 'select');
    choose.setAttribute('aria-label', 'Service rate source for item ' + serial);
    const none = appendText(choose, 'option', 'Choose service rule');
    none.value = '';
    const materialOnly = appendText(choose, 'option', 'Material only');
    materialOnly.value = 'material-only';
    for (const candidate of links.rules) {
      const option = appendText(choose, 'option', candidate.label);
      option.value = candidate.id;
    }
    if (source?.kind === 'po') {
      const current = appendText(choose, 'option', 'Service PO ' + source.reference);
      current.value = rule.id;
    }
    choose.value = line.materialOnly ? 'material-only' : rule?.id || '';
    choose.onchange = () => {
      line.materialOnly = choose.value === 'material-only';
      line.rule = links.byId.get(choose.value);
      line.source = line.rule && links.sources.get(line.rule.reference);
      line.quantity = line.source ? serviceQuantityFor(material.input, line.source.unit) : null;
      line.confirmed = line.automatic = line.poIncludesMaterial = false;
      renderMaterialDashboard();
    };
    if (source) {
      appendText(settings, 'p', source.reference + ' · ' + rule.relationship
        + (source.kind === 'po' ? '' : ' · ' + rule.treatment));
      const basis = appendText(settings, 'details');
      appendText(basis, 'summary', 'Scope and original rate');
      appendText(basis, 'p', rule.scope);
      appendText(basis, 'p', rule.overlap);
      appendText(basis, 'small', source.name + ' · ' + serviceSourceLocation(source) +
        (source.kind === 'po' && source.date ? ' · ' + source.date : ''));
      const controls = appendText(settings, 'div');
      controls.className = 'service-controls';
      const qtyLabel = appendText(controls, 'label', 'Service quantity (' + source.unit + ')');
      const serviceQty = appendText(qtyLabel, 'input');
      serviceQty.type = 'number';
      serviceQty.min = '0';
      serviceQty.step = 'any';
      serviceQty.value = line.quantity ?? '';
      serviceQty.onchange = () => {
        const value = numeric(serviceQty.value);
        line.quantity = value !== null && value >= 0 ? value : null;
        updateLine();
        renderMaterialSummary(rows);
      };
      const scopeLabel = appendText(controls, 'label', '');
      const checked = appendText(scopeLabel, 'input');
      checked.type = 'checkbox';
      checked.checked = line.confirmed;
      const scopeState = appendText(scopeLabel, 'span', line.automatic ? 'Scope matched by rule' : 'Confirm service scope');
      checked.onchange = () => {
        line.confirmed = checked.checked;
        line.automatic = false;
        scopeState.textContent = 'Confirm service scope';
        updateLine();
        renderMaterialSummary(rows);
      };
      if (source.kind === 'po') {
        const materialLabel = appendText(controls, 'label', '');
        const materialIncluded = appendText(materialLabel, 'input');
        materialIncluded.type = 'checkbox';
        materialIncluded.checked = line.poIncludesMaterial;
        appendText(materialLabel, 'span', 'PO rate includes material');
        materialIncluded.onchange = () => {
          line.poIncludesMaterial = materialIncluded.checked;
          updateLine();
          renderMaterialSummary(rows);
        };
      }
    }
    const poPanel = appendText(settings, 'details');
    appendText(poPanel, 'summary', 'Find or use a service PO');
    const picker = appendText(poPanel, 'form');
    picker.className = 'service-po-form';
    const label = appendText(picker, 'label', 'PO / item / service line');
    const reference = appendText(label, 'input');
    reference.type = 'search';
    reference.placeholder = '4300099732 / 10 / 10';
    const apply = appendText(picker, 'button', 'Use PO reference');
    apply.type = 'submit';
    const feedback = appendText(picker, 'p', '');
    feedback.setAttribute('role', 'status');
    const applyPo = candidate => {
      selectServicePo(line, candidate);
      renderMaterialDashboard();
    };
    picker.addEventListener('submit', event => {
      event.preventDefault();
      const match = links.servicePo.find(reference.value);
      if (match) applyPo(match);
      else feedback.textContent = 'Enter a catalogued 43-series PO with its item and service line.';
    });
    poPanel.addEventListener('toggle', () => {
      if (!poPanel.open || poPanel.dataset.loaded) return;
      poPanel.dataset.loaded = 'true';
      const matches = links.servicePo.candidates(material.input, rule
        ? {...rule, unit:source?.unit} : undefined);
      if (!matches.length) {
        appendText(poPanel, 'p', 'No related service POs found for this description.');
        return;
      }
      const list = appendText(poPanel, 'ul');
      for (const candidate of matches) {
        const option = appendText(list, 'li', candidate.reference + ' · ' + (candidate.short || 'Service line'));
        appendText(option, 'p', inr.format(candidate.rate) + ' / ' + candidate.unit);
        if (candidate.description) {
          const scope = appendText(option, 'details');
          appendText(scope, 'summary', 'PO scope');
          appendText(scope, 'p', candidate.description);
        }
        const use = appendText(option, 'button', 'Use this service PO');
        use.type = 'button';
        use.className = 'candidate-action';
        use.addEventListener('click', () => applyPo(candidate));
      }
    });
    const service = appendText(tr, 'td');
    const serviceAmount = appendText(service, 'strong', '');
    if (source) appendText(service, 'p', '₹' + rateDisplay.format(source.rate) + ' / ' + source.unit);
    const combined = appendText(tr, 'td');
    const status = appendText(tr, 'td');
    function updateLine() {
      const value = materialLineCosts(line);
      purchaseAmount.textContent = value.purchase === undefined ? '—' : inr.format(value.purchase);
      serviceAmount.textContent = value.service === undefined ? '—' : inr.format(value.service);
      combined.textContent = value.total === undefined ? '—' : inr.format(value.total);
      billing.textContent = value.billing ?? '';
      billing.hidden = !value.billing;
      tr.classList.toggle('review-row', value.pending.length > 0);
      status.replaceChildren();
      appendText(status, 'strong', value.pending.length ? 'Review' : 'Calculated');
      for (const reason of value.pending) appendText(status, 'p', reason);
    }
    updateLine();
  }
}

dashboardId('material-prev').addEventListener('click', () => { materialDashboardState.page--; renderMaterialDashboard(); });
dashboardId('material-next').addEventListener('click', () => { materialDashboardState.page++; renderMaterialDashboard(); });
