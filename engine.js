const HEAD = {
  boq: ['SL. NO.', 'SHORT DESCRIPTION', 'JOB DESCRIPTION/ ACTIVITIES/LONG DESCRIPTION', 'UNIT', 'QUANTITY'],
  sor: ['ITEM CODE', 'DESCRIPTION', 'UNIT', 'RATE (₹)'],
  po: ['PO NUMBER', 'ITEM NUMBER', 'SERVICE LINE', 'DESCRIPTION', 'UNIT', 'RATE (₹)']
};

const OUTPUT = ['RATE (₹)', 'AMOUNT (₹)', 'RATE SOURCE (NRL SOR 2023)', 'RATE SOURCE (NRL POs)',
  'RATE SOURCE (to be mentioned)', 'Reference', 'Unit Conversion', 'Status', 'Review Reason',
  'Source Workbook', 'Source Sheet', 'Source Row', 'Source Description', 'Original Source Rate', 'Original Unit', 'Match Method', 'Input Sheet', 'Input Row', 'Input Item Code', 'Original Currency', 'Exchange Rate Audit', 'Unit Conversion Factor', 'FX Rate (INR per source currency)'];

const norm = value => String(value ?? '').normalize('NFKC').toLowerCase().replace(/[‐‑–—]/g, '-').replace(/\s+/g, ' ').trim();
const header = value => norm(value).replace(/[^a-z0-9]/g, '');
const present = value => String(value ?? '').trim() !== '';
const aliases = {
  slno: ['sl', 'sno', 'serialno'], shortdescription: ['shorttext'],
  jobdescriptionactivitieslongdescription: ['jobdescription', 'activities', 'longdescription', 'jobdescriptionlongdescription'],
  unit: ['uom', 'unitofmeasure'], quantity: ['qty'], itemcode: ['soritemcode', 'soritemno', 'soritem', 'itemno', 'itemnumber', 'sorcode', 'scheduleitemcode', 'code'],
  description: ['jobdescription', 'servicedescription', 'servicedetails', 'servicetext', 'longdescription', 'longtext', 'activitydescription', 'materialdescription', 'itemdescription', 'shortdescription', 'shorttext', 'jobdescriptionactivitieslongdescription'],
  rate: ['unitrate', 'unitprice', 'rateinr', 'unitrateinr', 'rateperunit', 'netprice', 'priceperunit', 'price', 'unitpriceinr', 'netunitprice'],
  ponumber: ['po', 'pono', 'purchaseorderno', 'purchaseordernumber', 'purchasingdocument', 'ebeln'], itemnumber: ['itemno', 'poitem', 'poitemnumber', 'poitemno', 'ebelp', 'item'],
  serviceline: ['servicelineno', 'servicelinenumber', 'servicelineid', 'line', 'lineitem', 'serviceno']
};

function readBook(workbook, kind, name) {
  const result = [];
  let found = false;
  let missing = HEAD[kind];
  for (const sheet of workbook.SheetNames) {
    const ws = workbook.Sheets[sheet];
    if (!ws['!ref']) continue;
    const end = XLSX.utils.decode_range(ws['!ref']).e;
    if (end.r > 100000 || end.c > 300) throw new Error(name + ' has a sheet exceeding 100,001 rows or 301 columns.');
    const raw = XLSX.utils.sheet_to_json(ws, {header: 1, raw: true, defval: '', blankrows: true, range: 0});
    let indexes;
    const start = raw.findIndex((row, i) => {
      if (i > 99) return false;
      const keys = row.map(header);
      indexes = HEAD[kind].map(label => {
        const key = header(label);
        const exact = keys.indexOf(key);
        return exact >= 0 ? exact : keys.findIndex(k => aliases[key]?.includes(k));
      });
      const absent = HEAD[kind].filter((_, column) => indexes[column] < 0);
      if (absent.length < missing.length) missing = absent;
      if (kind === 'boq') return indexes[3] >= 0 && indexes[4] >= 0 && (indexes[1] >= 0 || indexes[2] >= 0);
      return !absent.length && new Set(indexes).size === indexes.length;
    });
    if (start < 0) continue;
    found = true;
    const itemColumn = kind === 'boq' ? raw[start].findIndex(value =>
      ['itemcode', 'itemreference', 'sourceitemcode', 'soritemcode', 'materialcode', 'item'].includes(header(value))) : -1;
    const currencyIndex = raw[start].findIndex(value => ['currency', 'currencycode', 'waers'].includes(header(value)));
    for (let i = start + 1; i < raw.length; i++) {
      const cells = indexes.map(index => {
        if (index < 0) return '';
        const cell = ws[XLSX.utils.encode_cell({r:i, c:index})];
        return kind === 'boq' && cell?.f && !present(raw[i][index]) ? '=' + cell.f : raw[i][index];
      });
      const itemCell = itemColumn < 0 ? undefined : ws[XLSX.utils.encode_cell({r:i, c:itemColumn})];
      const itemCode = itemCell ? XLSX.utils.format_cell(itemCell) : '';
      if (!cells.some(present) && !present(itemCode)) continue;
      const displayed = j => {
        if (indexes[j] < 0) return '';
        const cell = ws[XLSX.utils.encode_cell({r: i, c: indexes[j]})];
        return cell ? (cell.w ?? XLSX.utils.format_cell(cell)) : '';
      };
      const provenance = {name, sheet, row: i + 1};
      if (kind === 'boq') {
        const summary = /^(grand total|sub[ -]?total|total)$/.test(norm(cells[1] || cells[0]))
          && !present(cells[2]) && !present(cells[3]);
        if (summary && !present(itemCode)) continue;
        result.push({...provenance, summary, itemCode, input:[displayed(0) || cells[0], ...cells.slice(1)]});
        continue;
      }
      const [description, unit, rate] = cells.slice(-3);
      const currency = currencyIndex >= 0 ? norm(raw[i][currencyIndex]) : '';
      const references = cells.slice(0, -3).map((_, j) => displayed(j));
      if (/^(grand total|sub[ -]?total|total)$/.test(norm(description)) && !present(unit)) continue;
      if (!present(description)) continue;
      result.push({...provenance, kind, description, unit, rate: currency && !['inr', '₹', 'rs', 'rs.'].includes(currency) ? null : numeric(rate),
        reference: references.every(present) ? references.join(' / ') : ''});
    }
  }
  if (!found) throw new Error(name + (missing.length && missing.length < HEAD[kind].length ? ' is missing these headers: ' + missing.join(', ') : ' needs these headers within the first 100 rows: ' + HEAD[kind].join(', ')));
  if (!result.length) throw new Error(name + ' has no ' + (kind === 'boq' ? 'estimate' : 'rate') + ' rows.');
  return result;
}

function numeric(value) {
  if (typeof value === 'number') return Number.isFinite(value) ? value : null;
  const input = String(value ?? '').trim().replace(/^(₹|INR)\s*/i, '');
  if (!/^(?:\d+(?:\.\d+)?|\.\d+|\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d{1,2}(?:,\d{2})*,\d{3}(?:\.\d+)?)$/.test(input)) return null;
  const number = Number(input.replace(/,/g, ''));
  return Number.isFinite(number) ? number : null;
}

const units = new Map();
for (const [dimension, factor, symbols] of [
  ['count', 1, 'ea|each|no|nos|number|numbers|pc|pcs|piece|pieces'],
  ['length', 1, 'm|mtr|mtrs|metre|meter|metres|meters'],
  ['length', .001, 'mm|millimetre|millimeter'],
  ['length', .01, 'cm|centimetre|centimeter'],
  ['length', 1000, 'km|kilometre|kilometer'],
  ['length', .3048, 'ft|foot|feet'],
  ['area', 1, 'm2|m^2|sq m|sqm'],
  ['area', .09290304, 'ft2|ft^2|sq ft|sqft'],
  ['mass', 1, 'kg|kilogram|kilograms'],
  ['mass', 1000, 't|mt|tonne|tonnes|metric ton'],
  ['time', 1, 'h|hr|hrs|hour|hours']
]) {
  for (const symbol of symbols.split('|')) units.set(symbol, {dimension, factor});
}

function conversion(from, to) {
  const a = norm(from).replace(/\.$/, '');
  const b = norm(to).replace(/\.$/, '');
  if (!a || !b) return null;
  if (a === b) return 1;
  const source = units.get(a);
  const target = units.get(b);
  return source && target && source.dimension === target.dimension ? target.factor / source.factor : null;
}

const decimal = number => Number(number.toPrecision(12)).toString();
const money = amount => Math.round((amount + Number.EPSILON * Math.abs(amount)) * 100) / 100;

function itemKey(value) {
  return norm(value).replace(/^sl\.?\s*no\.?(?:\s+|(?=\d))/, '').replace(/\s*\/\s*/g, '/');
}

function sourceItemKeys(source) {
  return new Set([source.reference, source.material].map(itemKey).filter(Boolean));
}

function materialDescriptions(item) {
  const prefix = item.short + ' · ';
  const long = item.short && item.description.startsWith(prefix)
    ? item.description.slice(prefix.length) : item.description;
  return {short:[item.short, item.description], full:[item.description, long, item.short + ' ' + long]};
}

function rateMatch(source, unit, qty, exchange) {
  const factor = conversion(source.unit, unit);
  if (factor === null || !Number.isFinite(source.rate) || source.rate < 0 || !source.reference) return null;
  const rate = exchange ? money(source.rate * factor * exchange.rate) : source.rate * factor;
  const amount = qty === null ? undefined : money(rate * qty);
  if (!Number.isFinite(rate) || (amount !== undefined && !Number.isFinite(amount))) return null;
  const audit = norm(source.unit) === norm(unit) ? '' :
    '1 ' + unit + ' = ' + decimal(factor) + ' ' + source.unit +
    (exchange ? '' : '; ₹' + decimal(source.rate) + ' × ' + decimal(factor) + ' = ₹' + decimal(rate) + ' / ' + unit);
  const exchangeAudit = exchange
    ? source.currency + ' ' + decimal(source.rate) + ' × ' + decimal(factor) + ' (unit factor) × ' +
      decimal(exchange.rate) + ' INR/' + source.currency + ' = ₹' + rate.toFixed(2) + ' per ' + unit +
      ' · Federal Reserve via FRED · ' + exchange.date + ' · ' + exchange.series
    : '';
  return {source, rate, amount, audit, exchangeAudit, unitFactor:factor, fxRate:exchange?.rate};
}

function includesServiceWork(...descriptions) {
  return descriptions.some(value => {
    const text = norm(value);
    return /(?:^|[;.:]\s*|\b(?:and|including|for|with)\s+)(?:install(?:ation|ing)?|dismantl(?:e|ing)|commission(?:ing)?|overhaul(?:ing)?|retrofit(?:ting)?|remov(?:e|al)|replac(?:e|ement)|erect(?:ion)?)\b(?!\s+(?:kit|tool|hardware|accessories)\b)/.test(text)
      || /\b(?:calibration|repair|testing|maintenance|servicing|fabrication|mounting)\s+(?:of|and)\b/.test(text)
      || /^(?:test|repair|calibrate|mount|fabricate|service)\s+(?:the|a|an)\b/.test(text);
  });
}

function rateFromCatalogSource(source, unit, quantity, exchangeRates) {
  const currency = norm(source.currency || (source.kind === 'material' ? '' : 'INR'));
  if (['inr', '₹'].includes(currency)) return rateMatch(source, unit, quantity);
  const exchange = exchangeRates[currency.toUpperCase()]?.[source.date];
  if (exchange && Number.isFinite(exchange.rate) && exchange.rate > 0) return rateMatch(source, unit, quantity, exchange);
  return rateMatch(source, unit, null) ? {source} : null;
}

function applyCatalogCandidate(row, source, exchangeRates = {}) {
  const [, short, long, unit, quantity] = row.input;
  const code = itemKey(row.itemCode);
  if (row.summary || (code && !sourceItemKeys(source).has(code))
      || (source.kind === 'material' && includesServiceWork(short, long))) return null;
  const parsed = numeric(quantity);
  const qty = parsed !== null && parsed >= 0 ? parsed : null;
  const match = rateFromCatalogSource(source, unit, qty, exchangeRates);
  if (!match) return null;
  const reason = match.rate === undefined
    ? 'Source selected in the dashboard. INR conversion requires a verified exchange rate.'
    : qty === null
      ? 'Source selected in the dashboard. Enter a valid quantity to calculate the amount.'
      : 'Source selected in the dashboard. Rate and amount are for review.';
  return {...row, ...match, method:'Selected from related sources', status:'Review', reason};
}

function fillRelatedPoRates(rows, sources, exchangeRates) {
  if (!sources.length || typeof createRelatedSearch !== 'function') return rows;
  let lookup;
  for (const [index, row] of rows.entries()) {
    if (row.rate !== undefined || row.summary || row.status !== 'Review') continue;
    const [, short, long, unit, quantity] = row.input;
    if (!present(unit) || ![short, long, row.itemCode].some(present)) continue;
    lookup ??= createRelatedSearch(sources);
    const parsedQty = numeric(quantity);
    const qty = parsedQty !== null && parsedQty >= 0 ? parsedQty : null;
    const isPoRate = source => ['po', 'material'].includes(source.kind)
      && source.reference && Number.isFinite(source.rate) && source.rate >= 0;
    const usableSource = source => {
      if (!isPoRate(source)) return false;
      const currency = norm(source.currency || (source.kind === 'material' ? '' : 'INR'));
      const exchange = exchangeRates[currency.toUpperCase()]?.[source.date];
      return ['inr', '₹'].includes(currency) || (Number.isFinite(exchange?.rate) && exchange.rate > 0);
    };
    const [source] = lookup(row, usableSource);
    const match = source && rateFromCatalogSource(source, unit, qty, exchangeRates);
    if (!match) {
      if (!row.source) {
        const [original] = lookup(row, isPoRate);
        if (original) rows[index] = {...row, source:original, method:'First related PO rate',
          reason:'Related PO rate shown in source currency. INR conversion requires a verified exchange rate.'};
      }
      continue;
    }
    rows[index] = {...row, ...match, status:'Review', method:'First related PO rate',
      reason:qty === null
        ? 'Related PO rate. Enter a valid quantity to calculate the amount.'
        : 'Related PO rate. Verify the full specification and scope before use.'};
  }
  return rows;
}

function uniqueRates(matches) {
  return [...new Map(matches.map(match => [
    JSON.stringify([match.source.reference, norm(match.source.unit), match.source.rate]), match
  ])).values()];
}

function priceRows(boq, sor, po, analysis = [], material = [], exchangeRates = {}) {
  const normalize = typeof semanticKey === 'function' ? semanticKey : norm;
  const relaxed = typeof reviewDescriptionKey === 'function' ? reviewDescriptionKey : norm;
  const signature = typeof pricingSignature === 'function' ? pricingSignature : () => '';
  const makeIndex = (records, keyOf) => {
    const index = new Map();
    for (const record of records) {
      for (const key of new Set([keyOf(record.description), keyOf(record.short)].filter(Boolean))) {
        if (!index.has(key)) index.set(key, []);
        index.get(key).push(record);
      }
    }
    return index;
  };
  const pricingSources = [sor, po, analysis];
  const itemIndexes = pricingSources.map(records => {
    const index = new Map();
    for (const record of records) for (const key of sourceItemKeys(record)) {
      if (!index.has(key)) index.set(key, []);
      index.get(key).push(record);
    }
    return index;
  });
  const catalog = pricingSources.flatMap((records, tier) => tier === 1
    ? [{index:new Map([['service', records]]), keyOf:() => 'service', method:'Service PO match'}]
    : [
    {index:makeIndex(records, norm), keyOf:norm, method:'Exact description'},
    {index:makeIndex(records, normalize), keyOf:normalize, method:'Equivalent terminology'},
    {index:makeIndex(records, signature), keyOf:signature, method:'Semantic match'},
    {index:makeIndex(records, relaxed), keyOf:relaxed, method:'Description formatting match'}
  ]);
  const comparisons = [norm, normalize, signature, relaxed];
  const serviceOrder = new Map(po.map((source, position) => [source, position]));
  const serviceIndexes = comparisons.map(compare => {
    const full = new Map();
    for (const source of po) {
      const key = compare(source.description);
      if (!key) continue;
      if (!full.has(key)) full.set(key, []);
      full.get(key).push(source);
    }
    return {compare, short:makeIndex(po, compare), full};
  });
  function serviceCandidates(value, field) {
    const hits = new Set();
    for (const search of serviceIndexes) {
      const key = search.compare(value);
      const index = field === 'Long description' ? search.full : search.short;
      if (key) for (const source of index.get(key) || []) hits.add(source);
    }
    return [...hits].sort((a, b) => serviceOrder.get(a) - serviceOrder.get(b));
  }
  const materialKey = value => relaxed(value)
    .replace(/^(?:supply of|supply only:?|supply|procurement of|purchase of)\s+/, '')
    .replace(/\s*([,;:])\s*/g, '$1');
  const materialIndex = new Map();
  for (const source of material) {
    const descriptions = materialDescriptions(source);
    for (const key of new Set([...sourceItemKeys(source), ...descriptions.short.map(materialKey),
      ...descriptions.full.map(materialKey)].filter(Boolean))) {
      if (!materialIndex.has(key)) materialIndex.set(key, []);
      materialIndex.get(key).push(source);
    }
  }
  const rows = boq.map(row => {
    const [, short, long, unit, quantity] = row.input;
    // Non-PO work rates use the full activity description when supplied.
    const key = norm(present(long) ? long : short);
    const parsedQty = numeric(quantity);
    const qty = parsedQty !== null && parsedQty >= 0 ? parsedQty : null;
    const review = reason => ({...row, status: 'Review', reason});
    const withRate = (match, method, reviewReason) => {
      if (qty === null) return {...review('Rate found. Enter a valid quantity to calculate the amount.'), ...match, method};
      if (reviewReason) return {...review(reviewReason), ...match, method};
      return {...row, ...match, method, status:'Priced'};
    };
    if (row.summary) return review('Subtotal or total copied from the input workbook.');
    const explicitCode = itemKey(row.itemCode);
    const inlineCode = [short, long].map(itemKey).find(value => itemIndexes.some(index => index.has(value)) || materialIndex.get(value)?.some(source => sourceItemKeys(source).has(value)));
    const code = explicitCode || inlineCode;
    const description = [long, short].find(value => present(value) && (!code || itemKey(value) !== code));
    if ((!key && !code) || !present(unit)) return review('Check the description or item code, unit and quantity.');
    if (explicitCode && inlineCode && explicitCode !== inlineCode) return review('The input contains conflicting item codes.');
    const tiers = code ? itemIndexes.map(index => ({index, keyOf:() => code, method:'Item code'})) : catalog;
    for (const {index, keyOf, method} of tiers) {
      const matchKey = keyOf(description);
      const candidates = index.get(matchKey) || [];
      const service = method === 'Service PO match' || candidates[0]?.kind === 'po';
      if (service) {
        const fields = [[short, 'Short description'], [long, 'Long description'], [long, 'Item title in long description']]
          .filter(([value]) => present(value) && (!code || itemKey(value) !== code));
        if (!fields.length && code) fields.push(['', 'Item code']);
        for (const [value, field] of fields) {
          for (const source of code ? candidates : serviceCandidates(value, field)) {
            const texts = field === 'Long description' ? [source.description] : [source.short, source.description];
            if (code && value && !comparisons.some(compare => {
              const key = compare(value);
              return key && texts.some(text => compare(text) === key);
            })) continue;
            const match = rateMatch(source, unit, qty);
            if (match) return withRate(match, field + ' · service PO',
              'First defensible service PO rate. Verify the scope before using it.');
          }
        }
        continue;
      }
      const matches = candidates.flatMap(source => {
        if (code && description && !comparisons.some(compare => {
          const value = compare(description);
          return value && [source.description, source.short].some(text => compare(text) === value);
        })) return [];
        if (!code && present(long) && keyOf(source.description) !== matchKey
            && !(method === 'Semantic match' && keyOf(source.short) === matchKey)) return [];
        const match = rateMatch(source, unit, qty);
        return match ? [match] : [];
      });
      const unique = uniqueRates(matches);
      if (unique.length > 1) {
        const labels = {sor:'NRL SOR', po:'service PO', analysis:'rate analysis'};
        return withRate(matches[0], method,
          'First defensible ' + labels[matches[0].source.kind] + ' rate. Multiple records match. Verify the reference.');
      }
      if (unique.length === 1) return withRate(unique[0], method, method === 'Description formatting match'
        ? 'Equivalent description formatting. Verify the source before using the rate.'
        : undefined);
    }
    const serviceScope = includesServiceWork(short, long);
    if (!serviceScope) {
      const fields = [[short, 'short', 'Short description'], [long, 'full', 'Long description'],
        [long, 'short', 'Item title in long description']]
        .filter(([value]) => present(value) && (!code || itemKey(value) !== code));
      if (!fields.length && code) fields.push(['', 'short', 'Item code']);
      for (const [value, type, field] of fields) {
        const key = materialKey(value);
        if (!key && value) continue;
        const candidates = materialIndex.get(code || key) || [];
        for (const source of candidates) {
          if (code && !sourceItemKeys(source).has(code)) continue;
          if (key && !materialDescriptions(source)[type].some(text => materialKey(text) === key)) continue;
          const method = field + ' · material PO';
          const match = rateFromCatalogSource(source, unit, qty, exchangeRates);
          if (!match) continue;
          if (match.rate === undefined) return {
            ...review('Material PO rate shown in source currency. INR conversion requires a verified exchange rate.'),
            source, method
          };
          return withRate(match, method, 'First defensible material PO rate. Verify the specification before using it.');
        }
      }
    }
    if (code) return review('No eligible rate for this item code and description. Check the reference, scope and unit.');
    return review(catalog.some(({index, keyOf, method}) => method !== 'Service PO match' && index.has(keyOf(present(long) ? long : short)))
      ? 'Matching description found, but its rate, reference or unit conversion could not be verified.'
      : 'No defensible description match in the fixed rate catalog.');
  });
  return po.length || material.length
    ? fillRelatedPoRates(rows, [...sor, ...po, ...analysis, ...material], exchangeRates)
    : rows;
}

function exportRows(rows, material = []) {
  const workbook = XLSX.utils.book_new();
  const data = rows.map(result => {
    const s = result.source;
    const input = result.input.slice();
    if (result.amount !== undefined) input[4] = numeric(input[4]);
    return [...input, result.rate, result.amount, s?.kind === 'sor' ? s.reference : '',
      s?.kind === 'po' ? s.reference : '', s?.kind === 'analysis' ? 'Rate analysis · ' + s.reference : s?.kind === 'material' ? 'Material PO · ' + s.reference : '', s?.reference, result.audit, result.status,
      result.reason, s?.name, s?.sheet, s?.row, s?.description, s?.rate, s?.unit, result.method, result.sheet, result.row, result.itemCode, s ? (s.currency || (s.kind === 'material' ? 'Unspecified' : 'INR')) : undefined, result.exchangeAudit, result.unitFactor, result.fxRate];
  });
  const ws = XLSX.utils.aoa_to_sheet([[...HEAD.boq, ...OUTPUT], ...data]);
  const lastItemRow = data.length + 1;
  const footerRow = lastItemRow + 1;
  XLSX.utils.sheet_add_aoa(ws, [['TOTAL (priced rows)', null, null, null, null, null, estimateTotal(rows)]],
    {origin:'A' + footerRow});
  ws['!merges'] = [XLSX.utils.decode_range('A' + footerRow + ':F' + footerRow)];
  ws['!cols'] = [10, 30, 50, 12, 14, 16, 18, 27, 27, 27, 26, 52, 14, 55, 26, 20, 14, 45, 20, 16, 26, 22, 12, 20, 18, 60, 23, 34].map(wch => ({wch}));
  ws['!autofilter'] = {ref: 'A1:AB' + lastItemRow};
  for (let i = 2; i <= lastItemRow; i++) {
    const rate = ws['F' + i];
    const amount = ws['G' + i];
    if (rate?.t === 'n') {
      rate.f = ws['AB' + i]?.t === 'n'
        ? 'ROUND(S' + i + '*AA' + i + '*AB' + i + ',2)'
        : 'S' + i + '*AA' + i;
      rate.z = '0.00######';
    }
    if (amount?.t === 'n') {
      amount.f = 'ROUND(E' + i + '*F' + i + ',2)';
      amount.z = '#,##0.00';
    }
  }
  const total = ws['G' + footerRow];
  if (rows.length) total.f = 'SUMIF(M2:M' + lastItemRow + ',"Priced",G2:G' + lastItemRow + ')';
  total.z = '#,##0.00';
  XLSX.utils.book_append_sheet(workbook, ws, 'Instrumentation estimate');
  const materialIndexes = {short:new Map(), full:new Map(), item:new Map()};
  for (const item of material) {
    const descriptions = materialDescriptions(item);
    const keys = {short:descriptions.short.map(norm), full:descriptions.full.map(norm), item:sourceItemKeys(item)};
    for (const [type, values] of Object.entries(keys)) {
      const index = materialIndexes[type];
      for (const key of new Set([...values].filter(Boolean))) {
        if (!index.has(key)) index.set(key, []);
        index.get(key).push(item);
      }
    }
  }
  const evidence = [];
  for (const row of rows) {
    if (row.status !== 'Review') continue;
    const [serial, short, long] = row.input;
    const codeMatches = [row.itemCode, short, long].flatMap(value => materialIndexes.item.get(itemKey(value)) || []);
    const descriptionMatches = present(long) ? materialIndexes.full.get(norm(long)) : materialIndexes.short.get(norm(short));
    for (const item of new Set([...codeMatches, ...(descriptionMatches || [])])) {
      evidence.push([serial, row.sheet, row.row, item.reference, item.description, item.unit, item.rate,
        item.currency, item.name, item.sheet, item.row]);
    }
  }
  if (evidence.length) {
    const sheet = XLSX.utils.aoa_to_sheet([['Take-off SL. NO.', 'Take-off Sheet', 'Take-off Row',
      'Material PO / Item', 'Description', 'Unit', 'Reported Price', 'Currency', 'Source File', 'Order', 'Item Index'], ...evidence]);
    sheet['!cols'] = [16, 20, 14, 26, 62, 12, 18, 14, 48, 14, 14].map(wch => ({wch}));
    XLSX.utils.book_append_sheet(workbook, sheet, 'Material references for review');
  }
  return workbook;
}

const estimateTotal = rows => money(rows.reduce((sum, row) => sum + (row.status === 'Priced' ? (row.amount ?? 0) : 0), 0));
