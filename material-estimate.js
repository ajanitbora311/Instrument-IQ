const BOE_HEADERS = ['Sl. No.', 'Item Code', 'Item Description', 'QTY', 'UOM',
  'Offered Rate', 'Amount', 'Basis of Estimate'];
const MATERIAL_SPEC_TITLE = 'Item type or search name';

function readProcurementLayout(headings, rows) {
  if (!headings.includes('NRL MATERIAL BOM V2')) return null;
  const lookup = headings.indexOf('Procurement type lookup');
  const placeholders = headings.indexOf('Unspecified input lookup');
  const fields = headings.flatMap((name, column) => /^Specification \d+ value$/.test(name) ? [column] : []);
  if (lookup < 0 || placeholders < 0 || !fields.length) {
    throw new Error('Download a fresh material BOM template. Its procurement checklist structure is missing.');
  }
  const commonLabels = ['Tag or line reference', 'Make and model', 'Datasheet or specification reference and revision', 'Scope notes'];
  const common = commonLabels.map(label => ({label, column:headings.indexOf(label)}));
  const type = headings.indexOf('Instrument or material subtype');
  const search = headings.indexOf('Catalog search name');
  const datasheet = headings.indexOf(commonLabels[2]);
  if ([type, search, ...common.map(field => field.column)].some(column => column < 0)) {
    throw new Error('Download a fresh material BOM template. Its procurement input columns are missing.');
  }
  const definitions = new Map(rows.filter(row => present(row[lookup])).map(row => [norm(row[lookup]), {
    title:row[lookup + 1], labels:row.slice(lookup + 2, lookup + 2 + fields.length)
  }]));
  const unspecified = new Set(rows.map(row => norm(row[placeholders])));
  return {type, search, datasheet, common, fields, definitions, unspecified};
}

function readProcurementRow(layout, displayed, quantity, unit) {
  const read = column => {
    const value = displayed(column).trim();
    return !value || layout.unspecified.has(norm(value)) ? '' : value;
  };
  const type = read(layout.type);
  const definition = layout.definitions.get(norm(type));
  const title = read(layout.search) || definition?.title || type;
  const fields = layout.fields.map((column, i) => ({column, label:definition?.labels[i]}));
  const details = [...fields.map(({column, label}, i) => ({column, label:label || 'Specification ' + (i + 1)})), ...layout.common]
    .flatMap(({column, label}) => {
      const value = read(column);
      return value ? [label + ' = ' + value] : [];
    });
  const missing = [];
  if (!definition) missing.push('Instrument or material subtype');
  if (!Number.isFinite(quantity) || quantity <= 0) missing.push('QTY');
  if (!present(unit) || layout.unspecified.has(norm(unit))) missing.push('UOM');
  if (!read(layout.datasheet)) missing.push('Datasheet or specification reference and revision');
  for (const [i, {column, label}] of fields.entries()) {
    const value = read(column);
    if (label && !value) missing.push(label);
    if (definition && !label && value) missing.push('Clear unused specification ' + (i + 1));
  }
  const entered = [layout.type, layout.search, ...layout.fields, ...layout.common.map(field => field.column)]
    .some(column => present(displayed(column)));
  return {description:[title, details.join(' | ')].filter(Boolean).join('\n'), missing, entered};
}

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
    const headings = rows[start];
    const columns = headings.map(header);
    const index = inputHeaders.map(key => columns.indexOf(key));
    const basisIndex = columns.indexOf(header('Basis of Estimate'));
    const procurement = readProcurementLayout(headings, rows.slice(start + 1));
    const specificationColumn = columns.indexOf(header(MATERIAL_SPEC_TITLE));
    const materialGroup = rows.slice(0, start).find(row => row[0] === 'NRL MATERIAL BOM V1')?.[1];
    const specificationFields = materialGroup && specificationColumn >= 0
      ? headings.slice(specificationColumn + 1).map((label, offset) => ({
        label: String(label).replace(/\s*\*$/, '').trim(),
        column: specificationColumn + 1 + offset
      })).filter(field => field.label)
      : [];
    for (let i = start + 1; i < rows.length; i++) {
      const row = rows[i];
      const displayed = column => {
        if (column < 0) return '';
        const cell = sheet[XLSX.utils.encode_cell({r:i, c:column})];
        return cell ? XLSX.utils.format_cell(cell) : '';
      };
      const serial = displayed(index[0]);
      const itemCode = displayed(index[1]).trim();
      let description = String(row[index[2]] ?? '');
      const quantity = row[index[3]];
      const unit = row[index[4]];
      const basis = basisIndex < 0 ? '' : row[basisIndex];
      const procurementRow = procurement && readProcurementRow(procurement, displayed, quantity, unit);
      if (procurementRow) {
        description = procurementRow.description;
      } else if (specificationFields.length) {
        // Values entered in the template are authoritative even without cached Excel formulas.
        const title = displayed(specificationColumn).trim();
        const details = specificationFields.flatMap(({label, column}) => {
          const value = displayed(column).trim();
          return value ? [label + ' = ' + value] : [];
        });
        description = title || details.length
          ? [title || materialGroup, details.join(' | ')].filter(Boolean).join('\n')
          : '';
      }
      const entered = procurementRow
        ? procurementRow.entered || [itemCode,quantity,unit,basis].some(present)
        : [serial,itemCode,description,quantity,unit].some(present);
      if (!entered) continue;
      if (!present(itemCode) && !present(unit) && /^(grand total|sub[ -]?total|total|subtotal of calculated costs)$/i
        .test(String(description || serial).trim())) continue;
      const inputSerial = serial || (procurement || specificationFields.length ? String(i - start) : '');
      const confirmation = /^\s*Confirm before procurement\s*:\s*/i;
      const searchLines = [];
      const procurementMissing = [...(procurementRow?.missing || [])];
      for (const line of description.split(/\r?\n/)) {
        if (confirmation.test(line)) {
          procurementMissing.push(...line.replace(confirmation, '').split('|').map(value => value.trim()).filter(Boolean));
        } else {
          searchLines.push(line);
        }
      }
      const title = searchLines.find(present) || '';
      records.push({
        name:filename, sheet:name, row:i + 1, itemCode,
        boe:{description, basis, procurementMissing},
        input:[inputSerial, title, searchLines.join('\n'), unit, quantity]
      });
    }
  }
  if (!found) throw new Error('Use the material BOM template. It needs Sl. No., Item Description, QTY and UOM headers. Item Code is optional.');
  if (!records.length) throw new Error('The BOM has no material rows. Enter at least one item and upload it again.');
  return records;
}

const serviceSubjects = [
  ['pressure gauge', /\b(?:pressure gauges?|pg\s*[,;:]|dpg\b)/, 'link-1'],
  ['temperature gauge', /\b(?:temperature gauges?|temp\.? gauges?|tg bimet|bimetallic thermometer)/, 'link-2'],
  ['rotameter', /\b(?:rotameters?|variable[ -]area flow\s*meter)/, 'link-3'],
  ['flow gauge', /\bflow gauges?\b/, 'link-4'],
  ['pressure transmitter', /\b(?:pressure transmitters?|[d]?pt\s*\(\s*[dr]\s*\)|dpt\s*[,;:])/, 'link-5'],
  ['pressure switch', /\bpressure switch(?:es)?\b/, 'link-6'],
  ['temperature switch', /\btemp(?:erature)?\.? switch(?:es)?\b/, 'link-7'],
  ['solenoid valve', /\b(?:solenoid(?:[ -]operated)? valves?|sov set)\b/, 'link-8'],
  ['i/p converter', /\b(?:i\s*\/?\s*p converter|current[ -]to[ -]pressure converter)\b/, 'link-9'],
  ['thermocouple', /\bthermocouples?\b/, 'link-10'],
  ['rtd', /\b(?:rtds?|resistance temperature detectors?)\b(?!\s+(?:input|module|card))/, 'link-11'],
  ['limit switch', /\blimit switch(?:es)?\b/, 'link-12'],
  ['position transmitter', /\bposition transmitters?\b/, 'link-13'],
  ['vibration transmitter', /\bvibration transmitters?\b/, 'link-14'],
  ['proximity probe', /\b(?:proximity|vibration) probes?\b/, 'link-15'],
  ['temperature transmitter', /\b(?:temp(?:erature)?\.?\s*(?:transmitters?|tx\b))/, 'link-16'],
  ['speed probe', /\bspeed probes?\b/, 'link-17'],
  ['flow transmitter', /\bflow transmitters?\b/, 'link-18'],
  ['level switch', /\b(?:level switch(?:es)?|tuning[ -]fork(?: type)? level)\b/, 'link-22'],
  ['displacer', /\bdisplacer\b/, 'link-23'],
  ['radar level', /\b(?:radar(?:[ -]type)?\s+(?:tank\s+)?(?:level transmitters?|lt)|tank level transmitters? radar|guided[ -]wave radar|non[ -]contact radar)\b/, 'link-24'],
  ['servo level', /\b(?:servo(?:[ -]type)?\s+(?:tank\s+)?(?:level transmitters?|level gauge|lt)|tank level transmitters? servo)\b/, 'link-25'],
  ['control valve', /\b(?:control valves?|globe control)\b/, 'link-26'],
  ['cable tray', /\b(?:cable trays?|ladder trays?)\b/],
  ['cable gland', /\b(?:cable glands?|(?:cable )?glanding)\b/],
  ['cable', /\b(?:signal cables?|armou?red cables?|instrument(?:ation)? (?:signal )?cables?|cable laying|laying of cables)\b/],
  ['junction box', /\b(?:junction box(?:es)?|jb)\b/, 'link-42'],
  ['push button station', /\bpush[ -]button stations?\b/],
  ['tubing', /\b(?:instrument tubing|impulse tub(?:e|ing)|ss tub(?:e|ing)|seamless tubing|re[ -]tubing)\b/],
  ['coriolis', /\b(?:coriolis|mass flow\s*meters?)\b/],
  ['magnetic flowmeter', /\b(?:electromagnetic|magnetic|mag) flow\s*meters?\b/],
  ['vortex flowmeter', /\bvortex(?: type)? flow\s*meters?\b/],
  ['ultrasonic flowmeter', /\bultrasonic flow\s*meters?\b/],
  ['turbine flowmeter', /\bturbine flow\s*meters?\b/],
  ['level gauge', /\b(?:level gauges?|gauge glass(?: assembly)?)\b/],
  ['thermowell', /\bthermowells?\b/],
  ['orifice', /\borifice(?: plate| assembly| primary element|s)\b/],
  ['venturi', /\bventuri\b/],
  ['flow nozzle', /\bflow nozzles?\b/],
  ['on/off valve', /\b(?:shut[ -]?down valves?|on[ /-]off valves?|rosov|sdv)\b/],
  ['safety valve', /\b(?:(?:pressure |thermal )?safety valves?|pressure relief valves?|psv|tsv)\b/],
  ['flame detector', /\bflame(?:\s*\([^)]*\))? detectors?\b/],
  ['gas detector', /\b(?:(?:gas|h2s|h2|hydrocarbon|hc) detectors?)\b/],
  ['analyzer', /\banaly[sz]ers?\b/]
];

// Specific installation lines whose scope was verified in the supplied service POs.
const installationPo = [
  ['coriolis', /\bcoriolis\b/, '4300096279 / 20 / 630'],
  ['on/off valve', /\b(?:shut[ -]?down|on[ /-]off|sdv|rosov)\b/, '4300096279 / 20 / 650'],
  ['safety valve', /\b(?:pressure (?:safety|relief) valve|psv)\b/, '4300096279 / 20 / 2180'],
  ['flame detector', /\b(?:hydrocarbon|infrared|multispectrum ir|uv\/ir)\b(?![^|]*\bhydrogen\b)/, '4300099731 / 10 / 700'],
  ['analyzer', /\bparamagnetic\b/, '4300097321 / 20 / 3110'],
  ['analyzer', /\bfield[ -]mounted analy[sz]ers?\b/, '4300099731 / 10 / 620'],
  ['level gauge', /\b(?:reflex|bi[ -]colou?r|transparent)\b/, '4300099731 / 10 / 80'],
  ['level gauge', /\bmagnetic\b/, '4300099731 / 10 / 90'],
  ['radar level', /\bguided[ -]wave\b/, '4300099731 / 10 / 70']
];

function serviceSubject(text) {
  let first;
  let offset = Infinity;
  for (const subject of serviceSubjects) {
    const match = subject[1].exec(text);
    if (match && match.index < offset) {
      first = subject;
      offset = match.index;
    }
  }
  return first;
}

function remoteSeal(text) {
  return /\b(?:remote[ -]seals?\b|diaphragm[ -]seals?\b|d?pt\s*\(\s*r\s*\))/.test(text
    .replace(/\b(?:without|no)\s+(?:a\s+)?(?:remote[ -]seals?|diaphragm[ -]seals?)\b/g, ''));
}

function serviceClass(text) {
  const value = text.match(/\b(?:class|ansi|(?:flange |pressure )?rating)\s*[:#-]?\s*(125|150|300|400|600|800|900|1500|2500)\b|\b(125|150|300|400|600|800|900|1500|2500)\s*#/);
  return value ? Number(value[1] || value[2]) : null;
}

function serviceInches(text) {
  const size = text.replace(/⁄/g, '/').match(/\b(?:(\d+)[ -])?(\d+\/\d+|\d+(?:\.\d+)?)\s*(?:["″]|in(?:ch(?:es)?)?\b)/);
  if (!size) {
    const dn = text.match(/\bdn\s*(\d+)\b/);
    return dn ? ({6:.25, 8:.375, 10:.375, 15:.5, 20:.75, 25:1, 32:1.25, 40:1.5,
      50:2, 65:2.5, 80:3, 100:4, 125:5, 150:6, 200:8, 250:10, 300:12})[dn[1]] ?? null : null;
  }
  const [numerator, denominator = 1] = size[2].split('/');
  return Number(size[1] || 0) + Number(numerator) / Number(denominator);
}

function cableSize(text) {
  const size = text.match(/\b(\d+)\s*(?:twisted\s+)?(pairs?|p|triads?|t|cores?|c)\s*(?:×|x)\s*(\d+(?:\.\d+)?)\s*(?:sq\.?\s*mm|mm\s*(?:2|\^2)?)/);
  return size && `${Number(size[1])}${size[2][0]}x${Number(size[3])}mm2`;
}

function cableOutsideDiameter(text) {
  const od = text.match(/\b(?:od|outer diameter)\s*(?:=|:)?\s*(\d+(?:\.\d+)?)(?:\s*(?:-|to)\s*(\d+(?:\.\d+)?))?\s*mm\b/);
  return od && [Number(od[1]) / 25.4, Number(od[2] || od[1]) / 25.4];
}

function boxPairs(text) {
  const pairs = Number(text.match(/\b(\d+)[ -]*(?:p|pairs?)\b/)?.[1]);
  const terminals = Number(text.match(/\b(\d+)\s*(?:feed-through )?terminals?\b/)?.[1]);
  return pairs || terminals / 2 || null;
}

function serviceOperation(text) {
  if (/\b(?:install(?:ation|ing)?|erect(?:ion|ing)?|laying|glanding|re[ -]tubing)\b/.test(text)) return 'install';
  if (/\b(?:calibrat\w*|stroke check\w*)\b/.test(text)) return 'calibrate';
  if (/\b(?:repair|overhaul|servic(?:e|ing)|maintenance|testing|hydrotest\w*|dismantl\w*|commission\w*)\b/.test(text)) return 'other';
  return '';
}

function requestedService(row) {
  const [, short, long, unit] = row.input;
  const title = norm(short || long);
  const text = norm(long || short);
  const source = row.source && row.method !== 'First related PO rate' ? row.source : null;
  const subject = serviceSubject(title) || serviceSubject(text) || serviceSubject(norm(source?.short));
  const operation = /^(?:repair|overhaul|maintenance|testing|commission|dismantl|(?:testing (?:and|&) )?calibrat)/.test(title)
    ? serviceOperation(title) : 'install';
  return {title, text, unit, subject, operation, source};
}

const serviceComponent = /\b(?:spare parts?|repair kits?|trim sets?|replacement coils?|actuator only|sensor modules?|input cards?|pcb|diaphragm only)\b/;

function suggestedService(request, links) {
  const {title, text, subject, source} = request;
  const kind = subject?.[0];
  const size = serviceInches(text);
  const pick = id => links.byId.get(id);
  const alias = links.aliases.get(title.replace(/^(?:supply of|supply)\s+/, ''));
  const keyed = links.rules.find(rule => norm(rule.label) === title);
  if (keyed) return keyed;

  if (kind === 'cable tray') {
    const width = Number(text.match(/\b(\d{1,4})\s*mm\b/)?.[1]);
    if (width === 750 && /\blad[d]?er\b/.test(text) && /\bh2u\b/.test(text)) return pick('link-37');
    if (!/\b(?:gi|galvani[sz]ed|frp)\b/.test(text) || !/existing supports?/.test(text)) return;
    if (width > 0 && width <= 60) return pick('link-34');
    if (width > 60 && width <= 100) return pick('link-35');
    if (width >= 150 && width <= 300) return pick('link-36');
    return;
  }
  if (kind === 'tubing' && size && /\b(?:ss(?: ?316l?)?|stainless|316l)\b/.test(text)) {
    return size <= .5 ? pick('link-54') : size <= .75 ? pick('link-55') : undefined;
  }
  if (kind === 'cable' && /\barmou?red\b/.test(text) && /\bfrls\b/.test(text)) {
    const [min, max] = cableOutsideDiameter(text) || [];
    if (min > 0 && max <= .5) return pick('link-27');
    if (min > .5 && max <= 1) return pick('link-28');
    if (min > 1 && max <= 1.5) return pick('link-29');
  }
  if (kind === 'cable gland') {
    const [min, max] = cableOutsideDiameter(text) || [];
    if (min >= .5 && max <= .75) return pick('link-30');
    if (min >= 1 && max <= 1.5) return pick('link-31');
  }
  const sealed = {'pressure gauge':'link-19', 'pressure transmitter':'link-20', 'pressure switch':'link-21'}[kind];
  if (sealed && remoteSeal(text)) return pick(sealed);
  const hint = source && links.poHints[source.reference];
  return pick(alias || subject?.[2] || hint);
}

function crosswalkCanApply(rule, request) {
  if (!rule || request.operation !== 'install') return false;
  const {title, text, subject} = request;
  const size = serviceInches(text);
  const rating = serviceClass(text);
  if (serviceComponent.test(title)) return false;
  switch (rule.id) {
    case 'link-1':
    case 'link-5':
      return !remoteSeal(text) && !/\b(?:differential pressure|dpg|dpt)\b/.test(title);
    case 'link-3':
      return !/\bwith (?:a )?transmitter\b/.test(text);
    case 'link-2':
      return !/\b(?:capillary|skin type)\b/.test(text);
    case 'link-8':
      return (size === null || size >= .25 && size <= 1);
    case 'link-18':
      return !/\b(?:coriolis|vortex|magnetic|ultrasonic|turbine|rotameter|inline|orifice assembly|primary element|full meter)\b/.test(text);
    case 'link-19':
    case 'link-20':
    case 'link-21':
    case 'link-22':
    case 'link-23':
      return rating === null || rating <= 600;
    case 'link-24':
      return /\btank\b/.test(text) && !/\b(?:guided[ -]wave|external cage)\b/.test(text);
    case 'link-25':
      return /\btank\b/.test(text);
    case 'link-26':
      return size !== null && size <= 2 && rating !== null && rating <= 300;
    case 'link-42': {
      const pairs = boxPairs(text);
      return pairs > 0 && pairs <= 12 &&
        /existing support/.test(text) && !/\b(?:motor|lighting|power junction box)\b/.test(text);
    }
    default:
      return ['link-4','link-6','link-7','link-9','link-10','link-11','link-12',
        'link-13','link-14','link-15','link-16','link-17','link-27','link-28','link-29',
        'link-30','link-31','link-34','link-35','link-36','link-37','link-54','link-55'].includes(rule.id) ||
        (rule.relationship !== 'Scope check' && title === norm(rule.label) && !subject);
  }
}

function serviceQuantityFor(input, unit) {
  const quantity = numeric(input[4]);
  const factor = conversion(unit, input[3]);
  return quantity !== null && quantity >= 0 && factor !== null
    ? Number((quantity * factor).toPrecision(12)) : null;
}

function servicePoScope(source) {
  const short = norm(source.short).replace(/_/g, ' ');
  const heading = norm(source.description).replace(/(\d)(?=[a-z]{4})/g, '$1 ')
    .split(/scope of work|taking delivery|installation charges including|handling, shifting/)[0].slice(0, 260);
  const text = [short, heading].join(' ');
  const shortAction = serviceOperation(short);
  const bundle = /\bsupply\s*(?:and|&|,)\s*(?:complete\s+)?(?:install\w*|erect\w*)\b/;
  const installationOnly = /\b(?:installation|erection)\s*$/.test(short) && !bundle.test(short);
  const excluded = /\b(?:supervision|installation materials? for|connector kit|jointing kit|reset pb station|prefabricated[. ]+canopies|structural steel erection)(?=\b|\d)/.test(heading)
    || /\b(?:supervision|connector kit|jointing kit|reset pb station)\b/.test(short)
    || /\bexcept\b.{0,100}\b(?:psv|control valve|on[ -]off valve)\b/.test(text);
  const supply = /\bsuppl(?:y|py)\b/.test(short) && !bundle.test(short) && !shortAction;
  const operation = excluded || supply ? '' : shortAction || serviceOperation(heading);
  return {text, operation, subject:serviceSubject(short) || serviceSubject(heading),
    bundled:!installationOnly && !/\b(?:free issue|exclusive of supply|without supply|supply of [^.;]{1,45} excluded)\b/.test(heading) && bundle.test(text)};
}

function closeServiceScope(request, scope) {
  const {subject, text} = request;
  const kind = subject?.[0];
  if (kind && scope.subject?.[0] !== kind) return false;
  const source = scope.text;
  if (!kind) {
    const terms = [...termsFor(request.title)].filter(term => /[a-z]{3}/.test(term)
      && !/^(?:install|supply|erection|material|instrument|equipment|assembly|type|complete)$/.test(term));
    const sourceTerms = termsFor(source);
    if (terms.length < 2 || terms.filter(term => sourceTerms.has(term)).length < Math.ceil(terms.length * .8)) return false;
  }
  const size = serviceInches(text);
  const sourceSize = serviceInches(source);
  const rating = serviceClass(text);
  const sourceClass = serviceClass(source);
  if (kind === 'cable' && cableSize(text) !== cableSize(source)) return false;
  if (size !== null && sourceSize !== null && (/\bup\s*to\b/.test(source) ? size > sourceSize : size !== sourceSize)) return false;
  if (rating !== null && sourceClass !== null && rating !== sourceClass && !new RegExp('\\b' + rating + '\\b').test(source)) return false;
  if (['pressure gauge', 'pressure transmitter', 'pressure switch'].includes(kind)) {
    if (remoteSeal(text) !== remoteSeal(source)) return false;
    const differentialGauge = /\bdpg\b|\bdiff(?:erential)?\.? pressure gauges?\b/;
    if (differentialGauge.test(text) !== differentialGauge.test(source)) return false;
  }
  if (kind === 'radar level' && /\bguided[ -]wave\b/.test(text) !== /\bguided[ -]wave\b/.test(source)) return false;
  if (kind === 'ultrasonic flowmeter' && /\bclamp[ -]on\b/.test(text) !== /\bclamp[ -]on\b/.test(source)) return false;
  if (kind === 'coriolis' && /\b(?:remote|transmitters? only)\b/.test(source) && !/\bremote\b/.test(text)) return false;
  if (kind === 'junction box') {
    if (/\b(?:lighting|motor|power junction box)\b/.test(source) && !/\b(?:lighting|motor|power junction box)\b/.test(text)) return false;
    if (boxPairs(text) > 12 && !(boxPairs(source) >= boxPairs(text))) return false;
  }
  if (kind === 'flame detector' && /\b(?:h2|hydrogen)\b/.test(text) !== /\b(?:h2|hydrogen)\b/.test(source)) return false;
  if (kind === 'analyzer' && [/\b(?:nuclear|nucleonic|density)\b/, /\bparamagnetic\b/, /\bchromatograph\w*\b/]
    .some(technology => technology.test(source) && !technology.test(text))) return false;
  if (kind === 'analyzer' && /\b(?:pc[ -]|cabinet|shelter|sample tube|sampling unit)\b/.test(source) && !/\banaly[sz]er\b.*\bwith\b/.test(source)) return false;
  if (kind === 'thermowell' && /\b(?:temperature elements?|thermocouples?|rtds?|temperature gauges?)\b/.test(source)) return false;
  return true;
}

function createServicePoLookup(records) {
  const sources = records.filter(source => /^43\d+\s*\/\s*[^/]+\s*\/\s*[^/]+$/.test(source.reference)
    && source.kind === 'po' && Number.isFinite(source.rate) && source.rate >= 0
    && ['inr','₹'].includes(norm(source.currency)) && present(source.unit));
  const byReference = new Map();
  const descriptions = new Map();
  const scopes = new Map();
  for (const source of sources) {
    const ref = itemKey(source.reference);
    if (!byReference.has(ref)) byReference.set(ref, source);
    scopes.set(source, servicePoScope(source));
    const keys = new Set([source.short, source.description].flatMap(text => [norm(text), semanticKey(text), reviewDescriptionKey(text)]));
    for (const key of keys) {
      if (!key) continue;
      if (!descriptions.has(key)) descriptions.set(key, []);
      descriptions.get(key).push(source);
    }
  }
  let related;
  const automaticMatches = new Map();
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

  function automatic(input, request) {
    if (serviceComponent.test(request.title)) return;
    const key = [request.title, request.text, request.unit, request.operation, request.subject?.[0]].join('\n');
    if (automaticMatches.has(key)) return automaticMatches.get(key);
    const eligible = source => source && conversion(source.unit, request.unit) !== null;
    const operationMatches = source => scopes.get(source).operation === request.operation;
    const qualified = source => eligible(source) && operationMatches(source)
      && closeServiceScope(request, scopes.get(source));
    let match = exact(input).find(source => eligible(source) && operationMatches(source)
      && (request.subject ? closeServiceScope(request, scopes.get(source)) : request.title.length >= 18));
    let scopeOnly;
    if (!match && request.operation === 'install') {
      const kind = request.subject?.[0];
      for (const [subject, specification, reference] of installationPo) {
        if (kind !== subject || !specification.test(request.text)) continue;
        const source = byReference.get(itemKey(reference));
        if (eligible(source)) { match = source; break; }
        scopeOnly ||= source;
      }
    }
    if (!match && ['install', 'calibrate'].includes(request.operation)) {
      related ??= createCandidateSearch(sources);
      const queries = new Set([request.title, request.text]);
      if (request.subject) queries.add(`${request.operation} ${request.subject[0]}`);
      const instrumentCable = request.subject?.[0] === 'cable' && cableSize(request.text);
      if (instrumentCable) queries.add('laying ' + instrumentCable + ' instrumentation cable');
      const [best] = [...queries].flatMap(query => related(query, request.unit, qualified))
        .sort((a,b) => b.score - a.score || a.position - b.position);
      match = best?.source;
    }
    match ||= scopeOnly;
    automaticMatches.set(key, match);
    return match;
  }
  return {candidates, automatic, scope:source => scopes.get(source), find:reference => byReference.get(itemKey(reference))};
}

function servicePoRule(source, scope) {
  return {id:'po:' + source.reference, label:source.short || 'Service PO', reference:source.reference,
    relationship:'Service PO', treatment:scope.bundled ? 'Bundled' : 'Separate',
    scope:source.description || source.short,
    overlap:scope.bundled ? 'The PO scope includes material supply.' : 'The estimate carries material separately.'};
}

function selectServicePo(line, source, lookup, automatic = false) {
  line.rule = servicePoRule(source, lookup.scope(source));
  line.source = source;
  line.quantity = serviceQuantityFor(line.material.input, source.unit);
  line.materialOnly = false;
  line.confirmed = line.automatic = automatic;
  line.poIncludesMaterial = line.rule.treatment === 'Bundled';
}

function serviceSourceLocation(source) {
  if (!source) return '';
  return source.kind === 'po' ? source.sheet + ' · line ' + source.row : source.sheet + '!T' + source.row;
}

function materialServiceRow(row, links) {
  const request = requestedService(row);
  const rule = suggestedService(request, links);
  const source = rule && links.sources.get(rule.reference);
  const quantity = source ? serviceQuantityFor(row.input, source.unit) : null;
  const scopeMatches = !!source && Number.isFinite(source.rate) && source.rate >= 0 && crosswalkCanApply(rule, request);
  const automatic = scopeMatches && conversion(source.unit, request.unit) !== null;
  const line = {material:row, rule, source, quantity, materialOnly:false, confirmed:automatic, automatic};
  if (!automatic) {
    const match = links.servicePo.automatic(row.input, request);
    if (match) selectServicePo(line, match, links.servicePo, true);
    else if (scopeMatches) line.confirmed = line.automatic = true;
    else {
      line.rule = undefined;
      line.source = undefined;
      line.quantity = null;
    }
  }
  return line;
}

function createMaterialEstimate(takeoff, catalog, crosswalk, name) {
  const links = {
    rules:crosswalk.rules, byId:new Map(crosswalk.rules.map(rule => [rule.id, rule])),
    aliases:new Map(Object.entries(crosswalk.aliases).map(([key, id]) => [norm(key), id])),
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
  if (material.boe?.procurementMissing?.length) {
    pending.push('Procurement details missing · ' + material.boe.procurementMissing.join(' · '));
  }
  if (!included && !waitForBundle && !serviceOnly && purchase === undefined) pending.push(material.rate === undefined ? 'Material rate unavailable' : 'Enter material quantity in Excel');
  if (!included && !waitForBundle && !serviceOnly && material.rate !== undefined) pending.push(
    material.method === 'First related PO rate' ? 'Review related material PO' : 'Review material PO rate');
  if (!materialOnly && !source) pending.push('No defensible service match');
  if (!materialOnly && source && !confirmed) pending.push('Confirm service scope');
  if (!materialOnly && source && confirmed && quantity === null) pending.push('Enter service quantity in ' + source.unit);
  const billing = included
    ? (bundled ? 'Material included in service rate' : 'Service-only scope')
    : waitForBundle ? 'Material subtotal awaits bundled scope confirmation'
      : serviceOnly ? 'Service scope. Related material benchmark excluded.' : undefined;
  return {purchase, service, total, included, pending, billing};
}

function materialTotals(rows) {
  const total = {material:0, service:0, servicePriced:0, serviceReview:0};
  for (const row of rows) {
    const cost = materialLineCosts(row);
    total.material += cost.purchase ?? 0;
    total.service += cost.service ?? 0;
    if (cost.service !== undefined) total.servicePriced++;
    else if (!row.materialOnly) total.serviceReview++;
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
  dashboardId('material-review-count').textContent = totals.servicePriced + ' service lines priced · ' + totals.serviceReview + ' need service review';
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
      const scopeState = appendText(scopeLabel, 'span', line.automatic ? 'Service rate selected automatically' : 'Include service in estimate');
      checked.onchange = () => {
        line.confirmed = checked.checked;
        line.automatic = false;
        scopeState.textContent = 'Include service in estimate';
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
      selectServicePo(line, candidate, links.servicePo);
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
