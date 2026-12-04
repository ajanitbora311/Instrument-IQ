// Only interchangeable instrumentation terms are normalized for automatic pricing.
// Quantities, punctuation, ratings, materials and scope qualifiers remain in the key.
const equivalentTerms = [
  [/\b(?:instal\.|(?:installing|installed|installation|install)\b)\s*(?:of\b)?/g, 'install '],
  [/\b(?:calibrating|calibrated|calibration|calibrate)\b\s*(?:of\b)?/g, 'calibrate '],
  [/\b(?:testing|tested|test)\b\s*(?:of\b)?/g, 'test '],
  [/\b(?:laying of|laying|lay)\b/g, 'lay'],
  [/\b(?:cables|cable)\b/g, 'cable'],
  [/\b(?:junction boxes|junction box|jbs|jb)\b/g, 'junction box'],
  [/\b(?:weather proof|weather-proof|weatherproof|wp)\b/g, 'weatherproof'],
  [/\b(?:ex-proof|ex proof|exproof)\b/g, 'ex-proof'],
  [/\b(?:up to|upto)\b/g, 'up to'],
  [/\b(?:supply and installation|supply & installation|supply and install|supply & install)\b/g, 'supply and install'],
  [/\b(?:stainless steel|ss)\b/g, 'stainless steel'],
  [/\b(?:outer diameter|od)\b/g, 'outer diameter'],
  [/\b(?:instru?\.|instr\.|instruments?)\s*/g, 'instrument '],
  [/\btransmitters\b/g, 'transmitter']
];

function semanticKey(value) {
  let phrase = norm(value);
  for (const [pattern, term] of equivalentTerms) phrase = phrase.replace(pattern, term);
  return phrase.replace(/\s+/g, ' ').trim();
}


// Move a single action to a consistent position in passive and active descriptions.
// Keep the remaining words and specification punctuation in their original order.
function pricingSignature(value) {
  const words = semanticKey(value)
    .replace(/\b(?:to be|shall be|is to be)\s+(?=(?:install|calibrate|test|lay)\b)/g, '')
    .replace(/\b(?:a|an|the)\b/g, '')
    .replace(/\s+/g, ' ').trim();
  const actions = [...words.matchAll(/\b(?:install|calibrate|test|lay|supply|remove|repair|replace|fabricate|erect|commission|terminate)\b/g)];
  if (actions.length !== 1 || !['install', 'calibrate', 'test', 'lay'].includes(actions[0][0])) return '';
  if (/\b(?:no|not|without|except|excluding|exclude|only|optional|before|after|if)\b/.test(words)) return '';
  const [{0:action, index}] = actions;
  if (index !== 0 && index + action.length !== words.length) return '';
  const subject = (words.slice(0, index) + ' ' + words.slice(index + action.length)).replace(/\s+/g, ' ').trim();
  return (subject.match(/[\p{L}\p{N}]+/gu) || []).length >= 2 ? action + ' ' + subject : '';
}

// Normalize editorial label formatting while retaining technical identifiers and values.
function reviewDescriptionKey(value) {
  return semanticKey(value)
    .replace(/^sl\.?\s*(?:no\.?\s*)?\d+(?:\.\d+)*[.)]?\s+(?=[a-z])/, '')
    .replace(/\b(tag|part|model)\s+(?:no\b\.?|number\b)\s*[:#=-]?\s*(?=[a-z0-9])/g, '$1 ')
    .replace(/\b(tag|part|model)\s*(?:#)?\s*[:=-]\s*(?=[a-z0-9])/g, '$1 ')
    .replace(/\bp\s*\/\s*n\s*[:=-]?\s*(?=[a-z0-9])/g, 'part ')
    .replace(/(?<!\d)[,;:](?=\s*[^\d\s])/g, ' ')
    .replace(/\s+/g, ' ').trim();
}

const commonWords = new Set(['a', 'an', 'and', 'for', 'from', 'in', 'of', 'on', 'the', 'to', 'with']);
const termsFor = text => new Set((semanticKey(text).match(/[\p{L}\p{N}]+(?:[.-][\p{L}\p{N}]+)*/gu) || [])
  .filter(word => !commonWords.has(word)));

function createCandidateSearch(sources) {
  const postings = new Map();
  const documents = sources.map((source, position) => {
    const terms = termsFor([source.short, source.description].filter(present).join(' '));
    for (const word of terms) {
      if (!postings.has(word)) postings.set(word, []);
      postings.get(word).push(position);
    }
    return {source, terms};
  });
  const squaredWeights = new Map([...postings].map(([word, positions]) =>
    [word, (1 + Math.log((documents.length + 1) / (positions.length + 1))) ** 2]));
  const unseenWeight = (1 + Math.log(documents.length + 1)) ** 2;
  const magnitude = terms => Math.sqrt([...terms].reduce((sum, word) => sum + (squaredWeights.get(word) ?? unseenWeight), 0));
  for (const document of documents) {
    document.length = magnitude(document.terms);
    delete document.terms;
  }
  return (description, unit, accepts) => {
    const query = termsFor(description);
    if (!query.size) return [];
    const length = magnitude(query);
    const shared = new Map();
    for (const word of query) for (const position of postings.get(word) || []) {
      if (!shared.has(position)) shared.set(position, {count:0, weight:0});
      const overlap = shared.get(position);
      overlap.count++;
      overlap.weight += squaredWeights.get(word);
    }
    return [...shared].flatMap(([position, overlap]) => {
      const document = documents[position];
      if (overlap.count < 2 || !accepts(document.source) || (unit !== null && conversion(document.source.unit, unit) === null)) return [];
      const score = overlap.weight / (length * document.length);
      return score >= .2 ? [{source:document.source, score, position}] : [];
    }).sort((a, b) => b.score - a.score || a.position - b.position).slice(0, 5);
  };
}

function createRelatedSearch(sources) {
  const search = createCandidateSearch(sources);
  const codes = new Map();
  for (const source of sources) for (const code of sourceItemKeys(source)) {
    if (!codes.has(code)) codes.set(code, []);
    codes.get(code).push(source);
  }
  return (row, accepts = () => true) => {
    const [, short, long, unit] = row.input;
    const keys = [row.itemCode, short, long].map(itemKey).filter(Boolean);
    const byCode = keys.flatMap(key => codes.get(key) || [])
      .filter(source => accepts(source) && conversion(source.unit, unit) !== null);
    const ranked = [...search(short, unit, accepts), ...search(long, unit, accepts)]
      .sort((a, b) => b.score - a.score);
    return [...new Set([...byCode, ...ranked.map(result => result.source)])].slice(0, 5);
  };
}
