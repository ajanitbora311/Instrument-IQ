const byId = id => document.getElementById(id);
const input = byId('workbook');
const download = byId('download');
const drop = byId('drop');
let selectedFile;
let catalogRequest;
let estimate;
let mode = 'work';
let crosswalkRequest;

function chooseEstimateMode(next) {
  if (mode === next || download.dataset.busy) return;
  mode = next;
  byId('mode-work').setAttribute('aria-pressed', String(mode === 'work'));
  byId('mode-material').setAttribute('aria-pressed', String(mode === 'material'));
  byId('upload-title').textContent = mode === 'material' ? 'Upload a material take-off' : 'Upload your take-off';
  byId('upload-help').textContent = mode === 'material'
    ? 'Use the Material BOE template. Enter the description, quantity and UOM. Item Code is optional.'
    : 'Use an optional Item Code column to match by source reference.';
  const example = byId('filled-example');
  example.href = mode === 'material' ? 'material-service-example.xlsx' : 'example-template.xlsx';
  example.download = mode === 'material' ? 'material-service-example.xlsx' : 'example template.xlsx';
  estimate = undefined;
  hideEstimate();
  announce('');
}

function hideEstimate() {
  for (const id of ['estimate-actions','dashboard','material-dashboard']) byId(id).hidden = true;
}

function fetchCrosswalk() {
  crosswalkRequest ??= fetch('./service-links.json?v=20261203-material-service', {cache:'no-cache'})
    .then(async response => {
      if (!response.ok) throw new Error();
      const data = await response.json();
      if (!Array.isArray(data.rules) || !data.aliases || !data.poHints) throw new Error();
      return data;
    })
    .catch(() => {
      crosswalkRequest = undefined;
      throw new Error('The material-to-service crosswalk is unavailable. Check that service-links.json was deployed.');
    });
  return crosswalkRequest;
}

byId('mode-work').addEventListener('click', () => chooseEstimateMode('work'));
byId('mode-material').addEventListener('click', () => chooseEstimateMode('material'));

function announce(text, error = false) {
  const status = byId('message');
  status.hidden = !text;
  status.textContent = text;
  status.classList.toggle('error', error);
}

function selectFile(file) {
  selectedFile = undefined;
  estimate = undefined;
  hideEstimate();
  announce('');
  if (file && !/\.(xlsx|xls|xlsm)$/i.test(file.name)) {
    announce('Choose an XLSX, XLS, or XLSM workbook.', true);
  } else if (file && file.size > 30 * 1024 * 1024) {
    announce('Choose a workbook under 30 MB.', true);
  } else {
    selectedFile = file;
  }
  byId('file-label').textContent = selectedFile?.name || 'Choose Excel file';
  download.disabled = !selectedFile;
}

input.addEventListener('change', () => selectFile(input.files[0]));
drop.addEventListener('dragover', event => {
  event.preventDefault();
  drop.classList.add('active');
});
drop.addEventListener('dragleave', () => drop.classList.remove('active'));
drop.addEventListener('drop', event => {
  event.preventDefault();
  drop.classList.remove('active');
  if (download.dataset.busy) return;
  if (event.dataTransfer.files.length !== 1) {
    input.value = '';
    selectFile(undefined);
    announce('Drop one Excel workbook at a time.', true);
    return;
  }
  input.value = '';
  selectFile(event.dataTransfer.files[0]);
});

function fetchCatalog() {
  const readJson = async path => {
    const response = await fetch(path + '?v=20261203-po-pricing', {cache:'no-cache'});
    if (!response.ok) throw new Error();
    return response.json();
  };
  catalogRequest ??= readJson('./catalog.json')
    .then(async catalog => {
      for (const name of ['sor', 'po', 'analysis', 'material']) {
        if (!Array.isArray(catalog[name])) throw new Error();
      }
      const files = catalog.materialFiles ?? [];
      if (!Array.isArray(files) || files.some(path => !/^catalog-material-[0-9]+\.json$/.test(path))) {
        throw new Error();
      }
      const parts = await Promise.all(files.map(path => readJson('./' + path)));
      if (parts.some(part => !Array.isArray(part))) throw new Error();
      catalog.material = catalog.material.concat(...parts);
      return catalog;
    })
    .catch(() => {
      catalogRequest = undefined;
      throw new Error('The rate catalog is unavailable. Check that catalog.json and all catalog-material JSON files were deployed together.');
    });
  return catalogRequest;
}

download.addEventListener('click', async () => {
  if (!selectedFile) return;
  const file = selectedFile;
  estimate = undefined;
  hideEstimate();
  download.disabled = input.disabled = true;
  download.dataset.busy = 'true';
  announce('Preparing your estimate…');
  try {
    const workbook = XLSX.read(await file.arrayBuffer(), {type:'array'});
    const takeoff = mode === 'material'
      ? readMaterialTakeoff(workbook, file.name)
      : readBook(workbook, 'boq', file.name);
    const catalog = await fetchCatalog();
    if (mode === 'material') {
      estimate = createMaterialEstimate(takeoff, catalog, await fetchCrosswalk(), file.name);
      announce('Material and service estimate ready.');
      showMaterialDashboard(estimate);
    } else {
      const rows = priceRows(takeoff, catalog.sor, catalog.po, catalog.analysis, catalog.material, catalog.exchangeRates);
      estimate = {rows, catalog, name:file.name};
      byId('estimate-actions').hidden = false;
      const review = rows.filter(row => row.status === 'Review').length;
      announce('Estimate ready. ' + (rows.length - review) + ' priced · ' + review + ' for review.');
    }
  } catch (error) {
    announce(error.message || 'The estimate could not be generated.', true);
  } finally {
    download.disabled = input.disabled = false;
    delete download.dataset.busy;
  }
});

byId('view').addEventListener('click', () => {
  if (estimate) showDashboard(estimate);
});

byId('export').addEventListener('click', () => {
  if (!estimate) return;
  try {
    XLSX.writeFile(exportRows(estimate.rows, estimate.catalog.material),
      estimate.name.replace(/\.[^.]+$/, '') + '-estimate.xlsx');
  } catch (error) {
    announce(error.message || 'The estimate could not be exported.', true);
  }
});

byId('material-export').addEventListener('click', () => {
  if (estimate?.mode !== 'material') return;
  try {
    XLSX.writeFile(exportMaterialEstimate(estimate),
      estimate.name.replace(/\.[^.]+$/, '') + '-material-service.xlsx');
  } catch (error) {
    announce(error.message || 'The material and service estimate could not be exported.', true);
  }
});

byId('template').addEventListener('click', () => {
  const workbook = XLSX.utils.book_new();
  const sheet = XLSX.utils.aoa_to_sheet([[...HEAD.boq, 'Item Code', ...OUTPUT.slice(0, 5)]]);
  sheet['!cols'] = [10, 32, 60, 12, 14, 20, 16, 18, 28, 28, 28].map(wch => ({wch}));
  XLSX.utils.book_append_sheet(workbook, sheet, 'Take-off');
  XLSX.writeFile(workbook, 'take-off-template.xlsx');
});
