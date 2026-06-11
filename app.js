const VAT_RATE = 0.12;
const SAMPLE_FILE = 'Заказы с товарами - АСОСИЙ.xls';
const INVOICE_TEMPLATE_FILE = 'ШАБЛОН СЧФ для КОРЗИНКИ-365.xlsx';
const JSZIP_CDN_URL = 'https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js';
const INVOICE_BLOCK_ROWS = 113;
const INVOICE_PRODUCTS = [
  { name: 'Бум. полотенце 365 kun 2-сл 2рул', price: 7200 },
  { name: 'САЛФЕТКА СТОЛ. 24*24 365 kun 100ШТ', price: 2975.9 },
  { name: 'Туалетная бумага 365 kun 2-слой шт', price: 1815.6 },
  { name: 'Бум. полотенце 365 kun BIG SIZE 1шт', price: 10430 },
  { name: 'Салфетки 365 kun для авто короб.70шт', price: 4062.5 },
  { name: 'САЛФЕТКИ КОРОБОЧНЫЕ 365 kun 100ШТ', price: 6205.35 },
  { name: 'САЛФЕТКИ КОРОБ 365 KUN 2СЛ 200ШТ', price: 8571.42 },
  { name: 'ТУАЛЕТНАЯ БУМАГА 365 kun 2СЛ 8ШТ', price: 16950 },
  { name: 'ТУАЛЕТНАЯ БУМАГА 365 kun 2СЛ 4ШТ', price: 10000 },
  { name: 'ТУАЛЕТНАЯ БУМАГА 365 kun 2СЛ 6ШТ', price: 12053.57 },
  { name: 'САЛФЕТКИ 365 kun 27Х27 100ШТ', price: 3426.07 },
  { name: 'Салфетки 365 kun 24*22 50шт', price: 1245.54 },
  { name: 'Салфетки 365 kun 27*27 50шт', price: 1892.86 },
  { name: 'Туалетная бумага Iz Korzinki 8шт', price: 20535.71 },
  { name: 'Туалетная бумага Iz Korzinki Aroma 8шт', price: 22321.4 },
  { name: 'Туалет.бумага Из Корзинки трехслой.8шт', price: 22321.43 },
  { name: 'Туалетная бумага Iz Korzinki 6шт', price: 14285.7 },
  { name: 'Сал.дисп 365 kun целлюлозные 20х20 180шт', price: 7544.64 },
];
const SUPPLIER_DEFAULTS = {
  name: '"NILPAK" MCHJ QK',
  address: 'Toshkent shahri, Yangihayot tumani, Janubiy Sanoat hududi, 28-uy',
  inn: '305124079.',
  vatReg: '326070033725.',
  account: '20208000900811474001.',
  bank: '01042,ТОШКЕНТ Ш., "КАПИТАЛБАНК" АТ БАНКИНИНГ СИРГАЛИ ФИЛ',
};
const BUYER_DEFAULTS = {
  name: '"ANGELESEY FOOD" MCHJ XK',
  address: 'Toshkent shaxri, Chilonzor tumani, Turob Tula ko\'chasi, 57-uy, "Besh Yog\'och" bozori hududida',
  inn: '202099756.',
  vatReg: '326060002860.',
  account: '20208000600578902001.',
  bank: '00450, ТОШКЕНТ Ш., "ТИФ МИЛЛИЙ БАНКИ" АЖ БОШ ОФИСИ',
};

const state = {
  fileName: '',
  rawRows: [],
  stores: [],
  warnings: [],
};

const els = {
  tabs: document.querySelectorAll('.tab'),
  panels: document.querySelectorAll('.panel'),
  fileInput: document.querySelector('#fileInput'),
  dropzone: document.querySelector('.dropzone'),
  statusText: document.querySelector('#statusText'),
  summaryList: document.querySelector('#summaryList'),
  resultsContent: document.querySelector('#resultsContent'),
  invoiceContent: document.querySelector('#invoiceContent'),
  loadSampleBtn: document.querySelector('#loadSampleBtn'),
  clearBtn: document.querySelector('#clearBtn'),
  exportCsvBtn: document.querySelector('#exportCsvBtn'),
  exportExcelBtn: document.querySelector('#exportExcelBtn'),
  exportInvoiceExcelBtn: document.querySelector('#exportInvoiceExcelBtn'),
  printBtn: document.querySelector('#printBtn'),
  buildInvoiceBtn: document.querySelector('#buildInvoiceBtn'),
  invoiceDate: document.querySelector('#invoiceDate'),
  supplierName: document.querySelector('#supplierName'),
  invoicePrefix: document.querySelector('#invoicePrefix'),
  showVat: document.querySelector('#showVat'),
  groupByPrice: document.querySelector('#groupByPrice'),
};

els.invoiceDate.valueAsDate = new Date();

els.tabs.forEach((tab) => {
  tab.addEventListener('click', () => activateTab(tab.dataset.tab));
});

els.fileInput.addEventListener('change', (event) => {
  const [file] = event.target.files;
  if (file) readFile(file);
});

['dragenter', 'dragover'].forEach((eventName) => {
  els.dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    els.dropzone.classList.add('dragover');
  });
});

['dragleave', 'drop'].forEach((eventName) => {
  els.dropzone.addEventListener(eventName, (event) => {
    event.preventDefault();
    els.dropzone.classList.remove('dragover');
  });
});

els.dropzone.addEventListener('drop', (event) => {
  const [file] = event.dataTransfer.files;
  if (file) readFile(file);
});

els.loadSampleBtn.addEventListener('click', async () => {
  try {
    setStatus('Загружается пример из репозитория...');
    const response = await fetch(encodeURI(SAMPLE_FILE));
    if (!response.ok) throw new Error('Файл-пример не найден. Откройте сайт через локальный сервер.');
    const buffer = await response.arrayBuffer();
    processWorkbook(buffer, SAMPLE_FILE);
  } catch (error) {
    showError(error.message);
  }
});

els.clearBtn.addEventListener('click', () => {
  state.fileName = '';
  state.rawRows = [];
  state.stores = [];
  state.warnings = [];
  els.fileInput.value = '';
  setStatus('Файл ещё не загружен.');
  els.summaryList.innerHTML = '';
  els.resultsContent.className = 'empty-state';
  els.resultsContent.textContent = 'Сначала загрузите Excel-файл.';
  els.invoiceContent.className = 'invoice-preview empty-state';
  els.invoiceContent.textContent = 'Сначала загрузите Excel-файл.';
});

els.exportCsvBtn.addEventListener('click', exportCsv);
els.exportExcelBtn.addEventListener('click', exportOrdersExcel);
els.exportInvoiceExcelBtn.addEventListener('click', exportInvoiceTemplateExcel);
els.printBtn.addEventListener('click', () => {
  activateTab('invoice');
  window.print();
});
els.buildInvoiceBtn.addEventListener('click', renderInvoice);
[els.supplierName, els.invoicePrefix, els.invoiceDate, els.showVat].forEach((el) => {
  el.addEventListener('change', renderInvoice);
  el.addEventListener('input', renderInvoice);
});
els.groupByPrice.addEventListener('change', () => {
  if (state.rawRows.length) {
    const parsed = parseRows(state.rawRows);
    state.stores = parsed.stores;
    state.warnings = parsed.warnings;
    renderSummary();
    renderResults();
  }
  renderInvoice();
});

function activateTab(name) {
  els.tabs.forEach((tab) => tab.classList.toggle('active', tab.dataset.tab === name));
  els.panels.forEach((panel) => panel.classList.toggle('active', panel.id === name));
}

function readFile(file) {
  const reader = new FileReader();
  reader.onload = (event) => processWorkbook(event.target.result, file.name);
  reader.onerror = () => showError('Ошибка чтения файла.');
  setStatus(`${file.name} читается...`);
  reader.readAsArrayBuffer(file);
}

function processWorkbook(buffer, fileName) {
  if (!window.XLSX) {
    showError('Библиотека XLSX не загружена. Проверьте подключение к интернету или подключите xlsx-js-style локально.');
    return;
  }

  try {
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: false, raw: true });
    const allRows = [];

    workbook.SheetNames.forEach((sheetName) => {
      const sheet = workbook.Sheets[sheetName];
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '', raw: true, blankrows: false });
      rows.forEach((row) => allRows.push(row));
    });

    const parsed = parseRows(allRows);
    state.fileName = fileName;
    state.rawRows = allRows;
    state.stores = parsed.stores;
    state.warnings = parsed.warnings;

    renderSummary();
    renderResults();
    renderInvoice();
    activateTab('results');
  } catch (error) {
    showError(`Не удалось проанализировать Excel-файл: ${error.message}`);
  }
}

function parseRows(rows) {
  const flatResult = parseFlatTableRows(rows);
  if (flatResult.stores.length) return flatResult;

  const warnings = [];
  const storeMap = new Map();
  let currentStore = null;
  let currentTotal = 0;
  let productColumns = null;

  rows.forEach((row, rowIndex) => {
    const normalized = row.map(normalizeText);

    const shopHeader = findShopHeader(normalized);
    if (shopHeader) {
      const dataRow = findNextDataRow(rows, rowIndex + 1, shopHeader.nameIndex);
      if (dataRow) {
        const storeName = cleanName(dataRow.row[shopHeader.nameIndex]);
        currentTotal = parseNumber(dataRow.row[shopHeader.totalIndex]);
        if (storeName) currentStore = getStore(storeMap, storeName, currentTotal);
      }
      productColumns = null;
      return;
    }

    const directShopIndex = normalized.findIndex((cell) => cell === 'магазин');
    if (directShopIndex !== -1 && !currentStore) {
      const name = cleanName(row[directShopIndex + 1]) || cleanName(row[directShopIndex]);
      if (name && name.toLowerCase() !== 'магазин') currentStore = getStore(storeMap, name, 0);
    }

    const detectedProductColumns = findProductColumns(normalized);
    if (detectedProductColumns) {
      productColumns = detectedProductColumns;
      return;
    }

    if (!productColumns || !currentStore) return;
    if (isSectionBreak(normalized)) return;

    const productName = cleanName(row[productColumns.product]);
    if (!productName || isIgnoredProductName(productName)) return;

    const quantity = parseNumber(row[productColumns.quantity]);
    const price = parseNumber(row[productColumns.price]);
    const net = parseNumber(row[productColumns.net]) || quantity * price;
    const vatCell = parseNumber(row[productColumns.vat]);
    const vat = vatCell && vatCell !== 12 ? vatCell : net * VAT_RATE;
    const gross = parseNumber(row[productColumns.gross]) || net + vat;

    if (!quantity && !net && !gross) return;

    addProduct(currentStore, {
      name: productName,
      quantity,
      price: price || (quantity ? net / quantity : 0),
      net,
      vat,
      gross,
      sourceRow: rowIndex + 1,
    }, els.groupByPrice.checked);
  });

  const stores = Array.from(storeMap.values()).map((store) => ({
    ...store,
    products: Array.from(store.products.values()).sort((a, b) => a.name.localeCompare(b.name, 'ru')),
  })).sort((a, b) => a.name.localeCompare(b.name, 'ru'));

  if (!stores.length) warnings.push('Строки магазинов и товаров не найдены. Проверьте названия заголовков.');
  stores.forEach((store) => {
    if (!store.products.length) warnings.push(`${store.name} — товары не найдены.`);
  });

  return { stores, warnings };
}


function parseFlatTableRows(rows) {
  const headerInfo = findFlatHeader(rows);
  if (!headerInfo) return { stores: [], warnings: [] };

  const { headerIndex, columns } = headerInfo;
  const productCol = findColumn(columns, ({ header }) => header === 'товар' || header.includes('товар'));
  const quantityCol = findColumn(columns, ({ header }) => header.includes('кол-во') || header.includes('количество'));
  const priceCol = findColumn(columns, ({ header }) => header.includes('цена за единицу') || header === 'цена');
  const netCol = findColumn(columns, ({ header, full }) => header === 'стоимость' && !full.includes('ндс'));
  const vatRateCol = findColumn(columns, ({ header, parent }) => header === 'ставка' && parent.includes('ндс'));
  const vatAmountCol = findColumn(columns, ({ header, parent }) => header === 'сумма' && parent.includes('ндс'));
  const grossCol = findColumn(columns, ({ full }) => full.includes('стоимость с учетом ндс') || full.includes('стоимость с учётом ндс'));
  const totalCol = findColumn(columns, ({ full }) => full.includes('общая сумма'));
  const orderCol = findColumn(columns, ({ header, parent }) => header === 'номер' && parent.includes('заказ'));
  const storeNameCol = findColumn(columns, ({ header, parent }) => header.includes('название') && parent.includes('магазин'));

  if (storeNameCol === -1 || productCol === -1 || quantityCol === -1) return { stores: [], warnings: [] };

  const storeMap = new Map();
  const orderStorePairs = new Set();

  rows.slice(headerIndex + 1).forEach((row, offset) => {
    const sourceRow = headerIndex + offset + 2;
    const storeName = cleanName(row[storeNameCol]);
    const productName = cleanName(row[productCol]);
    if (!storeName || !productName || isIgnoredProductName(productName)) return;

    const quantity = parseNumber(row[quantityCol]);
    const price = parseNumber(row[priceCol]);
    const net = parseNumber(row[netCol]) || quantity * price;
    const vatRate = parseNumber(row[vatRateCol]) || 12;
    const vat = parseNumber(row[vatAmountCol]) || net * (vatRate / 100 || VAT_RATE);
    const gross = parseNumber(row[grossCol]) || net + vat;
    if (!quantity && !net && !gross) return;

    const orderNumber = cleanName(row[orderCol]);
    const declaredTotal = parseNumber(row[totalCol]);
    const store = getStore(storeMap, storeName, 0, false);
    const pairKey = `${normalizeText(storeName)}|${orderNumber || sourceRow}`;
    if (!orderStorePairs.has(pairKey)) {
      orderStorePairs.add(pairKey);
      store.parts += 1;
      store.declaredTotal += declaredTotal || 0;
    }

    addProduct(store, {
      name: productName,
      quantity,
      price: price || (quantity ? net / quantity : 0),
      net,
      vat,
      gross,
      sourceRow,
    }, els.groupByPrice.checked);
  });

  const stores = Array.from(storeMap.values()).map((store) => ({
    ...store,
    products: Array.from(store.products.values()).sort((a, b) => a.name.localeCompare(b.name, 'ru')),
  })).filter((store) => store.products.length).sort((a, b) => a.name.localeCompare(b.name, 'ru'));

  return { stores, warnings: [] };
}

function findFlatHeader(rows) {
  for (let index = 0; index < Math.min(rows.length, 20); index += 1) {
    const headerRow = rows[index] || [];
    const normalized = headerRow.map(normalizeText);
    const hasProduct = normalized.some((cell) => cell === 'товар' || cell.includes('товар'));
    const hasQuantity = normalized.some((cell) => cell.includes('кол-во') || cell.includes('количество'));
    const hasPrice = normalized.some((cell) => cell.includes('цена за единицу'));
    if (!hasProduct || !hasQuantity || !hasPrice) continue;

    const parentRow = rows[Math.max(0, index - 1)] || [];
    const parents = fillMergedParents(parentRow, headerRow.length);
    const columns = headerRow.map((cell, columnIndex) => {
      const header = normalizeText(cell);
      const parent = normalizeText(parents[columnIndex]);
      return {
        index: columnIndex,
        header,
        parent,
        full: `${parent} ${header}`.trim(),
      };
    });
    return { headerIndex: index, columns };
  }
  return null;
}

function fillMergedParents(parentRow, length) {
  const parents = [];
  let current = '';
  for (let index = 0; index < length; index += 1) {
    const value = cleanName(parentRow[index]);
    if (value) current = value;
    parents[index] = current;
  }
  return parents;
}

function findColumn(columns, predicate) {
  const column = columns.find(predicate);
  return column ? column.index : -1;
}

function findShopHeader(normalized) {
  const nameIndex = normalized.findIndex((cell) => cell === 'название' || cell.includes('название'));
  const totalIndex = normalized.findIndex((cell) => cell.includes('общая сумма'));
  const hasShop = normalized.some((cell) => cell.includes('магазин'));
  if (nameIndex !== -1 && (totalIndex !== -1 || hasShop)) {
    return { nameIndex, totalIndex };
  }
  return null;
}

function findNextDataRow(rows, start, nameIndex) {
  for (let i = start; i < Math.min(rows.length, start + 6); i += 1) {
    const row = rows[i] || [];
    const name = cleanName(row[nameIndex]);
    const normalized = row.map(normalizeText);
    if (name && !normalized.includes('название') && !normalized.includes('товар')) return { row, index: i };
  }
  return null;
}

function findProductColumns(normalized) {
  const product = normalized.findIndex((cell) => cell === 'товар' || cell.includes('товар'));
  const quantity = normalized.findIndex((cell) => cell.includes('кол-во') || cell.includes('количество'));
  const price = normalized.findIndex((cell) => cell.includes('цена за единицу') || cell === 'цена');
  const gross = normalized.findIndex((cell) => cell.includes('стоимость с учетом ндс') || cell.includes('стоимость с учётом ндс'));
  const vat = normalized.findIndex((cell, index) => index !== gross && (cell === 'ндс' || cell.includes('ндс')));
  const net = normalized.findIndex((cell, index) => index !== gross && (cell === 'стоимость' || cell.includes('стоимость')));

  if (product !== -1 && quantity !== -1) {
    return { product, quantity, price, net, vat, gross };
  }
  return null;
}

function isSectionBreak(normalized) {
  return normalized.some((cell) => ['итого', 'всего', 'название', 'магазин'].includes(cell));
}

function isIgnoredProductName(name) {
  const value = normalizeText(name);
  return ['товар', 'итого', 'всего'].includes(value) || value.includes('общая сумма');
}

function getStore(storeMap, name, declaredTotal, incrementParts = true) {
  const key = normalizeText(name);
  if (!storeMap.has(key)) {
    storeMap.set(key, { name, declaredTotal: 0, products: new Map(), parts: 0 });
  }
  const store = storeMap.get(key);
  if (incrementParts) store.parts += 1;
  store.declaredTotal += declaredTotal || 0;
  return store;
}

function addProduct(store, product, groupByPrice) {
  const key = groupByPrice ? `${normalizeText(product.name)}|${normalizeNumber(product.price)}` : normalizeText(product.name);
  if (!store.products.has(key)) {
    store.products.set(key, { ...product, rows: [product.sourceRow] });
    return;
  }
  const existing = store.products.get(key);
  existing.quantity += product.quantity;
  existing.net += product.net;
  existing.vat += product.vat;
  existing.gross += product.gross;
  existing.price = existing.quantity ? existing.net / existing.quantity : product.price;
  existing.rows.push(product.sourceRow);
}

function normalizeText(value) {
  return String(value ?? '')
    .replace(/ё/g, 'е')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
}

function cleanName(value) {
  return String(value ?? '').replace(/\s+/g, ' ').trim();
}

function parseNumber(value) {
  if (typeof value === 'number') return value;
  const text = String(value ?? '').replace(/\s/g, '').replace('%', '').replace(',', '.').replace(/[^\d.-]/g, '');
  const number = Number.parseFloat(text);
  return Number.isFinite(number) ? number : 0;
}

function totals(products) {
  return products.reduce((acc, item) => {
    acc.quantity += item.quantity;
    acc.net += item.net;
    acc.vat += item.vat;
    acc.gross += item.gross;
    return acc;
  }, { quantity: 0, net: 0, vat: 0, gross: 0 });
}

function renderSummary() {
  const productCount = state.stores.reduce((sum, store) => sum + store.products.length, 0);
  const grand = totals(state.stores.flatMap((store) => store.products));
  setStatus(`<b>${state.fileName}</b> успешно проанализирован.`);
  els.summaryList.innerHTML = [
    `Магазины: <b>${state.stores.length}</b>`,
    `Объединённые строки товаров: <b>${productCount}</b>`,
    `Общая сумма с НДС: <b>${formatMoney(grand.gross)}</b>`,
    ...state.warnings.map((warning) => `<span class="error">${escapeHtml(warning)}</span>`),
  ].map((item) => `<li>${item}</li>`).join('');
}

function renderResults() {
  if (!state.stores.length) {
    els.resultsContent.className = 'empty-state';
    els.resultsContent.textContent = 'Нет результатов анализа.';
    return;
  }

  els.resultsContent.className = 'store-grid';
  els.resultsContent.innerHTML = state.stores.map((store) => storeTable(store)).join('');
}

function storeTable(store) {
  const total = totals(store.products);
  return `
    <article class="store-card">
      <div class="store-head">
        <div><strong>${escapeHtml(store.name)}</strong><br><span class="badge">${store.parts} блок(ов) объединено</span></div>
        <div class="kpis">
          <span class="kpi">Товар: ${store.products.length}</span>
          <span class="kpi">НДС: ${formatMoney(total.vat)}</span>
          <span class="kpi">Итого: ${formatMoney(total.gross)}</span>
        </div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>${productHeader(true)}</thead>
          <tbody>${store.products.map(productRow).join('')}</tbody>
          <tfoot>${totalRow(total, true)}</tfoot>
        </table>
      </div>
    </article>`;
}

function renderInvoice() {
  if (!state.stores.length) {
    els.invoiceContent.className = 'invoice-preview empty-state';
    els.invoiceContent.textContent = 'Сначала загрузите Excel-файл.';
    return;
  }

  const stores = rebuildStoresForCurrentGrouping();
  els.invoiceContent.className = 'invoice-preview';
  els.invoiceContent.innerHTML = stores
    .map((store, index) => invoiceDocument({ ...store, products: buildInvoiceProducts(store.products) }, index + 1))
    .join('');
}

function rebuildStoresForCurrentGrouping() {
  const storeMap = new Map();
  state.stores.forEach((store) => {
    const target = getStore(storeMap, store.name, store.declaredTotal);
    store.products.forEach((product) => addProduct(target, product, els.groupByPrice.checked));
  });
  return Array.from(storeMap.values()).map((store) => ({ ...store, products: Array.from(store.products.values()) }));
}

function invoiceDocument(store, number) {
  const total = totals(store.products);
  const date = els.invoiceDate.value || new Date().toISOString().slice(0, 10);
  const showVat = els.showVat.checked;
  return `
    <article class="invoice-document">
      <div class="invoice-title">
        <h2>Счёт-фактура № ${escapeHtml(els.invoicePrefix.value || 'NK')}-${String(number).padStart(3, '0')}</h2>
        <p>${formatDate(date)}</p>
      </div>
      <div class="invoice-meta">
        <div><b>Поставщик:</b> ${escapeHtml(els.supplierName.value || '-')}</div>
        <div><b>Покупатель / Магазин:</b> ${escapeHtml(store.name)}</div>
        <div><b>Исходный файл:</b> ${escapeHtml(state.fileName)}</div>
        <div><b>12% НДС:</b> ${formatMoney(total.vat)}</div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>${productHeader(showVat)}</thead>
          <tbody>${store.products.map((item, index) => productRow(item, index + 1, showVat)).join('')}</tbody>
          <tfoot>${totalRow(total, showVat)}</tfoot>
        </table>
      </div>
      <div class="signatures">
        <div>Отпустил</div>
        <div>Получил</div>
      </div>
    </article>`;
}

function productHeader(showVat) {
  return `<tr>
    <th>№</th><th>Наименование товаров</th><th class="num">Кол-во</th><th class="num">Цена за единицу</th><th class="num">Стоимость</th>
    ${showVat ? '<th class="num">НДС 12%</th><th class="num">Стоимость с учётом НДС</th>' : ''}
  </tr>`;
}

function productRow(item, index = '', showVat = true) {
  return `<tr>
    <td>${index}</td><td>${escapeHtml(item.name)}</td><td class="num">${formatQuantity(item.quantity)}</td><td class="num">${formatMoney(item.price)}</td><td class="num">${formatMoney(item.net)}</td>
    ${showVat ? `<td class="num">${formatMoney(item.vat)}</td><td class="num">${formatMoney(item.gross)}</td>` : ''}
  </tr>`;
}

function totalRow(total, showVat) {
  return `<tr><td colspan="2">Итого</td><td class="num">${formatQuantity(total.quantity)}</td><td></td><td class="num">${formatMoney(total.net)}</td>${showVat ? `<td class="num">${formatMoney(total.vat)}</td><td class="num">${formatMoney(total.gross)}</td>` : ''}</tr>`;
}

function exportCsv() {
  if (!state.stores.length) {
    showError('Сначала загрузите и разберите файл заказов.');
    return;
  }
  const lines = buildFlatExportRows();
  const csv = lines.map((line) => line.map(csvCell).join(';')).join('\n');
  downloadBlob(csv, `nakladnoy-${Date.now()}.csv`, 'text/csv;charset=utf-8');
}

function exportOrdersExcel() {
  if (!state.stores.length) {
    showError('Сначала загрузите и разберите файл заказов.');
    return;
  }
  if (!window.XLSX) {
    showError('Библиотека XLSX не загружена. Проверьте подключение к интернету.');
    return;
  }

  try {
    const stores = rebuildStoresForCurrentGrouping();
    const workbook = XLSX.utils.book_new();
    const summaryRows = buildOrdersSummaryRows(stores);
    const summarySheet = XLSX.utils.aoa_to_sheet(summaryRows);
    applyOrdersSheetLayout(summarySheet, summaryRows);
    XLSX.utils.book_append_sheet(workbook, summarySheet, 'Все накладные');

    stores.forEach((store) => {
      const rows = buildStoreExportRows(store);
      const sheet = XLSX.utils.aoa_to_sheet(rows);
      applyOrdersSheetLayout(sheet, rows);
      XLSX.utils.book_append_sheet(workbook, sheet, uniqueSheetName(workbook, safeSheetName(store.name)));
    });

    XLSX.writeFile(workbook, `nakladnoy-${Date.now()}.xlsx`);
    setStatus(`<b>${state.fileName}</b>: ${stores.length} магазинов выгружено в Excel.`);
  } catch (error) {
    showError(`Не удалось выгрузить накладные в Excel: ${error.message}`);
  }
}

async function exportInvoiceTemplateExcel() {
  if (!state.stores.length) {
    showError('Сначала загрузите и разберите файл заказов.');
    return;
  }
  if (!window.XLSX) {
    showError('Библиотека XLSX не загружена. Проверьте подключение к интернету.');
    return;
  }
  if (!window.JSZip) {
    try {
      await loadExternalScript(JSZIP_CDN_URL);
    } catch (error) {
      showError(`Библиотека JSZip не загружена: ${error.message}`);
      return;
    }
  }

  const buttons = [els.exportExcelBtn, els.exportInvoiceExcelBtn];
  buttons.forEach((button) => { button.disabled = true; });

  try {
    setStatus('Шаблон загружается, все магазины собираются в один лист...');
    const response = await fetch(encodeURI(INVOICE_TEMPLATE_FILE));
    if (!response.ok) throw new Error('Файл шаблона СЧФ не найден.');

    const templateBuffer = await response.arrayBuffer();
    const stores = rebuildStoresForCurrentGrouping().map((store) => ({
      ...store,
      products: buildInvoiceProducts(store.products),
    }));
    const output = await buildCombinedInvoicePackage(templateBuffer, stores);
    downloadBlob(
      output,
      `schf-korzinka-${Date.now()}.xlsx`,
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    );
    setStatus(`<b>${state.fileName}</b>: ${stores.length} магазинов выгружено в один лист Excel.`);
  } catch (error) {
    showError(`Не удалось создать Excel по шаблону: ${error.message}`);
  } finally {
    buttons.forEach((button) => { button.disabled = false; });
  }
}

function buildInvoiceProducts(products) {
  const quantities = new Map();
  products.forEach((product) => {
    const key = normalizeProductKey(product.name);
    quantities.set(key, (quantities.get(key) || 0) + Number(product.quantity || 0));
  });

  return INVOICE_PRODUCTS.map((templateProduct) => {
    const quantity = normalizeNumber(quantities.get(normalizeProductKey(templateProduct.name)) || 0);
    const net = normalizeNumber(quantity * templateProduct.price);
    const vat = normalizeNumber(net * VAT_RATE);
    return {
      name: templateProduct.name,
      quantity,
      price: templateProduct.price,
      net,
      vat,
      gross: normalizeNumber(net + vat),
    };
  });
}

function normalizeProductKey(value) {
  return normalizeText(value)
    .replace(/[×х]/g, 'x')
    .replace(/[^a-zа-я0-9]+/gi, '');
}

async function buildCombinedInvoicePackage(templateBuffer, stores) {
  const archive = await JSZip.loadAsync(templateBuffer);
  const sheetFile = findArchiveFile(archive, 'xl/worksheets/sheet1.xml');
  if (!sheetFile) throw new Error('В шаблоне не найден первый лист.');

  const parser = new DOMParser();
  const serializer = new XMLSerializer();
  const worksheetXml = await sheetFile.async('string');
  const documentXml = parser.parseFromString(worksheetXml, 'application/xml');
  if (documentXml.getElementsByTagName('parsererror').length) {
    throw new Error('Не удалось прочитать структуру листа шаблона.');
  }

  const namespace = documentXml.documentElement.namespaceURI;
  const sheetData = documentXml.getElementsByTagNameNS(namespace, 'sheetData')[0];
  const mergeCells = documentXml.getElementsByTagNameNS(namespace, 'mergeCells')[0];
  const dimension = documentXml.getElementsByTagNameNS(namespace, 'dimension')[0];
  const templateRows = Array.from(sheetData.children).map((row) => row.cloneNode(true));
  const templateMerges = mergeCells
    ? Array.from(mergeCells.children).map((merge) => merge.cloneNode(true))
    : [];

  sheetData.replaceChildren();
  if (mergeCells) mergeCells.replaceChildren();

  stores.forEach((store, storeIndex) => {
    const rowOffset = storeIndex * INVOICE_BLOCK_ROWS;
    const cellMap = appendTemplateXmlBlock(documentXml, sheetData, templateRows, rowOffset);
    appendTemplateXmlMerges(mergeCells, templateMerges, rowOffset);
    fillInvoiceXmlCopy(documentXml, cellMap, rowOffset, store, storeIndex + 1);
    fillInvoiceXmlCopy(documentXml, cellMap, rowOffset + 57, store, storeIndex + 1);
  });

  if (mergeCells) mergeCells.setAttribute('count', String(templateMerges.length * stores.length));
  dimension.setAttribute('ref', `A1:V${Math.max(1, stores.length * INVOICE_BLOCK_ROWS)}`);
  const updatedWorksheetXml = serializer.serializeToString(documentXml);
  archive.file(sheetFile.name, updatedWorksheetXml);
  await setWorkbookToFullCalculation(archive, parser, serializer);
  await removeCalculationChain(archive, parser, serializer);

  return archive.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

function findArchiveFile(archive, path) {
  const normalized = path.replace(/\\/g, '/').toLowerCase();
  const fileName = Object.keys(archive.files).find((item) => (
    !archive.files[item].dir && item.replace(/\\/g, '/').toLowerCase().endsWith(normalized)
  ));
  return fileName ? archive.files[fileName] : null;
}

function appendTemplateXmlBlock(documentXml, sheetData, templateRows, rowOffset) {
  const cellMap = new Map();
  templateRows.forEach((templateRow) => {
    const row = templateRow.cloneNode(true);
    const sourceRowNumber = Number(row.getAttribute('r'));
    row.setAttribute('r', String(sourceRowNumber + rowOffset));

    Array.from(row.children).forEach((cell) => {
      if (cell.localName !== 'c') return;
      const shiftedAddress = shiftCellAddress(cell.getAttribute('r'), rowOffset);
      cell.setAttribute('r', shiftedAddress);
      const formula = Array.from(cell.children).find((child) => child.localName === 'f');
      if (formula && formula.textContent) formula.textContent = shiftFormulaRows(formula.textContent, rowOffset);
      cellMap.set(shiftedAddress, cell);
    });

    sheetData.appendChild(row);
  });
  return cellMap;
}

function appendTemplateXmlMerges(mergeCells, templateMerges, rowOffset) {
  if (!mergeCells) return;
  templateMerges.forEach((templateMerge) => {
    const merge = templateMerge.cloneNode(true);
    merge.setAttribute('ref', shiftRangeRows(merge.getAttribute('ref'), rowOffset));
    mergeCells.appendChild(merge);
  });
}

function shiftCellAddress(address, rowOffset) {
  return String(address).replace(/(\$?[A-Z]{1,3})(\$?)(\d+)/, (match, column, absolute, row) => (
    `${column}${absolute}${Number(row) + rowOffset}`
  ));
}

function shiftRangeRows(range, rowOffset) {
  return String(range).split(':').map((address) => shiftCellAddress(address, rowOffset)).join(':');
}

function shiftFormulaRows(formula, rowOffset) {
  return String(formula).replace(/(\$?[A-Z]{1,3})(\$?)(\d+)/g, (match, column, absolute, row) => {
    if (absolute === '$') return match;
    return `${column}${Number(row) + rowOffset}`;
  });
}

function fillInvoiceXmlCopy(documentXml, cellMap, offset, store, invoiceNumber) {
  const titleRow = 1 + offset;
  const contractRow = 2 + offset;
  const infoStart = 3 + offset;
  const headerRow = 10 + offset;
  const vatSubHeaderRow = 11 + offset;
  const firstProductRow = 12 + offset;
  const totalRowIndex = 30 + offset;
  const signRow = 34 + offset;
  const stampRow = 36 + offset;
  const total = totals(store.products);
  const date = els.invoiceDate.value || new Date().toISOString().slice(0, 10);
  const invoiceNo = `${els.invoicePrefix.value || 'NK'}-${String(invoiceNumber).padStart(3, '0')}`;

  const monthText = formatRussianInvoiceMonth(date);
  setXmlCell(documentXml, cellMap, `A${titleRow}`, store.name);
  setXmlCell(documentXml, cellMap, `H${titleRow}`, `СЧЕТ-ФАКТУРА № ${invoiceNo}                         от           ${monthText}г.`);
  setXmlCell(documentXml, cellMap, `A${contractRow}`, '      к Договору № 15/365 от «28» ноября 2022г.');

  setXmlCell(documentXml, cellMap, `A${infoStart}`, 'Поставщик:');
  setXmlCell(documentXml, cellMap, `C${infoStart}`, els.supplierName.value || SUPPLIER_DEFAULTS.name);
  setXmlCell(documentXml, cellMap, `M${infoStart}`, 'Покупатель:');
  setXmlCell(documentXml, cellMap, `O${infoStart}`, BUYER_DEFAULTS.name);
  setXmlCell(documentXml, cellMap, `A${infoStart + 1}`, 'Адрес:');
  setXmlCell(documentXml, cellMap, `C${infoStart + 1}`, SUPPLIER_DEFAULTS.address);
  setXmlCell(documentXml, cellMap, `M${infoStart + 1}`, 'Адрес:');
  setXmlCell(documentXml, cellMap, `O${infoStart + 1}`, BUYER_DEFAULTS.address);
  setXmlCell(documentXml, cellMap, `A${infoStart + 2}`, 'ИНН:');
  setXmlCell(documentXml, cellMap, `C${infoStart + 2}`, SUPPLIER_DEFAULTS.inn);
  setXmlCell(documentXml, cellMap, `M${infoStart + 2}`, 'ИНН:');
  setXmlCell(documentXml, cellMap, `O${infoStart + 2}`, BUYER_DEFAULTS.inn);
  setXmlCell(documentXml, cellMap, `A${infoStart + 3}`, 'РКП НДС:');
  setXmlCell(documentXml, cellMap, `C${infoStart + 3}`, SUPPLIER_DEFAULTS.vatReg);
  setXmlCell(documentXml, cellMap, `M${infoStart + 3}`, 'РКП НДС:');
  setXmlCell(documentXml, cellMap, `O${infoStart + 3}`, BUYER_DEFAULTS.vatReg);
  setXmlCell(documentXml, cellMap, `A${infoStart + 4}`, 'Банковский счет:');
  setXmlCell(documentXml, cellMap, `C${infoStart + 4}`, SUPPLIER_DEFAULTS.account);
  setXmlCell(documentXml, cellMap, `M${infoStart + 4}`, 'Банковский счет:');
  setXmlCell(documentXml, cellMap, `O${infoStart + 4}`, BUYER_DEFAULTS.account);
  setXmlCell(documentXml, cellMap, `A${infoStart + 5}`, 'МФО банка:');
  setXmlCell(documentXml, cellMap, `C${infoStart + 5}`, SUPPLIER_DEFAULTS.bank);
  setXmlCell(documentXml, cellMap, `M${infoStart + 5}`, 'МФО банка:');
  setXmlCell(documentXml, cellMap, `O${infoStart + 5}`, BUYER_DEFAULTS.bank);

  setXmlCell(documentXml, cellMap, `A${headerRow}`, '№');
  setXmlCell(documentXml, cellMap, `B${headerRow}`, 'Наименование товаров ');
  setXmlCell(documentXml, cellMap, `I${headerRow}`, 'Ед.');
  setXmlCell(documentXml, cellMap, `J${headerRow}`, 'Кол-во');
  setXmlCell(documentXml, cellMap, `M${headerRow}`, 'Цена');
  setXmlCell(documentXml, cellMap, `N${headerRow}`, 'Стоимость поставки');
  setXmlCell(documentXml, cellMap, `Q${headerRow}`, 'НДС');
  setXmlCell(documentXml, cellMap, `S${headerRow}`, 'Стоим. поставки с учетом НДС');
  setXmlCell(documentXml, cellMap, `Q${vatSubHeaderRow}`, 'Ставка');
  setXmlCell(documentXml, cellMap, `R${vatSubHeaderRow}`, 'Сумма');

  store.products.forEach((item, index) => {
    const row = firstProductRow + index;
    setXmlCell(documentXml, cellMap, `A${row}`, index + 1);
    setXmlCell(documentXml, cellMap, `B${row}`, item.name);
    setXmlCell(documentXml, cellMap, `I${row}`, 'пачка');
    setXmlCell(documentXml, cellMap, `J${row}`, item.quantity ? normalizeNumber(item.quantity) : '');
    setXmlCell(documentXml, cellMap, `M${row}`, normalizeNumber(item.price));
    setXmlCell(documentXml, cellMap, `N${row}`, normalizeNumber(item.net), `M${row}*J${row}`);
    setXmlCell(documentXml, cellMap, `Q${row}`, 12);
    setXmlCell(documentXml, cellMap, `R${row}`, normalizeNumber(item.vat), `N${row}*12/100`);
    setXmlCell(documentXml, cellMap, `S${row}`, normalizeNumber(item.gross), `N${row}+R${row}`);
  });

  setXmlCell(documentXml, cellMap, `A${totalRowIndex}`, 'Итого:');
  setXmlCell(documentXml, cellMap, `N${totalRowIndex}`, normalizeNumber(total.net), `SUM(N${firstProductRow}:P${firstProductRow + 17})`);
  setXmlCell(documentXml, cellMap, `R${totalRowIndex}`, normalizeNumber(total.vat), `SUM(R${firstProductRow}:R${firstProductRow + 17})`);
  setXmlCell(documentXml, cellMap, `S${totalRowIndex}`, normalizeNumber(total.gross), `SUM(S${firstProductRow}:U${firstProductRow + 17})`);
  setXmlCell(documentXml, cellMap, `A${signRow}`, 'Товар отпустил:');
  setXmlCell(documentXml, cellMap, `P${signRow}`, 'Получил:');
  setXmlCell(documentXml, cellMap, `B${stampRow}`, 'М.П.');
}

function setXmlCell(documentXml, cellMap, address, value, formula = '') {
  const cell = cellMap.get(address);
  if (!cell) throw new Error(`В шаблоне отсутствует ячейка ${address}.`);
  const namespace = documentXml.documentElement.namespaceURI;
  Array.from(cell.children).forEach((child) => cell.removeChild(child));
  cell.removeAttribute('t');

  if (value === '') return;

  if (typeof value === 'number') {
    if (formula) {
      const formulaNode = documentXml.createElementNS(namespace, 'f');
      formulaNode.textContent = formula;
      cell.appendChild(formulaNode);
    }
    const valueNode = documentXml.createElementNS(namespace, 'v');
    valueNode.textContent = String(value);
    cell.appendChild(valueNode);
    return;
  }

  cell.setAttribute('t', 'inlineStr');
  const inlineString = documentXml.createElementNS(namespace, 'is');
  const text = documentXml.createElementNS(namespace, 't');
  if (/^\s|\s$/.test(value)) text.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
  text.textContent = String(value);
  inlineString.appendChild(text);
  cell.appendChild(inlineString);
}

async function setWorkbookToFullCalculation(archive, parser, serializer) {
  const workbookFile = findArchiveFile(archive, 'xl/workbook.xml');
  if (!workbookFile) return;
  const workbookXml = parser.parseFromString(
    await workbookFile.async('string'),
    'application/xml',
  );
  const namespace = workbookXml.documentElement.namespaceURI;
  let calcPr = workbookXml.getElementsByTagNameNS(namespace, 'calcPr')[0];
  if (!calcPr) {
    calcPr = workbookXml.createElementNS(namespace, 'calcPr');
    workbookXml.documentElement.appendChild(calcPr);
  }
  calcPr.setAttribute('calcMode', 'auto');
  calcPr.setAttribute('calcId', '0');
  calcPr.setAttribute('fullCalcOnLoad', '1');
  calcPr.setAttribute('forceFullCalc', '1');
  archive.file(workbookFile.name, serializer.serializeToString(workbookXml));
}

async function removeCalculationChain(archive, parser, serializer) {
  const calcChainFile = findArchiveFile(archive, 'xl/calcChain.xml');
  if (calcChainFile) archive.remove(calcChainFile.name);

  const workbookRelsFile = findArchiveFile(archive, 'xl/_rels/workbook.xml.rels');
  if (workbookRelsFile) {
    const relsXml = parser.parseFromString(await workbookRelsFile.async('string'), 'application/xml');
    Array.from(relsXml.getElementsByTagName('Relationship')).forEach((relationship) => {
      const type = relationship.getAttribute('Type') || '';
      const target = relationship.getAttribute('Target') || '';
      if (type.includes('/calcChain') || target.replace(/\\/g, '/').endsWith('calcChain.xml')) {
        relationship.parentNode.removeChild(relationship);
      }
    });
    archive.file(workbookRelsFile.name, serializer.serializeToString(relsXml));
  }

  const contentTypesFile = findArchiveFile(archive, '[Content_Types].xml');
  if (contentTypesFile) {
    const contentTypesXml = parser.parseFromString(await contentTypesFile.async('string'), 'application/xml');
    Array.from(contentTypesXml.getElementsByTagName('Override')).forEach((override) => {
      if ((override.getAttribute('PartName') || '').toLowerCase() === '/xl/calcchain.xml') {
        override.parentNode.removeChild(override);
      }
    });
    archive.file(contentTypesFile.name, serializer.serializeToString(contentTypesXml));
  }
}

function formatRussianDate(value) {
  const [year, month, day] = value.split('-');
  const monthNames = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const monthIndex = Number(month) - 1;
  if (!day || monthIndex < 0 || monthIndex > 11 || !year) return value;
  return `${Number(day)} ${monthNames[monthIndex]} ${year}`;
}

function formatRussianInvoiceMonth(value) {
  const [year, month] = value.split('-');
  const monthNames = ['января', 'февраля', 'марта', 'апреля', 'мая', 'июня', 'июля', 'августа', 'сентября', 'октября', 'ноября', 'декабря'];
  const monthIndex = Number(month) - 1;
  if (monthIndex < 0 || monthIndex > 11 || !year) return value;
  return `${monthNames[monthIndex]} ${year}`;
}

function buildFlatExportRows() {
  const lines = [['Магазин', 'Товар', 'Кол-во', 'Цена', 'Стоимость', 'НДС 12%', 'Стоимость с НДС']];
  state.stores.forEach((store) => {
    store.products.forEach((item) => lines.push([store.name, item.name, item.quantity, item.price, item.net, item.vat, item.gross]));
  });
  return lines;
}


function buildOrdersSummaryRows(stores) {
  const rows = [['Магазин', 'Товар', 'Кол-во', 'Цена', 'Стоимость', 'НДС 12%', 'Стоимость с НДС']];
  stores.forEach((store) => {
    store.products.forEach((item) => rows.push([
      store.name,
      item.name,
      normalizeNumber(item.quantity),
      roundMoney(item.price),
      roundMoney(item.net),
      roundMoney(item.vat),
      roundMoney(item.gross),
    ]));
    const total = totals(store.products);
    rows.push([`${store.name} — Итого`, '', normalizeNumber(total.quantity), '', roundMoney(total.net), roundMoney(total.vat), roundMoney(total.gross)]);
    rows.push([]);
  });
  return rows;
}

function buildStoreExportRows(store) {
  const total = totals(store.products);
  return [
    ['Магазин', store.name],
    ['Блоков объединено', store.parts],
    [],
    ['№', 'Товар', 'Кол-во', 'Цена', 'Стоимость', 'НДС 12%', 'Стоимость с НДС'],
    ...store.products.map((item, index) => [
      index + 1,
      item.name,
      normalizeNumber(item.quantity),
      roundMoney(item.price),
      roundMoney(item.net),
      roundMoney(item.vat),
      roundMoney(item.gross),
    ]),
    ['Итого', '', normalizeNumber(total.quantity), '', roundMoney(total.net), roundMoney(total.vat), roundMoney(total.gross)],
  ];
}

function applyOrdersSheetLayout(sheet, rows) {
  const range = XLSX.utils.decode_range(sheet['!ref']);
  sheet['!cols'] = [
    { wch: 28 },
    { wch: 52 },
    { wch: 12 },
    { wch: 14 },
    { wch: 16 },
    { wch: 16 },
    { wch: 18 },
  ];
  sheet['!autofilter'] = { ref: XLSX.utils.encode_range(range) };

  for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
    for (let columnIndex = 0; columnIndex <= range.e.c; columnIndex += 1) {
      const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
      const cell = sheet[address];
      if (!cell) continue;
      const isHeader = rows[rowIndex]?.some((value) => ['Магазин', '№'].includes(value)) && rowIndex <= 3;
      const isTotal = normalizeText(rows[rowIndex]?.[0]).includes('итого');
      cell.s = {
        font: { bold: isHeader || isTotal },
        alignment: { vertical: 'center', wrapText: true },
        border: {
          top: { style: 'thin', color: { rgb: 'D9E2EF' } },
          bottom: { style: 'thin', color: { rgb: 'D9E2EF' } },
          left: { style: 'thin', color: { rgb: 'D9E2EF' } },
          right: { style: 'thin', color: { rgb: 'D9E2EF' } },
        },
      };
      if (isHeader || isTotal) {
        cell.s.fill = { fgColor: { rgb: isTotal ? 'F8FAFC' : 'EAF2FF' } };
      }
      if (columnIndex >= 2 && typeof cell.v === 'number') cell.z = '#,##0.00';
    }
  }
}

function uniqueSheetName(workbook, name) {
  const existingNames = new Set(workbook.SheetNames.map((sheetName) => sheetName.toLowerCase()));
  const baseName = safeSheetName(name);
  if (!existingNames.has(baseName.toLowerCase())) return baseName;

  for (let index = 2; index < 1000; index += 1) {
    const suffix = ` ${index}`;
    const candidate = safeSheetName(`${baseName.slice(0, 31 - suffix.length)}${suffix}`);
    if (!existingNames.has(candidate.toLowerCase())) return candidate;
  }
  return safeSheetName(`${Date.now()}`);
}

function safeSheetName(name) {
  return String(name || 'Sheet').replace(/[:\\/?*\[\]]/g, ' ').slice(0, 31) || 'Sheet';
}

function csvCell(value) {
  return `"${String(value ?? '').replace(/"/g, '""')}"`;
}


function loadExternalScript(src) {
  return new Promise((resolve, reject) => {
    const existingScript = document.querySelector(`script[src="${src}"]`);
    if (existingScript) {
      existingScript.addEventListener('load', resolve, { once: true });
      if (existingScript.dataset.loadFailed === 'true') {
        reject(new Error('проверьте подключение к интернету'));
        return;
      }
      existingScript.addEventListener('error', () => reject(new Error('проверьте подключение к интернету')), { once: true });
      return;
    }

    const script = document.createElement('script');
    script.src = src;
    script.onload = resolve;
    script.onerror = () => {
      script.dataset.loadFailed = 'true';
      reject(new Error('проверьте подключение к интернету'));
    };
    document.head.appendChild(script);
  });
}

function downloadBlob(content, name, type) {
  const blob = new Blob([content], { type });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  link.click();
  URL.revokeObjectURL(url);
}

function setStatus(html) {
  els.statusText.innerHTML = html;
}

function showError(message) {
  setStatus(`<span class="error">${escapeHtml(message)}</span>`);
}

function roundMoney(value) {
  return normalizeNumber(value, 2);
}

function normalizeNumber(value, digits = 6) {
  const number = Number(value || 0);
  if (!Number.isFinite(number)) return 0;
  return Math.round((number + Number.EPSILON) * (10 ** digits)) / (10 ** digits);
}

function formatMoney(value) {
  return new Intl.NumberFormat('ru-RU', { minimumFractionDigits: 0, maximumFractionDigits: 6 }).format(normalizeNumber(value));
}

function formatQuantity(value) {
  return new Intl.NumberFormat('ru-RU', { minimumFractionDigits: 0, maximumFractionDigits: 6 }).format(normalizeNumber(value));
}

function formatDate(value) {
  const [year, month, day] = value.split('-');
  return day && month && year ? `${day}.${month}.${year}` : value;
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>'"]/g, (char) => ({
    '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&#39;', '"': '&quot;',
  }[char]));
}
