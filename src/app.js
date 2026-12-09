const ORDER_FIELDS = [
  ['number', '受注番号', 'text', true], ['reception', '受付番号'], ['quote', '見積番号'],
  ['received', '受注日', 'date'], ['customer', '顧客名', 'text', true], ['sales', '営業担当'],
  ['product', '商品名', 'text', true], ['quantity', '部数', 'number', true], ['paper', '用紙'],
  ['spec', '仕様', 'textarea'], ['due', '確定納期', 'date', true], ['artwork', '入稿データ名'],
  ['destination', '納品先'], ['notes', '備考', 'textarea'],
];
const INSTRUCTION_FIELDS = [
  ['issued', '発行日', 'date'], ['operator', '制作担当'], ['size', '仕上がりサイズ'],
  ['printSpec', '印刷仕様', 'textarea'], ['finishing', '加工・外注指示', 'textarea'],
  ['split', '分納指示', 'textarea'],
];
const SHIPMENT_FIELDS = [
  ['number', '出荷番号', 'text', true], ['date', '出荷日', 'date', true],
  ['installment', '分納回', 'number', true], ['quantity', '実出荷数', 'number', true],
  ['destination', '納品先'], ['carrier', '配送業者'], ['tracking', '追跡番号'],
  ['notes', '備考', 'textarea'],
];
const DATA_VERSION = 1;
const MAX_FILE = 32 * 1024 * 1024;
const IMPORT_PREVIEW_LIMIT = 20;
const SHIPMENT_STATUS_LABELS = { unshipped: '未出荷', partial: '分納中', shipped: '出荷済み' };
const $ = (id) => document.getElementById(id);
const formatQuantity = new Intl.NumberFormat('ja-JP');
const quantity = (number) => formatQuantity.format(number);
const orders = new Map();
let orderKey = null;
let formOpen = false;
let editingShipment = null;
let baseline = '';
let changed = false;
let dataName = '';
let fileActionPending = false;
let unconfirmedDownload = null;
let importRows = [];
let importRevision = 0;

function tag(name, value = '', className = '') {
  const node = document.createElement(name);
  node.textContent = value;
  if (className) node.className = className;
  return node;
}

function button(label, action, className = '') {
  const node = tag('button', label, className);
  node.type = 'button';
  node.addEventListener('click', action);
  return node;
}

function notice(message, error = false, id = 'notice') {
  const node = $(id);
  node.textContent = message;
  node.classList.toggle('error', error);
  node.hidden = !message;
}

function today() {
  const date = new Date();
  return [date.getFullYear(), date.getMonth() + 1, date.getDate()].map((part, index) =>
    String(part).padStart(index === 0 ? 4 : 2, '0')).join('-');
}

function cellText(value) {
  if (value?.error) throw new Error('Excel のセルにエラー、または計算結果のない数式があります。');
  return String(value?.display ?? value ?? '').trim();
}

function dateValue(value) {
  if (typeof value?.value === 'number') {
    const days = Math.floor(value.value);
    const base = value.date1904 ? Date.UTC(1904, 0, 1) : Date.UTC(1899, 11, days < 60 ? 31 : 30);
    const date = new Date(base + days * 86400000);
    if (days >= (value.date1904 ? 0 : 1) && (value.date1904 || days !== 60) && Number.isFinite(date.getTime())) {
      value = date.toISOString().slice(0, 10);
    }
  }
  const text = cellText(value);
  if (!text) return '';
  const match = text.normalize('NFKC').match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$/);
  if (match) {
    const date = [match[1], match[2].padStart(2, '0'), match[3].padStart(2, '0')].join('-');
    const parsed = new Date(date + 'T00:00:00Z');
    if (Number(match[1]) > 0 && Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0, 10) === date) return date;
  }
  throw new Error('実在する日付を入力してください。');
}

function numberValue(value) {
  const text = cellText(value).normalize('NFKC');
  if (!text) return '';
  const number = Number(text.replaceAll(',', ''));
  if (!/^(?:\d+|\d{1,3}(?:,\d{3})+)$/.test(text) || !Number.isSafeInteger(number) || number < 1) {
    throw new Error('1 以上の整数を入力してください。');
  }
  return number;
}

function validate(fields, raw, fromFile = false) {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new Error('項目の形式が不正です。');
  const values = {};
  const errors = [];
  for (const [key, label, type, required] of fields) {
    try {
      const value = raw[key];
      if (fromFile && value !== undefined && typeof value !== (type === 'number' ? 'number' : 'string')) {
        throw new Error('保存された値の形式が不正です。');
      }
      values[key] = type === 'date' ? dateValue(value) : type === 'number' ? numberValue(value) : cellText(value);
      if (required && values[key] === '') throw new Error('必須項目です。');
    } catch (error) {
      errors.push({ key, message: label + ' — ' + error.message });
    }
  }
  return { values, errors };
}

function requireValues(fields, raw) {
  const { values, errors } = validate(fields, raw, true);
  if (errors.length) throw new Error(errors.map((error) => error.message).join(' '));
  return values;
}

function totalShipped(order) {
  return order.shipments.reduce((total, shipment) => total + shipment.quantity, 0);
}

function parseData(text) {
  const data = JSON.parse(text.replace(/^\uFEFF/, ''));
  if (!data || data.version !== DATA_VERSION || !Array.isArray(data.orders)) {
    throw new Error('案件データの形式またはバージョンが対応していません。');
  }
  const restored = new Map();
  const shipmentNumbers = new Set();
  for (const record of data.orders) {
    const values = requireValues(ORDER_FIELDS, record);
    if (restored.has(values.number)) throw new Error('受注番号 ' + values.number + ' が重複しています。');
    const instruction = requireValues(INSTRUCTION_FIELDS, record.instruction);
    if (!Array.isArray(record.shipments)) throw new Error('出荷履歴の形式が不正です。');
    let remaining = values.quantity;
    const shipments = record.shipments.map((item) => {
      const shipment = requireValues(SHIPMENT_FIELDS, item);
      if (shipmentNumbers.has(shipment.number)) throw new Error('出荷番号 ' + shipment.number + ' が重複しています。');
      if (shipment.quantity > remaining) throw new Error('受注番号 ' + values.number + ' の出荷数が受注部数を超えています。');
      remaining -= shipment.quantity;
      shipmentNumbers.add(shipment.number);
      return shipment;
    });
    restored.set(values.number, { ...values, instruction, shipments });
  }
  return restored;
}

function buildFields(container, fields, prefix, values, readOnlyNumber = false) {
  container.replaceChildren(...fields.map(([key, caption, type = 'text', required]) => {
    const label = tag('label', caption + (required ? '（必須）' : ''), type === 'textarea' ? 'wide' : '');
    const input = tag(type === 'textarea' ? 'textarea' : 'input');
    input.id = prefix + key;
    if (type === 'textarea') input.rows = 2;
    else input.type = type;
    if (type === 'number') {
      input.min = '1';
      input.step = '1';
      input.max = String(Number.MAX_SAFE_INTEGER);
    }
    input.required = Boolean(required);
    input.readOnly = readOnlyNumber && key === 'number';
    input.value = values[key] ?? '';
    input.defaultValue = input.value;
    label.append(input);
    return label;
  }));
}

function fieldValues(fields, prefix) {
  return Object.fromEntries(fields.map(([key]) => [key, $(prefix + key).value]));
}

function formSnapshot() {
  return JSON.stringify([fieldValues(ORDER_FIELDS, 'order-'), fieldValues(INSTRUCTION_FIELDS, 'instruction-')]);
}

function draftChanged() {
  return formOpen && formSnapshot() !== baseline;
}

function hasChanges() {
  return changed || draftChanged() || shipmentDraftChanged();
}

function shipmentDraftChanged() {
  return $('shipment-dialog').open && Array.from($('shipment-fields').querySelectorAll('input, textarea'))
    .some((field) => field.value !== field.defaultValue);
}

function confirmShipmentDiscard() {
  return !shipmentDraftChanged() || window.confirm('入力中の出荷内容を破棄しますか？');
}

function updateSaveState() {
  const dirty = hasChanges();
  $('save-state').dataset.dirty = String(dirty);
  $('save-state').textContent = dirty ? '未保存の変更あり' : dataName || 'データ未読込';
  $('confirm-download').hidden = !unconfirmedDownload;
}

function renderList() {
  const query = $('search').value.trim().normalize('NFKC').toLocaleLowerCase('ja-JP');
  const selectedStatus = $('shipment-filter').value;
  const results = [];
  for (const order of orders.values()) {
    const shipped = totalShipped(order);
    const status = shipped === 0 ? 'unshipped' : shipped >= order.quantity ? 'shipped' : 'partial';
    if (selectedStatus && status !== selectedStatus) continue;
    const searchable = [order.number, order.customer, order.product];
    if (!searchable.some((value) => value.normalize('NFKC').toLocaleLowerCase('ja-JP').includes(query))) continue;
    results.push({ order, status });
  }
  $('case-count').textContent = results.length + ' / ' + orders.size + ' 件';
  const rows = results.map(({ order, status }) => {
    const row = tag('tr');
    const number = tag('td');
    number.append(button(order.number, () => openOrder(order), 'text-button'));
    row.append(number, tag('td', order.customer), tag('td', order.product), tag('td', order.due),
      tag('td', quantity(order.quantity), 'number'), tag('td', SHIPMENT_STATUS_LABELS[status]));
    return row;
  });
  $('order-rows').replaceChildren(...rows);
  $('orders-table').hidden = !rows.length;
  $('empty-list').hidden = Boolean(rows.length);
  $('empty-list').textContent = query || selectedStatus ? '条件に一致する案件はありません。' : '受注台帳を取り込むか、新規案件を登録してください。';
}

function resetCaseFilters() {
  $('search').value = '';
  $('shipment-filter').value = '';
}

function goToList() {
  formOpen = false;
  orderKey = null;
  $('order-view').hidden = true;
  $('list-view').hidden = false;
  renderList();
  updateSaveState();
  $('list-title').focus();
}

function updateOrderHeading(order) {
  $('order-code').textContent = order ? '受注 ' + order.number : '';
  $('order-title').textContent = order?.product ?? '新規案件';
  $('order-subtitle').textContent = order?.customer ?? '必須項目を入力して案件を登録します。';
  $('apply-order').textContent = order ? '案件に反映' : '案件を登録';
  $('shipment-card').hidden = !order;
  $('instruction-card').hidden = !order;
  updateSpecReference();
  if (order) renderShipments(order);
}

function updateSpecReference() {
  const spec = $('order-spec').value.trim();
  $('spec-reference').textContent = spec ? '受注台帳の仕様\n' + spec : '';
  $('spec-reference').hidden = !spec;
}

function openOrder(order) {
  notice('');
  orderKey = order?.number ?? null;
  buildFields($('order-fields'), ORDER_FIELDS, 'order-', order ?? {}, Boolean(order));
  buildFields($('instruction-fields'), INSTRUCTION_FIELDS, 'instruction-', order?.instruction ?? { issued: today() });
  baseline = formSnapshot();
  formOpen = true;
  updateOrderHeading(order);
  $('list-view').hidden = true;
  $('order-view').hidden = false;
  $('order-title').focus();
  updateSaveState();
}

function commitOrder() {
  if (!$('order-form').reportValidity()) return false;
  const order = validate(ORDER_FIELDS, fieldValues(ORDER_FIELDS, 'order-'));
  const instruction = validate(INSTRUCTION_FIELDS, fieldValues(INSTRUCTION_FIELDS, 'instruction-'));
  const existing = orders.get(orderKey);
  const errors = [...order.errors, ...instruction.errors];
  if (!existing && orders.has(order.values.number)) errors.push({ key: 'number', message: '受注番号が既に登録されています。' });
  if (existing && order.values.quantity < totalShipped(existing)) {
    errors.push({ key: 'quantity', message: '部数を累計出荷数より小さくすることはできません。' });
  }
  if (errors.length) {
    notice(errors.map((error) => error.message).join('\n'), true);
    ($('order-' + errors[0].key) ?? $('instruction-' + errors[0].key))?.focus();
    return false;
  }
  const record = { ...order.values, instruction: instruction.values, shipments: existing?.shipments ?? [] };
  changed ||= !existing || draftChanged();
  orders.set(record.number, record);
  orderKey = record.number;
  $('order-number').readOnly = true;
  baseline = formSnapshot();
  updateOrderHeading(record);
  updateSaveState();
  notice('案件に反映しました。ファイルに書き出すには「データを保存」を選んでください。');
  return true;
}

function splitPastedRows(text) {
  const input = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n') + '\n';
  const result = [];
  let row = [];
  let field = '';
  let quoted = false;
  let number = 1;
  let rowNumber = 1;
  for (let index = 0; index < input.length; index++) {
    const character = input[index];
    if (quoted && character === '"') {
      if (input[index + 1] === '"') {
        field += character;
        index++;
      } else quoted = false;
    } else if (character === '"' && !field && (index === 0 || ['\t', '\n'].includes(input[index - 1]))) {
      quoted = true;
    } else if (!quoted && (character === '\t' || character === '\n')) {
      row.push(field);
      field = '';
      if (character === '\n') {
        result.push({ number: rowNumber, cells: row });
        row = [];
        rowNumber = number + 1;
      }
    } else field += character;
    if (character === '\n') number++;
  }
  if (quoted) throw new Error('貼り付けた表の引用符が閉じていません。Excel から範囲をコピーし直してください。');
  return result;
}

function assessImport(rows) {
  const headings = (rows.find((row) => row.number === 1)?.cells ?? []).map(cellText);
  const columns = ORDER_FIELDS.map(([, label]) => {
    if (headings.filter((heading) => heading === label).length !== 1) {
      throw new Error('1 行目の「' + label + '」見出しが不足しているか、複数あります。受注台帳の見出しを確認してください。');
    }
    return headings.indexOf(label);
  });
  const seen = new Set(orders.keys());
  const ready = [];
  const issues = [];
  let duplicateCount = 0;
  let invalidCount = 0;
  for (const { number, cells } of rows) {
    if (number === 1 || !cells.some((cell) => cell && (typeof cell === 'object' || cell.trim()))) continue;
    const raw = Object.fromEntries(ORDER_FIELDS.map(([key], index) => [key, cells[columns[index]]]));
    const { values, errors } = validate(ORDER_FIELDS, raw);
    if (errors.length) {
      invalidCount++;
      issues.push(number + ' 行目：' + errors.map((error) => error.message).join(' '));
    } else if (seen.has(values.number)) {
      duplicateCount++;
      issues.push(number + ' 行目：受注番号 ' + values.number + ' が重複しています。');
    } else {
      seen.add(values.number);
      const record = { ...values, instruction: requireValues(INSTRUCTION_FIELDS, { issued: today() }), shipments: [] };
      ready.push({ rowNumber: number, record });
    }
  }
  return { ready, issues, duplicateCount, invalidCount };
}

function renderShipments(order) {
  const shipped = totalShipped(order);
  const orderedShipments = [...order.shipments].sort((left, right) => left.date.localeCompare(right.date));
  const metrics = [['受注部数', order.quantity], ['累計出荷数', shipped], ['未出荷部数', order.quantity - shipped]];
  $('shipment-metrics').replaceChildren(...metrics.map(([label, value]) => {
    const metric = tag('div');
    metric.append(tag('dt', label), tag('dd', quantity(value) + ' 部'));
    return metric;
  }));
  let prior = 0;
  $('shipment-rows').replaceChildren(...orderedShipments.map((shipment) => {
    const shippedBefore = prior;
    prior += shipment.quantity;
    const row = tag('tr');
    const action = tag('td');
    const actions = tag('div', '', 'actions');
    actions.append(button('転記内容を見る', () => showDelivery(order, shipment, shippedBefore), 'text-button'),
      button('訂正', () => openShipmentForm(shipment), 'text-button'));
    action.append(actions);
    row.append(tag('td', shipment.number), tag('td', shipment.date), tag('td', String(shipment.installment)),
      tag('td', quantity(shipment.quantity), 'number'), tag('td', [shipment.carrier, shipment.tracking].filter(Boolean).join(' / ')), action);
    return row;
  }));
  $('shipment-table').hidden = !orderedShipments.length;
  $('empty-shipments').hidden = Boolean(orderedShipments.length);
}

function showDelivery(order, shipment, previous) {
  const values = [
    ['受注番号', order.number], ['商品名', order.product], ['仕様', order.spec], ['受注部数', quantity(order.quantity)],
    ['今回納品数の参考', quantity(shipment.quantity)], ['前回までの累計の参考', quantity(previous)],
    ['今回出荷後の残数', quantity(order.quantity - previous - shipment.quantity)],
    ['納品日（要確認）', '出荷日 ' + shipment.date], ['次回予定日', '合意した予定日を記入'],
    ['備考', shipment.notes], ['納品先', shipment.destination || order.destination],
  ];
  $('delivery-values').replaceChildren(...values.flatMap(([label, value]) => [tag('dt', label), tag('dd', value || '—')]));
  $('delivery-dialog').showModal();
}

function showPrint(order) {
  const work = order.instruction;
  const values = [
    ['受注番号', order.number], ['発行日', work.issued || today()], ['営業担当', order.sales],
    ['制作担当', work.operator], ['顧客名', order.customer], ['商品名', order.product],
    ['指示部数', quantity(order.quantity) + ' 部'], ['用紙', order.paper],
    ['仕上がりサイズ', work.size], ['印刷仕様', work.printSpec || order.spec], ['加工・外注指示', work.finishing],
    ['入稿データ名', order.artwork], ['確定納期', order.due], ['納品先', order.destination],
    ['引渡日'], ['良品数'], ['不良数'], ['不足時の対応'], ['分納指示', work.split], ['備考', order.notes],
  ];
  const table = tag('table');
  const body = tag('tbody');
  for (const [label, value] of values) {
    const row = tag('tr', '', value === undefined ? 'write-in' : '');
    const heading = tag('th', label);
    heading.scope = 'row';
    row.append(heading, tag('td', value ?? ''));
    body.append(row);
  }
  table.append(body);
  $('print-sheet').replaceChildren(tag('h2', '作業指示書'), table);
  $('print-dialog').showModal();
}

function setFileActionPending(pending) {
  fileActionPending = pending;
  $('open-data').disabled = pending;
  $('save-data').disabled = pending;
  $('confirm-download').disabled = pending;
}

function serializeData() {
  return JSON.stringify({ version: DATA_VERSION, orders: [...orders.values()] }, null, 2) + '\n';
}

async function saveData() {
  if (fileActionPending || (draftChanged() && !commitOrder())) return;
  const content = serializeData();
  const name = dataName || '案件データ-' + today() + '.json';
  const file = new Blob([content], { type: 'application/json' });
  if (file.size > MAX_FILE) {
    notice('データファイルが 32 MB を超えています。入力内容を確認してください。', true);
    return;
  }
  setFileActionPending(true);
  try {
    let saved = false;
    if ('showSaveFilePicker' in window) {
      try {
        const handle = await window.showSaveFilePicker({
          suggestedName: name, types: [{ description: '案件データ', accept: { 'application/json': ['.json'] } }],
        });
        const stream = await handle.createWritable();
        await stream.write(file);
        await stream.close();
        dataName = handle.name;
        saved = true;
      } catch (error) {
        if (error.name === 'AbortError') return;
        if (error.name !== 'SecurityError') throw error;
      }
    }
    if (!saved) {
      const link = tag('a');
      link.href = URL.createObjectURL(file);
      link.download = name;
      link.click();
      setTimeout(() => URL.revokeObjectURL(link.href), 60000);
      unconfirmedDownload = { content, name };
      updateSaveState();
      notice('ダウンロードを開始しました。保存先にJSONファイルがあることを確認したら「ダウンロードを確認済み」を押してください。');
      return;
    }
    unconfirmedDownload = null;
    changed = serializeData() !== content;
    updateSaveState();
    notice('データを保存しました。');
  } catch (error) {
    notice('保存できませんでした。' + error.message, true);
  } finally {
    setFileActionPending(false);
  }
}

for (const close of document.querySelectorAll('.close-dialog')) {
  close.addEventListener('click', () => {
    const dialog = close.closest('dialog');
    if (dialog.id !== 'shipment-dialog' || confirmShipmentDiscard()) dialog.close();
  });
}
$('search').addEventListener('input', renderList);
$('shipment-filter').addEventListener('change', renderList);
$('new-order').addEventListener('click', () => openOrder(null));
$('order-form').addEventListener('input', () => { updateSaveState(); updateSpecReference(); });
$('order-form').addEventListener('submit', (event) => { event.preventDefault(); commitOrder(); });
$('back-to-list').addEventListener('click', () => {
  if (!draftChanged() || window.confirm('案件に反映していない編集を破棄して一覧に戻りますか？')) {
    notice('');
    goToList();
  }
});
$('show-print').addEventListener('click', () => {
  if (!draftChanged() || commitOrder()) showPrint(orders.get(orderKey));
});
$('print-order').addEventListener('click', () => window.print());
$('save-data').addEventListener('click', saveData);
$('confirm-download').addEventListener('click', () => {
  if (!unconfirmedDownload) return;
  dataName = unconfirmedDownload.name;
  changed = serializeData() !== unconfirmedDownload.content;
  unconfirmedDownload = null;
  updateSaveState();
  notice(hasChanges() ? 'ダウンロード確認後も未保存の変更があります。' : 'ダウンロードを確認しました。');
});
$('open-data').addEventListener('click', () => $('data-file').click());
$('data-file').addEventListener('change', async ({ target }) => {
  const file = target.files[0];
  target.value = '';
  if (!file || fileActionPending) return;
  setFileActionPending(true);
  try {
    if (file.size > MAX_FILE) throw new Error('案件データは 32 MB まで開けます。');
    const restored = parseData(await file.text());
    if (hasChanges() && !window.confirm('未保存の変更があります。保存する場合は「キャンセル」を選び、「データを保存」してください。変更を破棄して開きますか？')) return;
    unconfirmedDownload = null;
    orders.clear();
    for (const [number, order] of restored) orders.set(number, order);
    changed = false;
    dataName = file.name;
    resetCaseFilters();
    goToList();
    notice(orders.size + ' 件の案件データを開きました。');
  } catch (error) {
    notice('データを開けませんでした。現在の案件は保持されています。' + error.message, true);
  } finally {
    setFileActionPending(false);
  }
});
window.addEventListener('beforeunload', (event) => {
  if (hasChanges()) event.preventDefault();
});
$('shipment-dialog').addEventListener('input', updateSaveState);
$('shipment-dialog').addEventListener('close', updateSaveState);
$('shipment-dialog').addEventListener('cancel', (event) => {
  if (!confirmShipmentDiscard()) event.preventDefault();
});

function resetImport() {
  importRevision++;
  importRows = [];
  $('apply-import').disabled = true;
  $('import-apply-actions').hidden = true;
  $('import-report').textContent = '';
  $('import-report').classList.remove('error');
  $('import-guidance').hidden = true;
  $('import-preview').hidden = true;
  $('import-preview-rows').replaceChildren();
  $('import-issues').hidden = true;
  $('import-issues').replaceChildren();
}

function showImportResult({ ready, issues, duplicateCount, invalidCount }) {
  importRows = ready;
  $('apply-import').disabled = ready.length === 0;
  $('import-apply-actions').hidden = ready.length === 0;
  $('import-report').textContent = '取り込み可能 ' + ready.length + ' 件　重複 ' + duplicateCount + ' 件　不備 ' + invalidCount + ' 件';
  if (!ready.length && !issues.length) {
    $('import-guidance').textContent = '見出しは確認できました。案件データはまだありません。Excelの2行目から入力し、保存してから選び直してください。';
    $('import-guidance').hidden = false;
  }
  if (ready.length) {
    const shown = ready.slice(0, IMPORT_PREVIEW_LIMIT);
    $('import-preview-title').textContent = shown.length === ready.length
      ? '追加する案件' : '追加する案件（先頭 ' + shown.length + ' 件を表示）';
    $('import-preview-rows').replaceChildren(...shown.map(({ rowNumber, record }) => {
      const row = tag('tr');
      row.append(tag('td', String(rowNumber)), tag('td', record.number), tag('td', record.customer),
        tag('td', record.product), tag('td', record.due), tag('td', quantity(record.quantity), 'number'));
      return row;
    }));
    $('import-preview').hidden = false;
  }
  if (issues.length) {
    const fragment = document.createDocumentFragment();
    for (const issue of issues) fragment.append(tag('li', issue));
    $('import-issues').append(fragment);
    $('import-issues').hidden = false;
  }
}

$('import-orders').addEventListener('click', () => {
  $('import-form').reset();
  $('paste-orders').open = false;
  resetImport();
  $('import-dialog').showModal();
});
$('xlsx-file').addEventListener('change', resetImport);
$('order-paste').addEventListener('input', resetImport);
$('import-form').addEventListener('submit', async (event) => {
  event.preventDefault();
  if ($('scan-import').disabled) return;
  resetImport();
  const revision = importRevision;
  const file = $('xlsx-file').files[0];
  const paste = $('order-paste').value;
  const report = $('import-report');
  const scan = $('scan-import');
  scan.disabled = $('xlsx-file').disabled = $('order-paste').disabled = true;
  try {
    if (file && paste.trim()) throw new Error('Excel ファイルまたは貼り付けの片方を指定してください。');
    if (!file && !paste.trim()) throw new Error('Excel ファイルを選ぶか、見出し付きの表を貼り付けてください。');
    const result = assessImport(file ? await readOrderWorkbook(file) : splitPastedRows(paste));
    if (revision !== importRevision || !$('import-dialog').open) return;
    showImportResult(result);
  } catch (error) {
    if (revision === importRevision && $('import-dialog').open) {
      report.textContent = error.message;
      report.classList.add('error');
    }
  } finally {
    scan.disabled = $('xlsx-file').disabled = $('order-paste').disabled = false;
  }
});
$('apply-import').addEventListener('click', () => {
  if (!importRows.length) return;
  const newOrders = importRows.map(({ record }) => record).filter((record) => !orders.has(record.number));
  for (const record of newOrders) orders.set(record.number, record);
  changed ||= Boolean(newOrders.length);
  $('import-dialog').close();
  resetCaseFilters();
  renderList();
  updateSaveState();
  notice(newOrders.length + ' 件の案件を追加しました。');
});

function openShipmentForm(shipment = null) {
  if (draftChanged() && !commitOrder()) return;
  const order = orders.get(orderKey);
  const next = order.shipments.reduce((last, shipment) => Math.max(last, shipment.installment), 0) + 1;
  editingShipment = shipment;
  const available = order.quantity - totalShipped(order) + (shipment?.quantity ?? 0);
  const defaults = { date: today(), installment: next, destination: order.destination };
  buildFields($('shipment-fields'), SHIPMENT_FIELDS, 'shipment-', shipment ?? defaults);
  $('shipment-dialog-title').textContent = shipment ? '出荷内容を訂正' : '出荷を登録';
  $('save-shipment').textContent = shipment ? '訂正を保存' : '出荷履歴に追加';
  $('shipment-context').textContent = order.number + '　' + order.customer + '　' + order.product + '\n入力可能な実出荷数 ' + quantity(available) + ' 部';
  notice('', false, 'shipment-error');
  $('shipment-dialog').showModal();
}

$('add-shipment').addEventListener('click', () => openShipmentForm());
$('shipment-form').addEventListener('submit', (event) => {
  event.preventDefault();
  const order = orders.get(orderKey);
  const { values, errors } = validate(SHIPMENT_FIELDS, fieldValues(SHIPMENT_FIELDS, 'shipment-'));
  if ([...orders.values()].some((item) => item.shipments.some((shipment) => shipment !== editingShipment && shipment.number === values.number))) {
    errors.push({ key: 'number', message: '出荷番号 ' + values.number + ' は既に登録されています。' });
  }
  if (values.quantity > order.quantity - totalShipped(order) + (editingShipment?.quantity ?? 0)) {
    errors.push({ key: 'quantity', message: '実出荷数が入力可能な部数を超えています。' });
  }
  if (errors.length) {
    notice(errors.map((error) => error.message).join('\n'), true, 'shipment-error');
    $('shipment-' + errors[0].key).focus();
    return;
  }
  const shipmentIndex = order.shipments.indexOf(editingShipment);
  if (shipmentIndex === -1) order.shipments.push(values);
  else order.shipments[shipmentIndex] = values;
  changed = true;
  $('shipment-dialog').close();
  renderShipments(order);
  updateSaveState();
  notice(shipmentIndex === -1 ? '出荷履歴に追加しました。' : '出荷内容を訂正しました。');
});

renderList();
