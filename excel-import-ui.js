'use strict';
let excelContext = null, excelRows = null, excelResult = null, excelWorker = null, excelTimer = null;
let excelToken = 0, excelPage = 1, excelBusy = false, excelFocus = null;
const excelSignature = key => JSON.stringify([draft[key], names[key], prices[key]]);
function excelIsDirty() { return Boolean(excelContext && $('excelFileName').textContent); }
function excelOpen() {
  if (saving) return;
  excelFocus = document.activeElement;
  excelContext = { activity, group, signature: excelSignature(activity) };
  excelRows = null; excelResult = null; excelPage = 1;
  $('excelTarget').textContent = $('activity').selectedOptions[0].textContent + ' / ' + (names[activity][group] || '全部商品');
  $('excelFileName').textContent = ''; $('excelMessage').textContent = ''; $('excelSummary').textContent = '';
  $('excelPreview').classList.add('hidden'); $('excelOverwriteArea').classList.add('hidden'); $('excelOverwrite').checked = false;
  $('excelDialog').classList.remove('hidden'); setBackground(true); excelSetBusy(false); $('excelChoose').focus();
}
function excelStop() { excelToken++; excelWorker?.terminate(); excelWorker = null; clearTimeout(excelTimer); excelBusy = false; }
function excelClose(force = false) {
  if (!force && excelIsDirty() && !confirm('关闭导入窗口？尚未导入的文件和校验结果将被清除。')) return;
  excelStop(); excelContext = null; excelRows = null; excelResult = null;
  $('excelDialog').classList.add('hidden'); setBackground(false); excelFocus?.focus();
}
function excelSetBusy(busy) {
  excelBusy = busy; $('excelMessage').classList.toggle('busy', busy); $('excelChoose').disabled = busy; $('excelApply').disabled = busy || !excelResult || excelResult.errorRows > 0 || (excelResult.changes > 0 && !$('excelOverwrite').checked);
  $('excelDialog').setAttribute('aria-busy', String(busy));
}
function excelRenderResult() {
  const result = excelResult;
  $('excelPreview').classList.remove('hidden');
  $('excelSummary').textContent = result.errorRows
    ? `共 ${result.rows.length} 行，${result.errorRows} 行需修改。未导入任何数据，请按下方提示修改文件后重新上传。`
    : `校验通过：${result.productIds.length} 个商品、${result.rows.length} 个SKU。确认后将向当前分类添加 ${result.additions.length} 个商品，并更新文件中SKU的活动价。`;
  $('excelSummary').className = result.errorRows ? 'excel-summary error' : 'excel-summary';
  $('excelOverwriteArea').classList.toggle('hidden', !result.changes || Boolean(result.errorRows));
  $('excelOverwriteText').textContent = `确认覆盖本活动 ${result.changes} 个SKU的活动价`;
  const pages = Math.ceil(result.rows.length / 50); excelPage = Math.min(excelPage, pages);
  $('excelRows').innerHTML = result.rows.slice((excelPage - 1) * 50, excelPage * 50).map(row => `<tr>
    <td>${row.row}</td>
    <td><div>${esc(row.productId)}</div><div class="sub">${esc(row.productName || '')}</div></td>
    <td><div>${esc(row.skuId)}</div><div class="sub">${esc(row.skuName || '')}</div></td>
    <td>${esc(row.selling || '—')}</td><td>${esc(row.previous || '未设置')}</td><td>${esc(row.normalized || row.price || '未填写')}</td>
    <td class="${row.errors.length ? 'excel-cell-error' : 'good'}">${esc(row.errors.length ? row.errors.join('；') : '通过')}</td></tr>`).join('');
  $('excelPageInfo').textContent = `第 ${excelPage} / ${pages} 页，每页50行`;
  $('excelPrev').disabled = excelPage <= 1; $('excelNext').disabled = excelPage >= pages;
  excelSetBusy(false);
}
function excelValidate() {
  const key = excelContext.activity, ids = draft[key][excelContext.group];
  const retainedIds = ids.filter(id => saved[key].flat().includes(id) && !pendingAdded[key][excelContext.group].has(id));
  return CampaignExcel.validateRows(excelRows, catalog, prices[key], ids, retainedIds);
}
function excelReadBuffer(buffer) {
  return new Promise((resolve, reject) => {
    try {
      excelWorker = new Worker('excel-import-worker.js?v=20261208-copy');
      excelTimer = setTimeout(() => { excelWorker?.terminate(); excelWorker = null; reject(new Error('文件解析超时，请拆分文件后重试。')); }, 15000);
      excelWorker.onmessage = event => {
        clearTimeout(excelTimer); excelWorker?.terminate(); excelWorker = null;
        event.data.error ? reject(new Error(event.data.error)) : resolve(event.data.rows);
      };
      excelWorker.onerror = event => {
        event.preventDefault(); clearTimeout(excelTimer); excelWorker?.terminate(); excelWorker = null;
        reject(new Error('文件解析失败，请重新选择文件；仍失败时请刷新页面重试。'));
      };
      excelWorker.postMessage({ buffer }, [buffer]);
    } catch { clearTimeout(excelTimer); excelWorker?.terminate(); excelWorker = null; reject(new Error('暂时无法解析文件，请刷新页面后重试。')); }
  });
}
async function excelChooseFile(file) {
  if (!file || !excelContext || excelBusy) return;
  const token = ++excelToken; excelRows = null; excelResult = null; excelPage = 1;
  $('excelFileName').textContent = file.name; $('excelMessage').textContent = ''; $('excelSummary').textContent = '';
  $('excelPreview').classList.add('hidden'); $('excelOverwriteArea').classList.add('hidden'); $('excelOverwrite').checked = false;
  excelSetBusy(true);
  let readTimer;
  try {
    if (!/\.xlsx$/i.test(file.name)) throw new Error('仅支持.xlsx文件，请下载模板填写后上传。');
    if (!file.size || file.size > CampaignExcel.limits.bytes) throw new Error(file.size ? '文件超过5MB，请拆分后上传。' : '文件为空，请重新选择。');
    $('excelMessage').textContent = '正在读取并校验文件…';
    const buffer = await Promise.race([file.arrayBuffer(), new Promise((_, reject) => { readTimer = setTimeout(() => reject(new Error('文件读取超时，请重新选择后重试。')), 10000); })]);
    clearTimeout(readTimer);
    if (token !== excelToken || !excelContext) return;
    const rows = await excelReadBuffer(buffer);
    if (token !== excelToken || !excelContext) return;
    excelRows = rows; excelResult = excelValidate(); $('excelMessage').textContent = ''; excelRenderResult();
  } catch (error) {
    if (token === excelToken && excelContext) { $('excelMessage').textContent = error.message || '无法读取文件，请重新选择。'; excelSetBusy(false); }
  } finally { clearTimeout(readTimer); }
}
function excelApply() {
  if (excelBusy || !excelRows || !excelContext || !excelResult || excelResult.errorRows || (excelResult.changes && !$('excelOverwrite').checked)) return;
  const { activity: key, group: target, signature } = excelContext;
  if (excelSignature(key) !== signature) { $('excelMessage').textContent = '当前活动的配置已修改，请关闭窗口后重新上传文件。'; $('excelApply').disabled = true; return; }
  const checked = excelValidate();
  if (checked.errorRows) { excelResult = checked; excelRenderResult(); $('excelMessage').textContent = '商品信息已更新，请按下方提示修改文件后重新上传。'; return; }
  const nextItems = structuredClone(draft[key]), nextPrices = structuredClone(prices[key]);
  for (const id of checked.additions) nextItems[target].push(id);
  for (const row of checked.rows) nextPrices[row.skuId] = row.normalized;
  draft[key] = nextItems; prices[key] = nextPrices;
  for (const id of checked.additions) pendingAdded[key][target].add(id);
  excelClose(true); render(); toast(excelSignature(key) === signature ? '文件内容与当前配置一致，无需更新。' : '已导入，尚未生效。请点击页面“保存生效”。', 'success');
}
$('excelImport').onclick = excelOpen;
$('excelCancel').onclick = () => excelClose();
$('excelClose').onclick = () => excelClose();
$('excelChoose').onclick = () => $('excelFile').click();
$('excelFile').onchange = event => { const file = event.target.files[0]; event.target.value = ''; excelChooseFile(file); };
$('excelOverwrite').onchange = () => excelSetBusy(false);
$('excelApply').onclick = excelApply;
$('excelPrev').onclick = () => { if (excelPage > 1) { excelPage--; excelRenderResult(); $('excelPreviewScroll').scrollTop = 0; } };
$('excelNext').onclick = () => { if (excelResult && excelPage < Math.ceil(excelResult.rows.length / 50)) { excelPage++; excelRenderResult(); $('excelPreviewScroll').scrollTop = 0; } };
