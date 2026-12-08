'use strict';
let exportBusy = false;
function exportSnapshot() {
  const key = activity;
  return {
    activityId: key === 'a' ? 'ACT202611001' : 'ACT202611002',
    activityName: $('activity').selectedOptions[0].textContent,
    exportedAt: new Intl.DateTimeFormat('sv-SE', { timeZone: 'Asia/Shanghai', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false }).format(new Date()),
    groups: saved[key].map((ids, i) => ({ name: savedNames[key][i] || '全部商品', ids: [...ids] })),
    products: Object.fromEntries([...new Set(saved[key].flat())].map(id => [id, structuredClone(product(id))])),
    prices: structuredClone(savedPrices[key])
  };
}
$('excelExport').onclick = async () => {
  if (exportBusy || saving) return;
  if (storageLoadFailed) { toast('无法读取已保存的配置，请刷新后重试'); return; }
  try {
    if (localStorage.getItem('ut-campaign-prototype-v2') !== storageVersion) { toast('配置已在其他页面更新，请刷新后再导出'); return; }
  } catch { toast('无法读取已保存的配置，请刷新后重试'); return; }
  if (dirty() && !confirm('当前修改尚未保存，导出不包含这些修改。是否继续导出最近保存生效的配置？')) return;
  exportBusy = true;
  const button = $('excelExport'); button.disabled = true; button.textContent = '正在导出…'; button.setAttribute('aria-busy', 'true');
  let worker, timer;
  try {
    const snapshot = exportSnapshot();
    const buffer = await new Promise((resolve, reject) => {
      worker = new Worker('excel-export-worker.js?v=20261208-copy');
      timer = setTimeout(() => reject(new Error('导出超时，请重试')), 15000);
      worker.onmessage = e => e.data.error ? reject(new Error(e.data.error)) : resolve(e.data.buffer);
      worker.onerror = e => { e.preventDefault(); reject(new Error('导出失败，请刷新后重试')); };
      worker.postMessage(snapshot);
    });
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob), link = document.createElement('a');
    try {
      const safeName = snapshot.activityName.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_');
      link.href = url; link.download = `${safeName}_${snapshot.activityId}_${snapshot.exportedAt.replace(/[-: ]/g, '')}.xlsx`;
      document.body.appendChild(link); link.click();
    } finally { link.remove(); setTimeout(() => URL.revokeObjectURL(url), 60000); }
    toast(`已发起“${snapshot.activityName}”导出，请查看浏览器下载记录`, 'success');
  } catch (error) { toast(error.message || '导出失败，请重试'); }
  finally { clearTimeout(timer); worker?.terminate(); exportBusy = false; button.disabled = false; button.textContent = '导出活动商品'; button.setAttribute('aria-busy', 'false'); }
};
