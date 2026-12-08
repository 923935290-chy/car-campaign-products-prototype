'use strict';
importScripts('vendor/xlsx.full.min.js');
self.onmessage = function (event) {
  try {
    const { activityId, activityName, exportedAt, groups, products, prices } = event.data;
    const tabs = [['活动ID', '活动名称', 'Tab顺序', 'Tab名称', '商品数', '导出时间（北京时间）']];
    const details = [['活动ID', '活动名称', 'Tab顺序', 'Tab名称', '商品顺序', '商品ID', '商品名称', '商家名称', '在线状态', '商品可售库存', 'SKU ID', '规格', '商品编码', 'SKU售卖价（元）', 'SKU活动价（元）', 'SKU库存（件）', '导出时间（北京时间）']];
    for (let i = 0; i < groups.length; i++) {
      const g = groups[i];
      tabs.push([activityId, activityName, i + 1, g.name, g.ids.length, exportedAt]);
      g.ids.forEach((id, order) => {
        const p = products[id];
        if (!p) throw new Error('商品信息缺失，请刷新后重试');
        const skus = p.skus.length ? p.skus : [null];
        for (const sku of skus) details.push([activityId, activityName, i + 1, g.name, order + 1, id, p.name, p.merchant, p.onlineStatus, p.stock,
          sku?.id || '', sku?.name || '', sku?.code || '', sku ? (sku.cents / 100).toFixed(2) : '', sku ? (prices[sku.id] ?? '') : '', sku?.stock ?? '', exportedAt]);
      });
    }
    if (details.length > 1048576) throw new Error('商品明细超过Excel单表行数上限，请联系管理员导出');
    const book = XLSX.utils.book_new();
    for (const [name, rows] of [['Tab清单', tabs], ['商品SKU明细', details]]) {
      // Text cells are explicit strings: IDs retain leading zeros and text never becomes a formula.
      const sheet = XLSX.utils.aoa_to_sheet(rows);
      sheet['!cols'] = rows[0].map(h => ({ wch: h.includes('名称') || h === '规格' ? 26 : h.includes('时间') ? 24 : 20 }));
      sheet['!autofilter'] = { ref: sheet['!ref'] };
      XLSX.utils.book_append_sheet(book, sheet, name);
    }
    const buffer = XLSX.write(book, { type: 'array', bookType: 'xlsx', compression: true });
    self.postMessage({ buffer }, [buffer]);
  } catch (error) { self.postMessage({ error: error.message || '导出失败，请重试' }); }
};
