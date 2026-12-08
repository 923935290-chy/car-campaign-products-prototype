'use strict';
importScripts('vendor/xlsx.full.min.js', 'excel-import-core.js?v=20261208-online-status');
self.onmessage = function (event) {
  try {
    CampaignExcel.checkZip(event.data.buffer);
    const book = XLSX.read(event.data.buffer, { type: 'array', sheetRows: 1002, cellFormula: true, cellNF: true, cellDates: false });
    const rows = CampaignExcel.parseWorkbook(book, XLSX);
    self.postMessage({ rows });
  } catch (error) {
    const message = String(error.message || '');
    self.postMessage({ error: /[\u4e00-\u9fff]/.test(message) ? message : '文件无法读取，请使用模板重新保存为.xlsx后上传。' });
  }
};
