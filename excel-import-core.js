(function (root) {
  'use strict';
  const headers = ['商品ID', 'SKU ID', '活动价（元）'];
  const limits = { bytes: 5 * 1024 * 1024, rows: 1000, expandedBytes: 25 * 1024 * 1024 };
  function checkZip(buffer) {
    const bytes = new Uint8Array(buffer), view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (bytes.length > limits.bytes) throw new Error('文件超过5MB，请拆分后上传。');
    if (bytes.length < 22 || view.getUint32(0, true) !== 0x04034b50) throw new Error('文件不是有效的.xlsx文件，请使用模板重新保存。');
    let end = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 65557); i--) {
      if (view.getUint32(i, true) === 0x06054b50 && i + 22 + view.getUint16(i + 20, true) === bytes.length) { end = i; break; }
    }
    if (end < 0) throw new Error('文件已损坏或格式不受支持，请重新保存为.xlsx文件。');
    const entries = view.getUint16(end + 10, true), offset = view.getUint32(end + 16, true);
    if (entries > 2000 || entries === 65535 || offset >= end) throw new Error('文件内容过多，请使用模板重新填写后上传。');
    let cursor = offset, expanded = 0;
    for (let i = 0; i < entries; i++) {
      if (cursor + 46 > end || view.getUint32(cursor, true) !== 0x02014b50) throw new Error('文件无法读取，请重新保存为.xlsx后上传。');
      if (view.getUint16(cursor + 8, true) & 1) throw new Error('不支持加密文件，请取消密码后上传。');
      expanded += view.getUint32(cursor + 24, true);
      if (expanded > limits.expandedBytes) throw new Error('文件内容过大，请使用模板分批上传。');
      cursor += 46 + view.getUint16(cursor + 28, true) + view.getUint16(cursor + 30, true) + view.getUint16(cursor + 32, true);
    }
    if (cursor > end) throw new Error('文件已损坏，请重新保存后上传。');
  }
  function cellValue(cell, kind, XLSX) {
    if (!cell) return '';
    if (cell.f) throw new Error('请填写文本或数字，不要使用公式');
    if (cell.v === undefined || cell.v === null) return '';
    if (!['s', 'n', 'str'].includes(cell.t)) throw new Error('请填写文本或数字，不要使用公式、日期或布尔值');
    if (cell.t === 'n' && cell.z && XLSX?.SSF.is_date(cell.z)) throw new Error('请勿使用日期格式');
    if (kind === 'id' && cell.t === 'n') {
      if (!Number.isSafeInteger(cell.v) || String(cell.v).length > 15) throw new Error('长ID请设为文本后重新填写，避免Excel丢失精度');
      let displayed;
      try { displayed = String(cell.w ?? (cell.z && XLSX?.SSF ? XLSX.SSF.format(cell.z, cell.v) : cell.v)).trim(); }
      catch { throw new Error('ID的数字格式无法识别，请改为文本并重新填写完整ID'); }
      if (displayed !== String(cell.v)) throw new Error('ID显示值与实际数值不一致，请改为文本并重新填写完整ID');
    }
    if (cell.t === 'n' && !Number.isFinite(cell.v)) throw new Error('请填写有效数字');
    return String(cell.v).trim().normalize('NFC');
  }
  function parseWorkbook(book, XLSX) {
    if (!book.SheetNames.includes('活动价配置') || book.SheetNames[0] !== '活动价配置') throw new Error('请使用模板，保留首个工作表“活动价配置”。');
    if (book.SheetNames.some(name => !['活动价配置', '填写说明'].includes(name))) throw new Error('文件中有额外工作表，请只保留“活动价配置”和“填写说明”。');
    const sheet = book.Sheets['活动价配置'];
    if (!sheet || !sheet['!ref']) throw new Error('表格为空，请先填写商品和活动价。');
    if (sheet['!merges']?.length) throw new Error('请取消合并单元格后上传。');
    const range = XLSX.utils.decode_range(sheet['!fullref'] || sheet['!ref']);
    if (range.e.r > limits.rows || range.e.c > 2 || range.s.r !== 0 || range.s.c !== 0) throw new Error('请保留模板的三列，最多填写1000行数据，不要添加额外行列。');
    for (let c = 0; c < 3; c++) if (cellValue(sheet[XLSX.utils.encode_cell({ r: 0, c })], 'header', XLSX) !== headers[c]) throw new Error('表头不匹配，请使用模板中的“商品ID、SKU ID、活动价（元）”。');
    const rows = [];
    for (let r = 1; r <= range.e.r; r++) {
      const row = { row: r + 1, productId: '', skuId: '', price: '', errors: [] };
      const cells = [0, 1, 2].map(c => sheet[XLSX.utils.encode_cell({ r, c })]);
      if (cells.every(cell => !cell?.f && (cell?.v === undefined || cell?.v === null || String(cell.v).trim() === ''))) continue;
      ['productId', 'skuId', 'price'].forEach((key, c) => {
        try { row[key] = cellValue(cells[c], c < 2 ? 'id' : 'price', XLSX); }
        catch (error) { row.errors.push(headers[c] + '：' + error.message); row[key] = String(cells[c]?.w ?? cells[c]?.v ?? '').slice(0, 100); }
        if (row[key].length > 100) { row.errors.push(headers[c] + '内容过长，请核对'); row[key] = row[key].slice(0, 100); }
      });
      rows.push(row);
    }
    if (!rows.length) throw new Error('没有可导入的数据，请从第2行开始填写。');
    return rows;
  }
  function priceError(value, sku) {
    if (!value) return '请输入活动价';
    if (!/^\d+(\.\d{1,2})?$/.test(value)) return '请输入数字金额，最多两位小数';
    const [whole, fraction = ''] = value.split('.');
    const cents = BigInt(whole) * 100n + BigInt(fraction.padEnd(2, '0'));
    if (cents <= 0n) return '最低可填0.01元';
    if (cents > BigInt(sku.cents)) return '活动价不能高于售卖价';
    return '';
  }
  function normalizePrice(value) {
    const [whole, fraction = ''] = value.split('.');
    return BigInt(whole).toString() + '.' + fraction.padEnd(2, '0');
  }
  function validateRows(sourceRows, catalog, prices, targetIds, retainedIds = targetIds) {
    const products = new Map(catalog.map(p => [p.id, p])), occurrences = new Map();
    const rows = sourceRows.map(row => ({ ...row, errors: [...row.errors] }));
    for (const row of rows) {
      const same = occurrences.get(row.skuId) || []; same.push(row.row); occurrences.set(row.skuId, same);
    }
    for (const row of rows) {
      const p = products.get(row.productId);
      if (!/^\d{1,32}$/.test(row.productId)) row.errors.push('商品ID必填，限1至32位数字');
      if (!/^\d{1,32}$/.test(row.skuId)) row.errors.push('SKU ID必填，限1至32位数字');
      if (!p) row.errors.push('未找到商品，请核对商品ID');
      else {
        row.productName = p.name;
        const retained = targetIds.includes(p.id) && retainedIds.includes(p.id);
        if (!retained && p.onlineStatus !== '在线') row.errors.push('商品已下线，请先上线商品');
        if (!retained && !(p.stock > 0)) row.errors.push('商品暂无可售库存，补充库存后再添加');
        const sku = p.skus.find(s => s.id === row.skuId);
        if (!sku) row.errors.push('SKU不属于该商品，请核对商品ID和SKU ID');
        else {
          row.skuName = sku.name; row.selling = (sku.cents / 100).toFixed(2);
          if (!sku.saleable) row.errors.push('该SKU当前不可售，请从文件中移除该行');
          const issue = priceError(row.price, sku); if (issue) row.errors.push(issue);
          else row.normalized = normalizePrice(row.price);
        }
      }
      const duplicates = occurrences.get(row.skuId);
      if (row.skuId && duplicates.length > 1) row.errors.push('SKU重复，出现在第' + duplicates.join('、') + '行，请仅保留一行');
      row.previous = prices[row.skuId] ?? '';
    }
    const effective = { ...prices };
    for (const row of rows) if (!row.errors.length) effective[row.skuId] = row.normalized;
    for (const id of new Set(rows.filter(r => !r.errors.length).map(r => r.productId))) {
      const p = products.get(id);
      if (p.onlineStatus !== '在线') continue;
      const missing = p.skus.filter(s => s.saleable && priceError(String(effective[s.id] ?? ''), s));
      if (missing.length) for (const row of rows.filter(r => r.productId === id && !r.errors.length)) row.errors.push('该商品还有' + missing.length + '个可售规格未配好活动价，请补齐后上传');
    }
    const errorRows = rows.filter(r => r.errors.length).length;
    const productIds = [...new Set(rows.map(r => r.productId))];
    const changes = rows.filter(r => !r.errors.length && r.previous !== '' && r.previous !== r.normalized).length;
    return { rows, errorRows, productIds, additions: productIds.filter(id => !targetIds.includes(id)), changes };
  }
  root.CampaignExcel = { headers, limits, checkZip, parseWorkbook, validateRows };
  if (typeof module !== 'undefined' && module.exports) module.exports = root.CampaignExcel;
})(typeof self !== 'undefined' ? self : globalThis);
