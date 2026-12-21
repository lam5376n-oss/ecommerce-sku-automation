/* 上下架核心算法（浏览器 / Node 通用） */
(function (root, factory) {
  var api = factory();
  // 同时挂到 window 和 module.exports，避免被当作 CommonJS 环境时不挂 window
  try { if (root) root.SXJ = api; } catch (e) {}
  if (typeof module === 'object' && module.exports) module.exports = api;
})(typeof globalThis !== 'undefined' ? globalThis : (typeof self !== 'undefined' ? self : this), function () {
  'use strict';

  var R = { UP: '尺码下线有库存需上架', DN: '尺码上线无库存需下架', LOCK_UP: '达播锁零上架', LOCK_KEEP: '达播锁零不下架' };

  function normKey(s) { return String(s == null ? '' : s).replace(/[\s\u3000]/g, ''); }
  function toStr(v) {
    if (v == null) return '';
    var s = String(v).trim();
    if (/^\d+\.0+$/.test(s)) s = s.replace(/\.0+$/, '');
    return s;
  }
  function toNum(v) {
    if (v == null || v === '') return NaN;
    var n = Number(String(v).replace(/[,\s]/g, ''));
    return isFinite(n) ? n : NaN;
  }
  function shortReason(t) {
    t = String(t == null ? '' : t);
    var ms = [], re = /\[([^\]]*)\]/g, m;
    while ((m = re.exec(t))) { if (m[1].indexOf('sizeId') === -1) ms.push(m[1]); }
    if (ms.length) return ms[ms.length - 1];
    if (t.indexOf('不满足平台上架规则') > -1) return '不满足平台规则';
    return t.slice(-30);
  }

  function pickSheet(XLSX, wb, prefer) {
    if (prefer && wb.Sheets[prefer]) return prefer;
    var best = wb.SheetNames[0], bestRows = -1;
    wb.SheetNames.forEach(function (n) {
      var ws = wb.Sheets[n], ref = ws && ws['!ref'];
      if (!ref) return;
      var r = XLSX.utils.decode_range(ref).e.r;
      if (r > bestRows) { bestRows = r; best = n; }
    });
    return best;
  }

  function sheetToAOA(XLSX, ws) {
    return XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: false, raw: true });
  }

  function headerIndex(header) {
    var idx = {};
    header.forEach(function (h, i) { var k = normKey(h); if (k && !(k in idx)) idx[k] = i; });
    return idx;
  }

  // 主流程
  function processAll(XLSX, opt) {
    var wbM = XLSX.read(new Uint8Array(opt.masterBuf), { type: 'array', cellDates: false });
    var wsM = wbM.Sheets[pickSheet(XLSX, wbM)];
    var aoaM = sheetToAOA(XLSX, wsM);
    var iM = headerIndex(aoaM[0]);
    if (iM['商品ID'] == null || iM['上下架备注'] == null)
      throw new Error('母表缺少「商品ID」或「上下架备注」列，实际表头：' + aoaM[0].slice(0, 12).join(' / '));

    var noteMap = {}; var nAct = 0;
    for (var r = 1; r < aoaM.length; r++) {
      var row = aoaM[r];
      var pid = toStr(row[iM['商品ID']]);
      if (!pid) continue;
      var note = toStr(row[iM['上下架备注']]);
      if (note === '活动款') nAct++;
      noteMap[pid] = note;
    }

    // 当日表：支持多个文件（a/b/c/d + 尾巴），按表头名对齐后合并
    var bufs = (opt.dayBufs && opt.dayBufs.length) ? opt.dayBufs : (opt.dayBuf ? [opt.dayBuf] : []);
    if (!bufs.length) throw new Error('没有选择当日表');
    var aoaD = null, hD = null, dayName = '', dayFiles = 0;
    for (var f = 0; f < bufs.length; f++) {
      var wbD = XLSX.read(new Uint8Array(bufs[f]), { type: 'array', cellDates: false });
      var nm = pickSheet(XLSX, wbD, f === 0 ? opt.daySheet : null);
      var a = sheetToAOA(XLSX, wbD.Sheets[nm]);
      dayFiles++;
      if (!aoaD) { hD = a[0].slice(); aoaD = [hD]; dayName = nm; }
      var srcIdx = headerIndex(a[0]);
      var map = [];
      for (var cc = 0; cc < hD.length; cc++) {
        var key = normKey(hD[cc]);
        map.push(key && srcIdx[key] != null ? srcIdx[key] : -1);
      }
      for (var rr = 1; rr < a.length; rr++) {
        var srcRow = a[rr];
        if (!srcRow) continue;
        var outRow = new Array(hD.length);
        var any = false;
        for (var q2 = 0; q2 < map.length; q2++) {
          outRow[q2] = map[q2] >= 0 ? srcRow[map[q2]] : '';
          if (outRow[q2] !== '' && outRow[q2] != null) any = true;
        }
        if (any) aoaD.push(outRow);
      }
    }
    var iD = headerIndex(hD);
    var need = ['商品ID', 'P_SKU', '条码', '尺码状态', '可售库存'];
    need.forEach(function (k) { if (iD[k] == null) throw new Error('当日表缺少列「' + k + '」，实际表头：' + hD.slice(0, 15).join(' / ')); });
    var col = function (k) { return iD[k] == null ? -1 : iD[k]; };

    var lock = {};
    if (opt.daboBuf) {
      var wbL = XLSX.read(new Uint8Array(opt.daboBuf), { type: 'array', cellDates: false });
      var aoaL = sheetToAOA(XLSX, wbL.Sheets[pickSheet(XLSX, wbL)]);
      var ci = -1;
      var hL = aoaL[0].map(normKey);
      var cand = ['货号', '款号', 'SKU', '款色编码sku'];
      for (var k = 0; k < cand.length; k++) { var p = hL.indexOf(normKey(cand[k])); if (p > -1) { ci = p; break; } }
      if (ci < 0) ci = 0;
      var start = hL.indexOf('货号') > -1 || hL.indexOf('款号') > -1 ? 1 : 0;
      if (hL[0] && hL[0].toUpperCase() === 'SKU' ) start = 1;
      for (var q = start; q < aoaL.length; q++) {
        var v = toStr(aoaL[q][ci]).toUpperCase();
        if (v && v.length >= 6) lock[v] = 1;
      }
    }

    var acts = [], rows = [], actDay = 0, rawRows = [];
    for (var i = 1; i < aoaD.length; i++) {
      var w = aoaD[i];
      if (!w || w.length === 0) continue;
      var pid2 = toStr(w[iD['商品ID']]);
      if (!pid2) continue;
      var status = toStr(w[iD['尺码状态']]);
      var stock = toNum(w[iD['可售库存']]);
      var hh = toStr(w[col('货号')]).toUpperCase();
      var isLock = !!lock[hh];
      var note2 = noteMap[pid2] || '';
      var isAct = note2 === '活动款';
      if (isAct) actDay++;
      var a = '';
      if (isLock && status === '尺码下线') a = R.LOCK_UP;
      else if (isLock && status === '尺码上线') a = R.LOCK_KEEP;
      else if (isAct && status === '尺码上线' && stock <= 0) a = R.DN;
      else if (isAct && status === '尺码下线' && stock > 0) a = R.UP;
      acts.push(a);
      rawRows.push(w);
      rows.push({
        pid: pid2,
        sku: toStr(w[iD['P_SKU']]),
        spu: col('P_SPU') > -1 ? toStr(w[col('P_SPU')]) : '',
        bar: toStr(w[col('条码')]),
        hh: toStr(w[col('货号')]),
        bind: col('已绑定档期') > -1 ? toStr(w[col('已绑定档期')]) : '',
        status: status, stock: stock, act: a,
        note: note2,
        price: col('唯品价') > -1 ? toNum(w[col('唯品价')]) : NaN,
        final: col('到手价') > -1 ? toNum(w[col('到手价')]) : NaN,
        diff: NaN
      });
    }

    var up = [], dn = [];
    for (var j = 0; j < rows.length; j++) {
      var x = rows[j];
      if (x.act === R.UP || x.act === R.LOCK_UP) up.push([x.pid, x.sku, x.bar, x.bind, '解禁上架']);
      else if (x.act === R.DN) dn.push([x.pid, x.sku, x.bar, x.bind, '禁售下架']);
    }

    var zeroRows = [], zeroUnknown = 0;
    for (var z = 0; z < rows.length; z++) {
      var zr = rows[z];
      zr.diff = (isFinite(zr.price) && isFinite(zr.final)) ? (zr.final - zr.price) : NaN;
      if (zr.act === R.DN) {
        if (!isFinite(zr.diff)) zeroUnknown++;
        else if (Math.abs(zr.diff) < 0.005) zeroRows.push([zr.pid, zr.sku, zr.bar, zr.hh, zr.price, zr.final, 0, zr.bind]);
      }
    }

    var detail = null, pivot = null, failCount = 0, okCount = 0;
    if (opt.resultBuf) {
      var wbR = XLSX.read(new Uint8Array(opt.resultBuf), { type: 'array', cellDates: false });
      var aoaR = sheetToAOA(XLSX, wbR.Sheets[pickSheet(XLSX, wbR)]);
      var hR = aoaR[0].map(normKey);
      var hasHead = hR.indexOf('处理结果') > -1;
      var cSku = hasHead ? (hR.indexOf('数据') > -1 ? hR.indexOf('数据') : 0) : 0;
      var cRes = hasHead ? hR.indexOf('处理结果') : 1;
      var cMsg = hasHead ? hR.indexOf('详细信息') : 2;
      var bySku = {}, order = {};
      for (var s2 = 0; s2 < rows.length; s2++) { bySku[rows[s2].sku] = rows[s2]; order[rows[s2].sku] = s2; }
      var fails = [];
      for (var t = hasHead ? 1 : 0; t < aoaR.length; t++) {
        var rr = aoaR[t]; if (!rr) continue;
        var sku = toStr(rr[cSku]); if (!sku) continue;
        var res = toStr(rr[cRes]);
        if (res === '成功') { okCount++; continue; }
        if (res !== '失败') continue;
        failCount++;
        var base = bySku[sku] || { sku: sku, spu: '', bar: '', hh: '', pid: '' };
        fails.push({
          pid: base.pid || '', sku: sku, spu: base.spu || '', bar: base.bar || '', hh: base.hh || '',
          msg: toStr(rr[cMsg]), act: base.act || '', o: order[sku] == null ? 1e9 : order[sku]
        });
      }
      fails.sort(function (p, q) { return p.o - q.o; });
      var seen = {}, cnt = [];
      fails.forEach(function (f) { if (!seen[f.hh]) { seen[f.hh] = 1; cnt.push(1); } else cnt.push(''); });
      detail = [['商品ID', 'P_SKU', 'P_SPU', '条码', '货号', '货号计数', '上架失败备注', '上下架失败报错备注']];
      fails.forEach(function (f, ix) {
        f.short = shortReason(f.msg);
        detail.push([f.pid, f.sku, f.spu, f.bar, f.hh, cnt[ix], f.short, f.msg]);
      });
      var g = {}, total = 0;
      fails.forEach(function (f, ix) { if (cnt[ix] === 1) { g[f.short] = (g[f.short] || 0) + 1; total++; } });
      pivot = [['上架失败备注', '计数项:货号', '计数项:货号2']];
      Object.keys(g).forEach(function (k2) { pivot.push([k2, g[k2], total ? g[k2] / total : 0]); });
      pivot.push(['总计', total, 1]);
    }

    // ===== 上下架 总表（只保留指定列）=====
    var FULL_COLS = ['商品ID','货号计数','上架失败明细','平台价','到手价','活动价','可售库存','已绑定档期','上下架操作','V_SKU','V_SPU','P_SKU','P_SPU','条码','货号','款号','尺码状态'];
    var fullAoa = [FULL_COLS];
    var failMap = {};
    if (detail) for (var di = 1; di < detail.length; di++) failMap[detail[di][1]] = detail[di][6];
    var hhSeen = {};   // 货号计数：同一货号第一次出现记 1，其余留空（筛选 1 即可去重）
    for (var fk = 0; fk < rows.length; fk++) {
      var frw = rows[fk];
      var rr = rawRows[fk] || [];
      var getC = function (name) { var ci = iD[name]; return ci == null ? '' : (rr[ci] != null ? rr[ci] : ''); };
      var hj = (isFinite(frw.price) && isFinite(frw.final)) ? Math.round((frw.final - frw.price) * 100) / 100 : '';
      var hhNow = toStr(frw.hh);
      var hhFlag = '';
      if (hhNow) { if (!hhSeen[hhNow]) hhFlag = 1; hhSeen[hhNow] = (hhSeen[hhNow] || 0) + 1; }
      fullAoa.push([
        frw.pid,
        hhFlag,
        failMap[frw.sku] || '',
        getC('唯品价'), getC('到手价'), hj,
        getC('可售库存'), getC('已绑定档期'),
        frw.act || '',
        getC('V_SKU'), getC('V_SPU'), getC('P_SKU'), getC('P_SPU'),
        getC('条码'), getC('货号'), getC('款号'), frw.status
      ]);
    }

    return {
      stats: {
        masterRows: aoaM.length - 1, actRows: actDay, masterActRows: nAct, dayFiles: dayFiles,
        dayRows: rows.length, lockCodes: Object.keys(lock).length,
        lockUp: acts.filter(function (a) { return a === R.LOCK_UP; }).length,
        lockKeep: acts.filter(function (a) { return a === R.LOCK_KEEP; }).length,
        up: up.length, dn: dn.length, fail: failCount, ok: okCount,
        unpriced: rows.filter(function (v) { return v.price === 0; }).length,
        zeroPrice: zeroRows.length, zeroUnknown: zeroUnknown,
        noStock: rows.filter(function (v) { return isNaN(v.stock); }).length
      },
      up: up, dn: dn, detail: detail, pivot: pivot, daySheet: dayName, zeroPrice: { rows: zeroRows, unknown: zeroUnknown }, fullAoa: fullAoa
    };
  }

  function buildWorkbook(XLSX, res, meta) {
    var wb = XLSX.utils.book_new();
    var mk = function (title, aoa, cols) {
      var ws = XLSX.utils.aoa_to_sheet(aoa);
      if (cols) ws['!cols'] = cols;
      XLSX.utils.book_append_sheet(wb, ws, title);
      return ws;
    };
    mk('解禁上架', [['商品ID', 'P_SKU', '条码', '已绑定档期', '备注']].concat(res.up), [{ wch: 21 }, { wch: 25 }, { wch: 20 }, { wch: 20 }, { wch: 10 }]);
    mk('禁售下架', [['商品ID', 'P_SKU', '条码', '已绑定档期', '备注']].concat(res.dn), [{ wch: 21 }, { wch: 25 }, { wch: 20 }, { wch: 20 }, { wch: 10 }]);
    if (res.fullAoa) mk('上下架', res.fullAoa, null);
    if (res.zeroPrice && res.zeroPrice.rows.length) {
      mk('活动价为零预警', [['商品ID', 'P_SKU', '条码', '货号', '平台价', '到手价', '活动价', '已绑定档期']].concat(res.zeroPrice.rows),
        [{ wch: 21 }, { wch: 25 }, { wch: 20 }, { wch: 17 }, { wch: 10 }, { wch: 10 }, { wch: 10 }, { wch: 20 }]);
    }
    if (res.detail) mk('上架失败明细', res.detail, [{ wch: 21 }, { wch: 25 }, { wch: 24 }, { wch: 20 }, { wch: 17 }, { wch: 10 }, { wch: 26 }, { wch: 80 }]);
    if (res.pivot) {
      var aoa = [['货号计数', 1, ''], ['', '', ''], res.pivot[0]];
      for (var i = 1; i < res.pivot.length; i++) aoa.push(res.pivot[i]);
      var ws = mk('数透', aoa, [{ wch: 26 }, { wch: 14 }, { wch: 14 }]);
      for (var r = 4; r <= aoa.length; r++) {
        var addr = XLSX.utils.encode_cell({ r: r - 1, c: 2 });
        if (ws[addr]) ws[addr].z = '0.00%';
      }
      var hdr = XLSX.utils.encode_cell({ r: 2, c: 1 });
      if (ws[hdr]) ws[hdr].z = '@';
    }
    var s = res.stats;
    var info = [
      ['本文件由「商品上下架生成器」网页版生成', ''],
      ['生成时间', meta.time],
      ['母表', meta.masterName], ['当日表', meta.dayName + '（sheet：' + res.daySheet + '）'],
      ['达播锁零名单', meta.daboName || '（未选）'], ['平台结果表', meta.resultName || '（未选）'],
      ['', ''],
      ['规则1', '达播锁零款（按货号）：尺码下线→强制上架（库存0也上）；尺码上线→不动'],
      ['规则2', '活动款 且 尺码上线 且 可售库存≤0 → 禁售下架'],
      ['规则3', '活动款 且 尺码下线 且 可售库存>0 → 解禁上架'],
      ['', ''],
      ['母表行数', s.masterRows], ['母表活动款行数', s.actRows],
      ['当日表行数', s.dayRows], ['达播锁零货号数', s.lockCodes],
      ['达播锁零·上架', s.lockUp], ['达播锁零·不动', s.lockKeep],
      ['解禁上架', s.up], ['禁售下架', s.dn],
      ['上架成功', s.ok], ['上架失败', s.fail],
      ['可售库存无法转数字的行', s.noStock],
      ['下架清单中活动价=0的行', s.zeroPrice + (s.zeroPrice ? '（需人工确认，见「活动价为零预警」）' : '')],
      ['活动价无法计算的行（平台价/到手价缺失）', s.zeroUnknown]
    ];
    mk('说明', info, [{ wch: 28 }, { wch: 100 }]);
    return wb;
  }

  return { processAll: processAll, buildWorkbook: buildWorkbook, shortReason: shortReason, normKey: normKey, toStr: toStr };
});