/**
 * 商品上下架自动导出（Edge）+ 合并筛表
 * 用法: node probe_flow.js [--ids N]
 */
const fs = require('fs');
const path = require('path');
const readline = require('readline');
const { execFileSync } = require('child_process');
const { chromium } = require('playwright');
const XLSX = require('../web/node_modules/xlsx');

const PY = process.env.SJ_PYTHON || 'python';
const CFG = {
  startUrl: process.env.SJ_START_URL || '',
  masterPath: process.env.SJ_MASTER || '',
  browserChannel: process.env.SJ_BROWSER || 'msedge',
  profileDir: path.join(__dirname, 'edge-profile'),
  outDir: process.env.SJ_OUT_DIR || path.join(__dirname, 'downloads'),
  dlDir: process.env.SJ_DL_DIR || path.join(__dirname, 'downloads'),
  resultDir: process.env.SJ_RESULT_DIR || path.join(__dirname, 'results'),
  batch: 1800
};
const args = process.argv.slice(2);
const LIMIT = (i => i > -1 ? parseInt(args[i + 1], 10) : 0)(args.indexOf('--ids'));
const sleep = ms => new Promise(r => setTimeout(r, ms));
const ts = () => new Date().toTimeString().slice(0, 8);
const log = (...a) => console.log('[' + ts() + '] ' + a.join(' '));
const pad = n => (n < 10 ? '0' : '') + n;

function resolveMaster() {
  if (CFG.masterPath && fs.existsSync(CFG.masterPath)) return CFG.masterPath;
  const cands = [];
  const dir1 = path.join(__dirname, '上下架表');
  if (fs.existsSync(dir1)) for (const f of fs.readdirSync(dir1)) if (/上下架表.*\.xlsx$/i.test(f)) cands.push(path.join(dir1, f));
  if (!cands.length) throw new Error('找不到母表');
  cands.sort((a, b) => fs.statSync(b).mtimeMs - fs.statSync(a).mtimeMs);
  log('自动选择母表：' + cands[0]);
  return cands[0];
}
function findDabo() {
  // 只认 达播锁零 目录里的文件，且取文件名日期最新的一个
  const dir = path.join(__dirname, '达播锁零');
  if (!fs.existsSync(dir)) return '';
  const cands = fs.readdirSync(dir).filter(f => !f.startsWith('~') && /\.xlsx?$/i.test(f));
  if (!cands.length) return '';
  const score = f => {
    const m = f.match(/(\d{1,2})[.月-]?(\d{1,2})/);
    if (!m) return 0;
    return parseInt(m[1], 10) * 100 + parseInt(m[2], 10);
  };
  cands.sort((a, b) => {
    const sa = score(a), sb = score(b);
    if (sa !== sb) return sb - sa;
    return fs.statSync(path.join(dir, b)).mtimeMs - fs.statSync(path.join(dir, a)).mtimeMs;
  });
  return path.join(dir, cands[0]);
}
function askQuestion(q) {
  return new Promise(resolve => {
    const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
    rl.question(q, a => { rl.close(); resolve(a); });
  });
}
function loadIds() {
  CFG.masterPath = resolveMaster();
  const wb = XLSX.readFile(CFG.masterPath);
  const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '', blankrows: false });
  const H = aoa[0].map(x => String(x).replace(/\s/g, ''));
  const iPid = H.indexOf('商品ID'), iNote = H.indexOf('上下架备注');
  if (iPid < 0) throw new Error('母表缺少 商品ID 列');
  const all = new Set(), act = new Set();
  for (let i = 1; i < aoa.length; i++) {
    const v = String(aoa[i][iPid] == null ? '' : aoa[i][iPid]).trim();
    if (!v) continue;
    all.add(v);
    if (iNote >= 0 && String(aoa[i][iNote]).trim() === '活动款') act.add(v);
  }
  log('母表商品ID 共 ' + all.size + ' 个，其中活动款 ' + act.size + ' 个（只导出活动款，按 1800/批 切分）');
  return Array.from(act);
}
function frames(page) { return page.frames().filter(f => !/^about:blank/.test(f.url())); }

async function describe(loc) {
  try {
    const h = await loc.evaluate(el => {
      const r = el.getBoundingClientRect();
      const up = el.parentElement ? el.parentElement.className : '';
      const idx = el.parentElement ? Array.from(el.parentElement.children).indexOf(el) : -1;
      return { tag: el.tagName.toLowerCase(), text: (el.innerText || el.value || '').trim().slice(0, 30),
        cls: (el.className || '').toString().slice(0, 120), parentCls: (up || '').toString().slice(0, 60),
        i: idx, rect: Math.round(r.x) + ',' + Math.round(r.y) + ' ' + Math.round(r.width) + 'x' + Math.round(r.height) };
    });
    return 'tag=' + h.tag + ' text=' + h.text + ' class=' + h.cls + ' parent=' + h.parentCls + ' i=' + h.i + ' rect=' + h.rect;
  } catch (e) { return 'describe失败 ' + e.message; }
}
async function shot(page, name) { try { await page.screenshot({ path: path.join(__dirname, '定位_' + name + '.png') }); } catch (e) {} }

async function hideSider(ctx) {
  for (const pg of ctx.pages()) for (const fr of pg.frames()) {
    await fr.evaluate(() => {
      document.querySelectorAll('section.sider-service, .sider-service').forEach(el => {
        el.style.setProperty('display', 'none', 'important');
        el.style.setProperty('pointer-events', 'none', 'important');
      });
    }).catch(() => {});
  }
}
async function clearOverlays(page, keepText) {
  for (const f of page.frames()) {
    await f.evaluate((keep) => {
      try {
        const sel = '.v-modal, .el-loading-mask, .el-drawer__wrapper, .el-dialog__wrapper, .el-overlay, .el-popover';
        document.querySelectorAll(sel).forEach(el => {
          if (keep && (el.innerText || '').includes(keep)) return;
          el.style.setProperty('display', 'none', 'important');
          el.style.setProperty('pointer-events', 'none', 'important');
        });
        const vw = window.innerWidth;
        document.querySelectorAll('body *').forEach(el => {
          const cs = getComputedStyle(el);
          if (cs.position !== 'fixed') return;
          const z = parseInt(cs.zIndex || '0', 10);
          const r = el.getBoundingClientRect();
          if (r.width === 0 || r.height === 0) return;
          if (keep && (el.innerText || '').includes(keep)) return;
          if (z >= 500 && r.right > vw * 0.5) {
            el.style.setProperty('display', 'none', 'important');
            el.style.setProperty('pointer-events', 'none', 'important');
          }
        });
      } catch (e) {}
    }, keepText || '').catch(() => {});
  }
  await sleep(300);
}
async function applyUnfreeze(page, zoom) {
  for (const f of page.frames()) {
    await f.evaluate((z) => {
      try {
        const d = document;
        d.documentElement.style.overflowX = 'auto';
        if (d.body) { d.body.style.overflowX = 'auto'; d.body.style.zoom = z || ''; }
        const all = d.querySelectorAll('*');
        for (let i = 0; i < all.length; i++) {
          const n = all[i];
          const cs = getComputedStyle(n);
          if (/(hidden|clip)/.test(cs.overflowX) && n.scrollWidth > n.clientWidth + 4) n.style.setProperty('overflow-x', 'auto', 'important');
          try { n.scrollLeft = n.scrollWidth; } catch (e) {}
        }
        try { d.documentElement.scrollLeft = d.documentElement.scrollWidth; } catch (e) {}
      } catch (e) {}
    }, zoom || '').catch(() => {});
  }
  await sleep(400);
}
async function ensureVisibleForClick(page, loc) {
  const vp = page.viewportSize() || { width: 1920, height: 1080 };
  const inView = b => b && b.x >= 2 && b.y >= 2 && (b.x + b.width) <= (vp.width - 4) && (b.y + b.height) <= (vp.height - 4);
  await applyUnfreeze(page, '');
  await loc.scrollIntoViewIfNeeded().catch(() => {});
  let box = await loc.boundingBox().catch(() => null);
  for (const z of ['0.85', '0.7', '0.55', '0.45']) {
    if (inView(box)) break;
    log('  按钮不在可视区，临时缩放 ' + z + ' 并右划 ...');
    await applyUnfreeze(page, z);
    await loc.scrollIntoViewIfNeeded().catch(() => {});
    box = await loc.boundingBox().catch(() => null);
  }
  return box;
}
async function restorZoom(page) {
  for (const f of page.frames()) await f.evaluate(() => { if (document.body) document.body.style.zoom = ''; }).catch(() => {});
}

function listDl() { try { return fs.readdirSync(CFG.dlDir); } catch (e) { return []; } }
function snapDl() { return new Set(listDl()); }
function hasTemp() { return listDl().some(f => /\.(crdownload|tmp|part)$/i.test(f)); }
function newExportFiles(before) { return listDl().filter(f => /\.xlsx$/i.test(f) && !before.has(f)); }
async function waitComplete(before, ms) {
  const t0 = Date.now();
  while (Date.now() - t0 < ms) {
    const news = newExportFiles(before);
    if (news.length && !hasTemp()) {
      const p = path.join(CFG.dlDir, news[news.length - 1]);
      try {
        const s1 = fs.statSync(p).size;
        if (s1 > 0) {
          await sleep(1500);
          const s2 = fs.statSync(p).size;
          if (s2 === s1) return p;
        }
      } catch (e) {}
    }
    await sleep(600);
  }
  return null;
}
async function moveToOutDir(src) {
  fs.mkdirSync(CFG.outDir, { recursive: true });
  const base = path.basename(src, path.extname(src));
  let dst = path.join(CFG.outDir, path.basename(src));
  let n = 1;
  while (fs.existsSync(dst)) { dst = path.join(CFG.outDir, base + '_' + n + path.extname(src)); n++; }
  for (let i = 0; i < 20; i++) {
    try {
      try { fs.renameSync(src, dst); }
      catch (e) {
        if (e.code === 'EXDEV' || e.code === 'EPERM' || e.code === 'EBUSY') { fs.copyFileSync(src, dst); fs.unlinkSync(src); }
        else throw e;
      }
      return dst;
    } catch (e) { await sleep(500); }
  }
  throw new Error('文件移动失败: ' + src);
}
function validateExportFile(p) {
  try {
    const st = fs.statSync(p);
    if (st.size < 2000) return { ok: false, reason: '文件过小(' + st.size + '字节)' };
    const buf = fs.readFileSync(p);
    const head = buf.slice(0, 500).toString('utf8');
    if (/未知服务器错误|服务器错误|系统错误|Internal Server Error/i.test(head)) return { ok: false, reason: '报错内容' };
    try {
      const wb = XLSX.read(buf, { type: 'buffer' });
      if (!wb.SheetNames || !wb.SheetNames.length) return { ok: false, reason: '空工作簿' };
    } catch (e) { return { ok: false, reason: '不是合法 xlsx: ' + e.message }; }
    return { ok: true };
  } catch (e) { return { ok: false, reason: e.message }; }
}

async function findAny(ctx, re, opts) {
  opts = opts || {};
  const tags = opts.tags || 'button, a, span';
  const scoped = !!opts.scopeSel;
  for (const pg of ctx.pages().slice().reverse()) {
    for (const fr of pg.frames()) {
      try {
        const base = scoped ? fr.locator(opts.scopeSel).last() : fr;
        const cands = base.locator(tags).filter({ hasText: re });
        const n = await cands.count().catch(() => 0);
        for (let i = 0; i < n; i++) {
          const l = cands.nth(i);
          if (await l.isVisible({ timeout: 700 }).catch(() => false)) return { page: pg, frame: fr, locator: l };
        }
      } catch (e) {}
    }
  }
  return null;
}
async function clickForce(loc) {
  try { await loc.click({ timeout: 5000 }); }
  catch (e) { log('  普通点击失败，force 点击：' + String(e.message).split('\n')[0]); await loc.click({ force: true, timeout: 5000 }); }
}
async function closeDrawerOn(ctx, page) {
  await hideSider(ctx);
  for (let i = 0; i < 4; i++) {
    let clicked = false;
    for (const pg of ctx.pages().slice().reverse()) {
      for (const fr of pg.frames()) {
        const btn = fr.locator('.el-drawer:visible .el-drawer__close-btn, .el-dialog:visible .el-dialog__headerbtn, .el-drawer__close-btn:visible, .el-dialog__headerbtn:visible').last();
        if (await btn.count().catch(() => 0) && await btn.isVisible({ timeout: 500 }).catch(() => false)) {
          await btn.click({ force: true }).catch(() => {});
          clicked = true; await sleep(800); break;
        }
      }
      if (clicked) break;
    }
    if (!clicked) break;
  }
  await sleep(500);
  let vis = 0;
  for (const pg of ctx.pages()) for (const fr of pg.frames()) vis += await fr.locator('.el-drawer:visible, .el-dialog:visible').count().catch(() => 0);
  log('关弹窗后可见弹层数: ' + vis);
  return vis;
}

async function triggerDownloadAndWait(ctx, page, clickable) {
  let dlEvt = null;
  const onDl = d => { if (!dlEvt) dlEvt = d; };
  const ps = ctx.pages();
  ps.forEach(p => p.on('download', onDl));
  const onNewPage = p => { log('  [事件] 新页面: ' + p.url()); p.on('download', onDl); };
  ctx.on('page', onNewPage);
  const before = snapDl();
  try {
    await page.bringToFront().catch(() => {});
    await sleep(1500);
    await clearOverlays(page, '下载文件');
    await hideSider(ctx);
    let box = await ensureVisibleForClick(page, clickable);
    if (!box) box = await clickable.boundingBox().catch(() => null);
    if (!box) throw new Error('找不到下载文件按钮坐标');
    const cx = box.x + box.width / 2, cy = box.y + box.height / 2;
    const topInfo = await clickable.evaluate((el) => {
      const r = el.getBoundingClientRect();
      const t = document.elementFromPoint(r.left + r.width / 2, r.top + r.height / 2);
      return t ? t.tagName + '|' + ((t.innerText || '').trim().slice(0, 20)) + '|' + ((t.className || '').toString().slice(0, 50)) : 'null';
    }).catch(() => '?');
    log('  按钮中心 (' + Math.round(cx) + ',' + Math.round(cy) + ')，该点最上层元素: ' + topInfo);

    const attempts = [
      async () => { log('  尝试1：真实鼠标单击'); await page.mouse.move(cx, cy); await page.mouse.click(cx, cy); },
      async () => { log('  尝试2：JS el.click()'); await clickable.evaluate(el => el.click()); },
      async () => { log('  尝试3：派发 MouseEvent 序列'); await clickable.evaluate(el => { const r = el.getBoundingClientRect(); const o = { bubbles: true, cancelable: true, view: window, clientX: r.left + r.width / 2, clientY: r.top + r.height / 2 }; el.dispatchEvent(new MouseEvent('mousedown', o)); el.dispatchEvent(new MouseEvent('mouseup', o)); el.dispatchEvent(new MouseEvent('click', o)); }); },
      async () => { log('  尝试4：点内部 span / 最近 button'); await clickable.evaluate(el => { const b = el.closest('button,a'); const sp = el.querySelector('span') || el; (b || sp).click(); }); }
    ];
    for (let i = 0; i < attempts.length; i++) {
      if (dlEvt) break;
      if (newExportFiles(before).length || hasTemp()) break;
      await attempts[i]().catch(e => log('    异常：' + String(e.message).split('\n')[0]));
      const t0 = Date.now();
      while (Date.now() - t0 < 4000 && !dlEvt) {
        await sleep(400);
        if (newExportFiles(before).length || hasTemp()) break;
      }
      if (dlEvt) { log('  [事件] 已捕获下载事件: ' + dlEvt.suggestedFilename()); break; }
      if (newExportFiles(before).length || hasTemp()) { log('  下载目录出现新文件活动'); break; }
    }
    if (dlEvt) {
      try {
        const pth = await dlEvt.path();
        if (pth && fs.existsSync(pth)) {
          const nm = dlEvt.suggestedFilename() || ('export_' + Date.now() + '.xlsx');
          const dst = path.join(CFG.dlDir, nm);
          try { if (fs.existsSync(dst)) fs.unlinkSync(dst); fs.renameSync(pth, dst); }
          catch (e) { fs.copyFileSync(pth, dst); }
          log('  下载事件完成，文件已落位: ' + dst + ' 大小=' + fs.statSync(dst).size);
          return dst;
        }
      } catch (e) { log('  dlEvt.path 失败: ' + e.message); }
    }
    const got = await waitComplete(before, 60000);
    if (got) return got;
    throw new Error('点击后没有触发下载（已尝试 4 种点击方式）');
  } finally {
    ps.forEach(p => { try { p.off('download', onDl); } catch (e) {} });
    try { ctx.off('page', onNewPage); } catch (e) {}
  }
}

(async () => {
  const allIds = loadIds();
  const ids = LIMIT > 0 ? allIds.slice(0, LIMIT) : allIds;
  log('母表：' + CFG.masterPath + '，活动款ID ' + allIds.length + ' 个，本次跑 ' + ids.length + ' 个');
  const chunks = [];
  for (let i = 0; i < ids.length; i += CFG.batch) chunks.push(ids.slice(i, i + CFG.batch));
  log('共 ' + ids.length + ' 个商品ID -> 分 ' + chunks.length + ' 批（每批最多 ' + CFG.batch + '）：' + chunks.map(x => x.length).join(' / '));

  // ===== 询问本次是否有达播锁零名单（避免误用昨天的）=====
  let useDabo = false;
  let daboFile = '';
  if (args.includes('--no-dabo')) {
    log('参数 --no-dabo：本次不使用达播锁零名单');
  } else if (args.includes('--dabo')) {
    useDabo = true;
  } else if (process.stdin.isTTY) {
    const ans = await askQuestion('本次运行有没有达播锁零名单？(y=有 / n=没有，直接回车=没有): ');
    useDabo = /^y/i.test(String(ans).trim());
  } else {
    log('非交互模式：默认不使用达播锁零名单（要用请加 --dabo）');
  }
  if (useDabo) {
    daboFile = findDabo();
    if (!daboFile) {
      log('【提示】锁零名单目录里没找到名单，本次按“无锁零”处理');
      useDabo = false;
    } else {
      const mm2 = path.basename(daboFile).match(/(\d{1,2})[.月-]?(\d{1,2})/);
      const dd0 = new Date();
      const todayKey = (dd0.getMonth() + 1) * 100 + dd0.getDate();
      const fileKey = mm2 ? parseInt(mm2[1], 10) * 100 + parseInt(mm2[2], 10) : 0;
      log('找到锁零名单：' + daboFile);
      if (fileKey !== todayKey) {
        log('【警告】这份名单的日期不是今天（' + (dd0.getMonth() + 1) + '.' + dd0.getDate() + '），可能是旧的！');
        if (process.stdin.isTTY) {
          const a2 = await askQuestion('仍要用它吗？(y=用 / 回车=不用): ');
          if (!/^y/i.test(String(a2).trim())) useDabo = false;
        } else useDabo = false;
      }
    }
  }
  if (!useDabo) daboFile = '';
  log('本次达播锁零名单：' + (useDabo && daboFile ? path.basename(daboFile) : '（不使用）'));

  try {
    const idDir = path.join(__dirname, '商品ID批次');
    try { fs.rmSync(idDir, { recursive: true, force: true }); } catch (e) {}
    fs.mkdirSync(idDir, { recursive: true });
    chunks.forEach((c, i) => fs.writeFileSync(path.join(idDir, '批次' + pad(i + 1) + '_' + c.length + '个.txt'), c.join('\n'), 'utf8'));
    log('批次ID清单已保存：' + idDir + '（' + chunks.length + ' 个文件）');
  } catch (e) { log('写批次ID清单失败：' + e.message); }

  fs.mkdirSync(CFG.outDir, { recursive: true });
  try {
    const olds = fs.readdirSync(CFG.outDir).filter(f => /\.xlsx$/i.test(f));
    if (olds.length) {
      const hdir = path.join(CFG.outDir, 'history', String(Date.now()));
      fs.mkdirSync(hdir, { recursive: true });
      let moved = 0;
      for (const f of olds) { try { fs.renameSync(path.join(CFG.outDir, f), path.join(hdir, f)); moved++; } catch (e) {} }
      log('已归档上次 ' + moved + '/' + olds.length + ' 个文件到 history');
    }
  } catch (e) {}
  const ctx = await chromium.launchPersistentContext(CFG.profileDir, {
    channel: CFG.browserChannel, headless: false, acceptDownloads: true,
    downloadsPath: CFG.dlDir, viewport: { width: 1920, height: 1080 }
  });
  ctx.on('page', p => { try { p.on('download', d => log('  [事件] 下载事件: ' + d.suggestedFilename())); } catch (e) {} });
  const mainPage = ctx.pages()[0] || await ctx.newPage();
  await mainPage.goto(CFG.startUrl, { waitUntil: 'domcontentloaded' }).catch(e => log('打开失败 ' + e.message));
  await sleep(4000);

  let fr = null;
  for (const f of frames(mainPage)) if (await f.locator('div.condition-item').filter({ hasText: /商品\s*ID/ }).count().catch(() => 0)) { fr = f; break; }
  if (!fr) {
    console.log('>>> 请在弹出的浏览器里登录后回车 ...');
    await new Promise(r => { const rl = readline.createInterface({ input: process.stdin, output: process.stdout }); rl.question('', () => { rl.close(); r(); }); });
    await mainPage.goto(CFG.startUrl, { waitUntil: 'domcontentloaded' }).catch(() => {});
    await sleep(4000);
    for (const f of frames(mainPage)) if (await f.locator('div.condition-item').filter({ hasText: /商品\s*ID/ }).count().catch(() => 0)) { fr = f; break; }
  }
  if (!fr) throw new Error('找不到商品列表 iframe');
  log('锁定 frame: ' + fr.url());
  await hideSider(ctx);
  await closeDrawerOn(ctx, mainPage);

  const files = [];
  for (let c = 0; c < chunks.length; c++) {
    const list = chunks[c];
    log('========== 第 ' + (c + 1) + '/' + chunks.length + ' 批：' + list.length + ' 个ID');
    const batchPage = mainPage;
    try {
      await batchPage.bringToFront();
      await hideSider(ctx);
      for (const f of frames(batchPage)) if (await f.locator('div.condition-item').filter({ hasText: /商品\s*ID/ }).count().catch(() => 0)) { fr = f; break; }

      // ① 商品ID
      const condBtn = fr.locator('div.condition-item').filter({ hasText: /商品\s*ID/ }).locator('button.query-btn').first();
      await clickForce(condBtn);
      let pop = null;
      for (let w = 0; w < 25 && !pop; w++) {
        const v = fr.locator('.el-popover:visible');
        if (await v.count().catch(() => 0)) pop = v.last(); else await sleep(400);
      }
      if (!pop) throw new Error('点商品ID后浮层没出现');
      const input = pop.locator('textarea.el-textarea__inner, textarea, input').last();
      if (!(await input.count())) throw new Error('浮层里找不到输入框');
      const text = list.join('\n');
      try { await input.fill(text, { timeout: 8000, force: true }); log('  填ID：fill 成功（' + list.length + ' 行）'); }
      catch (e1) {
        await input.evaluate((el, val) => {
          const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
          const setter = Object.getOwnPropertyDescriptor(proto, 'value').set;
          setter.call(el, val);
          el.dispatchEvent(new Event('input', { bubbles: true }));
          el.dispatchEvent(new Event('change', { bubbles: true }));
        }, text);
        log('  填ID：JS 赋值完成（' + list.length + ' 行）');
      }
      const popOk = pop.locator('button, a, span').filter({ hasText: /确\s*定|确\s*认|应\s*用/ }).first();
      if (await popOk.count().catch(() => 0) && await popOk.isVisible({ timeout: 600 }).catch(() => false)) { await clickForce(popOk); await sleep(700); }

      const qBtn = fr.locator('button').filter({ hasText: /^\s*查\s*询\s*$/ }).first();
      await clickForce(qBtn);
      await sleep(1500);
      const t0 = Date.now();
      while (Date.now() - t0 < 30000) {
        const n = await fr.locator('.el-loading-mask:visible').count().catch(() => 0);
        if (!n) break;
        await sleep(500);
      }
      await sleep(800);
      await hideSider(ctx);

      // ② 导出
      const expBtn = fr.locator('button').filter({ hasText: /^\s*导\s*出\s*$/ }).first();
      if (!(await expBtn.count().catch(() => 0))) throw new Error('找不到导出按钮');
      await clickForce(expBtn);
      await sleep(2500);
      await hideSider(ctx);

      // ③ 右侧弹框下载
      const hit = await findAny(ctx, /^\s*下\s*载\s*$/, { scopeSel: '.el-drawer:visible, .el-dialog:visible', tags: 'a, button, span' });
      if (!hit) throw new Error('找不到导出弹框里的下载');
      await hideSider(ctx);
      await clickForce(hit.locator);
      await sleep(2000);
      await hideSider(ctx);

      // ④ 确定
      let okHit = await findAny(ctx, /^\s*确\s*定\s*$/, { scopeSel: '.el-message-box:visible', tags: 'button, .el-button, span' });
      if (!okHit) okHit = await findAny(ctx, /^\s*确\s*定\s*$/, { tags: 'button, .el-button' });
      if (okHit) { await clickForce(okHit.locator); await sleep(2000); }
      await hideSider(ctx);

      // ⑤ 点击去下载
      const goHit = await findAny(ctx, /点击去下载|去下载/, { tags: 'a, button, span' });
      if (!goHit) throw new Error('找不到点击去下载');
      const pagesBefore = ctx.pages().length;
      await clickForce(goHit.locator);
      await sleep(4000);
      let target = ctx.pages()[ctx.pages().length - 1] || batchPage;
      if (ctx.pages().length > pagesBefore) log('已切到新页面: ' + target.url());
      await target.waitForLoadState('domcontentloaded').catch(() => {});
      await hideSider(ctx);

      // ⑥ 下载页轮询 查询 -> 第一行 100% / 下载文件
      let dl2 = null, rowTxt = '', attempt = 0;
      const tStart = Date.now();
      while (!dl2 && Date.now() - tStart < 10 * 60 * 1000) {
        attempt++;
        let clickedQ = false;
        for (const f of target.frames()) {
          const qs = f.locator('button').filter({ hasText: /^\s*查\s*询\s*$/ });
          const nq = await qs.count().catch(() => 0);
          for (let qi = 0; qi < nq && !clickedQ; qi++) {
            const q = qs.nth(qi);
            if (await q.isVisible({ timeout: 300 }).catch(() => false)) {
              const box = await q.boundingBox().catch(() => null);
              if (qi === 0 || !box || box.x < 1200 || box.y < 400) { await clickForce(q); clickedQ = true; if (attempt === 1 || attempt % 2 === 0) log('  第' + attempt + '次刷新：点了【查询】'); }
            }
          }
          if (clickedQ) break;
        }
        await sleep(attempt === 1 ? 2500 : 3000);
        for (const f of target.frames()) {
          const rowSets = [f.locator('.el-table__body tr'), f.locator('tbody tr'), f.locator('tr'), f.locator('.el-table__row')];
          let first = null; let txt = '';
          for (const rs of rowSets) {
            const n = await rs.count().catch(() => 0);
            for (let r = 0; r < Math.min(n, 4); r++) {
              const row = rs.nth(r);
              const t = ((await row.innerText().catch(() => '')) || '').replace(/\s+/g, ' ').trim();
              if (!t) continue;
              const isHeader = (/序号/.test(t) && /操作/.test(t)) || (/导出时间/.test(t) && /状态/.test(t));
              const hasData = /\d+\s*%|下载|生成中|处理中|已完成|导出中|失败/.test(t);
              if (isHeader && !hasData) continue;
              if (!hasData) continue;
              first = row; txt = t; break;
            }
            if (first) break;
          }
          if (!first) continue;
          if (attempt === 1 || attempt % 5 === 0) log('  第一行[' + attempt + ']: ' + txt.slice(0, 200));
          let cand = null;
          const exact = first.getByText(/^\s*下载文件\s*$/).first();
          if (await exact.count().catch(() => 0) && await exact.isVisible({ timeout: 300 }).catch(() => false)) cand = exact;
          if (!cand) {
            const any = first.locator('a, button, span').filter({ hasText: /下载文件/ }).first();
            if (await any.count().catch(() => 0) && await any.isVisible({ timeout: 300 }).catch(() => false)) cand = any;
          }
          if (cand) { dl2 = cand; rowTxt = txt.slice(0, 160); log('  识别到「下载文件」-> 停止刷新'); break; }
        }
      }
      if (!dl2) throw new Error('等不到第一条 100% / 下载文件');

      // ⑦ 点击下载文件（4 种方式）+ 剪贴到实验文件夹
      let btn = dl2.locator('xpath=ancestor::button[1]').first();
      if (!(await btn.count().catch(() => 0))) btn = dl2.locator('xpath=ancestor::*[contains(@class,"el-button")][1]').first();
      const clickable = (await btn.count().catch(() => 0)) ? btn : dl2;
      let got = null;
      try { got = await triggerDownloadAndWait(ctx, target, clickable); }
      catch (e) { await shot(target, String(c + 1) + '_下载失败'); throw e; }
      log('  浏览器已下载：' + got + ' 大小=' + fs.statSync(got).size);
      let v = validateExportFile(got);
      if (!v.ok) {
        log('  [异常] 导出文件无效：' + v.reason + ' -> 删除并重试一次');
        try { fs.unlinkSync(got); } catch (e) {}
        got = await triggerDownloadAndWait(ctx, target, clickable);
        v = validateExportFile(got);
        if (!v.ok) throw new Error('重试后文件仍无效：' + v.reason);
      }
      const moved = await moveToOutDir(got);
      log('  已剪切到实验文件夹：' + moved + '，原目录已移走：' + (!fs.existsSync(got)));
      files.push(moved);
      await restorZoom(target).catch(() => {});
      await sleep(1200);

      // ⑧ 关新页回原页、关抽屉
      if (target !== batchPage) await target.close().catch(() => {});
      await batchPage.bringToFront();
      await hideSider(ctx);
      await closeDrawerOn(ctx, batchPage);
      await sleep(800);
    } catch (e) {
      log('第' + (c + 1) + '批失败：' + e.message);
      await shot(batchPage, String(c + 1) + '_error');
      await ctx.close().catch(() => {});
      process.exit(1);
    }
  }
  log('全部导出完成，共 ' + files.length + ' 份: ' + files.map(f => path.basename(f)).join(', '));
  await ctx.close().catch(() => {});

  // 合并 + 筛表
  const allXlsx = files;  // 只合并本次下载的文件（不再混入历史文件）
  const d = new Date();
  const stamp = pad(d.getMonth() + 1) + pad(d.getDate());
  const outDir = path.join(CFG.resultDir, stamp);
  fs.mkdirSync(outDir, { recursive: true });
  log('母表：' + CFG.masterPath + ' | 达播锁零名单：' + (useDabo && daboFile ? path.basename(daboFile) : '（无）'));
  const argv = ['-X', 'utf8', path.join(__dirname, 'filter_vip.py'), '--master', CFG.masterPath, '--out-dir', outDir, '--dabo', daboFile].concat(allXlsx);
  log('合并 ' + allXlsx.length + ' 个文件并筛表 ...');
  execFileSync(PY, argv, { stdio: 'inherit' });
  process.exit(0);
})().catch(e => {
  log('出错：' + e.message);
  process.exit(1);
});