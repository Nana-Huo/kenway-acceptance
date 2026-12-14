// generate.js — Kenway 货物验收单批量生成（纯 Node.js / exceljs）
// 策略：模板 xlsx 读成 buffer，每张 sheet 独立 load 干净的模板 → 绝无 clone 污染
const path = require('path');
const fs = require('fs');
const os = require('os');
const ExcelJS = require('exceljs');

const ROOT = __dirname;
const TEMPLATE_PATH = fs.existsSync(path.join(ROOT, 'template.xlsx'))
  ? path.join(ROOT, 'template.xlsx')
  : path.join(ROOT, '甘肃-货物验收单模板.xlsx');

// 预读模板 buffer（二进制，干净无修改）
const TEMPLATE_BUF = fs.readFileSync(TEMPLATE_PATH);

// 料品编码 → 产品名（后端兜底）
const CODE_TO_NAME = {
  "LW1011": "莽草酸", "LW1014": "胞苷酸", "LW1015": "胞磷胆碱",
  "LW1015N": "胞磷胆碱钠", "LW1016": "尿苷酸二钠",
  "LW4011": "丝氨酸", "LW4012": "L-胱氨酸",
  "LW4013": "L-半胱氨酸 盐酸盐 一水合物", "LW4014": "L-茶氨酸",
  "LW4015": "磷脂酰丝氨酸", "LW4016": "L-谷胱甘肽",
  "LW4018": "L-半胱氨酸 盐酸盐 无水物", "LW4019": "L-半胱氨酸",
  "LW4020": "N-乙酰-L-半胱氨酸", "LW4021": "L-亮氨酸", "LW4022": "速溶BCAA",
};

function resolveProductName(raw) {
  if (!raw) return '';
  const s = String(raw).trim();
  if (!s) return '';
  if (/[\u4e00-\u9fa5]/.test(s)) return s;
  if (CODE_TO_NAME[s]) return CODE_TO_NAME[s];
  const m = s.match(/^(LW\d+)/i);
  if (m && CODE_TO_NAME[m[1]]) return CODE_TO_NAME[m[1]];
  return s;
}

function parseDate(val) {
  if (!val) return null;
  if (val instanceof Date) return val;
  const s = String(val).trim().replace('Z', '').replace('T', ' ');
  const re = /^(\d{4})[-\/.]?(\d{1,2})[-\/.]?(\d{1,2})(?:[ T](\d{1,2}):?(\d{1,2}):?(\d{1,2}))?/;
  const m = s.match(re);
  if (m) return new Date(+m[1], +m[2]-1, +m[3], m[4]?+m[4]:0, m[5]?+m[5]:0, m[6]?+m[6]:0);
  return null;
}

function sheetNameFromOrder(orderNo) {
  let s = String(orderNo || '').trim();
  s = s.replace(/^[A-Za-z]+[-_]?/, '');
  const nums = s.match(/\d+/g);
  if (nums) s = nums.join('');
  return (s || 'Sheet1').slice(0, 31);
}

// 深拷贝 style（exceljs 的 style 对象不能直接赋值）
function cloneStyle(style) {
  if (!style) return undefined;
  const s = {};
  if (style.font) s.font = { ...style.font };
  if (style.alignment) s.alignment = { ...style.alignment };
  if (style.border) s.border = JSON.parse(JSON.stringify(style.border));
  if (style.fill) s.fill = JSON.parse(JSON.stringify(style.fill));
  if ('numFmt' in style) s.numFmt = style.numFmt;
  return s;
}

async function loadCleanTemplateSheet(newSheetName) {
  // 每次都从预读的二进制 buffer load → 绝对干净！
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(TEMPLATE_BUF);
  // 删掉多余 sheet，只留第一个
  while (wb.worksheets.length > 1) {
    wb.removeWorksheet(wb.worksheets[wb.worksheets.length - 1].id);
  }
  const ws = wb.worksheets[0];
  ws.name = newSheetName;
  return ws;
}

function copySheetToWorksheet(srcWs, dstWs) {
  // 复制所有行（值 + 深拷贝样式）
  const rowCount = srcWs.rowCount;
  const colCount = srcWs.columnCount;
  for (let r = 1; r <= rowCount; r++) {
    const srcRow = srcWs.getRow(r);
    const dstRow = dstWs.getRow(r);
    dstRow.height = srcRow.height;
    dstRow.hidden = srcRow.hidden;
    for (let c = 1; c <= colCount; c++) {
      const srcCell = srcRow.getCell(c);
      const dstCell = dstRow.getCell(c);
      dstCell.value = srcCell.value;
      if (srcCell.style && Object.keys(srcCell.style).length) {
        dstCell.style = cloneStyle(srcCell.style);
      }
    }
    dstRow.commit();
  }
  // 复制列宽
  for (let i = 0; i < dstWs.columns.length && i < srcWs.columns.length; i++) {
    const sc = srcWs.getColumn(i+1);
    const dc = dstWs.getColumn(i+1);
    dc.width = sc.width;
    dc.hidden = sc.hidden;
  }
  // 复制合并单元格
  const mergesObj = srcWs._merges || {};
  const mergeRanges = Array.isArray(mergesObj) ? mergesObj : Object.values(mergesObj);
  for (const m of mergeRanges) {
    try { dstWs.mergeCells(m); } catch(e) {}
  }
}

// 按模板固定位置填值
function fillSheet(ws, customer, addr, contract, shipDate, items, spec) {
  // C4 = 客户名
  ws.getCell('C4').value = customer;
  // F4 = 合同号/订单号
  ws.getCell('F4').value = contract;
  // C5 = 地址
  ws.getCell('C5').value = addr;
  // F5 = 发货日期（Date 对象，Excel 自动识别）
  ws.getCell('F5').value = shipDate ? new Date(shipDate) : null;

  // Row 7-10 产品行
  for (let i = 0; i < 4; i++) {
    const r = 7 + i;
    if (i < items.length) {
      const it = items[i];
      // B列 = 产品名
      ws.getCell(r, 2).value = resolveProductName(it.productName || it.code || '');
      // D列 = 规格
      ws.getCell(r, 4).value = it.spec || spec;
      // E列 = 数量，强制整数格式
      const eCell = ws.getCell(r, 5);
      eCell.value = it.qty;
      eCell.numFmt = '0';
      // G列清空
      ws.getCell(r, 7).value = null;
    } else {
      // 空行：清内容列，保留模板预填序号 A7-A10
      ws.getCell(r, 2).value = null;
      ws.getCell(r, 4).value = null;
      ws.getCell(r, 5).value = null;
      ws.getCell(r, 7).value = null;
    }
  }
}

async function generate(payload) {
  const companies = payload.companies || [];
  const specDefault = payload.spec || '25kg/桶';

  if (!companies.length) return { ok: false, error: '没有公司数据' };

  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const outDir = path.join(os.tmpdir(), 'kenway-out-' + stamp);
  fs.mkdirSync(outDir, { recursive: true });

  const filesOut = [];

  for (const comp of companies) {
    const customer = (comp.customer || '').trim();
    const addr = (comp.address || '').trim();
    const sheetsData = comp.sheets || [];
    if (!customer || !sheetsData.length) continue;

    // 这家公司的输出 workbook
    const wb = new ExcelJS.Workbook();

    // 为每个订单号创建 sheet
    const existingNames = new Set();
    for (let si = 0; si < sheetsData.length; si++) {
      const sd = sheetsData[si];
      const orderNo = sd.orderNo || '';
      const rawItems = sd.items || [];

      // 解析 item + 按发货日期升序排序
      const parsed = rawItems
        .map(it => ({
          productName: it.productName,
          code: it.code,
          qty: it.qty,
          shipDate: parseDate(it.shipDate),
        }))
        .sort((a, b) => {
          if (a.shipDate && b.shipDate) return a.shipDate - b.shipDate;
          if (a.shipDate) return -1;
          if (b.shipDate) return 1;
          return 0;
        });

      // 发货日期 = 该订单号所有 item 中最早的那个
      let earliest = parseDate(sd.earliest);
      if (!earliest) {
        const valid = parsed.filter(x => x.shipDate).map(x => x.shipDate);
        if (valid.length) earliest = new Date(Math.min(...valid.map(d => d.getTime())));
      }

      // 生成 sheet 名（从订单号提取纯数字）
      let sheetName = sheetNameFromOrder(orderNo);
      let dup = 1;
      while (existingNames.has(sheetName)) {
        sheetName = sheetNameFromOrder(orderNo) + '_' + dup++;
      }
      existingNames.add(sheetName);

      // ★★★ 关键：每次都从预读的二进制 buffer load 一份全新的干净模板 ★★★
      const cleanTemplateWs = await loadCleanTemplateSheet(sheetName);
      // 所有 sheet 都全新 addWorksheet（主 wb 是空的，没有第一个 sheet）
      const dstWs = wb.addWorksheet(sheetName);
      copySheetToWorksheet(cleanTemplateWs, dstWs);

      // 填数据
      fillSheet(dstWs, customer, addr, orderNo, earliest, parsed, specDefault);
    }

    const safeName = customer.replace(/[\\/:*?"<>|]/g, '_');
    const outFile = path.join(outDir, `${safeName}-货物验收单.xlsx`);
    await wb.xlsx.writeFile(outFile);
    filesOut.push({ company: customer, file: outFile });
  }

  return { ok: true, dir: outDir, files: filesOut };
}

module.exports = { generate };

if (require.main === module) {
  const input = process.argv[2];
  if (!input) { console.log('node generate.js <json>'); process.exit(1); }
  generate(JSON.parse(input)).then(r => console.log(JSON.stringify(r))).catch(e => { console.error(e); process.exit(1); });
}
