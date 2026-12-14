// generate.js — Kenway 货物验收单批量生成（纯 Node.js / exceljs）
// 模板驱动：load workbook → clone sheet → 填值 → 保存
const path = require('path');
const fs = require('fs');
const os = require('os');
const ExcelJS = require('exceljs');

// 优先找英文模板，fallback 中文模板
const ROOT = __dirname;
const TEMPLATE_PATH = path.join(ROOT, 'template.xlsx');
const TEMPLATE_PATH_FALLBACK = path.join(ROOT, '甘肃-货物验收单模板.xlsx');

function resolveTemplate() {
  if (fs.existsSync(TEMPLATE_PATH)) return TEMPLATE_PATH;
  if (fs.existsSync(TEMPLATE_PATH_FALLBACK)) return TEMPLATE_PATH_FALLBACK;
  return TEMPLATE_PATH; // 让后续报不存在错误
}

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
  if (/[\u4e00-\u9fa5]/.test(s)) return s;  // 含中文就是产品名
  if (CODE_TO_NAME[s]) return CODE_TO_NAME[s];
  const m = s.match(/^(LW\d+)/i);
  if (m && CODE_TO_NAME[m[1]]) return CODE_TO_NAME[m[1]];
  return s;
}

function parseDate(val) {
  if (!val) return null;
  if (val instanceof Date) return val;
  const s = String(val).trim().replace('Z', '').replace('T', ' ');
  const fmts = ['YYYY-MM-DD HH:mm:ss', 'YYYY-MM-DD HH:mm', 'YYYY-MM-DD', 'YYYY/MM/DD', 'YYYYMMDD'];
  for (const fmt of fmts) {
    const re = fmt.replace(/YYYY/g,'(\\d{4})').replace(/MM/g,'(\\d{1,2})').replace(/DD/g,'(\\d{1,2})').replace(/HH/g,'(\\d{1,2})').replace(/mm/g,'(\\d{1,2})').replace(/ss/g,'(\\d{1,2})');
    const m = s.match(new RegExp('^'+re+'$'));
    if (m) {
      return new Date(+m[1], +m[2]-1, +m[3], m[4]?+m[4]:0, m[5]?+m[5]:0, m[6]?+m[6]:0);
    }
  }
  return null;
}

function sheetNameFromOrder(orderNo) {
  let s = String(orderNo || '').trim();
  s = s.replace(/^[A-Za-z]+[-_]?/, '');
  const nums = s.match(/\d+/g);
  if (nums) s = nums.join('');
  return (s || 'Sheet1').slice(0, 31);
}

function escapeSheetName(name, existing) {
  let n = name;
  let i = 1;
  while (existing.has(n)) { n = name + '_' + i; i++; }
  existing.add(n);
  return n;
}

// 按模板固定位置填值（不动格式）
function fillSheet(ws, customer, addr, contract, shipDate, items, spec) {
  // C4 = 客户名（C4:D4 合并）
  ws.getCell('C4').value = customer;
  // F4 = 合同号/订单号（F4:G4 合并）
  ws.getCell('F4').value = contract;
  // C5 = 地址（C5:D5 合并）
  ws.getCell('C5').value = addr;
  // F5 = 发货日期（F5:G5 合并，日期格式模板已有）
  ws.getCell('F5').value = shipDate ? new Date(shipDate) : null;

  // Row 7-10 产品行
  for (let i = 0; i < 4; i++) {
    const r = 7 + i;
    if (i < items.length) {
      const it = items[i];
      // B列（B7:C7 合并）= 产品名
      ws.getCell(r, 2).value = resolveProductName(it.productName || it.code || '');
      // D列 = 规格
      ws.getCell(r, 4).value = it.spec || spec;
      // E列（E7:F7 合并）= 数量，强制整数格式
      const eCell = ws.getCell(r, 5);
      eCell.value = it.qty;
      eCell.numFmt = '0';
      // G列 = 空
      ws.getCell(r, 7).value = null;
    } else {
      // 空行：只清内容列，保留模板预填的序号 A7-A10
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
  if (!fs.existsSync(resolveTemplate())) return { ok: false, error: `模板不存在: ${TEMPLATE_PATH}` };

  // 输出目录（用 TMPDIR，FunctionWeb 平台要求）
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const outDir = path.join(os.tmpdir(), 'kenway-out-' + stamp);
  fs.mkdirSync(outDir, { recursive: true });

  const filesOut = [];
  const templateWB = new ExcelJS.Workbook();
  await templateWB.xlsx.readFile(TEMPLATE_PATH);

  for (const comp of companies) {
    const customer = (comp.customer || '').trim();
    const addr = (comp.address || '').trim();
    const sheetsData = comp.sheets || [];
    if (!customer || !sheetsData.length) continue;

    // 为这家公司 load 模板（clone 一份 workbook）
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(TEMPLATE_PATH);

    // 删掉多余 sheet，只留第一个
    while (wb.worksheets.length > 1) {
      wb.removeWorksheet(wb.worksheets[wb.worksheets.length - 1].id);
    }
    const templateWs = wb.worksheets[0];

    // ⚠️ 关键：冻结原始模板快照，fillSheet 污染 templateWs 后仍然能 clone 干净的模板
    const snap = {
      rowCount: templateWs.rowCount,
      colCount: templateWs.columnCount,
      rows: [],   // [{ height, cells: [{ value, style }] }]
      merges: [], // ['C4:D4', 'F4:G4', ...]
      cols: templateWs.columns.map(c => ({ width: c.width, hidden: c.hidden })),
      tabColor: templateWs.tabColor,
    };
    for (let r = 1; r <= snap.rowCount; r++) {
      const srcRow = templateWs.getRow(r);
      const cells = [];
      for (let c = 1; c <= snap.colCount; c++) {
        const srcCell = srcRow.getCell(c);
        cells.push({ value: srcCell.value, style: srcCell.style });
      }
      snap.rows.push({ height: srcRow.height, hidden: srcRow.hidden, cells });
    }
    const mergesObj = templateWs._merges || {};
    const mergeRanges = Array.isArray(mergesObj) ? mergesObj : Object.values(mergesObj);
    for (const m of mergeRanges) snap.merges.push(m);

    // 清空 templateWs 上模板自带的数据（让第一张 sheet 从干净状态开始）
    for (let r = 1; r <= snap.rowCount; r++) {
      const row = templateWs.getRow(r);
      for (let c = 1; c <= snap.colCount; c++) row.getCell(c).value = null;
      row.commit();
    }

    const existingNames = new Set();
    let firstDone = false;

    for (const sd of sheetsData) {
      const orderNo = sd.orderNo || '';
      let earliest = parseDate(sd.earliest);
      const rawItems = sd.items || [];

      // 解析 item 日期 + 排序
      const parsed = rawItems.map(it => ({
        productName: it.productName,
        code: it.code,
        qty: it.qty,
        shipDate: parseDate(it.shipDate),
      })).sort((a, b) => (a.shipDate || new Date(8640000000000000)) - (b.shipDate || new Date(8640000000000000)));

      if (!earliest) {
        const validDates = parsed.filter(x => x.shipDate).map(x => x.shipDate);
        if (validDates.length) earliest = new Date(Math.min(...validDates.map(d => d.getTime())));
      }

      const sheetName = escapeSheetName(sheetNameFromOrder(orderNo), existingNames);

      let ws;
      if (!firstDone) {
        // 第一张 sheet：直接用 templateWs，但先把冻结的快照复制回去
        ws = templateWs;
        ws.name = sheetName;
        // 先清空再从快照复制（确保不是被 fillSheet 污染过的）
        for (let r = 1; r <= snap.rowCount; r++) {
          const dstRow = ws.getRow(r);
          dstRow.height = snap.rows[r-1].height;
          dstRow.hidden = snap.rows[r-1].hidden;
          for (let c = 1; c <= snap.colCount; c++) {
            const dstCell = dstRow.getCell(c);
            dstCell.value = snap.rows[r-1].cells[c-1].value;
            dstCell.style = snap.rows[r-1].cells[c-1].style;
          }
          dstRow.commit();
        }
        // 复制列宽
        for (let i = 0; i < snap.cols && i < ws.columns.length; i++) {
          if (snap.cols[i]) { ws.getColumn(i+1).width = snap.cols[i].width; ws.getColumn(i+1).hidden = snap.cols[i].hidden; }
        }
        firstDone = true;
      } else {
        // 后续 sheet：全新创建 → 从快照复制所有行、样式、合并、列宽
        ws = wb.addWorksheet(sheetName);
        // 先把 templateWs 已有的 merges 清一下（addWorksheet 可能继承了引用）
        // 然后逐行从快照复制
        for (let r = 1; r <= snap.rowCount; r++) {
          const dstRow = ws.getRow(r);
          dstRow.height = snap.rows[r-1].height;
          dstRow.hidden = snap.rows[r-1].hidden;
          for (let c = 1; c <= snap.colCount; c++) {
            const dstCell = dstRow.getCell(c);
            dstCell.value = snap.rows[r-1].cells[c-1].value;
            dstCell.style = snap.rows[r-1].cells[c-1].style;
          }
          dstRow.commit();
        }
        // 复制合并单元格
        for (const merge of snap.merges) {
          try { ws.mergeCells(merge); } catch(e) { /* 已合并过则跳过 */ }
        }
        // 复制列宽
        for (let i = 0; i < snap.cols; i++) {
          const col = ws.getColumn(i+1);
          if (snap.cols[i]) { col.width = snap.cols[i].width; col.hidden = snap.cols[i].hidden; }
        }
        // tab 颜色
        if (snap.tabColor) ws.tabColor = snap.tabColor;
      }

      fillSheet(ws, customer, addr, orderNo, earliest, parsed, specDefault);
    }

    const safeName = customer.replace(/[\\/:*?"<>|]/g, '_');
    const outFile = path.join(outDir, `${safeName}-货物验收单.xlsx`);
    await wb.xlsx.writeFile(outFile);
    filesOut.push({ company: customer, file: outFile });
  }

  return { ok: true, dir: outDir, files: filesOut };
}

module.exports = { generate };

// 直接运行（node generate.js '{"companies":[...]}'）
if (require.main === module) {
  const input = process.argv[2];
  if (!input) { console.log('用法: node generate.js <json>'); process.exit(1); }
  generate(JSON.parse(input)).then(r => console.log(JSON.stringify(r))).catch(e => { console.error(e); process.exit(1); });
}
