// Kenway 货物验收单 —— Node.js 后端（纯 Node.js，零 Python 依赖）
// 功能：1) 解析 Excel  2) exceljs 生成 xlsx  3) 原生 zlib 打包 ZIP
const http = require('http');
const fs = require('fs');
const path = require('path');
const os = require('os');
const zlib = require('zlib');

const PORT = process.env.PORT || 3000;
const { generate } = require('./generate.js');

// ====== CRC32（纯 JS，ZIP 格式需要） ======
let CRC_TABLE;
function crc32Init() {
  CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    CRC_TABLE[i] = c >>> 0;
  }
}
function crc32(buf) {
  if (!CRC_TABLE) crc32Init();
  let c = 0xFFFFFFFF;
  for (let i = 0; i < buf.length; i++) c = CRC_TABLE[(c ^ buf[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0;
}

// ====== 响应助手 ======
function jsonSend(res, status, obj) {
  const body = JSON.stringify(obj);
  res.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Content-Type',
    'Access-Control-Allow-Methods': 'GET,POST,OPTIONS'
  });
  res.end(body);
}

function staticFile(filePath, res) {
  try {
    if (!fs.existsSync(filePath)) { res.writeHead(404); res.end('Not Found'); return; }
    let ct = 'text/html; charset=utf-8';
    if (filePath.endsWith('.xlsx')) ct = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    if (filePath.endsWith('.js')) ct = 'application/javascript';
    if (filePath.endsWith('.css')) ct = 'text/css';
    if (filePath.endsWith('.json')) ct = 'application/json';
    if (filePath.endsWith('.zip')) ct = 'application/zip';
    if (filePath.endsWith('.ico')) ct = 'image/x-icon';
    res.writeHead(200, { 'Content-Type': ct, 'Access-Control-Allow-Origin': '*' });
    fs.createReadStream(filePath).pipe(res);
  } catch(e) { res.writeHead(500); res.end('Server Error'); }
}

// ====== 主服务 ======
const server = http.createServer(async (req, res) => {
  if (req.method === 'OPTIONS') { res.writeHead(204, {'Access-Control-Allow-Origin':'*','Access-Control-Allow-Methods':'GET,POST,OPTIONS','Access-Control-Allow-Headers':'Content-Type'}); return res.end(); }

  const parsed = new URL(req.url, `http://${req.headers.host}`);
  const pathname = parsed.pathname;

  // --- API ---
  if (pathname === '/api/health') {
    return jsonSend(res, 200, { ok: true });
  }

  // === 生成验收单 ===
  if (pathname === '/api/generate' && req.method === 'POST') {
    let body = '';
    req.on('data', c => body += c);
    req.on('end', async () => {
      try {
        const payload = JSON.parse(body);
        const result = await generate(payload);
        jsonSend(res, 200, result);
      } catch(e) { jsonSend(res, 500, { error: e.message, stack: e.stack }); }
    });
    return;
  }

  // === 打包 ZIP（纯 Node.js，零外部依赖） ===
  if (pathname === '/api/zip' && req.method === 'POST') {
    let body = '';
    req.on('data', c => body += c);
    req.on('end', () => {
      try {
        const { dir } = JSON.parse(body);
        if (!dir || !fs.existsSync(dir)) throw new Error('目录不存在: ' + dir);
        // zipPath 后端自己决定（跨平台）
        const zipPath = path.join(os.tmpdir(), `kenway-${Date.now()}.zip`);
        // 收集目录下所有 xlsx 文件
        const files = [];
        for (const f of fs.readdirSync(dir)) {
          const full = path.join(dir, f);
          if (fs.statSync(full).isFile() && f.endsWith('.xlsx')) files.push({ name: f, path: full });
        }
        if (!files.length) throw new Error('目录下没有 xlsx 文件: ' + dir);
        // 写入 ZIP（最简实现：每个文件 local header + data + central directory + EOCD）
        const bufs = [];
        const centr = [];
        let offset = 0;
        const dosDate = new Date();
        const dosTime = (dosDate.getHours() << 11) | (dosDate.getMinutes() << 5) | (dosDate.getSeconds() >> 1);
        const dosDay = ((dosDate.getFullYear() - 1980) << 9) | ((dosDate.getMonth() + 1) << 5) | dosDate.getDate();

        for (const f of files) {
          const data = fs.readFileSync(f.path);
          const crc = crc32(data);
          const size = data.length;
          const nameBuf = Buffer.from(f.name, 'utf-8');
          const local = Buffer.alloc(30);
          local.writeUInt32LE(0x04034b50, 0);
          local.writeUInt16LE(20, 4);
          local.writeUInt16LE(0x0800, 6);  // UTF-8 文件名标志
          local.writeUInt16LE(0, 8);
          local.writeUInt16LE(dosTime, 10);
          local.writeUInt16LE(dosDay, 12);
          local.writeUInt32LE(crc >>> 0, 14);
          local.writeUInt32LE(size, 18);
          local.writeUInt32LE(size, 22);
          local.writeUInt16LE(nameBuf.length, 26);
          local.writeUInt16LE(0, 28);
          bufs.push(local, nameBuf, data);
          const cd = Buffer.alloc(46);
          cd.writeUInt32LE(0x02014b50, 0);
          cd.writeUInt16LE(20, 4);
          cd.writeUInt16LE(20, 6);
          cd.writeUInt16LE(0x0800, 8);  // UTF-8 文件名标志
          cd.writeUInt16LE(0, 10);
          cd.writeUInt16LE(dosTime, 12);
          cd.writeUInt16LE(dosDay, 14);
          cd.writeUInt32LE(crc >>> 0, 16);
          cd.writeUInt32LE(size, 20);
          cd.writeUInt32LE(size, 24);
          cd.writeUInt16LE(nameBuf.length, 28);
          cd.writeUInt16LE(0, 30);
          cd.writeUInt16LE(0, 32);
          cd.writeUInt16LE(0, 34);
          cd.writeUInt16LE(0, 36);
          cd.writeUInt32LE(0, 38);
          cd.writeUInt32LE(offset, 42);
          centr.push(Buffer.concat([cd, nameBuf]));
          offset += local.length + nameBuf.length + data.length;
        }

        const cdStart = offset;
        const cdBuf = Buffer.concat(centr);
        const eocd = Buffer.alloc(22);
        eocd.writeUInt32LE(0x06054b50, 0);
        eocd.writeUInt16LE(0, 4);
        eocd.writeUInt16LE(0, 6);
        eocd.writeUInt16LE(files.length, 8);
        eocd.writeUInt16LE(files.length, 10);
        eocd.writeUInt32LE(cdBuf.length, 12);
        eocd.writeUInt32LE(cdStart, 16);
        eocd.writeUInt16LE(0, 20);

        fs.writeFileSync(zipPath, Buffer.concat([...bufs, cdBuf, eocd]));
        jsonSend(res, 200, { ok: true, zipPath, fileCount: files.length });
      } catch(e) { jsonSend(res, 500, { error: e.message }); }
    });
    return;
  }

  // === 下载 ===
  if (pathname.startsWith('/files/')) {
    const filePath = decodeURIComponent(pathname.replace('/files/', ''));
    if (fs.existsSync(filePath)) return staticFile(filePath, res);
    res.writeHead(404); res.end('Not Found');
    return;
  }

  // === 静态文件 ===
  let staticPath;
  if (pathname === '/') staticPath = path.join(__dirname, 'public', 'index.html');
  else staticPath = path.join(__dirname, 'public', pathname);
  staticFile(staticPath, res);
});

server.listen(PORT, () => {
  console.log(`\n🚀 Kenway 验收单: http://localhost:${PORT}`);
  console.log(`   生成: Python openpyxl\n`);
});
