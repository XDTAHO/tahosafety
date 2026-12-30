// Cloudflare Pages Function：/api/qr?site=代碼
// 產生該廠表單連結的 QR code（PNG）。內容固定是本網站的 /?site=代碼，不能產生其他網址

import qrcode from "../../lib/qrcode.js";

const SITE_URL = "https://tahosafety.pages.dev"; // 和 GAS/SYNC.gs 相同
const PIXELS = 1000; // 圖片大約的寬度，足夠印成海報
const MARGIN = 4; // 四周留白的格數，掃描規範要求至少 4 格

export async function onRequestGet({ request }) {
  const code = (new URL(request.url).searchParams.get("site") || "").trim().toUpperCase();
  if (!/^[A-Z0-9]{1,10}$/.test(code)) return new Response("invalid site", { status: 400 });

  const qr = qrcode(0, "Q"); // 自動選擇大小；Q 級容錯，部分污損仍可掃描
  qr.addData(`${SITE_URL}/?site=${code}`);
  qr.make();
  return new Response(await toPng(qr), { headers: { "Content-Type": "image/png", "Cache-Control": "public, max-age=86400" } });
}

/** 黑白 PNG，每個像素 1 bit */
async function toPng(qr) {
  const count = qr.getModuleCount();
  const scale = Math.floor(PIXELS / (count + MARGIN * 2));
  const size = (count + MARGIN * 2) * scale;
  const rowLength = 1 + Math.ceil(size / 8); // 每列開頭的 0 是「不使用濾鏡」
  const raw = new Uint8Array(rowLength * size).fill(255);
  for (let y = 0; y < size; y++) {
    raw[y * rowLength] = 0;
    const row = Math.floor(y / scale) - MARGIN;
    for (let x = 0; x < size; x++) {
      const column = Math.floor(x / scale) - MARGIN;
      if (row >= 0 && row < count && column >= 0 && column < count && qr.isDark(row, column)) raw[y * rowLength + 1 + (x >> 3)] &= ~(128 >> (x & 7));
    }
  }
  const packed = await new Response(new Blob([raw]).stream().pipeThrough(new CompressionStream("deflate"))).arrayBuffer();
  const header = new DataView(new ArrayBuffer(13));
  header.setUint32(0, size);
  header.setUint32(4, size);
  header.setUint8(8, 1); // 1 bit 灰階
  return new Blob([Uint8Array.of(137, 80, 78, 71, 13, 10, 26, 10), chunk("IHDR", new Uint8Array(header.buffer)), chunk("IDAT", new Uint8Array(packed)), chunk("IEND", new Uint8Array(0))]);
}

function chunk(type, data) {
  const out = new Uint8Array(data.length + 12);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  out.set(new TextEncoder().encode(type), 4);
  out.set(data, 8);
  view.setUint32(data.length + 8, crc32(out.subarray(4, data.length + 8)));
  return out;
}

function crc32(bytes) {
  let crc = ~0;
  for (const byte of bytes) {
    crc ^= byte;
    for (let i = 0; i < 8; i++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
  }
  return ~crc >>> 0;
}
