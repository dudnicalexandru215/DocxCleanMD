// Legacy: converteste JPEG -> assets/icon.ico (PNG-in-ICO) + assets/img_small.png,
// fara Pillow. Alternativa veche a tools/make_icon.py (care foloseste Pillow);
// nu este necesara in build-ul curent. Rulare: npm install && node convert.js
// (citeste ../../img_small.png.jpg, scrie in ../../assets/).
const fs = require("fs");
const path = require("path");
const zlib = require("zlib");
const jpeg = require("jpeg-js");

const SRC = path.join(__dirname, "..", "..", "img_small.png.jpg");
const OUT_DIR = path.join(__dirname, "..", "..", "assets");

// tabel CRC32 standard
function makeCrcTable() {
  const t = [];
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
}
const CRC_TABLE = makeCrcTable();
function crc32final(buf) {
  let crc = 0xffffffff;
  for (let n = 0; n < buf.length; n++) {
    crc = CRC_TABLE[(crc ^ buf[n]) & 0xff] ^ (crc >>> 8);
  }
  return (crc ^ 0xffffffff) >>> 0;
}

function pngChunk(type, data) {
  const len = Buffer.alloc(4);
  len.writeUInt32BE(data.length, 0);
  const typeBuf = Buffer.from(type, "ascii");
  const crcBuf = Buffer.alloc(4);
  crcBuf.writeUInt32BE(crc32final(Buffer.concat([typeBuf, data])), 0);
  return Buffer.concat([len, typeBuf, data, crcBuf]);
}

function encodePNG(width, height, rgba) {
  const signature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
  const ihdr = Buffer.alloc(13);
  ihdr.writeUInt32BE(width, 0);
  ihdr.writeUInt32BE(height, 4);
  ihdr[8] = 8;   // bit depth
  ihdr[9] = 6;   // color type RGBA
  ihdr[10] = 0; ihdr[11] = 0; ihdr[12] = 0;
  // raw: fiecare rand cu filtru 0 inainte
  const raw = Buffer.alloc(height * (1 + width * 4));
  for (let y = 0; y < height; y++) {
    raw[y * (1 + width * 4)] = 0;
    rgba.copy(raw, y * (1 + width * 4) + 1, y * width * 4, (y + 1) * width * 4);
  }
  const idat = zlib.deflateSync(raw, { level: 9 });
  return Buffer.concat([
    signature,
    pngChunk("IHDR", ihdr),
    pngChunk("IDAT", idat),
    pngChunk("IEND", Buffer.alloc(0)),
  ]);
}

// redimensionare bilineara simpla
function resize(img, w, h) {
  const out = Buffer.alloc(w * h * 4);
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const gx = Math.min(img.width - 1, (x * (img.width - 1)) / Math.max(1, w - 1));
      const gy = Math.min(img.height - 1, (y * (img.height - 1)) / Math.max(1, h - 1));
      const x0 = Math.floor(gx), y0 = Math.floor(gy);
      const x1 = Math.min(img.width - 1, x0 + 1);
      const y1 = Math.min(img.height - 1, y0 + 1);
      const fx = gx - x0, fy = gy - y0;
      for (let c = 0; c < 4; c++) {
        const p00 = img.data[(y0 * img.width + x0) * 4 + c];
        const p10 = img.data[(y0 * img.width + x1) * 4 + c];
        const p01 = img.data[(y1 * img.width + x0) * 4 + c];
        const p11 = img.data[(y1 * img.width + x1) * 4 + c];
        out[(y * w + x) * 4 + c] = Math.round(
          p00 * (1 - fx) * (1 - fy) + p10 * fx * (1 - fy) +
          p01 * (1 - fx) * fy + p11 * fx * fy);
      }
    }
  }
  return { width: w, height: h, data: out };
}

function main() {
  const raw = fs.readFileSync(SRC);
  const img = jpeg.decode(raw, { useTArray: true, maxMemoryUsageInMB: 1024 });
  console.log(`Imagine sursa: ${img.width}x${img.height}`);

  const sizes = [16, 24, 32, 48, 64, 128, 256];
  // ICO: header + intrari + imagini PNG
  const header = Buffer.alloc(6);
  header.writeUInt16LE(0, 0);
  header.writeUInt16LE(1, 2); // type icon
  header.writeUInt16LE(sizes.length, 4);

  const entries = [];
  const pngs = [];
  let offset = 6 + sizes.length * 16;
  for (const s of sizes) {
    const resized = resize(img, s, s);
    const png = encodePNG(s, s, resized.data);
    const e = Buffer.alloc(16);
    e[0] = s === 256 ? 0 : s;   // width (0 = 256)
    e[1] = s === 256 ? 0 : s;   // height
    e[2] = 0;                   // palette
    e[3] = 0;                   // reserved
    e.writeUInt16LE(1, 4);      // planes
    e.writeUInt16LE(32, 6);     // bpp
    e.writeUInt32LE(png.length, 8);
    e.writeUInt32LE(offset, 12);
    offset += png.length;
    entries.push(e);
    pngs.push(png);
  }

  fs.writeFileSync(path.join(OUT_DIR, "icon.ico"),
    Buffer.concat([header, ...entries, ...pngs]));
  console.log("[OK] icon.ico generat (" + sizes.join("/") + " px)");

  // img_small.png (55x58) pentru wizard-ul Inno Setup
  const small = resize(img, 55, 58);
  fs.writeFileSync(path.join(OUT_DIR, "img_small.png"),
    encodePNG(55, 58, small.data));
  console.log("[OK] img_small.png generat (55x58)");
}

main();
