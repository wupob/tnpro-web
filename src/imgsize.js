// Đọc kích thước ảnh (px) từ dữ liệu base64: PNG, JPEG, GIF, BMP
export function imageInfo(b64) {
  const bin = typeof atob === 'function' ? atob(b64.slice(0, 80000)) : Buffer.from(b64.slice(0, 80000), 'base64').toString('binary');
  const u8 = (i) => bin.charCodeAt(i) & 0xff;
  const be16 = (i) => (u8(i) << 8) | u8(i + 1);
  const be32 = (i) => ((u8(i) << 24) | (u8(i + 1) << 16) | (u8(i + 2) << 8) | u8(i + 3)) >>> 0;
  const le16 = (i) => u8(i) | (u8(i + 1) << 8);
  const le32 = (i) => (u8(i) | (u8(i + 1) << 8) | (u8(i + 2) << 16) | (u8(i + 3) << 24)) | 0;
  if (bin.startsWith('\x89PNG')) return { mime: 'image/png', w: be32(16), h: be32(20) };
  if (bin.startsWith('GIF8')) return { mime: 'image/gif', w: le16(6), h: le16(8) };
  if (bin.startsWith('BM')) return { mime: 'image/bmp', w: Math.abs(le32(18)), h: Math.abs(le32(22)) };
  if (u8(0) === 0xff && u8(1) === 0xd8) {
    let i = 2;
    while (i < bin.length - 9) {
      if (u8(i) !== 0xff) { i++; continue; }
      const marker = u8(i + 1);
      if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker))
        return { mime: 'image/jpeg', w: be16(i + 7), h: be16(i + 5) };
      i += 2 + be16(i + 2);
    }
    return { mime: 'image/jpeg', w: 300, h: 200 };
  }
  // Dò chữ ký ảnh bên trong gói OLE
  for (const [sig, mime] of [['\x89PNG', 'image/png'], ['\xff\xd8\xff', 'image/jpeg'], ['GIF8', 'image/gif']]) {
    const k = bin.indexOf(sig);
    if (k > 0) return { mime, offset: k };
  }
  return null;
}
