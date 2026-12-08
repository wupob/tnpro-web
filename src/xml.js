// Tiện ích XML dùng chung (chạy được cả trong trình duyệt lẫn Node khi gán DOMParser/XMLSerializer toàn cục)
export const NS = {
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  m: 'http://schemas.openxmlformats.org/officeDocument/2006/math',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  v: 'urn:schemas-microsoft-com:vml',
  pkg: 'http://schemas.microsoft.com/office/2006/xmlPackage',
  rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
};

export function esc(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    // Ký tự điều khiển không hợp lệ trong XML 1.0
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '');
}

export function parseXml(str) {
  return new DOMParser().parseFromString(str, 'application/xml');
}

export function serialize(node) {
  return new XMLSerializer().serializeToString(node);
}

export function children(el, ns, local) {
  const out = [];
  for (let c = el.firstChild; c; c = c.nextSibling) {
    if (c.nodeType !== 1) continue;
    if (ns && c.namespaceURI !== ns) continue;
    if (local && c.localName !== local) continue;
    out.push(c);
  }
  return out;
}

export function child(el, ns, local) {
  for (let c = el.firstChild; c; c = c.nextSibling) {
    if (c.nodeType === 1 && c.namespaceURI === ns && c.localName === local) return c;
  }
  return null;
}

export function descendants(el, ns, local) {
  const out = [];
  const walk = (n) => {
    for (let c = n.firstChild; c; c = c.nextSibling) {
      if (c.nodeType !== 1) continue;
      if (c.namespaceURI === ns && c.localName === local) out.push(c);
      walk(c);
    }
  };
  walk(el);
  return out;
}

export function attr(el, ns, local) {
  if (!el) return null;
  const v = el.getAttributeNS(ns, local);
  return v === '' && !el.hasAttributeNS(ns, local) ? null : v;
}
