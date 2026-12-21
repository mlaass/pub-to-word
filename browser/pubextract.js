/* PubToWord: read the text and pictures out of a Publisher .pub file, in the browser.
   MIT License, (c) 2026 Top Focus LLC. Nothing is uploaded. Reads the OLE compound file, the Quill text stream (Quill/QuillSub/CONTENTS,
   chunk "TEXT", UTF-16LE) and the Escher picture store (Escher/EscherDelayStm, bitmap BLIPs). */
(function (root) {
  "use strict";
  var SIG = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1];
  var END = 0xfffffffe, FREE = 0xffffffff;

  function readCFB(buf) {
    var u8 = new Uint8Array(buf), dv = new DataView(buf);
    for (var i = 0; i < 8; i++) if (u8[i] !== SIG[i]) throw new Error("not-ole");
    var secSize = 1 << dv.getUint16(0x1e, true), miniSize = 1 << dv.getUint16(0x20, true);
    var nFat = dv.getUint32(0x2c, true), dirStart = dv.getUint32(0x30, true);
    var cutoff = dv.getUint32(0x38, true), miniFatStart = dv.getUint32(0x3c, true);
    var difatStart = dv.getUint32(0x44, true);
    function off(s) { return (s + 1) * secSize; }
    // FAT sector list from the header DIFAT plus DIFAT sectors
    var fatSecs = [];
    for (i = 0; i < 109 && fatSecs.length < nFat; i++) fatSecs.push(dv.getUint32(0x4c + 4 * i, true));
    var d = difatStart, guard = 0;
    while (d !== END && d !== FREE && fatSecs.length < nFat && guard++ < 100000) {
      for (i = 0; i < secSize / 4 - 1 && fatSecs.length < nFat; i++) fatSecs.push(dv.getUint32(off(d) + 4 * i, true));
      d = dv.getUint32(off(d) + secSize - 4, true);
    }
    var fat = [];
    fatSecs.forEach(function (s) {
      var o = off(s);
      if (o + secSize > u8.length) return;
      for (var j = 0; j < secSize / 4; j++) fat.push(dv.getUint32(o + 4 * j, true));
    });
    function chain(start, table) {
      var out = [], s = start, n = 0;
      while (s !== END && s !== FREE && s < table.length && n++ < 1e6) { out.push(s); s = table[s]; }
      return out;
    }
    function readBig(start, size) {
      var secs = chain(start, fat), out = new Uint8Array(secs.length * secSize);
      secs.forEach(function (s, k) { out.set(u8.subarray(off(s), Math.min(off(s) + secSize, u8.length)), k * secSize); });
      return size == null ? out : out.subarray(0, size);
    }
    var dir = readBig(dirStart), entries = [];
    var ddv = new DataView(dir.buffer, dir.byteOffset, dir.byteLength);
    for (var e = 0; e + 128 <= dir.length; e += 128) {
      var nl = ddv.getUint16(e + 0x40, true), name = "";
      for (i = 0; i + 2 < nl; i += 2) name += String.fromCharCode(ddv.getUint16(e + i, true));
      entries.push({ name: name, type: dir[e + 0x42], left: ddv.getUint32(e + 0x44, true), right: ddv.getUint32(e + 0x48, true),
        child: ddv.getUint32(e + 0x4c, true), start: ddv.getUint32(e + 0x74, true), size: ddv.getUint32(e + 0x78, true) });
    }
    var rootE = entries[0], miniStream = readBig(rootE.start, rootE.size);
    var miniFat = [];
    if (miniFatStart !== END) {
      var mf = readBig(miniFatStart), mdv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength);
      for (i = 0; i + 4 <= mf.length; i += 4) miniFat.push(mdv.getUint32(i, true));
    }
    function readStream(en) {
      if (en.size < cutoff) {
        var secs = chain(en.start, miniFat), out = new Uint8Array(secs.length * miniSize);
        secs.forEach(function (s, k) { out.set(miniStream.subarray(s * miniSize, (s + 1) * miniSize), k * miniSize); });
        return out.subarray(0, en.size);
      }
      return readBig(en.start, en.size);
    }
    var paths = {};
    function walk(id, prefix, depth) {
      if (id === FREE || id >= entries.length || depth > 64) return;
      var en = entries[id];
      walk(en.left, prefix, depth + 1);
      var p = prefix ? prefix + "/" + en.name : en.name;
      if (en.type === 2) paths[p] = en;
      if (en.type === 1) walk(en.child, p, depth + 1);
      walk(en.right, prefix, depth + 1);
    }
    walk(rootE.child, "", 0);
    return { paths: paths, read: function (p) { return paths[p] ? readStream(paths[p]) : null; } };
  }

  function quillText(bytes) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    if (String.fromCharCode.apply(null, bytes.subarray(0, 8)) !== "CHNKINK ") return null;
    var n = dv.getUint16(0x1a, true), parts = [];
    for (var k = 0; k < n; k++) {
      var e = 0x20 + k * 0x18;
      if (e + 0x18 > bytes.length) break;
      var name = String.fromCharCode.apply(null, bytes.subarray(e + 2, e + 6));
      if (name !== "TEXT") continue;
      var o = dv.getUint32(e + 0x10, true), len = dv.getUint32(e + 0x14, true), s = "";
      for (var i = o; i + 1 < Math.min(o + len, bytes.length); i += 2) s += String.fromCharCode(dv.getUint16(i, true));
      parts.push(s);
    }
    if (!parts.length) return null;
    return parts.join("\r")
      .replace(/\r\n?/g, "\n").replace(/\x0b/g, "\n")
      .replace(/[\x00-\x08\x0c\x0e-\x1f]/g, "")
      .replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();
  }

  var BITMAP = { 0xf01d: "jpg", 0xf01e: "png", 0xf02a: "jpg", 0xf01f: "dib", 0xf029: "tif" };
  var META = { 0xf01a: "emf", 0xf01b: "wmf", 0xf01c: "pict" };
  function sniff(b) {
    if (b[0] === 0x89 && b[1] === 0x50) return { ext: "png", mime: "image/png" };
    if (b[0] === 0xff && b[1] === 0xd8) return { ext: "jpg", mime: "image/jpeg" };
    if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46) return { ext: "gif", mime: "image/gif" };
    return null;
  }
  function escherPictures(bytes) {
    var dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), p = 0, pics = [], vector = 0;
    while (p + 8 <= bytes.length) {
      var verInst = dv.getUint16(p, true), type = dv.getUint16(p + 2, true), len = dv.getUint32(p + 4, true);
      if (len > bytes.length - p - 8) break;
      var inst = verInst >> 4, uids = 16 * (1 + (inst & 1));
      if (BITMAP[type]) {
        var b = bytes.subarray(p + 8 + uids + 1, p + 8 + len), kind = sniff(b);
        if (kind) pics.push({ ext: kind.ext, mime: kind.mime, data: b });
      } else if (META[type]) vector++;
      p += 8 + len;
    }
    return { pictures: pics, vector: vector };
  }

  function extract(buf) {
    var cfb;
    try { cfb = readCFB(buf); } catch (e) { return { error: "not-pub" }; }
    var q = cfb.read("Quill/QuillSub/CONTENTS");
    if (!cfb.paths["Contents"] && !q) return { error: "not-pub" };
    var text = q ? quillText(q) : null;
    var esc = cfb.read("Escher/EscherDelayStm");
    var pics = esc ? escherPictures(esc) : { pictures: [], vector: 0 };
    return { text: text, pictures: pics.pictures, vector: pics.vector, oldFormat: !q };
  }

  var api = { extract: extract };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.PubExtract = api;
})(this);
