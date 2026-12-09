/**
 * MiniZip – Leichtgewichtiger ZIP-Reader & -Writer in reinem Browser-JavaScript.
 * Nutzt die nativen Web-APIs CompressionStream / DecompressionStream ("deflate-raw").
 * Keine externen Bibliotheken, kein Server, 100 % offline.
 */
(function (global) {
  "use strict";

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder("utf-8");

  // CRC32 Lookup Table (IEEE 802.3)
  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  }

  async function runStream(bytes, stream) {
    const writer = stream.writable.getWriter();
    const writePromise = writer.write(bytes).then(() => writer.close());
    const reader = stream.readable.getReader();
    const chunks = [];
    let total = 0;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      chunks.push(value);
      total += value.byteLength;
    }
    await writePromise;
    const out = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      out.set(chunk, offset);
      offset += chunk.byteLength;
    }
    return out;
  }

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("Ihr Browser unterstützt DecompressionStream nicht. Bitte verwenden Sie einen aktuellen Browser (Chrome, Edge, Firefox oder Safari 16.4+).");
    }
    return runStream(bytes, new DecompressionStream("deflate-raw"));
  }

  async function deflateRaw(bytes) {
    if (typeof CompressionStream === "undefined") {
      return null; // Fallback auf STORE (unkomprimiert)
    }
    return runStream(bytes, new CompressionStream("deflate-raw"));
  }

  function findEOCD(view) {
    // End of Central Directory signature: 0x06054b50
    const minOffset = Math.max(0, view.byteLength - 65557);
    for (let pos = view.byteLength - 22; pos >= minOffset; pos--) {
      if (view.getUint32(pos, true) === 0x06054b50) {
        const commentLen = view.getUint16(pos + 20, true);
        if (pos + 22 + commentLen === view.byteLength) {
          return pos;
        }
      }
    }
    return -1;
  }

  /**
   * Liest ein ZIP-Archiv (ArrayBuffer oder Uint8Array) über das Central Directory.
   * Gibt { files: Map<string, Uint8Array>, order: string[] } zurück.
   */
  async function readZip(input) {
    const buf = input instanceof Uint8Array ? input : new Uint8Array(input);
    const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);

    const eocdPos = findEOCD(view);
    if (eocdPos < 0) {
      throw new Error("Die Datei ist kein gültiges .docx-Dokument (ZIP-Struktur nicht gefunden).");
    }

    const totalEntries = view.getUint16(eocdPos + 10, true);
    const cdSize = view.getUint32(eocdPos + 12, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);

    if (cdOffset + cdSize > buf.byteLength) {
      throw new Error("Beschädigtes ZIP-Archiv (Central Directory außerhalb der Dateigrenzen).");
    }

    const files = new Map();
    const order = [];
    let pos = cdOffset;

    for (let i = 0; i < totalEntries; i++) {
      if (pos + 46 > buf.byteLength || view.getUint32(pos, true) !== 0x02014b50) {
        throw new Error("Beschädigter Central-Directory-Eintrag im .docx-Archiv.");
      }

      const method = view.getUint16(pos + 10, true);
      const compressedSize = view.getUint32(pos + 20, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const localHeaderOffset = view.getUint32(pos + 42, true);

      const nameBytes = buf.subarray(pos + 46, pos + 46 + nameLen);
      const name = textDecoder.decode(nameBytes);
      pos += 46 + nameLen + extraLen + commentLen;

      // Skip directory entries
      if (name.endsWith("/")) {
        continue;
      }

      if (localHeaderOffset + 30 > buf.byteLength || view.getUint32(localHeaderOffset, true) !== 0x04034b50) {
        throw new Error(`Ungültiger Local Header für Eintrag „${name}“.`);
      }

      const lhNameLen = view.getUint16(localHeaderOffset + 26, true);
      const lhExtraLen = view.getUint16(localHeaderOffset + 28, true);
      const dataStart = localHeaderOffset + 30 + lhNameLen + lhExtraLen;
      const compData = buf.subarray(dataStart, dataStart + compressedSize);

      let rawBytes;
      if (method === 0) {
        rawBytes = new Uint8Array(compData);
      } else if (method === 8) {
        rawBytes = await inflateRaw(compData);
      } else {
        throw new Error(`Nicht unterstützte ZIP-Kompressionsmethode (${method}) in „${name}“.`);
      }

      files.set(name, rawBytes);
      order.push(name);
    }

    return { files, order };
  }

  function dosDateTime(date = new Date()) {
    const year = Math.max(1980, date.getFullYear());
    const dosTime =
      ((date.getHours() & 0x1f) << 11) |
      ((date.getMinutes() & 0x3f) << 5) |
      ((date.getSeconds() >> 1) & 0x1f);
    const dosDate =
      (((year - 1980) & 0x7f) << 9) |
      (((date.getMonth() + 1) & 0x0f) << 5) |
      (date.getDate() & 0x1f);
    return { dosTime, dosDate };
  }

  /**
   * Schreibt { files: Map<string, Uint8Array>, order?: string[] } als gültige ZIP-Datei (Uint8Array).
   */
  async function writeZip(files, order) {
    const names = [];
    const seen = new Set();
    if (Array.isArray(order)) {
      for (const n of order) {
        if (files.has(n) && !seen.has(n)) {
          names.push(n);
          seen.add(n);
        }
      }
    }
    for (const n of files.keys()) {
      if (!seen.has(n)) {
        names.push(n);
        seen.add(n);
      }
    }

    const { dosTime, dosDate } = dosDateTime();
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const name of names) {
      const raw = files.get(name);
      const nameBytes = textEncoder.encode(name);
      const crc = crc32(raw);

      // Already-compressed media formats don't benefit from deflate
      const isAlreadyCompressed = /\.(jpe?g|png|gif|webp|mp4|mp3|zip)$/i.test(name);
      let compData = raw;
      let method = 0;

      if (!isAlreadyCompressed && raw.byteLength > 64) {
        const deflated = await deflateRaw(raw);
        if (deflated && deflated.byteLength < raw.byteLength) {
          compData = deflated;
          method = 8;
        }
      }

      // Local File Header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lhView = new DataView(lh.buffer);
      lhView.setUint32(0, 0x04034b50, true);
      lhView.setUint16(4, 20, true);          // version needed: 2.0
      lhView.setUint16(6, 0x0800, true);      // UTF-8 filename flag
      lhView.setUint16(8, method, true);
      lhView.setUint16(10, dosTime, true);
      lhView.setUint16(12, dosDate, true);
      lhView.setUint32(14, crc, true);
      lhView.setUint32(18, compData.byteLength, true);
      lhView.setUint32(22, raw.byteLength, true);
      lhView.setUint16(26, nameBytes.length, true);
      lhView.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, compData);

      // Central Directory Header (46 bytes + name)
      const cd = new Uint8Array(46 + nameBytes.length);
      const cdView = new DataView(cd.buffer);
      cdView.setUint32(0, 0x02014b50, true);
      cdView.setUint16(4, 20, true);          // version made by
      cdView.setUint16(6, 20, true);          // version needed
      cdView.setUint16(8, 0x0800, true);      // UTF-8 flag
      cdView.setUint16(10, method, true);
      cdView.setUint16(12, dosTime, true);
      cdView.setUint16(14, dosDate, true);
      cdView.setUint32(16, crc, true);
      cdView.setUint32(20, compData.byteLength, true);
      cdView.setUint32(24, raw.byteLength, true);
      cdView.setUint16(28, nameBytes.length, true);
      cdView.setUint16(30, 0, true);          // extra len
      cdView.setUint16(32, 0, true);          // comment len
      cdView.setUint16(34, 0, true);          // disk start
      cdView.setUint16(36, 0, true);          // internal attrs
      cdView.setUint32(38, 0, true);          // external attrs
      cdView.setUint32(42, offset, true);     // local header offset
      cd.set(nameBytes, 46);

      centralParts.push(cd);
      offset += lh.byteLength + compData.byteLength;
    }

    const cdOffset = offset;
    let cdSize = 0;
    for (const part of centralParts) cdSize += part.byteLength;

    // End of Central Directory (22 bytes)
    const eocd = new Uint8Array(22);
    const eocdView = new DataView(eocd.buffer);
    eocdView.setUint32(0, 0x06054b50, true);
    eocdView.setUint16(4, 0, true);
    eocdView.setUint16(6, 0, true);
    eocdView.setUint16(8, names.length, true);
    eocdView.setUint16(10, names.length, true);
    eocdView.setUint32(12, cdSize, true);
    eocdView.setUint32(16, cdOffset, true);
    eocdView.setUint16(20, 0, true);

    const totalLen = cdOffset + cdSize + eocd.byteLength;
    const out = new Uint8Array(totalLen);
    let writePos = 0;
    for (const p of localParts) {
      out.set(p, writePos);
      writePos += p.byteLength;
    }
    for (const p of centralParts) {
      out.set(p, writePos);
      writePos += p.byteLength;
    }
    out.set(eocd, writePos);
    return out;
  }

  global.MiniZip = {
    readZip,
    writeZip,
    crc32,
  };
})(typeof window !== "undefined" ? window : globalThis);
