/* PRL Scan v1.0 - Exportador XLSX (molde intacto) y paquete ZIP auxiliar sin dependencias externas */
(function (global) {
  "use strict";

  const textEncoder = new TextEncoder();
  const textDecoder = new TextDecoder("utf-8");

  // --- CRC32 (IEEE 802.3) ---
  const CRC_TABLE = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) {
      c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
    }
    CRC_TABLE[i] = c >>> 0;
  }

  function crc32(bytes) {
    let crc = 0xFFFFFFFF;
    for (let i = 0; i < bytes.length; i++) {
      crc = CRC_TABLE[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
    }
    return (crc ^ 0xFFFFFFFF) >>> 0;
  }

  function dosDateTime(date) {
    const d = date instanceof Date ? date : new Date();
    const year = Math.max(1980, d.getFullYear());
    const dosTime = ((d.getHours() & 0x1F) << 11) | ((d.getMinutes() & 0x3F) << 5) | ((d.getSeconds() >> 1) & 0x1F);
    const dosDate = (((year - 1980) & 0x7F) << 9) | (((d.getMonth() + 1) & 0x0F) << 5) | (d.getDate() & 0x1F);
    return { dosTime, dosDate };
  }

  // --- Deflate / Inflate via Streams API (with safe STORED fallback on compress) ---
  async function readStreamToUint8(stream) {
    const reader = stream.getReader();
    const chunks = [];
    let total = 0;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      chunks.push(value);
      total += value.byteLength;
    }
    const out = new Uint8Array(total);
    let offset = 0;
    for (const chunk of chunks) {
      out.set(chunk, offset);
      offset += chunk.byteLength;
    }
    return out;
  }

  async function inflateRaw(compressedBytes) {
    if (typeof DecompressionStream === "undefined") {
      throw new Error("Tu navegador no soporta DecompressionStream para leer el archivo Excel.");
    }
    const ds = new DecompressionStream("deflate-raw");
    const writer = ds.writable.getWriter();
    writer.write(compressedBytes);
    writer.close();
    return readStreamToUint8(ds.readable);
  }

  async function deflateRaw(rawBytes) {
    if (typeof CompressionStream === "undefined") {
      return null;
    }
    try {
      const cs = new CompressionStream("deflate-raw");
      const writer = cs.writable.getWriter();
      writer.write(rawBytes);
      writer.close();
      return await readStreamToUint8(cs.readable);
    } catch (_) {
      return null;
    }
  }

  // --- Minimal ZIP Reader (preserves untouched entries raw) ---
  function readZip(arrayBuffer) {
    const bytes = new Uint8Array(arrayBuffer);
    const view = new DataView(arrayBuffer);

    // Find End of Central Directory (0x06054b50)
    const minPos = Math.max(0, bytes.length - 65557);
    let eocdPos = -1;
    for (let i = bytes.length - 22; i >= minPos; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos < 0) {
      throw new Error("El archivo plantilla no es un archivo .xlsx/.zip válido.");
    }

    const totalEntries = view.getUint16(eocdPos + 10, true);
    const cdOffset = view.getUint32(eocdPos + 16, true);

    const entries = [];
    let pos = cdOffset;
    for (let idx = 0; idx < totalEntries; idx++) {
      if (view.getUint32(pos, true) !== 0x02014b50) {
        throw new Error("Estructura ZIP corrupta en el directorio central.");
      }
      const flags = view.getUint16(pos + 8, true);
      const method = view.getUint16(pos + 10, true);
      const modTime = view.getUint16(pos + 12, true);
      const modDate = view.getUint16(pos + 14, true);
      const entryCrc = view.getUint32(pos + 16, true);
      const compSize = view.getUint32(pos + 20, true);
      const uncompSize = view.getUint32(pos + 24, true);
      const nameLen = view.getUint16(pos + 28, true);
      const extraLen = view.getUint16(pos + 30, true);
      const commentLen = view.getUint16(pos + 32, true);
      const localOffset = view.getUint32(pos + 42, true);

      const nameBytes = bytes.subarray(pos + 46, pos + 46 + nameLen);
      const name = textDecoder.decode(nameBytes);

      if (view.getUint32(localOffset, true) !== 0x04034b50) {
        throw new Error("Cabecera local ZIP inválida para " + name);
      }
      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;
      const compressedData = bytes.slice(dataStart, dataStart + compSize);

      entries.push({
        name,
        flags,
        method,
        modTime,
        modDate,
        crc: entryCrc,
        compSize,
        uncompSize,
        compressedData,
        modified: false
      });

      pos += 46 + nameLen + extraLen + commentLen;
    }
    return entries;
  }

  async function getEntryText(entry) {
    let raw;
    if (entry.method === 0) {
      raw = entry.compressedData;
    } else if (entry.method === 8) {
      raw = await inflateRaw(entry.compressedData);
    } else {
      throw new Error("Método de compresión ZIP no soportado (" + entry.method + ") en " + entry.name);
    }
    return textDecoder.decode(raw);
  }

  async function setEntryBytes(entry, rawBytes, compress) {
    entry.crc = crc32(rawBytes);
    entry.uncompSize = rawBytes.byteLength;
    entry.flags = 0x0800; // UTF-8 filename flag
    const { dosTime, dosDate } = dosDateTime(new Date());
    entry.modTime = dosTime;
    entry.modDate = dosDate;

    if (compress) {
      const deflated = await deflateRaw(rawBytes);
      if (deflated && deflated.byteLength < rawBytes.byteLength) {
        entry.method = 8;
        entry.compressedData = deflated;
        entry.compSize = deflated.byteLength;
        entry.modified = true;
        return;
      }
    }
    entry.method = 0;
    entry.compressedData = rawBytes;
    entry.compSize = rawBytes.byteLength;
    entry.modified = true;
  }

  // --- Minimal ZIP Writer ---
  function buildZipBlob(entries, mimeType) {
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (const entry of entries) {
      const nameBytes = textEncoder.encode(entry.name);
      const flags = (entry.flags || 0) | 0x0800;

      // Local File Header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true); // version needed 2.0
      lv.setUint16(6, flags, true);
      lv.setUint16(8, entry.method, true);
      lv.setUint16(10, entry.modTime || 0, true);
      lv.setUint16(12, entry.modDate || 0, true);
      lv.setUint32(14, entry.crc >>> 0, true);
      lv.setUint32(18, entry.compSize >>> 0, true);
      lv.setUint32(22, entry.uncompSize >>> 0, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, entry.compressedData);

      // Central Directory Header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true); // version made by
      cv.setUint16(6, 20, true); // version needed
      cv.setUint16(8, flags, true);
      cv.setUint16(10, entry.method, true);
      cv.setUint16(12, entry.modTime || 0, true);
      cv.setUint16(14, entry.modDate || 0, true);
      cv.setUint32(16, entry.crc >>> 0, true);
      cv.setUint32(20, entry.compSize >>> 0, true);
      cv.setUint32(24, entry.uncompSize >>> 0, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset >>> 0, true);
      ch.set(nameBytes, 46);

      centralParts.push(ch);
      offset += lh.byteLength + entry.compressedData.byteLength;
    }

    let cdSize = 0;
    for (const part of centralParts) cdSize += part.byteLength;

    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, cdSize >>> 0, true);
    ev.setUint32(16, offset >>> 0, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], {
      type: mimeType || "application/zip"
    });
  }

  // --- XML Helpers ---
  function escapeXml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;")
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
  }

  const COL_LETTERS = [
    "A", "B", "C", "D", "E", "F", "G", "H", "I",
    "J", "K", "L", "M", "N", "O", "P", "Q", "R"
  ];

  // Resolve target worksheet path for "Carga Exel" (falls back to xl/worksheets/sheet1.xml)
  async function resolveCargaExelPath(entries) {
    try {
      const wbEntry = entries.find(e => e.name === "xl/workbook.xml");
      const relsEntry = entries.find(e => e.name === "xl/_rels/workbook.xml.rels");
      if (!wbEntry || !relsEntry) return "xl/worksheets/sheet1.xml";

      const wbXml = await getEntryText(wbEntry);
      const relsXml = await getEntryText(relsEntry);

      const parser = new DOMParser();
      const wbDoc = parser.parseFromString(wbXml, "application/xml");
      const relsDoc = parser.parseFromString(relsXml, "application/xml");

      const sheets = Array.from(wbDoc.getElementsByTagName("*")).filter(el => el.localName === "sheet");
      const targetSheet =
        sheets.find(s => (s.getAttribute("name") || "").trim().toLowerCase() === "carga exel") ||
        sheets[0];
      if (!targetSheet) return "xl/worksheets/sheet1.xml";

      let rId = null;
      for (const attr of Array.from(targetSheet.attributes)) {
        if (attr.localName === "id") {
          rId = attr.value;
          break;
        }
      }
      if (!rId) return "xl/worksheets/sheet1.xml";

      const rels = Array.from(relsDoc.getElementsByTagName("*")).filter(el => el.localName === "Relationship");
      const rel = rels.find(r => r.getAttribute("Id") === rId);
      if (!rel) return "xl/worksheets/sheet1.xml";

      let target = rel.getAttribute("Target") || "worksheets/sheet1.xml";
      target = target.replace(/^\/+/, "");
      if (!target.startsWith("xl/")) target = "xl/" + target;
      return target;
    } catch (_) {
      return "xl/worksheets/sheet1.xml";
    }
  }

  // Parse existing sharedStrings.xml read-only to reuse plain string indices and get exact count
  function parseSharedStringsInfo(xmlText) {
    const map = new Map();
    let totalCount = 0;
    const parser = new DOMParser();
    const doc = parser.parseFromString(xmlText, "application/xml");
    const sis = Array.from(doc.getElementsByTagName("*")).filter(el => el.localName === "si");
    totalCount = sis.length;
    sis.forEach((si, idx) => {
      // Only reuse simple <si><t>...</t></si> entries (not rich text <r> blocks)
      const children = Array.from(si.children || []);
      if (children.length === 1 && children[0].localName === "t") {
        const text = children[0].textContent || "";
        if (!map.has(text)) map.set(text, idx);
      }
    });
    return { map, nextIndex: totalCount, appendedXml: [] };
  }

  function extractRowStyles(sheetDataInner) {
    // Grab column style indices (s="...") from row 2 if present in the template
    const styles = {};
    const row2Match = sheetDataInner.match(/<row\b[^>]*\br="2"[^>]*>([\s\S]*?)<\/row>/);
    if (!row2Match) return styles;
    const cellRegex = /<c\b([^>]*?)(?:\/>|>[\s\S]*?<\/c>)/g;
    let m;
    while ((m = cellRegex.exec(row2Match[1])) !== null) {
      const attrs = m[1];
      const refM = attrs.match(/\br="([A-Z]+)\d+"/);
      const sM = attrs.match(/\bs="(\d+)"/);
      if (refM && sM) {
        styles[refM[1]] = sM[1];
      }
    }
    return styles;
  }

  /**
   * Injects rows (array of 18-element arrays corresponding to columns A..R)
   * into a TD_EXCEL_MAQUINARIA.xlsx mold while preserving Hoja1, styles, S1, and x14:dataValidations 100% intact.
   */
  async function generateXlsxFromTemplate(templateArrayBuffer, rows) {
    const entries = readZip(templateArrayBuffer);
    const sheetPath = await resolveCargaExelPath(entries);
    const sheetEntry = entries.find(e => e.name === sheetPath);
    if (!sheetEntry) {
      throw new Error("No se encontró la hoja 'Carga Exel' dentro de la plantilla Excel.");
    }

    const ssEntry = entries.find(e => e.name === "xl/sharedStrings.xml");
    let ssXml = null;
    let ssInfo = null;
    if (ssEntry) {
      ssXml = await getEntryText(ssEntry);
      ssInfo = parseSharedStringsInfo(ssXml);
    }

    function getSharedStringIndex(str) {
      if (ssInfo.map.has(str)) return ssInfo.map.get(str);
      const idx = ssInfo.nextIndex++;
      ssInfo.map.set(str, idx);
      ssInfo.appendedXml.push(`<si><t xml:space="preserve">${escapeXml(str)}</t></si>`);
      return idx;
    }

    let sheetXml = await getEntryText(sheetEntry);
    const sdMatch = sheetXml.match(/<sheetData>([\s\S]*?)<\/sheetData>/);
    if (!sdMatch) {
      throw new Error("No se encontró el bloque <sheetData> en la hoja 'Carga Exel'.");
    }

    const sheetDataInner = sdMatch[1];
    const row1Match = sheetDataInner.match(/<row\b[^>]*\br="1"[^>]*>[\s\S]*?<\/row>/);
    if (!row1Match) {
      throw new Error("No se encontró la fila de cabeceras (fila 1) en 'Carga Exel'.");
    }
    const row1Xml = row1Match[0];
    const colStyles = extractRowStyles(sheetDataInner);

    // Build rows starting at Row 2
    const builtRows = [row1Xml];
    const totalDataRows = rows.length;

    for (let i = 0; i < totalDataRows; i++) {
      const rowNum = i + 2;
      const values = rows[i];
      let cellsXml = "";

      for (let c = 0; c < 18; c++) {
        const colLetter = COL_LETTERS[c];
        const coord = colLetter + rowNum;
        const sAttr = colStyles[colLetter] ? ` s="${colStyles[colLetter]}"` : "";
        const rawVal = values[c];
        const strVal = rawVal === null || rawVal === undefined ? "" : String(rawVal).trim();

        if (!strVal) {
          if (sAttr) {
            cellsXml += `<c r="${coord}"${sAttr}/>`;
          }
          continue;
        }

        // Columns I (idx 8) and J (idx 9) are Year numbers if purely numeric (e.g. 2018)
        if ((c === 8 || c === 9) && /^\d{4}$/.test(strVal)) {
          cellsXml += `<c r="${coord}"${sAttr}><v>${strVal}</v></c>`;
        } else if (ssInfo) {
          // Keep exact literal string (note Hoja1!C6 ends with trailing space! Do NOT trim C6!)
          const exactVal = (c === 3) ? String(rawVal) : strVal;
          const idx = getSharedStringIndex(exactVal);
          cellsXml += `<c r="${coord}"${sAttr} t="s"><v>${idx}</v></c>`;
        } else {
          const exactVal = (c === 3) ? String(rawVal) : strVal;
          cellsXml += `<c r="${coord}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${escapeXml(exactVal)}</t></is></c>`;
        }
      }
      builtRows.push(`<row r="${rowNum}" ht="20" customHeight="1">${cellsXml}</row>`);
    }

    // Replace <sheetData>...</sheetData> preserving everything before and after (including x14:dataValidations!)
    const newSheetData = `<sheetData>${builtRows.join("")}</sheetData>`;
    sheetXml = sheetXml.replace(/<sheetData>[\s\S]*?<\/sheetData>/, () => newSheetData);

    // Update <dimension ref="A1:S..."/>
    const lastRow = Math.max(2, totalDataRows + 1);
    sheetXml = sheetXml.replace(/<dimension\s+ref="[^"]*"\s*\/>/, `<dimension ref="A1:S${lastRow}"/>`);

    await setEntryBytes(sheetEntry, textEncoder.encode(sheetXml), true);

    // Update sharedStrings.xml if it existed and new strings were added
    if (ssEntry && ssInfo && ssInfo.appendedXml.length > 0) {
      let updatedSs = ssXml.replace(/<\/sst>\s*$/, () => ssInfo.appendedXml.join("") + "</sst>");
      const newTotal = ssInfo.nextIndex;
      updatedSs = updatedSs.replace(/<sst\b([^>]*)>/, (full, attrs) => {
        let a = attrs;
        if (/\buniqueCount="\d+"/.test(a)) {
          a = a.replace(/\buniqueCount="\d+"/, `uniqueCount="${newTotal}"`);
        } else {
          a += ` uniqueCount="${newTotal}"`;
        }
        if (/\bcount="\d+"/.test(a)) {
          a = a.replace(/\bcount="\d+"/, `count="${newTotal}"`);
        } else {
          a += ` count="${newTotal}"`;
        }
        return `<sst${a}>`;
      });
      await setEntryBytes(ssEntry, textEncoder.encode(updatedSs), true);
    }

    return buildZipBlob(
      entries,
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
  }

  /**
   * Creates a clean downloadable ZIP archive from an array of { name, data (Uint8Array|string), compress? }
   */
  async function createZipArchive(files) {
    const entries = [];
    for (const f of files) {
      const bytes = typeof f.data === "string" ? textEncoder.encode(f.data) : new Uint8Array(f.data);
      const entry = {
        name: f.name,
        flags: 0x0800,
        method: 0,
        modTime: 0,
        modDate: 0,
        crc: 0,
        compSize: 0,
        uncompSize: 0,
        compressedData: bytes
      };
      await setEntryBytes(entry, bytes, f.compress !== false);
      entries.push(entry);
    }
    return buildZipBlob(entries, "application/zip");
  }

  global.PRLXlsxExporter = {
    generateXlsxFromTemplate,
    createZipArchive
  };
})(window);
