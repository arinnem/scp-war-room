/**
 * SCP War Room — Zero-Dependency OOXML (.xlsx) & CSV Reader/Writer for Gantt v4.
 * Runs identically in modern Browsers (DecompressionStream/CompressionStream) and Node 18+ (zlib).
 * Supports the full 5-sheet v4 workbook schema including Summary_Dashboard with live Excel formulas.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.GanttXlsx = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  const MSG_NOT_XLSX = 'File không đọc được: cần file Excel .xlsx hợp lệ (không phải file hỏng hoặc bị khóa).';
  const MSG_LEGACY_XLS = 'Định dạng .xls cũ không được hỗ trợ offline. Vui lòng mở bằng Excel và lưu lại dạng .xlsx.';
  const MSG_EMPTY_DB = 'File Excel không có dữ liệu hợp lệ trong sheet Gantt_Database.';
  const MSG_EMPTY_PUBLIC_DB = 'Sheet P_Gantt_Database không có dữ liệu hợp lệ.';

  const GANTT_HEADERS = [
    'Period', 'WBS', 'Parent', 'Row_Type', 'Task_Name', 'PIC', 'Support_Units',
    'Deliverable', 'Focus_Blocks', 'Compartment', 'Layers_Scope',
    'Start_Day', 'End_Day', 'Duration_Days', 'Start_Date', 'End_Date',
    'Mode', 'Priority', 'Deps', 'Milestone_Label', 'Show_Gate_Line',
    'Alignment_Notes', 'Validation_Warning',
    'CauPhan', 'MaTB', 'TrangThai', 'Pct_HoanThanh', 'MaXN', 'BaoCao_Tuan',
  ];

  const ENC = new TextEncoder();
  const DEC = new TextDecoder('utf-8');

  // Precomputed IEEE 802.3 CRC-32 table
  const CRC_TABLE = (function buildCrcTable() {
    const tbl = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) {
        c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      }
      tbl[n] = c >>> 0;
    }
    return tbl;
  })();

  function crc32(bytes) {
    let c = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) {
      c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    }
    return (c ^ 0xffffffff) >>> 0;
  }

  function getNodeZlib() {
    if (typeof process !== 'undefined' && process.versions && process.versions.node && typeof require === 'function') {
      return require('node:zlib');
    }
    return null;
  }

  async function inflateRaw(data) {
    const zlib = getNodeZlib();
    if (zlib) {
      return new Uint8Array(zlib.inflateRawSync(data));
    }
    if (typeof DecompressionStream !== 'undefined') {
      const stream = new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
      return new Uint8Array(await new Response(stream).arrayBuffer());
    }
    throw new Error('Trình duyệt không hỗ trợ giải nén deflate-raw để đọc file .xlsx.');
  }

  async function deflateRaw(data) {
    const zlib = getNodeZlib();
    if (zlib) {
      return { method: 8, bytes: new Uint8Array(zlib.deflateRawSync(data)) };
    }
    if (typeof CompressionStream !== 'undefined') {
      const stream = new Blob([data]).stream().pipeThrough(new CompressionStream('deflate-raw'));
      return { method: 8, bytes: new Uint8Array(await new Response(stream).arrayBuffer()) };
    }
    // Stored fallback (valid ZIP method 0) when CompressionStream is unavailable
    return { method: 0, bytes: data };
  }

  async function unzipBuffer(arrayBuffer) {
    const ab = arrayBuffer instanceof ArrayBuffer ? arrayBuffer : arrayBuffer.buffer.slice(arrayBuffer.byteOffset, arrayBuffer.byteOffset + arrayBuffer.byteLength);
    const u = new Uint8Array(ab);
    if (u.length >= 8 && u[0] === 0xd0 && u[1] === 0xcf && u[2] === 0x11 && u[3] === 0xe0) {
      throw new Error(MSG_LEGACY_XLS);
    }
    if (u.length < 22) throw new Error(MSG_NOT_XLSX);
    const dv = new DataView(ab);
    if (dv.getUint32(0, true) !== 0x04034b50) throw new Error(MSG_NOT_XLSX);

    let eocd = -1;
    for (let i = u.length - 22; i >= Math.max(0, u.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error(MSG_NOT_XLSX);

    const entryCount = dv.getUint16(eocd + 10, true);
    let ptr = dv.getUint32(eocd + 16, true);
    const entries = Object.create(null);

    for (let k = 0; k < entryCount; k++) {
      if (ptr + 46 > u.length || dv.getUint32(ptr, true) !== 0x02014b50) {
        throw new Error(MSG_NOT_XLSX);
      }
      const method = dv.getUint16(ptr + 10, true);
      const compSize = dv.getUint32(ptr + 20, true);
      const nameLen = dv.getUint16(ptr + 28, true);
      const extraLen = dv.getUint16(ptr + 30, true);
      const commentLen = dv.getUint16(ptr + 32, true);
      const localOffset = dv.getUint32(ptr + 42, true);
      const name = DEC.decode(u.subarray(ptr + 46, ptr + 46 + nameLen));
      ptr += 46 + nameLen + extraLen + commentLen;
      entries[name] = { method, compSize, localOffset };
    }

    async function getBytes(name) {
      const f = entries[name];
      if (!f) return null;
      if (f.localOffset + 30 > u.length || dv.getUint32(f.localOffset, true) !== 0x04034b50) {
        throw new Error(MSG_NOT_XLSX);
      }
      const nl = dv.getUint16(f.localOffset + 26, true);
      const xl = dv.getUint16(f.localOffset + 28, true);
      const start = f.localOffset + 30 + nl + xl;
      const raw = u.subarray(start, start + f.compSize);
      return f.method === 0 ? new Uint8Array(raw) : await inflateRaw(raw);
    }

    async function getText(name) {
      const decoded = await getBytes(name);
      if (!decoded) return null;
      return DEC.decode(decoded).replace(/\r\n?/g, '\n');
    }

    return { entries, getBytes, getText };
  }

  async function unzipRawEntries(arrayBuffer) {
    const z = await unzipBuffer(arrayBuffer);
    const out = Object.create(null);
    const names = Object.keys(z.entries);
    for (let i = 0; i < names.length; i++) {
      out[names[i]] = await z.getBytes(names[i]);
    }
    return out;
  }

  async function zipFiles(fileMap) {
    const names = Object.keys(fileMap);
    const localParts = [];
    const centralParts = [];
    let offset = 0;

    for (let i = 0; i < names.length; i++) {
      const name = names[i];
      const nameBytes = ENC.encode(name);
      const content = fileMap[name];
      const rawBytes = typeof content === 'string' ? ENC.encode(content) : content;
      const crc = crc32(rawBytes);
      const compressed = await deflateRaw(rawBytes);
      const compBytes = compressed.bytes;
      const method = compressed.method;

      // Local file header (30 bytes + name)
      const lh = new Uint8Array(30 + nameBytes.length);
      const ldv = new DataView(lh.buffer);
      ldv.setUint32(0, 0x04034b50, true);
      ldv.setUint16(4, 20, true);          // version needed: 2.0
      ldv.setUint16(6, 0x0800, true);      // UTF-8 filename flag
      ldv.setUint16(8, method, true);
      ldv.setUint16(10, 0, true);          // mod time
      ldv.setUint16(12, 0x5921, true);     // mod date (deterministic)
      ldv.setUint32(14, crc, true);
      ldv.setUint32(18, compBytes.length, true);
      ldv.setUint32(22, rawBytes.length, true);
      ldv.setUint16(26, nameBytes.length, true);
      ldv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);

      localParts.push(lh, compBytes);

      // Central directory header (46 bytes + name)
      const ch = new Uint8Array(46 + nameBytes.length);
      const cdv = new DataView(ch.buffer);
      cdv.setUint32(0, 0x02014b50, true);
      cdv.setUint16(4, 20, true);
      cdv.setUint16(6, 20, true);
      cdv.setUint16(8, 0x0800, true);
      cdv.setUint16(10, method, true);
      cdv.setUint16(12, 0, true);
      cdv.setUint16(14, 0x5921, true);
      cdv.setUint32(16, crc, true);
      cdv.setUint32(20, compBytes.length, true);
      cdv.setUint32(24, rawBytes.length, true);
      cdv.setUint16(28, nameBytes.length, true);
      cdv.setUint16(30, 0, true);
      cdv.setUint16(32, 0, true);
      cdv.setUint16(34, 0, true);
      cdv.setUint16(36, 0, true);
      cdv.setUint32(38, 0, true);
      cdv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);

      offset += lh.length + compBytes.length;
    }

    let cdSize = 0;
    for (let i = 0; i < centralParts.length; i++) cdSize += centralParts[i].length;

    const eocd = new Uint8Array(22);
    const edv = new DataView(eocd.buffer);
    edv.setUint32(0, 0x06054b50, true);
    edv.setUint16(4, 0, true);
    edv.setUint16(6, 0, true);
    edv.setUint16(8, names.length, true);
    edv.setUint16(10, names.length, true);
    edv.setUint32(12, cdSize, true);
    edv.setUint32(16, offset, true);
    edv.setUint16(20, 0, true);

    const totalLen = offset + cdSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    for (let i = 0; i < localParts.length; i++) {
      out.set(localParts[i], pos);
      pos += localParts[i].length;
    }
    for (let i = 0; i < centralParts.length; i++) {
      out.set(centralParts[i], pos);
      pos += centralParts[i].length;
    }
    out.set(eocd, pos);
    return out.buffer;
  }

  function xmlUnescape(str) {
    return String(str).replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, function (_m, code) {
      if (code[0] === '#') {
        const isHex = code[1] === 'x' || code[1] === 'X';
        return String.fromCodePoint(isHex ? parseInt(code.slice(2), 16) : parseInt(code.slice(1), 10));
      }
      const map = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
      return map[code.toLowerCase()] || _m;
    });
  }

  function xmlEscape(str) {
    return String(str == null ? '' : str)
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');
  }

  function getXmlAttr(attrStr, attrName) {
    const escaped = attrName.replace(/[:.]/g, '\\$&');
    const re = new RegExp('(?:^|\\s)' + escaped + '="([^"]*)"');
    const m = re.exec(attrStr);
    return m ? xmlUnescape(m[1]) : null;
  }

  function extractTextRuns(xml) {
    let out = '';
    const cleaned = xml.replace(/<(?:\w+:)?rPh\b[\s\S]*?<\/(?:\w+:)?rPh>/g, '');
    cleaned.replace(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>|<(?:\w+:)?t(?:\s[^>]*)?\/>/g, function (_m, t) {
      if (t) out += xmlUnescape(t);
      return '';
    });
    return out;
  }

  function colLettersToIndex(ref) {
    let idx = 0;
    for (let i = 0; i < ref.length; i++) {
      const code = ref.charCodeAt(i);
      if (code < 65 || code > 90) break;
      idx = idx * 26 + (code - 64);
    }
    return idx - 1;
  }

  function colIndexToLetters(index) {
    let n = index + 1;
    let s = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      s = String.fromCharCode(65 + rem) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  function parsePctStyleSet(stylesXml) {
    const pctStyleIndices = new Set();
    if (!stylesXml) return pctStyleIndices;
    const pctNumFmtIds = new Set([9, 10]);
    stylesXml.replace(/<(?:\w+:)?numFmt\b([^>]*?)\/?>/g, function (_m, attrs) {
      const id = Number(getXmlAttr(attrs, 'numFmtId'));
      const code = String(getXmlAttr(attrs, 'formatCode') || '');
      if (isFinite(id) && code.indexOf('%') >= 0) pctNumFmtIds.add(id);
      return '';
    });
    const xfsMatch = /<(?:\w+:)?cellXfs\b[^>]*>([\s\S]*?)<\/(?:\w+:)?cellXfs>/.exec(stylesXml);
    if (xfsMatch) {
      let idx = 0;
      xfsMatch[1].replace(/<(?:\w+:)?xf\b([^>]*?)(?:\/>|>[\s\S]*?<\/(?:\w+:)?xf>)/g, function (_m, attrs) {
        const numFmtId = Number(getXmlAttr(attrs, 'numFmtId'));
        if (isFinite(numFmtId) && pctNumFmtIds.has(numFmtId)) pctStyleIndices.add(idx);
        idx += 1;
        return '';
      });
    }
    return pctStyleIndices;
  }

  function parseWorksheetXml(xml, sharedStrings, pctStyleIndices) {
    const rows = [];
    const cells = Object.create(null);
    let maxCol = -1;
    const bodyMatch = /<(?:\w+:)?sheetData\b[^>]*>([\s\S]*?)<\/(?:\w+:)?sheetData>/.exec(xml);
    const body = bodyMatch ? bodyMatch[1] : '';

    body.replace(/<(?:\w+:)?row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?row>)/g, function (_m, rowAttrs, rowContent) {
      const rAttr = getXmlAttr(rowAttrs, 'r');
      const ri = rAttr ? Number(rAttr) - 1 : rows.length;
      const rowArr = rows[ri] || (rows[ri] = []);
      let autoCol = 0;
      (rowContent || '').replace(/<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/g, function (_m2, cAttrs, cBody) {
        const ref = getXmlAttr(cAttrs, 'r');
        const ci = ref ? colLettersToIndex(ref) : autoCol;
        autoCol = ci + 1;
        if (ci > maxCol) maxCol = ci;
        const addr = ref || `${colIndexToLetters(ci)}${ri + 1}`;
        const t = getXmlAttr(cAttrs, 't');
        const sAttr = getXmlAttr(cAttrs, 's');
        const isPctFmt = Boolean(sAttr != null && pctStyleIndices && pctStyleIndices.has(Number(sAttr)));
        const inner = cBody || '';
        const fMatch = /<(?:\w+:)?f(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?f>/.exec(inner);
        const f = fMatch ? xmlUnescape(fMatch[1]) : null;
        const vMatch = /<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/.exec(inner);
        let v = null;
        if (t === 'inlineStr') {
          const txt = extractTextRuns(inner);
          v = txt === '' ? null : txt;
        } else if (vMatch) {
          const raw = xmlUnescape(vMatch[1]);
          if (t === 's') {
            v = sharedStrings[Number(raw)] !== undefined ? sharedStrings[Number(raw)] : '';
          } else if (t === 'b') {
            v = raw === '1';
          } else if (t === 'str' || t === 'e' || t === 'd') {
            v = raw;
          } else {
            v = raw === '' ? null : Number(raw);
          }
        }
        const cellObj = { r: addr, v, f, isPctFmt };
        rowArr[ci] = cellObj;
        cells[addr] = cellObj;
        return '';
      });
      return '';
    });

    for (let i = 0; i < rows.length; i++) {
      if (!rows[i]) rows[i] = [];
      for (let c = 0; c <= maxCol; c++) {
        if (rows[i][c] === undefined) rows[i][c] = null;
      }
    }
    return { rows, cells };
  }

  async function readXlsxBuffer(arrayBuffer) {
    const z = await unzipBuffer(arrayBuffer);
    const wbXml = await z.getText('xl/workbook.xml');
    if (!wbXml) throw new Error(MSG_NOT_XLSX);

    const relsXml = (await z.getText('xl/_rels/workbook.xml.rels')) || '';
    const targets = Object.create(null);
    relsXml.replace(/<(?:\w+:)?Relationship\b([^>]*?)\/?>/g, function (_m, attrs) {
      const id = getXmlAttr(attrs, 'Id');
      const target = getXmlAttr(attrs, 'Target');
      if (id && target) targets[id] = target;
      return '';
    });

    const ssXml = await z.getText('xl/sharedStrings.xml');
    const sharedStrings = [];
    if (ssXml) {
      ssXml.replace(/<(?:\w+:)?si\b[^>]*>([\s\S]*?)<\/(?:\w+:)?si>|<(?:\w+:)?si\b[^>]*\/>/g, function (_m, body) {
        sharedStrings.push(body ? extractTextRuns(body) : '');
        return '';
      });
    }

    const stylesXml = await z.getText('xl/styles.xml');
    const pctStyleIndices = parsePctStyleSet(stylesXml);

    const sheetNames = [];
    const sheets = Object.create(null);
    const sheetDefs = [];
    wbXml.replace(/<(?:\w+:)?sheet\b([^>]*?)\/?>/g, function (_m, attrs) {
      const name = getXmlAttr(attrs, 'name');
      const rid = getXmlAttr(attrs, 'r:id') || getXmlAttr(attrs, 'id');
      if (name && rid) sheetDefs.push({ name, rid });
      return '';
    });

    for (let i = 0; i < sheetDefs.length; i++) {
      const def = sheetDefs[i];
      let target = targets[def.rid] || '';
      target = target.replace(/^\/+/, '');
      if (!target.startsWith('xl/')) {
        target = 'xl/' + target.replace(/^\.\//, '');
      }
      const xml = await z.getText(target);
      if (xml != null) {
        sheetNames.push(def.name);
        sheets[def.name] = parseWorksheetXml(xml, sharedStrings, pctStyleIndices);
      }
    }

    return { sheetNames, sheets };
  }

  function sheetToObjects(sheet) {
    if (!sheet || !sheet.rows || sheet.rows.length < 2) return [];
    const headerRow = sheet.rows[0] || [];
    const headers = headerRow.map(function (cell, idx) {
      return cell && cell.v != null ? String(cell.v).trim() : `__col_${idx}`;
    });
    const out = [];
    for (let r = 1; r < sheet.rows.length; r++) {
      const row = sheet.rows[r] || [];
      let hasAny = false;
      const obj = { _rowNum: r + 1, _cells: Object.create(null) };
      for (let c = 0; c < headers.length; c++) {
        const cell = row[c];
        const val = cell ? cell.v : null;
        if (val != null && val !== '') hasAny = true;
        obj[headers[c]] = val == null ? '' : val;
        if (cell) obj._cells[headers[c]] = cell;
      }
      if (hasAny) out.push(obj);
    }
    return out;
  }

  function parseBoolFlag(val) {
    return /^(có|co|yes|true|1)$/i.test(String(val == null ? '' : val).trim());
  }

  function collectDateSamples(cfgRows, gRows, mRows) {
    const samples = [];
    for (let i = 0; i < (cfgRows || []).length; i++) {
      const r = cfgRows[i];
      const k = String(r.Key == null ? '' : r.Key).trim();
      if (k === 'Default_Start_Date' && r.Value !== '' && r.Value != null) {
        samples.push(r.Value);
      } else if (k === 'Holidays' && r.Value !== '' && r.Value != null) {
        String(r.Value).split(/[,;]/).forEach(function (p) { if (p.trim()) samples.push(p.trim()); });
      }
      if (r.Holiday_Date !== '' && r.Holiday_Date != null) {
        samples.push(r.Holiday_Date);
      }
    }
    for (let i = 0; i < (gRows || []).length; i++) {
      const r = gRows[i];
      if (r.Start_Date !== '' && r.Start_Date != null) samples.push(r.Start_Date);
      if (r.End_Date !== '' && r.End_Date != null) samples.push(r.End_Date);
      if (r.Start_Date_Override !== '' && r.Start_Date_Override != null) samples.push(r.Start_Date_Override);
      if (r.End_Date_Override !== '' && r.End_Date_Override != null) samples.push(r.End_Date_Override);
    }
    for (let i = 0; i < (mRows || []).length; i++) {
      const r = mRows[i];
      if (r.Ngay !== '' && r.Ngay != null) samples.push(r.Ngay);
    }
    return samples;
  }

  function parseGanttRows(gRows, config, holidays, core, dateContext) {
    const sheetHasDateFormulas = gRows.some(function (r) {
      const sc = r._cells && r._cells.Start_Date;
      const ec = r._cells && r._cells.End_Date;
      return Boolean((sc && sc.f) || (ec && ec.f));
    });
    const sheetHasRollupFormulas = gRows.some(function (r) {
      const rt = String(r.Row_Type || r.Type || '').trim().toLowerCase();
      if (rt !== 'phase') return false;
      const sc = r._cells && r._cells.Start_Day;
      const ec = r._cells && r._cells.End_Day;
      return Boolean((sc && sc.f) || (ec && ec.f));
    });

    const parsed = [];
    for (let i = 0; i < gRows.length; i++) {
      const r = gRows[i];
      const wbs = String(r.WBS == null ? '' : r.WBS).trim();
      if (!wbs) continue;

      const rawType = String(r.Row_Type || r.Type || 'task').trim().toLowerCase();
      const type = rawType === 'phase' ? 'phase' : 'task';
      const rawStartDay = parseInt(r.Start_Day, 10);
      const rawEndDay = parseInt(r.End_Day, 10);
      const hasStartDay = Number.isFinite(rawStartDay) && rawStartDay >= 1;
      const hasEndDay = Number.isFinite(rawEndDay) && rawEndDay >= 1;

      const preExpectedS = (type !== 'phase' && hasStartDay) ? core.toISODate(core.getWorkingDate(rawStartDay, config, holidays)) : '';
      const preExpectedE = (type !== 'phase' && hasEndDay) ? core.toISODate(core.getWorkingDate(rawEndDay, config, holidays)) : '';

      const sRes = core.resolveDateWithContext(r.Start_Date, preExpectedS, dateContext);
      const eRes = core.resolveDateWithContext(r.End_Date, preExpectedE, dateContext);
      const sDateStr = sRes.iso;
      const eDateStr = eRes.iso;

      let startDay = (!hasStartDay || (type === 'phase' && sRes.swapped))
        ? (sDateStr ? core.calendarDateToWorkingDay(sDateStr, config, holidays) : 1)
        : rawStartDay;
      let endDay = (!hasEndDay || (type === 'phase' && eRes.swapped))
        ? (eDateStr ? core.calendarDateToWorkingDay(eDateStr, config, holidays) : startDay)
        : rawEndDay;
      if (endDay < startDay) endDay = startDay;

      const expectedS = core.toISODate(core.getWorkingDate(startDay, config, holidays));
      const expectedE = core.toISODate(core.getWorkingDate(endDay, config, holidays));
      const sDateCell = r._cells && r._cells.Start_Date;
      const eDateCell = r._cells && r._cells.End_Date;
      const sManualLiteral = Boolean(sheetHasDateFormulas && sDateStr && sDateCell && !sDateCell.f && !sRes.swapped);
      const eManualLiteral = Boolean(sheetHasDateFormulas && eDateStr && eDateCell && !eDateCell.f && !eRes.swapped);

      const explicitStartOv = core.resolveDateWithContext(r.Start_Date_Override, expectedS, dateContext).iso;
      const explicitEndOv = core.resolveDateWithContext(r.End_Date_Override, expectedE, dateContext).iso;
      const startDateOverride = explicitStartOv || ((sDateStr && (sDateStr !== expectedS || sManualLiteral)) ? sDateStr : '');
      const endDateOverride = explicitEndOv || ((eDateStr && (eDateStr !== expectedE || eManualLiteral)) ? eDateStr : '');

      let autoRollup = type === 'phase';
      if (r.Auto_Rollup !== undefined && String(r.Auto_Rollup).trim() !== '') {
        autoRollup = parseBoolFlag(r.Auto_Rollup);
      } else if (type === 'phase') {
        const startCell = r._cells && r._cells.Start_Day;
        const endCell = r._cells && r._cells.End_Day;
        const manualDayOverride = sheetHasRollupFormulas && ((startCell && !startCell.f) || (endCell && !endCell.f));
        if (manualDayOverride || startDateOverride || endDateOverride) {
          autoRollup = false;
        }
      }

      const rawPri = String(r.Priority || 'Trung bình').trim();
      const priority = rawPri === 'Định khung' ? 'Dự kiến' : rawPri;
      const showGateLine = parseBoolFlag(r.Show_Gate_Line);
      const blocks = String(r.Focus_Blocks == null ? '' : r.Focus_Blocks)
        .split(/[,;]/)
        .map(function (s) { return s.trim(); })
        .filter(Boolean);
      const deps = String(r.Deps == null ? '' : r.Deps)
        .split(/[,;]/)
        .map(function (s) { return s.trim(); })
        .filter(Boolean);

      const pctCell = r._cells && r._cells.Pct_HoanThanh;
      const rawPctStr = String(r.Pct_HoanThanh == null ? '' : r.Pct_HoanThanh).trim();
      const hasPctSign = rawPctStr.indexOf('%') >= 0 || Boolean(pctCell && pctCell.isPctFmt);
      let rawPct = rawPctStr !== '' ? Number(rawPctStr.replace('%', '').replace(',', '.')) : 0;
      if (!isFinite(rawPct)) rawPct = 0;
      if (hasPctSign && rawPct > 0 && rawPct <= 1) rawPct = rawPct * 100;
      const pct = Math.max(0, Math.min(100, Math.round(rawPct)));

      const nameStr = String(r.Task_Name || r.Name || '').trim();
      const compartmentStr = String(r.Compartment == null ? '' : r.Compartment).trim();
      const picStr = String(r.PIC == null ? '' : r.PIC).trim();
      const deliverableStr = String(r.Deliverable == null ? '' : r.Deliverable).trim();
      const rawCauPhan = String(r.CauPhan == null ? '' : r.CauPhan).trim();
      const cauPhan = typeof core.inferTaskCauPhan === 'function'
        ? core.inferTaskCauPhan({
          type,
          cauPhan: rawCauPhan,
          compartment: compartmentStr,
          name: nameStr,
          deliverable: deliverableStr,
          pic: picStr,
        })
        : (rawCauPhan || (type === 'phase' ? 'Chung' : 'Số hóa'));

      parsed.push({
        wbs,
        parent: String(r.Parent == null ? '' : r.Parent).trim(),
        type,
        period: String(r.Period || 'Kế hoạch chính').trim(),
        name: nameStr,
        compartment: compartmentStr,
        layers: String(r.Layers_Scope || r.Layers || '').trim(),
        start: startDay,
        end: endDay,
        startDateOverride,
        endDateOverride,
        autoRollup,
        mode: String(r.Mode == null ? '' : r.Mode).trim(),
        priority,
        styleType: priority === 'Dự kiến' ? 'Dự kiến' : 'Chính thức',
        showGateLine,
        deps,
        blocks,
        milestone: String(r.Milestone_Label || r.Milestone || '').trim(),
        pic: picStr,
        support: String(r.Support_Units || r.Support || '').trim(),
        deliverable: deliverableStr,
        notes: String(r.Alignment_Notes || r.Notes || '').trim(),
        cauPhan,
        maTB: String(r.MaTB == null ? '' : r.MaTB).trim(),
        tieuBan: String(r.TieuBan == null ? '' : r.TieuBan).trim(),
        trangThai: String(r.TrangThai == null ? '' : r.TrangThai).trim() || 'Chưa bắt đầu',
        pct,
        quaHan: String(r.QuaHan == null ? '' : r.QuaHan).trim(),
        maXN: String(r.MaXN == null ? '' : r.MaXN).trim(),
        baoCaoTuan: String(r.BaoCao_Tuan == null ? '' : r.BaoCao_Tuan).trim(),
      });
    }
    return parsed;
  }

  function applyConfigRows(cfgRows, config, fallbackHolidays, core, dateContext) {
    const parsedHolidays = [];
    for (let i = 0; i < cfgRows.length; i++) {
      const r = cfgRows[i];
      const k = String(r.Key == null ? '' : r.Key).trim();
      const v = r.Value;
      if (k && v !== '' && v != null) {
        if (k === 'Default_Start_Date') {
          const dNorm = core.resolveDateWithContext(v, '', dateContext).iso;
          if (dNorm) config.Default_Start_Date = dNorm;
        } else if (k === 'Weekend_Code') {
          config.Weekend_Code = Number(v) === core.WEEKEND_SAT_SUN ? core.WEEKEND_SAT_SUN : core.WEEKEND_SUN_ONLY;
        } else if (k === 'Holidays') {
          String(v).split(/[,;]/).forEach(function (part) {
            const dt = core.resolveDateWithContext(part, '', dateContext).iso;
            if (dt) parsedHolidays.push({ date: dt, name: 'Ngày nghỉ lễ' });
          });
        } else if (Object.prototype.hasOwnProperty.call(config, k)) {
          config[k] = String(v).trim();
        }
      }
      const hDate = core.resolveDateWithContext(r.Holiday_Date, '', dateContext).iso;
      if (hDate) {
        parsedHolidays.push({
          date: hDate,
          name: String(r.Holiday_Name || 'Ngày nghỉ lễ').trim(),
        });
      }
    }
    if (!parsedHolidays.length) return fallbackHolidays;
    const byDate = new Map();
    parsedHolidays.forEach(function (h) {
      const prev = byDate.get(h.date);
      if (!prev || (prev.name === 'Ngày nghỉ lễ' && h.name !== 'Ngày nghỉ lễ')) {
        byDate.set(h.date, h);
      }
    });
    return Array.from(byDate.values());
  }

  function parseMeetingsRows(mRows, core, dateContext) {
    return mRows.map(function (r, idx) {
      const ngayNorm = core.resolveDateWithContext(r.Ngay, '', dateContext).iso;
      return {
        id: String(r.MaHop || '').trim() || ('m_imp_' + idx),
        timeLabel: String(r.Time_Label || r.Time || r['Thời gian'] || '').trim(),
        wbsLink: String(r.WBS_Link || r.WBS || '').trim(),
        sessionTitle: String(r.Session_Title || r.Session || r['Nội dung'] || '').trim(),
        pic: String(r.PIC || r.Chair_Note || r.Chair || r['Chủ trì'] || '').trim(),
        supportUnits: String(r.Support_Units || r.Support || r['Phối hợp'] || '').trim(),
        deliverableGoal: String(r.Deliverable_Goal || r.Goal || r['Mục tiêu'] || '').trim(),
        accent: /^(deep|amber)$/i.test(String(r.Accent || '').trim()) ? 'amber' : 'gold',
        maHop: String(r.MaHop == null ? '' : r.MaHop).trim(),
        ngay: ngayNorm || String(r.Ngay == null ? '' : r.Ngay).trim(),
        gioBatDau: String(r.Gio_BatDau == null ? '' : r.Gio_BatDau).trim().slice(0, 5),
        maTB: String(r.MaTB == null ? '' : r.MaTB).trim(),
        tieuBan: String(r.TieuBan == null ? '' : r.TieuBan).trim(),
        loai: String(r.Loai == null ? '' : r.Loai).trim(),
        diaDiem: String(r.DiaDiem == null ? '' : r.DiaDiem).trim(),
      };
    }).filter(function (m) { return Boolean(m.sessionTitle || m.timeLabel); });
  }

  function parseBlocksRows(bRows) {
    return bRows.map(function (r, idx) {
      const rawTone = String(r.Group_Tone || r.Tone || (idx >= 3 ? 'amber' : 'gold')).trim().toLowerCase();
      const normTone = (rawTone === 'deep' || rawTone === 'amber') ? 'amber' : 'gold';
      return {
        Rank: String(r.Rank || `Ưu tiên ${idx + 1}`).trim(),
        Block: String(r.Block || r.Block_Name || '').trim(),
        Owner: String(r.Owner || '').trim(),
        Wave: String(r.Wave || '').trim(),
        Steps: String(r.Steps || '').trim(),
        Layers: String(r.Layers || '').trim(),
        Tone: normTone,
      };
    }).filter(function (b) { return Boolean(b.Block); });
  }

  function inferEarliestStartDate(gRows, core, dateContext) {
    let earliest = '';
    for (let i = 0; i < (gRows || []).length; i++) {
      const r = gRows[i];
      const candidates = [r.Start_Date_Override, r.Start_Date, r.End_Date_Override, r.End_Date];
      for (let j = 0; j < candidates.length; j++) {
        const iso = core.resolveDateWithContext(candidates[j], '', dateContext).iso;
        if (iso && (!earliest || iso < earliest)) earliest = iso;
      }
    }
    return earliest || new Date().toISOString().slice(0, 10);
  }

  async function importWorkbookBuffer(arrayBuffer, core) {
    const book = await readXlsxBuffer(arrayBuffer);
    const base = typeof core.createEmptyData === 'function' ? core.createEmptyData() : core.createDefaultData();
    const config = base.config;
    let holidays = [];
    let meetings = [];
    let blocksRef = [];
    const importWarnings = [];

    const cfgRows = book.sheets['Config_Metadata'] ? sheetToObjects(book.sheets['Config_Metadata']) : [];
    const mRows = book.sheets['Weekly_Meetings'] ? sheetToObjects(book.sheets['Weekly_Meetings']) : [];
    const gSheetName = book.sheets['Gantt_Database'] ? 'Gantt_Database' : book.sheetNames[0];
    const gRows = gSheetName ? sheetToObjects(book.sheets[gSheetName]) : [];

    // Infer date order & unambiguous anchor cluster across ALL date cells in the workbook
    const dateContext = core.inferDateOrderFromSamples(collectDateSamples(cfgRows, gRows, mRows));

    if (book.sheets['Config_Metadata']) {
      holidays = applyConfigRows(cfgRows, config, [], core, dateContext);
    }
    if (!config.Default_Start_Date) {
      config.Default_Start_Date = inferEarliestStartDate(gRows, core, dateContext);
    }
    if (book.sheets['Weekly_Meetings']) {
      meetings = parseMeetingsRows(mRows, core, dateContext);
    }
    if (book.sheets['Prioritized_Blocks_Ref']) {
      blocksRef = parseBlocksRows(sheetToObjects(book.sheets['Prioritized_Blocks_Ref']));
    }

    const items = parseGanttRows(gRows, config, holidays, core, dateContext);
    if (!items.length) {
      throw new Error(MSG_EMPTY_DB);
    }

    return {
      config,
      holidays,
      blocksRef,
      meetings,
      items,
      importWarnings,
      sheetNames: book.sheetNames,
    };
  }

  // ==================== OOXML .xlsx BUILDER (5 SHEETS) ====================

  function buildStylesXml() {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<numFmts count="1">' +
      '<numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>' +
      '</numFmts>' +
      '<fonts count="4">' +
      '<font><sz val="10"/><color rgb="FF1D1D1F"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="10"/><color rgb="FF5C3A1E"/><name val="Calibri"/></font>' +
      '<font><b/><sz val="13"/><color rgb="FF5C3A1E"/><name val="Calibri"/></font>' +
      '</fonts>' +
      '<fills count="4">' +
      '<fill><patternFill patternType="none"/></fill>' +
      '<fill><patternFill patternType="gray125"/></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FF5C3A1E"/><bgColor indexed="64"/></patternFill></fill>' +
      '<fill><patternFill patternType="solid"><fgColor rgb="FFF6E9DA"/><bgColor indexed="64"/></patternFill></fill>' +
      '</fills>' +
      '<borders count="2">' +
      '<border><left/><right/><top/><bottom/><diagonal/></border>' +
      '<border><left style="thin"><color rgb="FFEAE4DC"/></left><right style="thin"><color rgb="FFEAE4DC"/></right><top style="thin"><color rgb="FFEAE4DC"/></top><bottom style="thin"><color rgb="FFEAE4DC"/></bottom><diagonal/></border>' +
      '</borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
      '<cellXfs count="6">' +
      '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>' +
      '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="164" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>' +
      '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="center"/></xf>' +
      '</cellXfs>' +
      '</styleSheet>';
  }

  function renderCellXml(addr, spec) {
    if (spec == null) return '';
    if (typeof spec === 'number' && isFinite(spec)) {
      return `<c r="${addr}" s="0"><v>${spec}</v></c>`;
    }
    if (typeof spec === 'string') {
      return `<c r="${addr}" t="inlineStr" s="0"><is><t xml:space="preserve">${xmlEscape(spec)}</t></is></c>`;
    }
    const style = spec.s != null ? spec.s : 0;
    if (spec.f) {
      const fXml = `<f>${xmlEscape(spec.f)}</f>`;
      if (spec.t === 's') {
        const vXml = spec.v != null ? `<v>${xmlEscape(spec.v)}</v>` : '<v></v>';
        return `<c r="${addr}" t="str" s="${style}">${fXml}${vXml}</c>`;
      }
      const vXml = (spec.v != null && spec.v !== '') ? `<v>${spec.v}</v>` : '';
      return `<c r="${addr}" s="${style}">${fXml}${vXml}</c>`;
    }
    if (spec.t === 'n' && typeof spec.v === 'number' && isFinite(spec.v)) {
      return `<c r="${addr}" s="${style}"><v>${spec.v}</v></c>`;
    }
    return `<c r="${addr}" t="inlineStr" s="${style}"><is><t xml:space="preserve">${xmlEscape(spec.v == null ? '' : String(spec.v))}</t></is></c>`;
  }

  function renderDataValidationsXml(validations) {
    if (!validations || !validations.length) return '';
    const inner = validations.map(function (dv) {
      if (dv.type === 'whole') {
        return `<dataValidation type="whole" operator="between" allowBlank="1" showErrorMessage="1" sqref="${xmlEscape(dv.sqref)}"><formula1>${dv.min}</formula1><formula2>${dv.max}</formula2></dataValidation>`;
      }
      const listCsv = '"' + (dv.values || []).join(',') + '"';
      return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${xmlEscape(dv.sqref)}"><formula1>${xmlEscape(listCsv)}</formula1></dataValidation>`;
    }).join('');
    return `<dataValidations count="${validations.length}">${inner}</dataValidations>`;
  }

  function buildWorksheetXml(rowSpecs, colWidths, freezeTopRow, dataValidations) {
    const colsXml = colWidths && colWidths.length
      ? '<cols>' + colWidths.map(function (w, idx) {
        return `<col min="${idx + 1}" max="${idx + 1}" width="${w}" customWidth="1"/>`;
      }).join('') + '</cols>'
      : '';
    const viewXml = freezeTopRow
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
      : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';

    const rowsXml = [];
    for (let r = 0; r < rowSpecs.length; r++) {
      const rowNum = r + 1;
      const cells = rowSpecs[r];
      if (!cells || !cells.length) continue;
      const cellXmls = [];
      for (let c = 0; c < cells.length; c++) {
        if (cells[c] == null) continue;
        const addr = `${colIndexToLetters(c)}${rowNum}`;
        cellXmls.push(renderCellXml(addr, cells[c]));
      }
      if (cellXmls.length) {
        rowsXml.push(`<row r="${rowNum}">${cellXmls.join('')}</row>`);
      }
    }

    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      viewXml +
      colsXml +
      '<sheetData>' + rowsXml.join('') + '</sheetData>' +
      renderDataValidationsXml(dataValidations) +
      '</worksheet>';
  }

  function buildGanttSheet(data, core, rowWarningsMap) {
    const items = data.items;
    const config = data.config;
    const holidays = data.holidays;
    const rows = [
      GANTT_HEADERS.map(function (h) { return { t: 's', v: h, s: 1 }; }),
    ];

    const rowByWbs = Object.create(null);
    const phaseRowByWbs = Object.create(null);
    const itemByWbs = Object.create(null);
    const childRowsByParent = Object.create(null);
    const childRowsByPhase = Object.create(null);
    const leafRowsByPhase = Object.create(null);
    for (let i = 0; i < items.length; i++) {
      const rowNum = i + 2;
      rowByWbs[items[i].wbs] = rowNum;
      itemByWbs[items[i].wbs] = items[i];
      if (items[i].type === 'phase') {
        phaseRowByWbs[items[i].wbs] = rowNum;
      } else if (items[i].parent) {
        if (!childRowsByParent[items[i].parent]) childRowsByParent[items[i].parent] = [];
        childRowsByParent[items[i].parent].push(rowNum);
      }
    }
    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      if (it.type === 'phase' || !it.parent) continue;
      let cur = it;
      const seen = new Set([it.wbs]);
      while (cur && cur.parent && !seen.has(cur.parent)) {
        seen.add(cur.parent);
        if (phaseRowByWbs[cur.parent]) {
          if (!childRowsByPhase[cur.parent]) childRowsByPhase[cur.parent] = [];
          childRowsByPhase[cur.parent].push(i + 2);
          if (!(childRowsByParent[it.wbs] && childRowsByParent[it.wbs].length)) {
            if (!leafRowsByPhase[cur.parent]) leafRowsByPhase[cur.parent] = [];
            leafRowsByPhase[cur.parent].push(i + 2);
          }
          break;
        }
        cur = itemByWbs[cur.parent];
      }
    }

    for (let i = 0; i < items.length; i++) {
      const it = items[i];
      const r = i + 2;
      const isPhase = it.type === 'phase';
      const baseStyle = isPhase ? 2 : 0;
      const dateStyle = isPhase ? 4 : 3;
      const effS = it.effStart || it.start || 1;
      const effE = it.effEnd || it.end || effS;
      const sIso = it.startDateOverride || core.toISODate(core.getWorkingDate(effS, config, holidays));
      const eIso = it.endDateOverride || core.toISODate(core.getWorkingDate(effE, config, holidays));
      const sSerial = core.isoToExcelSerial(sIso);
      const eSerial = core.isoToExcelSerial(eIso);
      const dur = Math.max(1, effE - effS + 1);
      const warns = (rowWarningsMap && rowWarningsMap.get(it.wbs)) || [];
      const childRows = isPhase ? (childRowsByPhase[it.wbs] || []) : [];
      const directKids = childRowsByParent[it.wbs] || [];
      const progressRows = isPhase ? (leafRowsByPhase[it.wbs] || childRows) : directKids;

      // Start_Day (L) & End_Day (M)
      const startDayOut = (!isPhase && it.startDateOverride && it.start) ? Number(it.start) : effS;
      const endDayOut = (!isPhase && it.endDateOverride && it.end) ? Number(it.end) : effE;
      let startCell = { t: 'n', v: startDayOut, s: baseStyle };
      let endCell = { t: 'n', v: endDayOut, s: baseStyle };
      if (isPhase && it.autoRollup && childRows.length) {
        const rMin = Math.min.apply(null, childRows);
        const rMax = Math.max.apply(null, childRows);
        startCell = { t: 'n', v: effS, f: `MIN(L${rMin}:L${rMax})`, s: baseStyle };
        endCell = { t: 'n', v: effE, f: `MAX(M${rMin}:M${rMax})`, s: baseStyle };
      }

      // Duration_Days (N)
      const durCell = {
        t: 'n',
        v: dur,
        f: `IF(AND(O${r}<>"",P${r}<>""),NETWORKDAYS.INTL(O${r},P${r},Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30),IF(AND(L${r}<>"",M${r}<>""),M${r}-L${r}+1,""))`,
        s: baseStyle,
      };

      // Start_Date (O) & End_Date (P) — numeric Excel date serials (no locale-fragile DATEVALUE)
      let sDateCell = { t: 'n', v: sSerial, s: dateStyle };
      let eDateCell = { t: 'n', v: eSerial, s: dateStyle };
      if (isPhase && it.autoRollup && childRows.length && !it.startDateOverride && !it.endDateOverride) {
        const rMin = Math.min.apply(null, childRows);
        const rMax = Math.max.apply(null, childRows);
        sDateCell = { t: 'n', v: sSerial, f: `IF(COUNT(O${rMin}:O${rMax})>0,MIN(O${rMin}:O${rMax}),"")`, s: dateStyle };
        eDateCell = { t: 'n', v: eSerial, f: `IF(COUNT(P${rMin}:P${rMax})>0,MAX(P${rMin}:P${rMax}),"")`, s: dateStyle };
      } else {
        if (!it.startDateOverride) {
          sDateCell = {
            t: 'n',
            v: sSerial,
            f: `IF(L${r}="","",WORKDAY.INTL(Config_Metadata!$B$4-1,L${r},Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))`,
            s: dateStyle,
          };
        }
        if (!it.endDateOverride) {
          eDateCell = {
            t: 'n',
            v: eSerial,
            f: `IF(M${r}="","",WORKDAY.INTL(Config_Metadata!$B$4-1,M${r},Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))`,
            s: dateStyle,
          };
        }
      }

      // Validation_Warning (W)
      let warnFormula;
      let warnCached;
      if (isPhase && childRows.length) {
        const rMin = Math.min.apply(null, childRows);
        const rMax = Math.max.apply(null, childRows);
        warnFormula = `IF(OR(AND(O${r}<>"",P${r}<>"",O${r}>P${r}),AND(L${r}<>"",M${r}<>"",L${r}>M${r})),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(OR(O${r}<>MIN(O${rMin}:O${rMax}),P${r}<>MAX(P${rMin}:P${rMax})),"⚠ Lệch cha–con: Đã đổi ngày nhóm cha, cần cập nhật ngày việc con","✓ Đồng bộ"))`;
        warnCached = warns.length ? warns.join(' | ') : '✓ Đồng bộ';
      } else {
        const pRow = it.parent ? rowByWbs[it.parent] : null;
        if (pRow) {
          warnFormula = `IF(OR(AND(O${r}<>"",P${r}<>"",O${r}>P${r}),AND(L${r}<>"",M${r}<>"",L${r}>M${r})),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(OR(O${r}<O$${pRow},P${r}>P$${pRow}),"⚠ Vượt khung nhóm cha: Cần đối chiếu ngày cha/con",IF(AND(X${r}<>"Quy trình",X${r}<>"Dữ liệu",X${r}<>"Số hóa"),"⚠ Thiếu Cấu phần (Quy trình/Dữ liệu/Số hóa)",IF(AND(L${r}<>"",M${r}<>"",OR(O${r}<>WORKDAY.INTL(Config_Metadata!$B$4-1,L${r},Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30),P${r}<>WORKDAY.INTL(Config_Metadata!$B$4-1,M${r},Config_Metadata!$B$5,Config_Metadata!$E$2:$E$30))),"ℹ Gõ đè ngày dương lịch (ưu tiên ngày thực tế)","✓ Hợp lệ"))))`;
        } else {
          warnFormula = `IF(OR(AND(O${r}<>"",P${r}<>"",O${r}>P${r}),AND(L${r}<>"",M${r}<>"",L${r}>M${r})),"⚠ Lỗi: Ngày kết thúc < Ngày bắt đầu",IF(AND(X${r}<>"Quy trình",X${r}<>"Dữ liệu",X${r}<>"Số hóa"),"⚠ Thiếu Cấu phần (Quy trình/Dữ liệu/Số hóa)","✓ Hợp lệ"))`;
        }
        warnCached = warns.length ? warns.join(' | ') : (it.startDateOverride || it.endDateOverride ? 'ℹ Gõ đè ngày dương lịch (ưu tiên ngày thực tế)' : '✓ Hợp lệ');
      }

      const pctVal = typeof it.effPct === 'number' && isFinite(it.effPct) ? it.effPct : (typeof it.pct === 'number' && isFinite(it.pct) ? it.pct : 0);
      const statusVal = it.effTrangThai || it.trangThai || 'Chưa bắt đầu';
      let statusCell = { t: 's', v: statusVal, s: baseStyle };
      let pctCell = { t: 'n', v: pctVal, s: baseStyle };
      if (progressRows.length) {
        const refs = progressRows.map(function (cr) { return `AA${cr}`; }).join(',');
        pctCell = { t: 'n', v: pctVal, f: `IFERROR(ROUND(AVERAGE(${refs}),0),0)`, s: baseStyle };
        statusCell = { t: 's', v: statusVal, f: `IF(AA${r}>=100,"Hoàn thành",IF(AA${r}>0,"Đang làm","Chưa bắt đầu"))`, s: baseStyle };
      }

      rows.push([
        { t: 's', v: it.period, s: baseStyle },
        { t: 's', v: it.wbs, s: baseStyle },
        { t: 's', v: it.parent, s: baseStyle },
        { t: 's', v: it.type, s: baseStyle },
        { t: 's', v: it.name, s: baseStyle },
        { t: 's', v: it.pic, s: baseStyle },
        { t: 's', v: it.support, s: baseStyle },
        { t: 's', v: it.deliverable, s: baseStyle },
        { t: 's', v: (it.blocks || []).join(', '), s: baseStyle },
        { t: 's', v: it.compartment, s: baseStyle },
        { t: 's', v: it.layers, s: baseStyle },
        startCell,
        endCell,
        durCell,
        sDateCell,
        eDateCell,
        { t: 's', v: it.mode, s: baseStyle },
        { t: 's', v: it.priority, s: baseStyle },
        { t: 's', v: (it.deps || []).join(', '), s: baseStyle },
        { t: 's', v: it.milestone, s: baseStyle },
        { t: 's', v: it.showGateLine ? 'Có' : 'Không', s: baseStyle },
        { t: 's', v: it.notes, s: baseStyle },
        { t: 's', v: warnCached, f: warnFormula, s: baseStyle },
        { t: 's', v: it.cauPhan || (isPhase ? 'Chung' : ''), s: baseStyle },
        { t: 's', v: it.maTB || '', s: baseStyle },
        statusCell,
        pctCell,
        { t: 's', v: it.maXN || '', s: baseStyle },
        { t: 's', v: it.baoCaoTuan || '', s: baseStyle },
      ]);
    }

    const maxRow = Math.max(500, items.length + 50);
    const validations = [
      { type: 'list', sqref: `D2:D${maxRow}`, values: ['phase', 'task'] },
      { type: 'list', sqref: `R2:R${maxRow}`, values: ['Đường găng', 'Cao', 'Trung bình', 'Dự kiến', 'Đợt'] },
      { type: 'list', sqref: `U2:U${maxRow}`, values: ['Có', 'Không'] },
      { type: 'list', sqref: `X2:X${maxRow}`, values: ['Quy trình', 'Dữ liệu', 'Số hóa'] },
      { type: 'list', sqref: `Z2:Z${maxRow}`, values: ['Chưa bắt đầu', 'Đang làm', 'Hoàn thành', 'Tạm dừng'] },
      { type: 'whole', sqref: `AA2:AA${maxRow}`, min: 0, max: 100 },
      { type: 'list', sqref: `AC2:AC${maxRow}`, values: ['Đã nhận', 'Chưa nhận được thông tin'] },
    ];
    const widths = [20, 8, 8, 9, 40, 24, 30, 36, 30, 22, 20, 10, 10, 11, 13, 13, 18, 13, 14, 34, 12, 42, 26, 14, 10, 16, 12, 14, 22];
    return { xml: buildWorksheetXml(rows, widths, true, validations), phaseRowByWbs };
  }

  function buildMeetingsSheet(meetings) {
    const headers = [
      'Time_Label', 'WBS_Link', 'Session_Title', 'PIC', 'Support_Units', 'Deliverable_Goal', 'Accent',
      'MaHop', 'Ngay', 'Gio_BatDau', 'MaTB', 'Loai', 'DiaDiem',
    ];
    const rows = [headers.map(function (h) { return { t: 's', v: h, s: 1 }; })];
    for (let i = 0; i < meetings.length; i++) {
      const m = meetings[i];
      rows.push([
        { t: 's', v: m.timeLabel || '', s: 0 },
        { t: 's', v: m.wbsLink || '', s: 0 },
        { t: 's', v: m.sessionTitle || '', s: 0 },
        { t: 's', v: m.pic || '', s: 0 },
        { t: 's', v: m.supportUnits || '', s: 0 },
        { t: 's', v: m.deliverableGoal || '', s: 0 },
        { t: 's', v: m.accent || 'gold', s: 0 },
        { t: 's', v: m.maHop || '', s: 0 },
        { t: 's', v: m.ngay || '', s: 0 },
        { t: 's', v: m.gioBatDau || '', s: 0 },
        { t: 's', v: m.maTB || '', s: 0 },
        { t: 's', v: m.loai || '', s: 0 },
        { t: 's', v: m.diaDiem || '', s: 0 },
      ]);
    }
    const maxRow = Math.max(500, meetings.length + 50);
    const validations = [
      { type: 'list', sqref: `G2:G${maxRow}`, values: ['gold', 'amber'] },
      { type: 'list', sqref: `L2:L${maxRow}`, values: ['Họp', 'Làm việc', 'Hạn nộp sản phẩm'] },
    ];
    return buildWorksheetXml(rows, [18, 10, 34, 24, 34, 48, 10, 16, 13, 10, 10, 14, 22], true, validations);
  }

  function buildBlocksSheet(blocksRef) {
    const headers = ['Rank', 'Block', 'Group_Tone', 'Owner', 'Wave', 'Steps', 'Layers'];
    const rows = [headers.map(function (h) { return { t: 's', v: h, s: 1 }; })];
    for (let i = 0; i < blocksRef.length; i++) {
      const b = blocksRef[i];
      const groupTone = (b.Tone === 'amber' || b.Tone === 'deep') ? 'deep' : 'gold';
      rows.push([
        { t: 's', v: b.Rank || '', s: 0 },
        { t: 's', v: b.Block || '', s: 0 },
        { t: 's', v: groupTone, s: 0 },
        { t: 's', v: b.Owner || '', s: 0 },
        { t: 's', v: b.Wave || '', s: 0 },
        { t: 's', v: b.Steps || '', s: 0 },
        { t: 's', v: b.Layers || '', s: 0 },
      ]);
    }
    return buildWorksheetXml(rows, [16, 20, 12, 26, 24, 36, 40], true);
  }

  function buildConfigSheet(config, holidays, core) {
    const startSerial = core.isoToExcelSerial(config.Default_Start_Date);
    const holList = Array.isArray(holidays) ? holidays : [];
    const holCsv = holList.map(function (h) { return h.date; }).filter(Boolean).join(', ');

    const metaRows = [
      ['Project_Title', { t: 's', v: config.Project_Title || '', s: 0 }, 'Tiêu đề chính hiển thị trên thanh đầu trang HTML'],
      ['Project_Subtitle', { t: 's', v: config.Project_Subtitle || '', s: 0 }, 'Mô tả phụ ngay dưới tiêu đề chính'],
      ['Default_Start_Date', startSerial != null ? { t: 'n', v: startSerial, s: 3 } : { t: 's', v: config.Default_Start_Date || '', s: 0 }, 'Ngày làm việc T+1 (YYYY-MM-DD). Đổi ô B4 sẽ dịch toàn bộ lịch ngày trên Excel và HTML'],
      ['Weekend_Code', { t: 'n', v: Number(config.Weekend_Code) === core.WEEKEND_SAT_SUN ? core.WEEKEND_SAT_SUN : core.WEEKEND_SUN_ONLY, s: 0 }, '11 = Chỉ nghỉ Chủ nhật (6 ngày/tuần T2–T7 · mặc định) | 1 = Nghỉ Thứ 7 & Chủ nhật (5 ngày/tuần)'],
      ['Lead_Badge_Label', { t: 's', v: config.Lead_Badge_Label || '', s: 0 }, 'Nhãn thẻ KPI nổi bật bên phải tiêu đề'],
      ['Lead_Badge_Value', { t: 's', v: config.Lead_Badge_Value || '', s: 0 }, 'Giá trị thẻ KPI nổi bật bên phải tiêu đề'],
      ['Weekly_Heading', { t: 's', v: config.Weekly_Heading || '', s: 0 }, 'Tiêu đề khu vực Accordion lịch họp trên HTML'],
      ['Weekly_Summary_Goal', { t: 's', v: config.Weekly_Summary_Goal || '', s: 0 }, 'Dòng mục tiêu tổng kết tuần đặt cạnh tiêu đề Accordion'],
      ['Holidays', { t: 's', v: holCsv, s: 0 }, 'Nhập ngày lễ dạng YYYY-MM-DD (cách nhau dấu phẩy) HOẶC thêm dòng vào bảng Holiday_Date bên phải (E2:E30)'],
    ];

    const rows = [
      [
        { t: 's', v: 'Key', s: 1 },
        { t: 's', v: 'Value', s: 1 },
        { t: 's', v: 'Description', s: 1 },
        null,
        { t: 's', v: 'Holiday_Date', s: 1 },
        { t: 's', v: 'Holiday_Name', s: 1 },
        { t: 's', v: 'Notes', s: 1 },
      ],
    ];

    const totalRows = Math.max(metaRows.length, holList.length);
    for (let i = 0; i < totalRows; i++) {
      const m = metaRows[i];
      const h = holList[i];
      const hSerial = h && h.date ? core.isoToExcelSerial(h.date) : null;
      rows.push([
        m ? { t: 's', v: m[0], s: 0 } : null,
        m ? m[1] : null,
        m ? { t: 's', v: m[2], s: 0 } : null,
        null,
        hSerial != null ? { t: 'n', v: hSerial, s: 3 } : null,
        h ? { t: 's', v: h.name || 'Ngày nghỉ lễ', s: 0 } : null,
        h ? { t: 's', v: i === 0 ? 'Mặc định bỏ qua khi tính ngày làm việc (WORKDAY.INTL & HTML). Có thể thêm vào E3:E30.' : '', s: 0 } : null,
      ]);
    }

    return buildWorksheetXml(rows, [22, 46, 52, 4, 15, 26, 44], true);
  }

  function buildSummarySheet(data, core, rowWarningsMap, phaseRowByWbs) {
    const items = data.items;
    const lastGanttRow = Math.max(60, items.length + 1);
    const lastMeetRow = Math.max(50, data.meetings.length + 1);
    const lastBlockRow = Math.max(50, data.blocksRef.length + 1);

    const phases = items.filter(function (x) { return x.type === 'phase'; });
    const tasks = items.filter(function (x) { return x.type === 'task'; });
    const critCount = items.filter(function (x) { return x.priority === 'Đường găng'; }).length;
    const warnRowsCount = rowWarningsMap ? rowWarningsMap.size : 0;

    const minDay = items.length ? Math.min.apply(null, items.map(function (x) { return x.effStart || 1; })) : 1;
    const maxDay = items.length ? Math.max.apply(null, items.map(function (x) { return x.effEnd || 1; })) : 1;
    const startFmt = core.toISODate(core.getWorkingDate(minDay, data.config, data.holidays));
    const endFmt = core.toISODate(core.getWorkingDate(maxDay, data.config, data.holidays));
    const rangeStr = items.length ? `${startFmt} → ${endFmt}` : 'Chưa có dữ liệu';

    const rows = [
      [{ t: 's', v: 'TỔNG HỢP TIẾN ĐỘ & CẢNH BÁO ĐỒNG BỘ DỰ ÁN SCP', s: 5 }],
      [],
      [
        { t: 's', v: 'Chỉ số tổng hợp', s: 1 },
        { t: 's', v: 'Giá trị', s: 1 },
        { t: 's', v: 'Ghi chú động', s: 1 },
      ],
      [
        { t: 's', v: 'Tổng số Nhóm lớn (Phases)', s: 0 },
        { t: 'n', v: phases.length, f: `COUNTIF(Gantt_Database!D2:D${lastGanttRow},"phase")`, s: 0 },
        { t: 's', v: 'Tự động đếm từ sheet Gantt_Database', s: 0 },
      ],
      [
        { t: 's', v: 'Tổng số Hạng mục con (Tasks)', s: 0 },
        { t: 'n', v: tasks.length, f: `COUNTIF(Gantt_Database!D2:D${lastGanttRow},"task")`, s: 0 },
        { t: 's', v: 'Chuẩn hóa Động từ + Đối tượng, đã tách PIC & Phối hợp', s: 0 },
      ],
      [
        { t: 's', v: 'Số đầu việc Đường găng (★)', s: 0 },
        { t: 'n', v: critCount, f: `COUNTIF(Gantt_Database!R2:R${lastGanttRow},"Đường găng")`, s: 0 },
        { t: 's', v: 'Hạng mục trọng yếu cần ưu tiên kiểm soát', s: 0 },
      ],
      [
        { t: 's', v: 'Số dòng cảnh báo lệch cha–con / ngày', s: 0 },
        { t: 'n', v: warnRowsCount, f: `COUNTIF(Gantt_Database!W2:W${lastGanttRow},"⚠*")`, s: 0 },
        { t: 's', v: 'Bằng 0 là toàn bộ ngày cha–con đang đồng bộ 100%', s: 0 },
      ],
      [
        { t: 's', v: 'Số phiên họp trong Weekly_Meetings', s: 0 },
        { t: 'n', v: data.meetings.length, f: `COUNTA(Weekly_Meetings!C2:C${lastMeetRow})`, s: 0 },
        { t: 's', v: 'Đã tách riêng 2 cột PIC và Support_Units', s: 0 },
      ],
      [
        { t: 's', v: 'Số Block trọng tâm đang theo dõi', s: 0 },
        { t: 'n', v: data.blocksRef.length, f: `COUNTA(Prioritized_Blocks_Ref!B2:B${lastBlockRow})`, s: 0 },
        { t: 's', v: 'Tự động sinh nút lọc trên thanh đầu trang HTML', s: 0 },
      ],
      [
        { t: 's', v: 'Lịch thực tế (Tránh CN & Ngày lễ)', s: 0 },
        {
          t: 's',
          v: rangeStr,
          f: `IF(COUNT(Gantt_Database!O2:O${lastGanttRow})>0,TEXT(MIN(Gantt_Database!O2:O${lastGanttRow}),"yyyy-mm-dd")&" → "&TEXT(MAX(Gantt_Database!P2:P${lastGanttRow}),"yyyy-mm-dd"),"Chưa có dữ liệu")`,
          s: 0,
        },
        { t: 's', v: 'Dựa trên Config_Metadata!B4, B5 & danh sách Holidays E2:E30', s: 0 },
      ],
      [],
      [
        { t: 's', v: 'WBS', s: 1 },
        { t: 's', v: 'Tên Nhóm triển khai', s: 1 },
        { t: 's', v: 'Bắt đầu (T+)', s: 1 },
        { t: 's', v: 'Kết thúc (T+)', s: 1 },
        { t: 's', v: 'Số ngày LV', s: 1 },
        { t: 's', v: 'Trạng thái đồng bộ', s: 1 },
        { t: 's', v: 'Offset', s: 1 },
      ],
    ];

    for (let i = 0; i < phases.length; i++) {
      const p = phases[i];
      const gRow = phaseRowByWbs[p.wbs];
      const sRow = 13 + i;
      const effS = p.effStart || p.start || 1;
      const effE = p.effEnd || p.end || effS;
      const warns = (rowWarningsMap && rowWarningsMap.get(p.wbs)) || [];
      rows.push([
        { t: 's', v: p.wbs, f: `Gantt_Database!B${gRow}`, s: 2 },
        { t: 's', v: p.name, f: `Gantt_Database!E${gRow}`, s: 2 },
        { t: 'n', v: effS, f: `Gantt_Database!L${gRow}`, s: 0 },
        { t: 'n', v: effE, f: `Gantt_Database!M${gRow}`, s: 0 },
        { t: 'n', v: Math.max(1, effE - effS + 1), f: `Gantt_Database!N${gRow}`, s: 0 },
        { t: 's', v: warns.length ? warns.join(' | ') : '✓ Đồng bộ', f: `Gantt_Database!W${gRow}`, s: 0 },
        { t: 'n', v: effS - 1, f: `C${sRow}-1`, s: 0 },
      ]);
    }

    return buildWorksheetXml(rows, [36, 46, 52, 14, 14, 24, 10], false);
  }

  function buildPackageFiles(sheetEntries) {
    const contentTypesOverrides = sheetEntries.map(function (_s, idx) {
      return `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`;
    }).join('');

    const contentTypesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      contentTypesOverrides +
      '</Types>';

    const rootRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
      '</Relationships>';

    const sheetsXml = sheetEntries.map(function (s, idx) {
      return `<sheet name="${xmlEscape(s.name)}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`;
    }).join('');

    const workbookXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      `<sheets>${sheetsXml}</sheets>` +
      '</workbook>';

    const wbRelsList = sheetEntries.map(function (_s, idx) {
      return `<Relationship Id="rId${idx + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`;
    });
    wbRelsList.push(
      `<Relationship Id="rId${sheetEntries.length + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`
    );

    const wbRelsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      wbRelsList.join('') +
      '</Relationships>';

    const files = Object.create(null);
    files['[Content_Types].xml'] = contentTypesXml;
    files['_rels/.rels'] = rootRelsXml;
    files['xl/workbook.xml'] = workbookXml;
    files['xl/_rels/workbook.xml.rels'] = wbRelsXml;
    files['xl/styles.xml'] = buildStylesXml();
    for (let i = 0; i < sheetEntries.length; i++) {
      files[`xl/worksheets/sheet${i + 1}.xml`] = sheetEntries[i].xml;
    }
    return files;
  }

  async function exportWorkbookBuffer(data, core) {
    const computed = core.recomputeScheduleAndValidate(data);
    const ganttBuilt = buildGanttSheet(data, core, computed.rowWarningsMap);
    const meetingsXml = buildMeetingsSheet(data.meetings || []);
    const blocksXml = buildBlocksSheet(data.blocksRef || []);
    const configXml = buildConfigSheet(data.config || {}, data.holidays || [], core);
    const summaryXml = buildSummarySheet(data, core, computed.rowWarningsMap, ganttBuilt.phaseRowByWbs);

    const files = buildPackageFiles([
      { name: 'Gantt_Database', xml: ganttBuilt.xml },
      { name: 'Weekly_Meetings', xml: meetingsXml },
      { name: 'Prioritized_Blocks_Ref', xml: blocksXml },
      { name: 'Config_Metadata', xml: configXml },
      { name: 'Summary_Dashboard', xml: summaryXml },
    ]);

    return zipFiles(files);
  }

  // Minimal multi-sheet OOXML builder for automated tests
  async function buildSimpleXlsxForTest(sheetsObj) {
    const entries = Object.keys(sheetsObj).map(function (name) {
      const aoa = sheetsObj[name];
      const rowSpecs = aoa.map(function (row) {
        return row.map(function (val) {
          if (val == null) return null;
          if (typeof val === 'number') return { t: 'n', v: val, s: 0 };
          return { t: 's', v: String(val), s: 0 };
        });
      });
      return { name, xml: buildWorksheetXml(rowSpecs, [], false) };
    });
    return zipFiles(buildPackageFiles(entries));
  }

  // ==================== CSV EXPORT / IMPORT ====================

  function csvQuote(v) {
    return `"${String(v == null ? '' : v).replace(/"/g, '""')}"`;
  }

  function exportCsvText(data, core) {
    const computed = core.recomputeScheduleAndValidate(data);
    const lines = [GANTT_HEADERS.map(csvQuote).join(',')];
    for (let i = 0; i < data.items.length; i++) {
      const it = data.items[i];
      const effS = it.effStart || it.start || 1;
      const effE = it.effEnd || it.end || effS;
      const warns = (computed.rowWarningsMap.get(it.wbs) || []).join(' | ');
      lines.push([
        it.period, it.wbs, it.parent, it.type, it.name, it.pic, it.support,
        it.deliverable, (it.blocks || []).join(', '), it.compartment, it.layers,
        effS, effE, Math.max(1, effE - effS + 1),
        it.startDateOverride || core.toISODate(core.getWorkingDate(effS, data.config, data.holidays)),
        it.endDateOverride || core.toISODate(core.getWorkingDate(effE, data.config, data.holidays)),
        it.mode, it.priority, (it.deps || []).join(', '), it.milestone,
        it.showGateLine ? 'Có' : 'Không', it.notes, warns,
        it.cauPhan || '', it.maTB || '', it.trangThai || 'Chưa bắt đầu',
        typeof it.pct === 'number' && isFinite(it.pct) ? it.pct : 0, it.maXN || '', it.baoCaoTuan || '',
      ].map(csvQuote).join(','));
    }
    return '\uFEFF' + lines.join('\r\n');
  }

  function parseCsvRows(text) {
    const src = String(text == null ? '' : text).replace(/^\uFEFF/, '');
    const rows = [];
    let row = [];
    let field = '';
    let inQuotes = false;

    for (let i = 0; i < src.length; i++) {
      const ch = src[i];
      if (inQuotes) {
        if (ch === '"') {
          if (src[i + 1] === '"') {
            field += '"';
            i += 1;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else if (ch === '"') {
        inQuotes = true;
      } else if (ch === ',') {
        row.push(field);
        field = '';
      } else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && src[i + 1] === '\n') i += 1;
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
    if (field !== '' || row.length > 0) {
      row.push(field);
      rows.push(row);
    }
    return rows;
  }

  function csvTextToObjects(csvText) {
    const rawRows = parseCsvRows(csvText);
    if (rawRows.length < 2) return [];
    const headers = rawRows[0].map(function (h) { return String(h).trim(); });
    const objs = [];
    for (let i = 1; i < rawRows.length; i++) {
      const r = rawRows[i];
      if (!r.some(function (x) { return String(x).trim() !== ''; })) continue;
      const o = { _rowNum: i + 1, _cells: null };
      for (let c = 0; c < headers.length; c++) {
        o[headers[c]] = r[c] == null ? '' : r[c];
      }
      objs.push(o);
    }
    return objs;
  }

  function csvHasColumn(csvText, colName) {
    const rawRows = parseCsvRows(csvText);
    if (!rawRows.length) return false;
    return rawRows[0].some(function (h) { return String(h).trim() === colName; });
  }

  function importCsvText(csvText, core) {
    const objs = csvTextToObjects(csvText);
    if (!objs.length) throw new Error(MSG_EMPTY_DB);
    const base = typeof core.createEmptyData === 'function' ? core.createEmptyData() : core.createDefaultData();
    const dateContext = core.inferDateOrderFromSamples(collectDateSamples([], objs, []));
    base.config.Default_Start_Date = inferEarliestStartDate(objs, core, dateContext);
    const items = parseGanttRows(objs, base.config, base.holidays, core, dateContext);
    if (!items.length) throw new Error(MSG_EMPTY_DB);
    return {
      config: base.config,
      holidays: base.holidays,
      blocksRef: base.blocksRef,
      meetings: base.meetings,
      items,
      importWarnings: [],
      sheetNames: ['CSV'],
    };
  }

  function importPublicSheetCsvs(csvMap, core, opts) {
    const src = csvMap || {};
    const allowEmpty = Boolean(opts && opts.allowEmpty);
    const base = allowEmpty && typeof core.createEmptyData === 'function'
      ? core.createEmptyData()
      : core.createDefaultData();
    const config = base.config;
    let holidays = base.holidays;
    let blocksRef = base.blocksRef;
    let meetings = base.meetings;
    let updatedAt = '';
    let webAppUrl = '';
    let demo = false;

    if (src.tongQuanCsv) {
      const tqRows = csvTextToObjects(src.tongQuanCsv);
      for (let i = 0; i < tqRows.length; i++) {
        const key = String(tqRows[i]['Khóa'] || tqRows[i].Key || '').trim();
        const val = String(tqRows[i]['Giá trị'] || tqRows[i].Value || '').trim();
        if (key === 'capNhatLuc' && val) updatedAt = val;
        if (key === 'webAppUrl' && val) webAppUrl = val;
        if (key === 'cheDoDemo') demo = val === '1';
      }
    }

    const cfgRows = src.configCsv ? csvTextToObjects(src.configCsv) : [];
    const mRows = src.meetingsCsv ? csvTextToObjects(src.meetingsCsv) : [];
    const gRows = src.ganttCsv ? csvTextToObjects(src.ganttCsv) : [];
    const dateContext = core.inferDateOrderFromSamples(collectDateSamples(cfgRows, gRows, mRows));

    if (cfgRows.length) {
      holidays = applyConfigRows(cfgRows, config, holidays, core, dateContext);
    }
    if (src.blocksCsv) {
      const parsedBlocks = parseBlocksRows(csvTextToObjects(src.blocksCsv));
      if (parsedBlocks.length || allowEmpty) blocksRef = parsedBlocks;
    }
    if (src.meetingsCsv) {
      meetings = parseMeetingsRows(mRows, core, dateContext);
    }

    const hasValidGanttSchema = Boolean(src.ganttCsv && csvHasColumn(src.ganttCsv, 'WBS'));
    const items = parseGanttRows(gRows, config, holidays, core, dateContext);
    if (!items.length) {
      if (!allowEmpty || !hasValidGanttSchema) {
        throw new Error(MSG_EMPTY_PUBLIC_DB);
      }
      return {
        config,
        holidays,
        blocksRef,
        meetings,
        items: [],
        isEmpty: true,
        updatedAt,
        webAppUrl,
        demo,
        importWarnings: [],
        sheetNames: ['P_Gantt_Database', 'P_Weekly_Meetings', 'P_Prioritized_Blocks_Ref', 'P_Config_Metadata'],
      };
    }

    return {
      config,
      holidays,
      blocksRef,
      meetings,
      items,
      isEmpty: false,
      updatedAt,
      webAppUrl,
      demo,
      importWarnings: [],
      sheetNames: ['P_Gantt_Database', 'P_Weekly_Meetings', 'P_Prioritized_Blocks_Ref', 'P_Config_Metadata'],
    };
  }

  return {
    GANTT_HEADERS,
    zipFiles,
    unzipRawEntries,
    readXlsxBuffer,
    importWorkbookBuffer,
    exportWorkbookBuffer,
    exportCsvText,
    importCsvText,
    importPublicSheetCsvs,
    buildSimpleXlsxForTest,
  };
});
