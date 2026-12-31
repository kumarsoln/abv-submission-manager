(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ABVXlsxReader = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function base64ToUint8Array(base64) {
    var clean = String(base64 || '').replace(/^data:[^;]+;base64,/, '').replace(/\s+/g, '');
    if (typeof atob === 'function') {
      var bin = atob(clean);
      var bytes = new Uint8Array(bin.length);
      for (var i = 0; i < bin.length; i++) {
        bytes[i] = bin.charCodeAt(i);
      }
      return bytes;
    }
    var chars = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
    var lookup = new Uint8Array(256);
    for (var j = 0; j < chars.length; j++) lookup[chars.charCodeAt(j)] = j;
    var len = clean.length;
    var pad = clean.endsWith('==') ? 2 : clean.endsWith('=') ? 1 : 0;
    var out = new Uint8Array((len * 3) / 4 - pad);
    var p = 0;
    for (var k = 0; k < len; k += 4) {
      var e1 = lookup[clean.charCodeAt(k)];
      var e2 = lookup[clean.charCodeAt(k + 1)];
      var e3 = lookup[clean.charCodeAt(k + 2)];
      var e4 = lookup[clean.charCodeAt(k + 3)];
      out[p++] = (e1 << 2) | (e2 >> 4);
      if (p < out.length) out[p++] = ((e2 & 15) << 4) | (e3 >> 2);
      if (p < out.length) out[p++] = ((e3 & 3) << 6) | e4;
    }
    return out;
  }

  function decodeUtf8(bytes) {
    if (typeof TextDecoder !== 'undefined') {
      return new TextDecoder('utf-8').decode(bytes);
    }
    var out = '';
    var i = 0;
    while (i < bytes.length) {
      var c = bytes[i++];
      if (c < 128) {
        out += String.fromCharCode(c);
      } else if (c > 191 && c < 224) {
        var c2 = bytes[i++];
        out += String.fromCharCode(((c & 31) << 6) | (c2 & 63));
      } else if (c > 239 && c < 365) {
        var c2b = bytes[i++];
        var c3b = bytes[i++];
        var c4b = bytes[i++];
        var u = (((c & 7) << 18) | ((c2b & 63) << 12) | ((c3b & 63) << 6) | (c4b & 63)) - 0x10000;
        out += String.fromCharCode(0xD800 + (u >> 10), 0xDC00 + (u & 1023));
      } else {
        var c2c = bytes[i++];
        var c3c = bytes[i++];
        out += String.fromCharCode(((c & 15) << 12) | ((c2c & 63) << 6) | (c3c & 63));
      }
    }
    return out;
  }

  // --- Pure-JS RFC 1951 Inflate (for XLSX ZIP entries) ---
  var LENS = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
  var LEXT = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
  var DISTS = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577];
  var DEXT = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
  var CL_ORDER = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];

  function buildHuffman(lengths, maxSym) {
    var blCount = new Int32Array(16);
    var i;
    for (i = 0; i < maxSym; i++) {
      if (lengths[i] > 0) blCount[lengths[i]]++;
    }
    var nextCode = new Int32Array(16);
    var code = 0;
    for (var bits = 1; bits <= 15; bits++) {
      code = (code + blCount[bits - 1]) << 1;
      nextCode[bits] = code;
    }
    var table = {};
    for (var n = 0; n < maxSym; n++) {
      var len = lengths[n];
      if (len !== 0) {
        var c = nextCode[len]++;
        // Reverse bits for LSB-first reading
        var rev = 0;
        for (var b = 0; b < len; b++) {
          rev = (rev << 1) | ((c >> b) & 1);
        }
        table[(len << 16) | rev] = n;
      }
    }
    return table;
  }

  var FIXED_LIT_TABLE = (function () {
    var lens = new Uint8Array(288);
    var i;
    for (i = 0; i <= 143; i++) lens[i] = 8;
    for (i = 144; i <= 255; i++) lens[i] = 9;
    for (i = 256; i <= 279; i++) lens[i] = 7;
    for (i = 280; i <= 287; i++) lens[i] = 8;
    return buildHuffman(lens, 288);
  })();

  var FIXED_DIST_TABLE = (function () {
    var lens = new Uint8Array(32);
    for (var i = 0; i < 32; i++) lens[i] = 5;
    return buildHuffman(lens, 32);
  })();

  function inflateRaw(data) {
    var pos = 0;
    var bitBuf = 0;
    var bitCnt = 0;
    var out = [];

    function needBits(n) {
      while (bitCnt < n) {
        if (pos >= data.length) throw new Error('Unexpected end of deflate stream');
        bitBuf |= data[pos++] << bitCnt;
        bitCnt += 8;
      }
    }

    function readBits(n) {
      if (n === 0) return 0;
      needBits(n);
      var v = bitBuf & ((1 << n) - 1);
      bitBuf >>>= n;
      bitCnt -= n;
      return v;
    }

    function decodeSym(table) {
      var code = 0;
      for (var len = 1; len <= 15; len++) {
        needBits(1);
        code |= (bitBuf & 1) << (len - 1);
        bitBuf >>>= 1;
        bitCnt--;
        var sym = table[(len << 16) | code];
        if (sym !== undefined) return sym;
      }
      throw new Error('Invalid Huffman code');
    }

    var bfinal = 0;
    while (!bfinal) {
      bfinal = readBits(1);
      var btype = readBits(2);
      if (btype === 0) {
        bitBuf = 0;
        bitCnt = 0;
        var len = data[pos] | (data[pos + 1] << 8);
        pos += 4; // skip len & nlen
        for (var i = 0; i < len; i++) {
          out.push(data[pos++]);
        }
      } else if (btype === 1 || btype === 2) {
        var litTable, distTable;
        if (btype === 1) {
          litTable = FIXED_LIT_TABLE;
          distTable = FIXED_DIST_TABLE;
        } else {
          var hlit = readBits(5) + 257;
          var hdist = readBits(5) + 1;
          var hclen = readBits(4) + 4;
          var clLens = new Uint8Array(19);
          for (var c = 0; c < hclen; c++) {
            clLens[CL_ORDER[c]] = readBits(3);
          }
          var clTable = buildHuffman(clLens, 19);
          var total = hlit + hdist;
          var allLens = new Uint8Array(total);
          var idx = 0;
          while (idx < total) {
            var s = decodeSym(clTable);
            if (s < 16) {
              allLens[idx++] = s;
            } else {
              var rep = 0, val = 0;
              if (s === 16) {
                rep = 3 + readBits(2);
                val = idx > 0 ? allLens[idx - 1] : 0;
              } else if (s === 17) {
                rep = 3 + readBits(3);
                val = 0;
              } else {
                rep = 11 + readBits(7);
                val = 0;
              }
              while (rep-- > 0 && idx < total) {
                allLens[idx++] = val;
              }
            }
          }
          litTable = buildHuffman(allLens.subarray(0, hlit), hlit);
          distTable = buildHuffman(allLens.subarray(hlit), hdist);
        }

        while (true) {
          var sym = decodeSym(litTable);
          if (sym < 256) {
            out.push(sym);
          } else if (sym === 256) {
            break;
          } else {
            var li = sym - 257;
            var matchLen = LENS[li] + readBits(LEXT[li]);
            var di = decodeSym(distTable);
            var dist = DISTS[di] + readBits(DEXT[di]);
            var start = out.length - dist;
            for (var m = 0; m < matchLen; m++) {
              out.push(out[start + m]);
            }
          }
        }
      } else {
        throw new Error('Invalid deflate block type');
      }
    }
    return new Uint8Array(out);
  }

  function readUint16LE(b, o) {
    return b[o] | (b[o + 1] << 8);
  }

  function readUint32LE(b, o) {
    return (b[o] | (b[o + 1] << 8) | (b[o + 2] << 16) | (b[o + 3] << 24)) >>> 0;
  }

  function unzipEntries(bytes) {
    // Find End of Central Directory (0x06054b50)
    var eocd = -1;
    var minOffset = Math.max(0, bytes.length - 65558);
    for (var i = bytes.length - 22; i >= minOffset; i--) {
      if (bytes[i] === 0x50 && bytes[i + 1] === 0x4b && bytes[i + 2] === 0x05 && bytes[i + 3] === 0x06) {
        eocd = i;
        break;
      }
    }
    if (eocd === -1) {
      throw new Error('Not a valid ZIP/XLSX archive.');
    }
    var cdSize = readUint32LE(bytes, eocd + 12);
    var cdOffset = readUint32LE(bytes, eocd + 16);
    var entries = {};
    var p = cdOffset;
    var cdEnd = cdOffset + cdSize;
    while (p < cdEnd && p + 46 <= bytes.length) {
      if (readUint32LE(bytes, p) !== 0x02014b50) break;
      var method = readUint16LE(bytes, p + 10);
      var compSize = readUint32LE(bytes, p + 20);
      var nameLen = readUint16LE(bytes, p + 28);
      var extraLen = readUint16LE(bytes, p + 30);
      var commentLen = readUint16LE(bytes, p + 32);
      var localOffset = readUint32LE(bytes, p + 42);
      var name = decodeUtf8(bytes.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith('/')) continue;
      if (readUint32LE(bytes, localOffset) !== 0x04034b50) continue;
      var lNameLen = readUint16LE(bytes, localOffset + 26);
      var lExtraLen = readUint16LE(bytes, localOffset + 28);
      var dataStart = localOffset + 30 + lNameLen + lExtraLen;
      var compData = bytes.subarray(dataStart, dataStart + compSize);
      if (method === 0) {
        entries[name] = compData;
      } else if (method === 8) {
        entries[name] = inflateRaw(compData);
      } else {
        throw new Error('Unsupported ZIP compression method: ' + method);
      }
    }
    return entries;
  }

  function decodeXmlEntities(str) {
    if (!str) return '';
    return str
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#x([0-9a-fA-F]+);/g, function (_, hex) {
        return String.fromCharCode(parseInt(hex, 16));
      })
      .replace(/&#([0-9]+);/g, function (_, dec) {
        return String.fromCharCode(parseInt(dec, 10));
      })
      .replace(/&amp;/g, '&');
  }

  function getAttr(attrStr, name) {
    var re = new RegExp('\\b' + name + '="([^"]*)"');
    var m = re.exec(attrStr);
    return m ? decodeXmlEntities(m[1]) : '';
  }

  function colLettersToIndex(letters) {
    var col = 0;
    for (var i = 0; i < letters.length; i++) {
      col = col * 26 + (letters.charCodeAt(i) - 64);
    }
    return col - 1;
  }

  function parseSharedStrings(xml) {
    if (!xml) return [];
    var strings = [];
    var siRegex = /<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g;
    var m;
    while ((m = siRegex.exec(xml)) !== null) {
      var body = m[1];
      var text = '';
      var tRegex = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
      var tm;
      while ((tm = tRegex.exec(body)) !== null) {
        text += decodeXmlEntities(tm[1]);
      }
      strings.push(text);
    }
    return strings;
  }

  function parseWorkbookMeta(entries) {
    var wbXml = entries['xl/workbook.xml'] ? decodeUtf8(entries['xl/workbook.xml']) : '';
    var relsXml = entries['xl/_rels/workbook.xml.rels'] ? decodeUtf8(entries['xl/_rels/workbook.xml.rels']) : '';
    var relMap = {};
    var relRe = /<Relationship\s+([^>]*?)\/>/g;
    var rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      var id = getAttr(rm[1], 'Id');
      var target = getAttr(rm[1], 'Target');
      if (id && target) {
        target = target.replace(/^\/+/, '');
        if (!target.startsWith('xl/')) target = 'xl/' + target;
        relMap[id] = target;
      }
    }

    var sheets = [];
    var sheetRe = /<sheet\s+([^>]*?)\/>/g;
    var sm;
    var idx = 1;
    while ((sm = sheetRe.exec(wbXml)) !== null) {
      var name = getAttr(sm[1], 'name') || ('Sheet' + idx);
      var rid = getAttr(sm[1], 'r:id') || getAttr(sm[1], 'id');
      var path = (rid && relMap[rid]) ? relMap[rid] : ('xl/worksheets/sheet' + idx + '.xml');
      sheets.push({ name: name, path: path });
      idx++;
    }

    if (sheets.length === 0) {
      Object.keys(entries).sort().forEach(function (k) {
        if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(k)) {
          sheets.push({ name: k.replace(/^.*\//, '').replace(/\.xml$/i, ''), path: k });
        }
      });
    }
    return sheets;
  }

  function parseWorksheetRows(xml, sharedStrings) {
    var rows = [];
    var rowRe = /<row(?:\s[^>]*)?>([\s\S]*?)<\/row>/g;
    var rm;
    while ((rm = rowRe.exec(xml)) !== null) {
      var rowContent = rm[1];
      var rowArr = [];
      var cellRe = /<c\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      var cm;
      var fallbackCol = 0;
      while ((cm = cellRe.exec(rowContent)) !== null) {
        var attrs = cm[1];
        var body = cm[2] || '';
        var ref = getAttr(attrs, 'r');
        var type = getAttr(attrs, 't');
        var colIdx = fallbackCol;
        if (ref) {
          var colMatch = /^([A-Z]+)/i.exec(ref);
          if (colMatch) {
            colIdx = colLettersToIndex(colMatch[1].toUpperCase());
          }
        }
        fallbackCol = colIdx + 1;

        var val = '';
        if (type === 'inlineStr') {
          var isT = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
          var im;
          while ((im = isT.exec(body)) !== null) {
            val += decodeXmlEntities(im[1]);
          }
        } else {
          var vMatch = /<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/.exec(body);
          var rawVal = vMatch ? decodeXmlEntities(vMatch[1]) : '';
          if (type === 's') {
            var sIdx = parseInt(rawVal, 10);
            val = (!isNaN(sIdx) && sharedStrings[sIdx] !== undefined) ? sharedStrings[sIdx] : '';
          } else if (type === 'b') {
            val = rawVal === '1' ? 'TRUE' : 'FALSE';
          } else {
            val = rawVal;
          }
        }

        while (rowArr.length <= colIdx) rowArr.push('');
        rowArr[colIdx] = val;
      }
      rows.push(rowArr);
    }
    return rows;
  }

  function parseXlsxBytes(bytes) {
    var entries = unzipEntries(bytes);
    var ssXml = entries['xl/sharedStrings.xml'] ? decodeUtf8(entries['xl/sharedStrings.xml']) : '';
    var sharedStrings = parseSharedStrings(ssXml);
    var sheetMeta = parseWorkbookMeta(entries);
    var sheets = [];
    for (var i = 0; i < sheetMeta.length; i++) {
      var meta = sheetMeta[i];
      if (!entries[meta.path]) continue;
      var wsXml = decodeUtf8(entries[meta.path]);
      sheets.push({
        name: meta.name,
        rows: parseWorksheetRows(wsXml, sharedStrings)
      });
    }
    return { format: 'xlsx', sheets: sheets };
  }

  function detectCsvDelimiter(text) {
    var firstLine = '';
    var lines = text.split(/\r?\n/);
    for (var i = 0; i < lines.length; i++) {
      if (lines[i].trim()) {
        firstLine = lines[i];
        break;
      }
    }
    var candidates = [',', ';', '\t'];
    var best = ',';
    var bestCount = -1;
    for (var c = 0; c < candidates.length; c++) {
      var ch = candidates[c];
      var count = 0;
      var inQuotes = false;
      for (var j = 0; j < firstLine.length; j++) {
        if (firstLine[j] === '"') inQuotes = !inQuotes;
        else if (!inQuotes && firstLine[j] === ch) count++;
      }
      if (count > bestCount) {
        bestCount = count;
        best = ch;
      }
    }
    return best;
  }

  function parseCsvText(text) {
    var clean = String(text || '').replace(/^\uFEFF/, '');
    var delim = detectCsvDelimiter(clean);
    var rows = [];
    var row = [];
    var field = '';
    var inQuotes = false;
    for (var i = 0; i < clean.length; i++) {
      var ch = clean[i];
      if (inQuotes) {
        if (ch === '"') {
          if (clean[i + 1] === '"') {
            field += '"';
            i++;
          } else {
            inQuotes = false;
          }
        } else {
          field += ch;
        }
      } else {
        if (ch === '"') {
          inQuotes = true;
        } else if (ch === delim) {
          row.push(field);
          field = '';
        } else if (ch === '\r') {
          if (clean[i + 1] === '\n') i++;
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
        } else if (ch === '\n') {
          row.push(field);
          rows.push(row);
          row = [];
          field = '';
        } else {
          field += ch;
        }
      }
    }
    if (field.length > 0 || row.length > 0) {
      row.push(field);
      rows.push(row);
    }
    return {
      format: 'csv',
      sheets: [{ name: 'CSV', rows: rows }]
    };
  }

  function parseSpreadsheetXml(text) {
    var sheets = [];
    var wsRe = /<(?:\w+:)?Worksheet\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?Worksheet>/gi;
    var wm;
    var idx = 1;
    while ((wm = wsRe.exec(text)) !== null) {
      var wsName = getAttr(wm[1], 'ss:Name') || getAttr(wm[1], 'Name') || ('Sheet' + idx);
      var rows = [];
      var rowRe = /<(?:\w+:)?Row\b[^>]*>([\s\S]*?)<\/(?:\w+:)?Row>/gi;
      var rm;
      while ((rm = rowRe.exec(wm[2])) !== null) {
        var rowArr = [];
        var cellRe = /<(?:\w+:)?Cell\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?Cell>/gi;
        var cm;
        while ((cm = cellRe.exec(rm[1])) !== null) {
          var idxAttr = getAttr(cm[1], 'ss:Index') || getAttr(cm[1], 'Index');
          if (idxAttr) {
            var targetCol = parseInt(idxAttr, 10) - 1;
            while (rowArr.length < targetCol) rowArr.push('');
          }
          var dMatch = /<(?:\w+:)?Data\b[^>]*>([\s\S]*?)<\/(?:\w+:)?Data>/i.exec(cm[2]);
          rowArr.push(dMatch ? decodeXmlEntities(dMatch[1]) : '');
        }
        rows.push(rowArr);
      }
      sheets.push({ name: wsName, rows: rows });
      idx++;
    }
    return { format: 'xls-xml', sheets: sheets };
  }

  function parseHtmlTableXls(text) {
    var rows = [];
    var trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    var tm;
    while ((tm = trRe.exec(text)) !== null) {
      var rowArr = [];
      var tdRe = /<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi;
      var dm;
      while ((dm = tdRe.exec(tm[1])) !== null) {
        var stripped = dm[1].replace(/<[^>]+>/g, '');
        rowArr.push(decodeXmlEntities(stripped).trim());
      }
      if (rowArr.length > 0) rows.push(rowArr);
    }
    return { format: 'xls-html', sheets: [{ name: 'Sheet1', rows: rows }] };
  }

  function parseFile(filename, input) {
    var lower = String(filename || '').toLowerCase();
    var bytes;
    if (typeof input === 'string') {
      var trimmed = input.trim();
      var looksBase64 = /^[A-Za-z0-9+/=\s]+$/.test(input) && input.length > 20 && input.indexOf(',') === -1 && input.indexOf('\n') === -1;
      if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
        if (looksBase64) {
          bytes = base64ToUint8Array(input);
          return parseCsvText(decodeUtf8(bytes));
        }
        return parseCsvText(input);
      }
      if (lower.endsWith('.xls') && !looksBase64) {
        if (/<(?:\w+:)?Workbook\b/i.test(trimmed)) {
          return parseSpreadsheetXml(input);
        }
        if (/<table\b/i.test(trimmed)) {
          return parseHtmlTableXls(input);
        }
        return parseCsvText(input);
      }
      bytes = base64ToUint8Array(input);
    } else if (input instanceof ArrayBuffer) {
      bytes = new Uint8Array(input);
    } else if (input instanceof Uint8Array) {
      bytes = input;
    } else {
      throw new Error('Unsupported file input type.');
    }

    // Check ZIP magic bytes PK\x03\x04 (.xlsx)
    if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
      return parseXlsxBytes(bytes);
    }
    if (lower.endsWith('.csv') || lower.endsWith('.tsv') || lower.endsWith('.txt')) {
      return parseCsvText(decodeUtf8(bytes));
    }
    // Check text-based .xls exports (SpreadsheetML 2003 XML or HTML table)
    if (lower.endsWith('.xls')) {
      var isOleBinary = bytes.length >= 4 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
      if (!isOleBinary) {
        var asText = decodeUtf8(bytes);
        if (/<(?:\w+:)?Workbook\b/i.test(asText)) {
          return parseSpreadsheetXml(asText);
        }
        if (/<table\b/i.test(asText)) {
          return parseHtmlTableXls(asText);
        }
        if (asText.indexOf('\t') !== -1 || asText.indexOf(',') !== -1) {
          return parseCsvText(asText);
        }
      }
    }
    // Optional SheetJS fallback for legacy binary BIFF8 .xls if user adds vendor/xlsx.full.min.js
    if (typeof root !== 'undefined' && root.XLSX) {
      var wb = root.XLSX.read(bytes, { type: 'array' });
      var sheets = wb.SheetNames.map(function (name) {
        return {
          name: name,
          rows: root.XLSX.utils.sheet_to_json(wb.Sheets[name], { header: 1, defval: '' })
        };
      });
      return { format: 'xls', sheets: sheets };
    }
    throw new Error('Binary .xls (Excel 97-2003) requires saving as .xlsx/.csv or adding SheetJS xlsx.full.min.js.');
  }

  return {
    parseFile: parseFile,
    parseCsvText: parseCsvText,
    parseXlsxBytes: parseXlsxBytes,
    base64ToUint8Array: base64ToUint8Array
  };
}));
