(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ABVExtractor = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var KNOWN_HEADER_KEYWORDS = [
    'version name', 'file name', 'filename', 'delivery name',
    'shot', 'shot name', 'version', 'clip name', 'name',
    'episode', 'seq', 'sequence', 'task', 'status', 'notes', 'frame range'
  ];

  function normalizeHeader(h) {
    return String(h || '').trim().toLowerCase().replace(/\s+/g, ' ');
  }

  function detectHeaderRow(rows, preferredColumns) {
    if (!rows || rows.length === 0) {
      return { headerRowIndex: 0, headers: [] };
    }
    var prefs = (preferredColumns || []).map(normalizeHeader).filter(Boolean);
    var maxScan = Math.min(rows.length, 25);
    var bestIdx = 0;
    var bestScore = -1;

    for (var r = 0; r < maxScan; r++) {
      var row = rows[r] || [];
      var nonEmpty = [];
      for (var c = 0; c < row.length; c++) {
        var val = String(row[c] || '').trim();
        if (val) nonEmpty.push(val);
      }
      if (nonEmpty.length === 0) continue;

      var score = 0;
      // Bonus for having multiple columns (avoids 1-cell title banners)
      if (nonEmpty.length >= 2) score += nonEmpty.length * 2;
      else score -= 5;

      for (var i = 0; i < nonEmpty.length; i++) {
        var norm = normalizeHeader(nonEmpty[i]);
        if (prefs.indexOf(norm) !== -1) score += 40;
        if (KNOWN_HEADER_KEYWORDS.indexOf(norm) !== -1) score += 15;
        // Penalize rows that look like actual shot filenames
        if (/_v\d+/i.test(norm) || /\.(mov|exr|csv|xlsx)$/i.test(norm)) score -= 20;
      }

      if (score > bestScore) {
        bestScore = score;
        bestIdx = r;
      }
    }

    var rawHeaders = rows[bestIdx] || [];
    var headers = rawHeaders.map(function (h, idx) {
      var s = String(h || '').trim();
      return s || ('Column ' + (idx + 1));
    });

    return { headerRowIndex: bestIdx, headers: headers };
  }

  function findColumnIndex(headers, targetName) {
    if (!targetName) return -1;
    var target = normalizeHeader(targetName);
    for (var i = 0; i < headers.length; i++) {
      if (normalizeHeader(headers[i]) === target) return i;
    }
    // Partial fallback
    for (var j = 0; j < headers.length; j++) {
      if (normalizeHeader(headers[j]).indexOf(target) !== -1) return j;
    }
    return -1;
  }

  function parseShotCoordinates(shotName, shotPrefix) {
    var clean = String(shotName || '').trim();
    // Remove extension for coordinate parsing
    var noExt = clean.replace(/\.(mov|exr)$/i, '');
    // Strip project prefix if present
    if (shotPrefix && noExt.toLowerCase().indexOf(shotPrefix.toLowerCase()) === 0) {
      noExt = noExt.slice(shotPrefix.length);
    }

    // Extract version if present at end: _v001 or .v001
    var verNum = 0;
    var verMatch = /[_.\-]v(\d+)/i.exec(noExt);
    if (verMatch) {
      verNum = parseInt(verMatch[1], 10);
    }

    // Try explicit named tokens first: ep01 / e01, sq010 / seq010, sh020 / shot020
    var epMatch = /(?:^|[_\-])(?:ep|e)(\d+)(?=[_\-]|$)/i.exec(noExt);
    var seqMatch = /(?:^|[_\-])(?:sq|seq)(\d+)(?=[_\-]|$)/i.exec(noExt);
    var shMatch = /(?:^|[_\-])(?:sh|shot)(\d+)(?=[_\-]|$)/i.exec(noExt);

    if (epMatch || seqMatch || shMatch) {
      var epStr = epMatch ? epMatch[1] : '';
      var seqStr = seqMatch ? seqMatch[1] : '';
      var shStr = shMatch ? shMatch[1] : '';
      return {
        episodeKey: epStr ? ('EP' + epStr) : '',
        epNum: epStr ? parseInt(epStr, 10) : 0,
        epStr: epStr,
        seqNum: seqStr ? parseInt(seqStr, 10) : 0,
        seqStr: seqStr,
        shotNum: shStr ? parseInt(shStr, 10) : 0,
        shotStr: shStr,
        verNum: verNum
      };
    }

    // Positional token parsing: split by _ or -
    var tokens = noExt.split(/[_\-]+/).filter(function (t) {
      return t && !/^v\d+$/i.test(t);
    });

    // Collect numeric or leading-digit tokens
    var numTokens = [];
    for (var i = 0; i < tokens.length; i++) {
      var tm = /^([A-Za-z]*)(\d+)([A-Za-z]*)$/.exec(tokens[i]);
      if (tm) {
        numTokens.push({ raw: tokens[i], num: parseInt(tm[2], 10) });
      }
    }

    // If first non-prefix token is pure letters (e.g. show code), skip it; numeric tokens represent ep/seq/shot
    if (numTokens.length >= 3) {
      return {
        episodeKey: numTokens[0].raw,
        epNum: numTokens[0].num,
        epStr: numTokens[0].raw,
        seqNum: numTokens[1].num,
        seqStr: numTokens[1].raw,
        shotNum: numTokens[2].num,
        shotStr: numTokens[2].raw,
        verNum: verNum
      };
    }
    if (numTokens.length === 2) {
      return {
        episodeKey: numTokens[0].raw,
        epNum: numTokens[0].num,
        epStr: numTokens[0].raw,
        seqNum: 0,
        seqStr: '',
        shotNum: numTokens[1].num,
        shotStr: numTokens[1].raw,
        verNum: verNum
      };
    }
    if (numTokens.length === 1) {
      return {
        episodeKey: '',
        epNum: 0,
        epStr: '',
        seqNum: 0,
        seqStr: '',
        shotNum: numTokens[0].num,
        shotStr: numTokens[0].raw,
        verNum: verNum
      };
    }

    return {
      episodeKey: '',
      epNum: 0,
      epStr: '',
      seqNum: 0,
      seqStr: '',
      shotNum: 0,
      shotStr: '',
      verNum: verNum
    };
  }

  function compareShots(a, b) {
    var ca = a.coords;
    var cb = b.coords;
    if (ca.epNum !== cb.epNum) return ca.epNum - cb.epNum;
    if (ca.epStr !== cb.epStr) return ca.epStr.localeCompare(cb.epStr);
    if (ca.seqNum !== cb.seqNum) return ca.seqNum - cb.seqNum;
    if (ca.seqStr !== cb.seqStr) return ca.seqStr.localeCompare(cb.seqStr);
    if (ca.shotNum !== cb.shotNum) return ca.shotNum - cb.shotNum;
    if (ca.shotStr !== cb.shotStr) return ca.shotStr.localeCompare(cb.shotStr);
    if (ca.verNum !== cb.verNum) return ca.verNum - cb.verNum;
    return a.name.localeCompare(b.name);
  }

  function stripExtensionIfNeeded(name, shouldStrip) {
    if (!shouldStrip) return name;
    return name.replace(/\.(mov|exr)$/i, '');
  }

  function formatVersionSuffix(verRaw) {
    var v = String(verRaw || '').trim();
    if (!v) return '';
    if (/^v\d+$/i.test(v)) return v;
    if (/^\d+$/.test(v)) return 'v' + v.padStart(3, '0');
    return v;
  }

  function extractShots(workbook, options) {
    var opts = options || {};
    var sheets = (workbook && workbook.sheets) || [];
    if (sheets.length === 0) {
      return {
        sheetName: '',
        headers: [],
        headerRowIndex: 0,
        shots: [],
        shotListText: '',
        shotCount: 0,
        episodes: [],
        episodeSummary: ''
      };
    }

    // Select worksheet
    var targetSheet = sheets[0];
    if (opts.worksheetName) {
      var wanted = opts.worksheetName.trim().toLowerCase();
      for (var s = 0; s < sheets.length; s++) {
        if (sheets[s].name.trim().toLowerCase() === wanted) {
          targetSheet = sheets[s];
          break;
        }
      }
    } else {
      // Pick first non-empty sheet
      for (var s2 = 0; s2 < sheets.length; s2++) {
        if (sheets[s2].rows && sheets[s2].rows.length > 0) {
          targetSheet = sheets[s2];
          break;
        }
      }
    }

    var rows = targetSheet.rows || [];
    var headerInfo;
    if (opts.headerRow && opts.headerRow > 0) {
      var idx = Math.min(opts.headerRow - 1, Math.max(0, rows.length - 1));
      headerInfo = {
        headerRowIndex: idx,
        headers: (rows[idx] || []).map(function (h, i) {
          var t = String(h || '').trim();
          return t || ('Column ' + (i + 1));
        })
      };
    } else {
      headerInfo = detectHeaderRow(rows, [opts.shotColumn, opts.versionColumn]);
    }

    var headers = headerInfo.headers;
    var shotColIdx = findColumnIndex(headers, opts.shotColumn);
    if (shotColIdx === -1) {
      // Fallback to common shot column names
      var fallbacks = ['Version Name', 'File Name', 'Delivery Name', 'Shot Name', 'Shot', 'Name'];
      for (var f = 0; f < fallbacks.length; f++) {
        shotColIdx = findColumnIndex(headers, fallbacks[f]);
        if (shotColIdx !== -1) break;
      }
    }
    var versionColIdx = opts.versionColumn ? findColumnIndex(headers, opts.versionColumn) : -1;

    var seen = {};
    var items = [];
    var dataStart = headerInfo.headerRowIndex + 1;

    for (var r = dataStart; r < rows.length; r++) {
      var row = rows[r] || [];
      // Ignore completely empty rows
      var hasAny = false;
      for (var c = 0; c < row.length; c++) {
        if (String(row[c] || '').trim() !== '') {
          hasAny = true;
          break;
        }
      }
      if (!hasAny) continue;
      if (shotColIdx === -1) continue;

      var rawShot = String(row[shotColIdx] || '').trim();
      if (!rawShot) continue;
      if (normalizeHeader(rawShot) === normalizeHeader(headers[shotColIdx])) continue;

      if (versionColIdx !== -1) {
        var rawVer = String(row[versionColIdx] || '').trim();
        var verSuffix = formatVersionSuffix(rawVer);
        if (verSuffix && rawShot.toLowerCase().indexOf(verSuffix.toLowerCase()) === -1) {
          var extMatch = /(\.(mov|exr))$/i.exec(rawShot);
          if (extMatch) {
            rawShot = rawShot.slice(0, -extMatch[1].length) + '_' + verSuffix + extMatch[1];
          } else {
            rawShot = rawShot + '_' + verSuffix;
          }
        }
      }

      var finalShot = stripExtensionIfNeeded(rawShot, opts.stripExtensions !== false);
      var dedupKey = finalShot.toLowerCase();
      if (seen[dedupKey]) continue;
      seen[dedupKey] = true;

      items.push({
        name: finalShot,
        raw: rawShot,
        coords: parseShotCoordinates(finalShot, opts.shotPrefix || '')
      });
    }

    items.sort(compareShots);

    // Group by episode with blank line between episodes
    var blankBetween = opts.blankLineBetweenEpisodes !== false;
    var lines = [];
    var episodes = [];
    var lastEp = null;

    for (var i = 0; i < items.length; i++) {
      var item = items[i];
      var epKey = item.coords.episodeKey;
      if (epKey && episodes.indexOf(epKey) === -1) {
        episodes.push(epKey);
      }
      if (blankBetween && i > 0 && epKey && lastEp && epKey !== lastEp) {
        lines.push('');
      }
      lines.push(item.name);
      if (epKey) lastEp = epKey;
    }

    return {
      sheetName: targetSheet.name,
      sheetNames: sheets.map(function (s) { return s.name; }),
      headers: headers,
      headerRowIndex: headerInfo.headerRowIndex,
      detectedShotColumn: shotColIdx !== -1 ? headers[shotColIdx] : '',
      shots: items.map(function (it) { return it.name; }),
      shotListText: lines.join('\n'),
      shotCount: items.length,
      episodes: episodes,
      episodeSummary: episodes.join(', ')
    };
  }

  return {
    detectHeaderRow: detectHeaderRow,
    findColumnIndex: findColumnIndex,
    parseShotCoordinates: parseShotCoordinates,
    extractShots: extractShots
  };
}));
