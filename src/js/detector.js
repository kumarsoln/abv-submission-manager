(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(root.ABVExtractor || (typeof require === 'function' ? require('./extractor.js') : null));
  } else {
    root.ABVDetector = factory(root.ABVExtractor);
  }
}(typeof self !== 'undefined' ? self : this, function (Extractor) {
  'use strict';

  function matchFilenameRule(filename, rule) {
    var fname = String(filename || '');
    var val = String((rule && rule.value) || '').trim();
    if (!val) return false;
    var type = (rule && rule.type) || 'contains';
    if (type === 'startsWith') {
      return fname.toLowerCase().indexOf(val.toLowerCase()) === 0;
    }
    if (type === 'regex') {
      try {
        return new RegExp(val, 'i').test(fname);
      } catch (e) {
        return false;
      }
    }
    // default: contains
    return fname.toLowerCase().indexOf(val.toLowerCase()) !== -1;
  }

  function sampleColumnValues(workbook, project) {
    if (!workbook || !workbook.sheets || workbook.sheets.length === 0) return [];
    var sheet = workbook.sheets[0];
    if (project.worksheetName) {
      var wanted = project.worksheetName.trim().toLowerCase();
      for (var s = 0; s < workbook.sheets.length; s++) {
        if (workbook.sheets[s].name.trim().toLowerCase() === wanted) {
          sheet = workbook.sheets[s];
          break;
        }
      }
    }
    var rows = sheet.rows || [];
    if (rows.length === 0) return [];

    var headerInfo = Extractor
      ? Extractor.detectHeaderRow(rows, [project.shotColumn, project.versionColumn])
      : { headerRowIndex: 0, headers: rows[0] || [] };

    var colIdx = Extractor
      ? Extractor.findColumnIndex(headerInfo.headers, project.shotColumn)
      : -1;

    var samples = [];
    var start = headerInfo.headerRowIndex + 1;
    var limit = Math.min(rows.length, start + 50);

    for (var r = start; r < limit; r++) {
      var row = rows[r] || [];
      if (colIdx !== -1) {
        var v = String(row[colIdx] || '').trim();
        if (v) samples.push(v);
      } else {
        for (var c = 0; c < row.length; c++) {
          var cell = String(row[c] || '').trim();
          if (cell) samples.push(cell);
        }
      }
    }
    return {
      headers: headerInfo.headers,
      hasShotColumn: colIdx !== -1,
      samples: samples
    };
  }

  function scoreProject(filename, workbook, project) {
    if (!project || project.enabled === false) {
      return { project: project, score: 0, filenameMatched: false, prefixMatched: false, columnMatched: false };
    }

    var filenameMatched = false;
    var rules = project.filenameRules || [];
    for (var i = 0; i < rules.length; i++) {
      if (matchFilenameRule(filename, rules[i])) {
        filenameMatched = true;
        break;
      }
    }

    var sampleInfo = sampleColumnValues(workbook, project);
    var prefixMatched = false;
    var prefixRatio = 0;

    if (project.shotPrefix && sampleInfo.samples && sampleInfo.samples.length > 0) {
      var prefLower = project.shotPrefix.toLowerCase();
      var hits = 0;
      for (var j = 0; j < sampleInfo.samples.length; j++) {
        if (sampleInfo.samples[j].toLowerCase().indexOf(prefLower) === 0) {
          hits++;
        }
      }
      if (hits > 0) {
        prefixMatched = true;
        prefixRatio = hits / sampleInfo.samples.length;
      }
    }

    var columnMatched = !!sampleInfo.hasShotColumn;

    // Combined scoring using BOTH filename and shot prefix
    var score = 0;
    if (filenameMatched) score += 45;
    if (prefixMatched) score += 50 + Math.round(prefixRatio * 10);
    if (columnMatched && (filenameMatched || prefixMatched)) score += 10;

    return {
      project: project,
      score: score,
      filenameMatched: filenameMatched,
      prefixMatched: prefixMatched,
      columnMatched: columnMatched
    };
  }

  function detectProject(filename, workbook, projects) {
    var scored = [];
    for (var i = 0; i < (projects || []).length; i++) {
      var res = scoreProject(filename, workbook, projects[i]);
      if (res.score > 0) {
        scored.push(res);
      }
    }

    scored.sort(function (a, b) { return b.score - a.score; });

    if (scored.length === 0) {
      return {
        status: 'unknown',
        project: null,
        candidates: []
      };
    }

    // Check for ambiguity: multiple strong matches with same or very close top score
    if (scored.length > 1) {
      var top = scored[0];
      var second = scored[1];
      if (top.score - second.score <= 10) {
        var tied = scored.filter(function (item) {
          return top.score - item.score <= 10;
        });
        return {
          status: 'ambiguous',
          project: null,
          candidates: tied
        };
      }
    }

    return {
      status: 'matched',
      project: scored[0].project,
      matchDetails: scored[0],
      candidates: scored
    };
  }

  function detectSubmissionType(filename, workbook, project, extractedShots) {
    if (!project || !Array.isArray(project.submissionTypes) || project.submissionTypes.length === 0) {
      return { id: 'VFX', label: 'VFX' };
    }

    var fnameUpper = String(filename || '').toUpperCase();
    var sheetNamesUpper = ((workbook && workbook.sheets) || [])
      .map(function (s) { return String(s.name || '').toUpperCase(); })
      .join(' ');
    var shotsSampleUpper = (extractedShots || []).slice(0, 20).join(' ').toUpperCase();

    // Check non-default submission types first (e.g., VZERO, EXR) so specific types win over generic VFX
    var nonDefault = project.submissionTypes.filter(function (st) { return !st.isDefault; });
    var ordered = nonDefault.concat(project.submissionTypes.filter(function (st) { return !!st.isDefault; }));

    for (var i = 0; i < ordered.length; i++) {
      var st = ordered[i];
      var kws = st.matchKeywords || [];
      for (var k = 0; k < kws.length; k++) {
        var kw = String(kws[k] || '').trim().toUpperCase();
        if (!kw) continue;
        // Word-boundary or separator-aware check
        var re = new RegExp('(?:^|[^A-Z0-9])' + kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '(?:[^A-Z0-9]|$)', 'i');
        if (re.test(fnameUpper) || re.test(sheetNamesUpper) || re.test(shotsSampleUpper)) {
          return st;
        }
      }
    }

    // Fallback to default submission type or first
    for (var d = 0; d < project.submissionTypes.length; d++) {
      if (project.submissionTypes[d].isDefault) return project.submissionTypes[d];
    }
    return project.submissionTypes[0];
  }

  return {
    matchFilenameRule: matchFilenameRule,
    detectProject: detectProject,
    detectSubmissionType: detectSubmissionType
  };
}));
