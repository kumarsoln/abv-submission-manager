(function () {
  'use strict';

  var Reader = window.ABVXlsxReader;
  var Storage = window.ABVStorage;
  var Extractor = window.ABVExtractor;
  var Detector = window.ABVDetector;
  var TemplateEngine = window.ABVTemplateEngine;
  var Bridge = window.ABVOutlookBridge;

  var settings = Storage.loadSettings();
  var attachmentsState = []; // Array of per-attachment isolated state objects
  var activeAttachmentIdx = 0;
  var sampleWorkbook = null;

  function $(id) { return document.getElementById(id); }

  function showStatus(msg, type) {
    var banner = $('statusBanner');
    banner.textContent = msg;
    banner.className = 'status-banner ' + (type || 'info');
    banner.classList.remove('hidden');
    clearTimeout(showStatus._timer);
    showStatus._timer = setTimeout(function () {
      banner.classList.add('hidden');
    }, 5000);
  }

  function switchTab(tabName) {
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      btn.classList.toggle('active', btn.dataset.tab === tabName);
    });
    document.querySelectorAll('.tab-panel').forEach(function (panel) {
      panel.classList.toggle('active', panel.id === 'tab-' + tabName);
    });
    if (tabName === 'projects') {
      showProjectsListView();
    } else if (tabName === 'settings') {
      renderSettingsTab();
    }
  }

  function processParsedWorkbook(name, workbook, source) {
    var detection = Detector.detectProject(name, workbook, settings.projects);
    var selectedProj = detection.status === 'matched' ? detection.project : null;

    var itemState = {
      id: source + '_' + name + '_' + Math.random().toString(36).slice(2, 7),
      name: name,
      source: source,
      workbook: workbook,
      detection: detection,
      selectedProjectId: selectedProj ? selectedProj.id : '',
      selectedSubmissionTypeId: '',
      selectedWorksheet: selectedProj && selectedProj.worksheetName ? selectedProj.worksheetName : '',
      stripExtensions: selectedProj ? selectedProj.stripExtensions !== false : settings.general.stripExtensionsDefault,
      extraction: null,
      draft: null
    };

    recomputeAttachmentState(itemState);
    return itemState;
  }

  function getProjectById(id) {
    for (var i = 0; i < settings.projects.length; i++) {
      if (settings.projects[i].id === id) return settings.projects[i];
    }
    return null;
  }

  function getSubmissionType(project, subId) {
    if (!project || !project.submissionTypes || project.submissionTypes.length === 0) return null;
    for (var i = 0; i < project.submissionTypes.length; i++) {
      if (project.submissionTypes[i].id === subId) return project.submissionTypes[i];
    }
    return project.submissionTypes[0];
  }

  function recomputeAttachmentState(itemState) {
    var project = getProjectById(itemState.selectedProjectId);
    if (!project) {
      // Unknown or ambiguous: extract basic shots without guessing recipients
      var basicExt = Extractor.extractShots(itemState.workbook, {
        worksheetName: itemState.selectedWorksheet,
        stripExtensions: itemState.stripExtensions,
        blankLineBetweenEpisodes: settings.general.blankLineBetweenEpisodes
      });
      itemState.extraction = basicExt;
      itemState.draft = {
        to: [],
        cc: [],
        subject: TemplateEngine.stripFileExtension(itemState.name),
        bodyText: '',
        bodyHtml: ''
      };
      return;
    }

    // Preliminary extraction to help detect submission type
    var prelimExt = Extractor.extractShots(itemState.workbook, {
      worksheetName: itemState.selectedWorksheet || project.worksheetName,
      headerRow: project.headerRow,
      shotColumn: project.shotColumn,
      versionColumn: project.versionColumn,
      shotPrefix: project.shotPrefix,
      stripExtensions: itemState.stripExtensions,
      blankLineBetweenEpisodes: settings.general.blankLineBetweenEpisodes
    });

    if (!itemState.selectedSubmissionTypeId) {
      var detectedSub = Detector.detectSubmissionType(itemState.name, itemState.workbook, project, prelimExt.shots);
      itemState.selectedSubmissionTypeId = detectedSub.id;
    }

    var subType = getSubmissionType(project, itemState.selectedSubmissionTypeId);
    var effectiveStrip = (subType && subType.stripExtensions !== null && subType.stripExtensions !== undefined)
      ? subType.stripExtensions
      : itemState.stripExtensions;

    var finalExt = Extractor.extractShots(itemState.workbook, {
      worksheetName: itemState.selectedWorksheet || project.worksheetName,
      headerRow: project.headerRow,
      shotColumn: project.shotColumn,
      versionColumn: project.versionColumn,
      shotPrefix: project.shotPrefix,
      stripExtensions: effectiveStrip,
      blankLineBetweenEpisodes: settings.general.blankLineBetweenEpisodes
    });
    itemState.extraction = finalExt;

    itemState.draft = TemplateEngine.generateEmailContent({
      filename: itemState.name,
      project: project,
      submissionType: subType,
      extraction: finalExt,
      general: settings.general
    });
  }

  function renderSubmissionManager() {
    var tabsEl = $('attachmentTabsContainer');
    var emptyEl = $('emptyAttachmentState');
    var workEl = $('submissionWorkspace');

    if (attachmentsState.length === 0) {
      tabsEl.classList.add('hidden');
      workEl.classList.add('hidden');
      emptyEl.classList.remove('hidden');
      return;
    }

    emptyEl.classList.add('hidden');
    workEl.classList.remove('hidden');

    if (activeAttachmentIdx >= attachmentsState.length) activeAttachmentIdx = 0;

    // Render attachment tabs if >= 1
    if (attachmentsState.length > 1) {
      tabsEl.classList.remove('hidden');
      tabsEl.innerHTML = '';
      attachmentsState.forEach(function (att, idx) {
        var btn = document.createElement('button');
        btn.className = 'att-tab' + (idx === activeAttachmentIdx ? ' active' : '');
        var proj = getProjectById(att.selectedProjectId);
        var tag = proj ? proj.name : 'Unknown';
        btn.textContent = att.name + ' (' + tag + ')';
        btn.addEventListener('click', function () {
          activeAttachmentIdx = idx;
          renderSubmissionManager();
        });
        tabsEl.appendChild(btn);
      });
    } else {
      tabsEl.classList.add('hidden');
    }

    var current = attachmentsState[activeAttachmentIdx];
    var project = getProjectById(current.selectedProjectId);

    // Alerts
    var unknownAlert = $('unknownProjectAlert');
    var ambigAlert = $('ambiguousMatchAlert');
    unknownAlert.classList.add('hidden');
    ambigAlert.classList.add('hidden');

    if (!project) {
      if (current.detection.status === 'ambiguous' && current.detection.candidates.length > 0) {
        ambigAlert.classList.remove('hidden');
        var choices = $('ambiguousChoices');
        choices.innerHTML = '';
        current.detection.candidates.forEach(function (cand) {
          var b = document.createElement('button');
          b.className = 'btn btn-secondary btn-sm';
          b.textContent = cand.project.name;
          b.addEventListener('click', function () {
            current.selectedProjectId = cand.project.id;
            current.selectedSubmissionTypeId = '';
            recomputeAttachmentState(current);
            renderSubmissionManager();
          });
          choices.appendChild(b);
        });
      } else {
        unknownAlert.classList.remove('hidden');
      }
    }

    // Detected Project badge & manual override dropdown
    var badge = $('dispDetectedProject');
    if (project) {
      badge.textContent = project.name;
      badge.className = 'badge badge-primary';
    } else {
      badge.textContent = 'Unknown Project';
      badge.className = 'badge badge-warn';
    }

    var selProj = $('selProjectOverride');
    selProj.innerHTML = '<option value="">-- Select Project --</option>';
    settings.projects.forEach(function (p) {
      var opt = document.createElement('option');
      opt.value = p.id;
      opt.textContent = p.name + (p.enabled ? '' : ' (Disabled)');
      if (p.id === current.selectedProjectId) opt.selected = true;
      selProj.appendChild(opt);
    });

    $('dispAttachedFile').textContent = current.name;
    $('dispShotCount').textContent = String((current.extraction && current.extraction.shotCount) || 0);

    // Submission Type dropdown
    var selSub = $('selSubmissionType');
    selSub.innerHTML = '';
    if (project && project.submissionTypes && project.submissionTypes.length > 0) {
      project.submissionTypes.forEach(function (st) {
        var opt = document.createElement('option');
        opt.value = st.id;
        opt.textContent = st.label || st.id;
        if (st.id === current.selectedSubmissionTypeId) opt.selected = true;
        selSub.appendChild(opt);
      });
    } else {
      var optDef = document.createElement('option');
      optDef.value = 'VFX';
      optDef.textContent = 'VFX';
      selSub.appendChild(optDef);
    }

    // Worksheet picker
    var sheets = (current.workbook && current.workbook.sheets) || [];
    var wsWrap = $('worksheetPickerWrap');
    var selWs = $('selWorksheet');
    if (sheets.length > 1) {
      wsWrap.classList.remove('hidden');
      selWs.innerHTML = '';
      sheets.forEach(function (s) {
        var opt = document.createElement('option');
        opt.value = s.name;
        opt.textContent = s.name;
        if (current.extraction && current.extraction.sheetName === s.name) opt.selected = true;
        selWs.appendChild(opt);
      });
    } else {
      wsWrap.classList.add('hidden');
    }

    $('chkStripExtensions').checked = !!current.stripExtensions;

    // Email preview fields
    var draft = current.draft || { to: [], cc: [], subject: '', bodyText: '' };
    $('prevTo').value = (draft.to || []).join(', ');
    $('prevCc').value = (draft.cc || []).join(', ');
    $('prevSubject').value = draft.subject || '';
    $('prevBody').value = draft.bodyText || '';
  }

  function refreshOutlookAttachments() {
    showStatus('Checking Outlook attachments...', 'info');
    Bridge.fetchComposeAttachments().then(function (res) {
      if (!res.available) {
        showStatus(res.reason || 'Load a local CSV or XLSX file to test.', 'warn');
        return;
      }
      var nextStates = [];
      res.attachments.forEach(function (att) {
        if (att.error) {
          showStatus('Could not read ' + att.name + ': ' + att.error, 'error');
          return;
        }
        try {
          var wb = Reader.parseFile(att.name, att.content);
          nextStates.push(processParsedWorkbook(att.name, wb, 'outlook'));
        } catch (e) {
          showStatus('Error parsing ' + att.name + ': ' + e.message, 'error');
        }
      });

      // Keep any manually loaded local files if no outlook attachments, or replace outlook ones
      var localOnly = attachmentsState.filter(function (a) { return a.source === 'local'; });
      attachmentsState = nextStates.concat(localOnly);
      activeAttachmentIdx = 0;
      renderSubmissionManager();

      if (nextStates.length > 0) {
        showStatus('Loaded ' + nextStates.length + ' Outlook attachment(s).', 'success');
      } else {
        showStatus('No CSV/XLSX attachments found on this email.', 'info');
      }
    }).catch(function (err) {
      showStatus(err.message, 'error');
    });
  }

  function handleLocalFiles(fileList) {
    if (!fileList || fileList.length === 0) return;
    var files = Array.prototype.slice.call(fileList);
    Promise.all(files.map(function (file) {
      return new Promise(function (resolve) {
        var reader = new FileReader();
        reader.onload = function (ev) {
          try {
            var wb = Reader.parseFile(file.name, ev.target.result);
            resolve(processParsedWorkbook(file.name, wb, 'local'));
          } catch (e) {
            showStatus('Error parsing ' + file.name + ': ' + e.message, 'error');
            resolve(null);
          }
        };
        reader.readAsArrayBuffer(file);
      });
    })).then(function (results) {
      var valid = results.filter(Boolean);
      if (valid.length > 0) {
        attachmentsState = attachmentsState.concat(valid);
        activeAttachmentIdx = attachmentsState.length - valid.length;
        renderSubmissionManager();
        showStatus('Loaded ' + valid.length + ' local file(s).', 'success');
      }
    });
  }

  // --- MANAGE PROJECTS ---
  function showProjectsListView() {
    $('projectsListView').classList.remove('hidden');
    $('projectEditorView').classList.add('hidden');
    renderProjectsList();
  }

  function renderProjectsList() {
    var list = $('projectsList');
    list.innerHTML = '';
    settings.projects.forEach(function (proj) {
      var card = document.createElement('div');
      card.className = 'project-card';

      var top = document.createElement('div');
      top.className = 'project-card-top';

      var title = document.createElement('div');
      title.className = 'project-card-title';
      title.innerHTML = '<span>' + escapeHtml(proj.name) + '</span>' +
        '<span class="badge ' + (proj.enabled ? 'badge-primary' : 'badge-off') + '">' +
        (proj.enabled ? 'Enabled' : 'Disabled') + '</span>';

      var toggleLabel = document.createElement('label');
      toggleLabel.className = 'checkbox-inline';
      var chk = document.createElement('input');
      chk.type = 'checkbox';
      chk.checked = !!proj.enabled;
      chk.addEventListener('change', function () {
        proj.enabled = chk.checked;
        Storage.saveSettings(settings);
        renderProjectsList();
      });
      toggleLabel.appendChild(chk);
      toggleLabel.appendChild(document.createTextNode('Active'));

      top.appendChild(title);
      top.appendChild(toggleLabel);

      var meta = document.createElement('div');
      meta.className = 'project-card-meta';
      var types = (proj.submissionTypes || []).map(function (t) { return t.label || t.id; }).join(', ');
      meta.textContent = 'Prefix: ' + (proj.shotPrefix || '(none)') +
        ' · Shot Col: ' + (proj.shotColumn || '(auto)') +
        ' · Types: ' + (types || 'VFX');

      var actions = document.createElement('div');
      actions.className = 'project-card-actions';

      var btnEdit = document.createElement('button');
      btnEdit.className = 'btn btn-secondary btn-sm';
      btnEdit.textContent = 'Edit';
      btnEdit.addEventListener('click', function () { openProjectEditor(proj, false); });

      var btnDup = document.createElement('button');
      btnDup.className = 'btn btn-secondary btn-sm';
      btnDup.textContent = 'Duplicate';
      btnDup.addEventListener('click', function () {
        var copy = Storage.clone(proj);
        copy.id = 'proj_' + Date.now();
        copy.name = proj.name + ' Copy';
        settings.projects.push(copy);
        Storage.saveSettings(settings);
        renderProjectsList();
        showStatus('Duplicated project "' + proj.name + '".', 'success');
      });

      var btnDel = document.createElement('button');
      btnDel.className = 'btn btn-ghost btn-sm';
      btnDel.style.color = 'var(--danger)';
      btnDel.textContent = 'Delete';
      btnDel.addEventListener('click', function () {
        settings.projects = settings.projects.filter(function (p) { return p.id !== proj.id; });
        Storage.saveSettings(settings);
        renderProjectsList();
        showStatus('Deleted project "' + proj.name + '".', 'info');
      });

      actions.appendChild(btnEdit);
      actions.appendChild(btnDup);
      actions.appendChild(btnDel);

      card.appendChild(top);
      card.appendChild(meta);
      card.appendChild(actions);
      list.appendChild(card);
    });
  }

  function escapeHtml(s) {
    return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function openProjectEditor(proj, isNew, preloadedWorkbook, suggestedFilename) {
    $('projectsListView').classList.add('hidden');
    $('projectEditorView').classList.remove('hidden');
    $('editorModeTitle').textContent = isNew ? 'Add New Project' : ('Edit Project: ' + proj.name);

    $('editProjectId').value = isNew ? '' : proj.id;
    $('editProjectName').value = proj.name || '';
    $('editShotPrefix').value = proj.shotPrefix || '';
    $('editProjectEnabled').checked = proj.enabled !== false;
    $('editWorksheet').value = proj.worksheetName || '';
    $('editHeaderRow').value = proj.headerRow || 0;
    $('editShotColumn').value = proj.shotColumn || '';
    $('editVersionColumn').value = proj.versionColumn || '';
    $('editDefaultGreeting').value = proj.defaultGreeting || 'Hi Team,';
    $('editStripExtensions').checked = proj.stripExtensions !== false;

    // Reset sample picker
    sampleWorkbook = preloadedWorkbook || null;
    if (sampleWorkbook) {
      applySampleWorkbookToEditor(sampleWorkbook, suggestedFilename);
    } else {
      $('editWorksheetSelect').classList.add('hidden');
      $('editShotColumnSelect').classList.add('hidden');
      $('editVersionColumnSelect').classList.add('hidden');
      $('btnAutoDetectHeaders').disabled = true;
      $('sampleStatus').textContent = 'Upload a sample file to inspect worksheets and column headers.';
    }

    renderFilenameRulesEditor(proj.filenameRules || []);
    renderGreetingRulesEditor(proj.greetingRules || []);
    renderSubmissionTypesEditor(proj.submissionTypes || [
      {
        id: 'VFX',
        label: 'VFX',
        isDefault: true,
        matchKeywords: ['VFX'],
        to: [],
        cc: [],
        subjectTemplate: '{filename}',
        bodyTemplate: Storage.DEFAULT_BODY_TEMPLATE,
        greetingOverride: '',
        stripExtensions: null
      }
    ]);
  }

  function applySampleWorkbookToEditor(wb, filename) {
    sampleWorkbook = wb;
    $('btnAutoDetectHeaders').disabled = false;
    $('sampleStatus').textContent = 'Sample loaded' + (filename ? ': ' + filename : '') + ' (' + wb.sheets.length + ' sheet(s))';

    var wsSel = $('editWorksheetSelect');
    wsSel.innerHTML = '<option value="">Auto (first non-empty)</option>';
    wb.sheets.forEach(function (s) {
      var opt = document.createElement('option');
      opt.value = s.name;
      opt.textContent = s.name;
      if ($('editWorksheet').value === s.name) opt.selected = true;
      wsSel.appendChild(opt);
    });
    wsSel.classList.remove('hidden');
    wsSel.onchange = function () {
      $('editWorksheet').value = wsSel.value;
      autoDetectSampleHeaders();
    };

    autoDetectSampleHeaders();
  }

  function autoDetectSampleHeaders() {
    if (!sampleWorkbook || !sampleWorkbook.sheets.length) return;
    var wantedWs = $('editWorksheet').value.trim().toLowerCase();
    var sheet = sampleWorkbook.sheets[0];
    if (wantedWs) {
      for (var i = 0; i < sampleWorkbook.sheets.length; i++) {
        if (sampleWorkbook.sheets[i].name.toLowerCase() === wantedWs) {
          sheet = sampleWorkbook.sheets[i];
          break;
        }
      }
    }
    var detected = Extractor.detectHeaderRow(sheet.rows, [$('editShotColumn').value, $('editVersionColumn').value]);
    $('editHeaderRow').value = detected.headerRowIndex + 1;

    var shotSel = $('editShotColumnSelect');
    var verSel = $('editVersionColumnSelect');
    shotSel.innerHTML = '<option value="">-- Pick Shot Column --</option>';
    verSel.innerHTML = '<option value="">-- None (included in shot) --</option>';

    detected.headers.forEach(function (h) {
      var o1 = document.createElement('option');
      o1.value = h;
      o1.textContent = h;
      if (h.toLowerCase() === $('editShotColumn').value.trim().toLowerCase()) o1.selected = true;
      shotSel.appendChild(o1);

      var o2 = document.createElement('option');
      o2.value = h;
      o2.textContent = h;
      if (h.toLowerCase() === $('editVersionColumn').value.trim().toLowerCase()) o2.selected = true;
      verSel.appendChild(o2);
    });

    shotSel.classList.remove('hidden');
    verSel.classList.remove('hidden');
    shotSel.onchange = function () { if (shotSel.value) $('editShotColumn').value = shotSel.value; };
    verSel.onchange = function () { $('editVersionColumn').value = verSel.value; };

    $('sampleStatus').textContent = 'Detected ' + detected.headers.length + ' columns on row ' + (detected.headerRowIndex + 1) + ' of "' + sheet.name + '".';
  }

  function renderFilenameRulesEditor(rules) {
    var container = $('filenameRulesList');
    container.innerHTML = '';
    (rules || []).forEach(function (rule) {
      addFilenameRuleRow(rule);
    });
  }

  function addFilenameRuleRow(rule) {
    var row = document.createElement('div');
    row.className = 'rule-row filename-rule-row';
    row.innerHTML =
      '<select class="select rule-type">' +
      '<option value="contains"' + ((rule && rule.type === 'contains') ? ' selected' : '') + '>Contains</option>' +
      '<option value="startsWith"' + ((rule && rule.type === 'startsWith') ? ' selected' : '') + '>Starts With</option>' +
      '<option value="regex"' + ((rule && rule.type === 'regex') ? ' selected' : '') + '>Regex</option>' +
      '</select>' +
      '<input type="text" class="input rule-value" placeholder="Keyword or pattern" value="' + escapeHtml(rule ? rule.value : '') + '">' +
      '<button type="button" class="btn btn-ghost btn-sm remove-row-btn" style="color:var(--danger)">&times;</button>';
    row.querySelector('.remove-row-btn').addEventListener('click', function () { row.remove(); });
    $('filenameRulesList').appendChild(row);
  }

  function renderGreetingRulesEditor(rules) {
    var container = $('greetingRulesList');
    container.innerHTML = '';
    (rules || []).forEach(function (rule) {
      addGreetingRuleRow(rule);
    });
  }

  function addGreetingRuleRow(rule) {
    var row = document.createElement('div');
    row.className = 'rule-row greeting-rule-row';
    row.innerHTML =
      '<select class="select gr-type">' +
      '<option value="filenameStartsWith"' + ((rule && rule.matchType === 'filenameStartsWith') ? ' selected' : '') + '>File Starts With</option>' +
      '<option value="filenameContains"' + ((rule && rule.matchType === 'filenameContains') ? ' selected' : '') + '>File Contains</option>' +
      '<option value="filenameRegex"' + ((rule && rule.matchType === 'filenameRegex') ? ' selected' : '') + '>File Regex</option>' +
      '</select>' +
      '<input type="text" class="input gr-pattern" placeholder="e.g. ABS" value="' + escapeHtml(rule ? rule.pattern : '') + '">' +
      '<input type="text" class="input gr-greeting" placeholder="Hi CO3 Team," value="' + escapeHtml(rule ? rule.greeting : '') + '">' +
      '<button type="button" class="btn btn-ghost btn-sm remove-row-btn" style="color:var(--danger)">&times;</button>';
    row.querySelector('.remove-row-btn').addEventListener('click', function () { row.remove(); });
    $('greetingRulesList').appendChild(row);
  }

  function renderSubmissionTypesEditor(types) {
    var container = $('submissionTypesList');
    container.innerHTML = '';
    (types || []).forEach(function (st) {
      addSubmissionTypeCard(st);
    });
  }

  function addSubmissionTypeCard(st) {
    var card = document.createElement('div');
    card.className = 'sub-type-card';
    var stripVal = (st && st.stripExtensions === true) ? 'true' : (st && st.stripExtensions === false) ? 'false' : 'inherit';

    card.innerHTML =
      '<div class="form-row-2">' +
        '<div class="field-group"><label>Type Name</label><input type="text" class="input st-label" placeholder="e.g. VFX, VZERO, EXR" value="' + escapeHtml(st ? (st.label || st.id) : '') + '"></div>' +
        '<div class="field-group"><label>Match Keywords (comma-sep)</label><input type="text" class="input st-keywords" placeholder="e.g. VZERO, V0" value="' + escapeHtml(st && st.matchKeywords ? st.matchKeywords.join(', ') : '') + '"></div>' +
      '</div>' +
      '<div class="field-group"><label>To Recipients (comma or semicolon separated)</label><input type="text" class="input st-to" placeholder="recipient@studio.com" value="' + escapeHtml(st && st.to ? st.to.join(', ') : '') + '"></div>' +
      '<div class="field-group"><label>CC Recipients</label><input type="text" class="input st-cc" placeholder="cc@studio.com" value="' + escapeHtml(st && st.cc ? st.cc.join(', ') : '') + '"></div>' +
      '<div class="form-row-2">' +
        '<div class="field-group"><label>Subject Template</label><input type="text" class="input st-subject" value="' + escapeHtml((st && st.subjectTemplate) || '{filename}') + '"></div>' +
        '<div class="field-group"><label>Greeting Override (optional)</label><input type="text" class="input st-greeting" placeholder="Leave blank to use project greeting" value="' + escapeHtml((st && st.greetingOverride) || '') + '"></div>' +
      '</div>' +
      '<div class="field-group"><label>Email Body Template</label><textarea class="textarea st-body" rows="5">' + escapeHtml((st && st.bodyTemplate) || Storage.DEFAULT_BODY_TEMPLATE) + '</textarea></div>' +
      '<div class="card-header-row">' +
        '<label class="checkbox-inline"><input type="checkbox" class="st-default"' + (st && st.isDefault ? ' checked' : '') + '><span>Default fallback type</span></label>' +
        '<select class="select-compact st-strip">' +
          '<option value="inherit"' + (stripVal === 'inherit' ? ' selected' : '') + '>Ext removal: Inherit</option>' +
          '<option value="true"' + (stripVal === 'true' ? ' selected' : '') + '>Remove .mov/.exr</option>' +
          '<option value="false"' + (stripVal === 'false' ? ' selected' : '') + '>Keep extensions</option>' +
        '</select>' +
        '<button type="button" class="btn btn-ghost btn-sm remove-st-btn" style="color:var(--danger)">Remove</button>' +
      '</div>';

    card.querySelector('.remove-st-btn').addEventListener('click', function () {
      card.remove();
    });
    $('submissionTypesList').appendChild(card);
  }

  function saveProjectFromForm(ev) {
    ev.preventDefault();
    var id = $('editProjectId').value.trim();
    var name = $('editProjectName').value.trim();
    var shotColumn = $('editShotColumn').value.trim();
    if (!name || !shotColumn) {
      showStatus('Project Name and Shot Name Column are required.', 'error');
      return;
    }

    var filenameRules = [];
    document.querySelectorAll('.filename-rule-row').forEach(function (row) {
      var val = row.querySelector('.rule-value').value.trim();
      if (val) {
        filenameRules.push({ type: row.querySelector('.rule-type').value, value: val });
      }
    });

    var greetingRules = [];
    document.querySelectorAll('.greeting-rule-row').forEach(function (row) {
      var pat = row.querySelector('.gr-pattern').value.trim();
      var gr = row.querySelector('.gr-greeting').value.trim();
      if (pat && gr) {
        greetingRules.push({ matchType: row.querySelector('.gr-type').value, pattern: pat, greeting: gr });
      }
    });

    var submissionTypes = [];
    var invalidEmails = [];
    document.querySelectorAll('.sub-type-card').forEach(function (card) {
      var label = card.querySelector('.st-label').value.trim() || 'VFX';
      var toList = Storage.parseEmailList(card.querySelector('.st-to').value);
      var ccList = Storage.parseEmailList(card.querySelector('.st-cc').value);

      toList.concat(ccList).forEach(function (e) {
        if (!Storage.isValidEmail(e)) invalidEmails.push(e);
      });

      var stripSel = card.querySelector('.st-strip').value;
      var stripVal = stripSel === 'true' ? true : stripSel === 'false' ? false : null;

      submissionTypes.push({
        id: label.toUpperCase().replace(/\s+/g, '_'),
        label: label,
        isDefault: card.querySelector('.st-default').checked,
        matchKeywords: card.querySelector('.st-keywords').value.split(',').map(function (s) { return s.trim(); }).filter(Boolean),
        to: toList,
        cc: ccList,
        subjectTemplate: card.querySelector('.st-subject').value.trim() || '{filename}',
        bodyTemplate: card.querySelector('.st-body').value,
        greetingOverride: card.querySelector('.st-greeting').value.trim(),
        stripExtensions: stripVal
      });
    });

    if (invalidEmails.length > 0) {
      showStatus('Invalid email address(es): ' + invalidEmails.join(', '), 'error');
      return;
    }

    var newProj = {
      id: id || ('proj_' + name.toLowerCase().replace(/[^a-z0-9]+/g, '_') + '_' + Date.now()),
      name: name,
      enabled: $('editProjectEnabled').checked,
      shotPrefix: $('editShotPrefix').value.trim(),
      shotColumn: shotColumn,
      versionColumn: $('editVersionColumn').value.trim(),
      worksheetName: $('editWorksheet').value.trim(),
      headerRow: parseInt($('editHeaderRow').value, 10) || 0,
      stripExtensions: $('editStripExtensions').checked,
      filenameRules: filenameRules,
      defaultGreeting: $('editDefaultGreeting').value.trim() || 'Hi Team,',
      greetingRules: greetingRules,
      submissionTypes: submissionTypes
    };

    if (id) {
      var idx = -1;
      for (var i = 0; i < settings.projects.length; i++) {
        if (settings.projects[i].id === id) { idx = i; break; }
      }
      if (idx !== -1) settings.projects[idx] = newProj;
      else settings.projects.push(newProj);
    } else {
      settings.projects.push(newProj);
    }

    Storage.saveSettings(settings);
    showProjectsListView();
    showStatus('Saved project "' + newProj.name + '".', 'success');

    // Recompute any open attachments in Submission Manager
    attachmentsState.forEach(function (att) {
      if (!att.selectedProjectId || att.selectedProjectId === newProj.id) {
        var det = Detector.detectProject(att.name, att.workbook, settings.projects);
        att.detection = det;
        if (det.status === 'matched') att.selectedProjectId = det.project.id;
        recomputeAttachmentState(att);
      }
    });
    renderSubmissionManager();
  }

  // --- SETTINGS TAB ---
  function renderSettingsTab() {
    $('setAutoDetectOnAttach').checked = settings.general.autoDetectOnAttach !== false;
    $('setPreserveSignature').checked = settings.general.preserveSignature !== false;
    $('setBlankLineEpisodes').checked = settings.general.blankLineBetweenEpisodes !== false;
    $('setStripExtensionsDefault').checked = settings.general.stripExtensionsDefault !== false;
    $('setDateFormat').value = settings.general.dateFormat || 'YYYY-MM-DD';

    var st = Bridge.getState();
    $('diagnosticsBox').innerHTML =
      '<div><strong>Host:</strong> ' + escapeHtml(st.hostName) + ' (' + escapeHtml(st.platform) + ')</div>' +
      '<div><strong>Compose Attachment API (1.8+):</strong> ' + (st.supportsAttachmentsApi ? 'Supported' : 'Not available (use Load Local File)') + '</div>' +
      '<div><strong>Auto AttachmentsChanged Event:</strong> ' + (st.supportsAttachmentsEvent ? 'Active' : 'Use Refresh Attachments button') + '</div>' +
      '<div><strong>External AI / Cloud Uploads:</strong> Disabled (100% offline local parsing)</div>';
  }

  // --- WIRE EVENTS ---
  function bindEvents() {
    document.querySelectorAll('.tab-btn').forEach(function (btn) {
      btn.addEventListener('click', function () {
        switchTab(btn.dataset.tab);
      });
    });

    $('btnRefreshAttachments').addEventListener('click', refreshOutlookAttachments);

    $('localFileInput').addEventListener('change', function (e) {
      handleLocalFiles(e.target.files);
      e.target.value = '';
    });

    $('btnQuickManageProjects').addEventListener('click', function () {
      switchTab('projects');
    });

    $('btnQuickAddProject').addEventListener('click', function () {
      switchTab('projects');
      openProjectEditor({}, true);
    });

    $('btnAddNewProject').addEventListener('click', function () {
      openProjectEditor({}, true);
    });

    $('btnCreateFromAttachment').addEventListener('click', function () {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      var baseName = TemplateEngine.stripFileExtension(cur.name);
      var firstWord = baseName.split(/[_\-\s]+/)[0] || baseName;
      switchTab('projects');
      openProjectEditor({
        name: firstWord,
        enabled: true,
        filenameRules: [{ type: 'contains', value: firstWord }]
      }, true, cur.workbook, cur.name);
    });

    $('selProjectOverride').addEventListener('change', function (e) {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      cur.selectedProjectId = e.target.value;
      cur.selectedSubmissionTypeId = '';
      var proj = getProjectById(cur.selectedProjectId);
      if (proj) cur.stripExtensions = proj.stripExtensions !== false;
      recomputeAttachmentState(cur);
      renderSubmissionManager();
    });

    $('selSubmissionType').addEventListener('change', function (e) {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      cur.selectedSubmissionTypeId = e.target.value;
      recomputeAttachmentState(cur);
      renderSubmissionManager();
    });

    $('selWorksheet').addEventListener('change', function (e) {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      cur.selectedWorksheet = e.target.value;
      recomputeAttachmentState(cur);
      renderSubmissionManager();
    });

    $('chkStripExtensions').addEventListener('change', function (e) {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      cur.stripExtensions = e.target.checked;
      recomputeAttachmentState(cur);
      renderSubmissionManager();
    });

    $('btnGenerateEmail').addEventListener('click', function () {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      recomputeAttachmentState(cur);
      renderSubmissionManager();
      showStatus('Email preview regenerated.', 'success');
    });

    $('btnApplyToDraft').addEventListener('click', function () {
      var cur = attachmentsState[activeAttachmentIdx];
      if (!cur) return;
      var toList = Storage.parseEmailList($('prevTo').value);
      var ccList = Storage.parseEmailList($('prevCc').value);
      var subject = $('prevSubject').value;
      var bodyText = $('prevBody').value;

      var invalid = toList.concat(ccList).filter(function (e) { return !Storage.isValidEmail(e); });
      if (invalid.length > 0) {
        showStatus('Invalid email address(es): ' + invalid.join(', '), 'error');
        return;
      }

      var draftPayload = {
        to: toList,
        cc: ccList,
        subject: subject,
        bodyHtml: TemplateEngine.plainTextToHtml(bodyText)
      };

      Bridge.applyDraftToOutlook(draftPayload, {
        preserveSignature: settings.general.preserveSignature !== false
      }).then(function (res) {
        var msg = 'Draft populated in Outlook (signature preserved). Review and click Send manually.';
        if (!res.appliedTo) {
          msg = 'Subject & body applied. Note: To field was empty — add recipients before sending.';
        }
        showStatus(msg, res.appliedTo ? 'success' : 'warn');
      }).catch(function (err) {
        showStatus(err.message, 'error');
      });
    });

    $('btnCopyDraft').addEventListener('click', function () {
      var text =
        'To: ' + $('prevTo').value + '\n' +
        'CC: ' + $('prevCc').value + '\n' +
        'Subject: ' + $('prevSubject').value + '\n\n' +
        $('prevBody').value;
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(text).then(function () {
          showStatus('Draft copied to clipboard for a separate email.', 'success');
        });
      } else {
        showStatus('Clipboard API unavailable in this view.', 'warn');
      }
    });

    // Project Editor
    $('btnBackToProjects').addEventListener('click', showProjectsListView);
    $('btnCancelEditProject').addEventListener('click', showProjectsListView);
    $('projectForm').addEventListener('submit', saveProjectFromForm);
    $('btnAddFilenameRule').addEventListener('click', function () { addFilenameRuleRow({}); });
    $('btnAddGreetingRule').addEventListener('click', function () { addGreetingRuleRow({}); });
    $('btnAddSubmissionType').addEventListener('click', function () { addSubmissionTypeCard({}); });
    $('btnAutoDetectHeaders').addEventListener('click', autoDetectSampleHeaders);

    $('sampleFileInput').addEventListener('change', function (e) {
      var file = e.target.files && e.target.files[0];
      if (!file) return;
      var reader = new FileReader();
      reader.onload = function (ev) {
        try {
          var wb = Reader.parseFile(file.name, ev.target.result);
          applySampleWorkbookToEditor(wb, file.name);
        } catch (err) {
          showStatus('Sample parse error: ' + err.message, 'error');
        }
      };
      reader.readAsArrayBuffer(file);
      e.target.value = '';
    });

    // Settings
    $('btnSaveGeneralSettings').addEventListener('click', function () {
      settings.general.autoDetectOnAttach = $('setAutoDetectOnAttach').checked;
      settings.general.preserveSignature = $('setPreserveSignature').checked;
      settings.general.blankLineBetweenEpisodes = $('setBlankLineEpisodes').checked;
      settings.general.stripExtensionsDefault = $('setStripExtensionsDefault').checked;
      settings.general.dateFormat = $('setDateFormat').value;
      Storage.saveSettings(settings);
      showStatus('General settings saved.', 'success');
    });

    $('btnExportSettings').addEventListener('click', function () {
      var json = Storage.exportSettingsJson(settings);
      var blob = new Blob([json], { type: 'application/json' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url;
      a.download = 'abv-submission-manager-settings.json';
      a.click();
      URL.revokeObjectURL(url);
      showStatus('Exported project settings JSON.', 'success');
    });

    $('importSettingsInput').addEventListener('change', function (e) {
      var file = e.target.files && e.target.files[0];
      if (!file) return;
      var reader = new FileReader();
      reader.onload = function (ev) {
        try {
          settings = Storage.importSettingsJson(ev.target.result);
          Storage.saveSettings(settings);
          renderProjectsList();
          showStatus('Imported project settings successfully.', 'success');
        } catch (err) {
          showStatus('Import failed: ' + err.message, 'error');
        }
      };
      reader.readAsText(file);
      e.target.value = '';
    });

    $('btnResetDefaults').addEventListener('click', function () {
      settings = Storage.resetToDefaults();
      renderProjectsList();
      renderSettingsTab();
      showStatus('Reset all settings to defaults.', 'info');
    });
  }

  // --- INIT ---
  document.addEventListener('DOMContentLoaded', function () {
    bindEvents();
    Bridge.init(
      function onReady(st) {
        // Reload settings after Office.onReady so Outlook roamingSettings are available
        settings = Storage.loadSettings();
        renderProjectsList();
        $('hostStatusBadge').textContent = st.isOutlook
          ? ('Outlook (' + st.platform + ') · Local Parser')
          : 'Browser Mode · Local Parser';
        if (st.isOutlook && st.supportsAttachmentsApi && settings.general.autoDetectOnAttach) {
          refreshOutlookAttachments();
        }
      },
      function onAttachmentsChanged() {
        if (settings.general.autoDetectOnAttach) {
          refreshOutlookAttachments();
        }
      }
    );
  });
})();
