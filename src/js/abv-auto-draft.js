/* global Office, ABVStorage, ABVXlsxReader, ABVExtractor, ABVDetector, ABVTemplateEngine, ABVOutlookBridge */
(function (root) {
  'use strict';

  var BASE_URL = 'https://kumarsoln.github.io/abv-submission-manager/src/js/';
  var DEPENDENCIES = [
    { file: 'storage.js', globalName: 'ABVStorage' },
    { file: 'xlsx-reader.js', globalName: 'ABVXlsxReader' },
    { file: 'extractor.js', globalName: 'ABVExtractor' },
    { file: 'detector.js', globalName: 'ABVDetector' },
    { file: 'template-engine.js', globalName: 'ABVTemplateEngine' },
    { file: 'outlook-bridge.js', globalName: 'ABVOutlookBridge' }
  ];

  var _depsPromise = null;

  function getGlobal() {
    if (typeof globalThis !== 'undefined') return globalThis;
    if (typeof self !== 'undefined') return self;
    if (typeof window !== 'undefined') return window;
    return root || {};
  }

  function loadScriptTag(dep) {
    var g = getGlobal();
    if (g[dep.globalName]) return Promise.resolve(true);

    return new Promise(function (resolve, reject) {
      var id = 'abv-dep-' + dep.globalName;
      var existing = document.getElementById(id);
      if (existing) {
        if (g[dep.globalName]) {
          resolve(true);
          return;
        }
        existing.remove();
      }

      var s = document.createElement('script');
      s.id = id;
      s.type = 'text/javascript';
      s.async = true;
      s.src = BASE_URL + dep.file + '?t=' + Date.now();
      var timer = setTimeout(function () {
        reject(new Error('Timeout loading ' + dep.file));
      }, 4000);

      s.onload = function () {
        clearTimeout(timer);
        if (g[dep.globalName]) resolve(true);
        else reject(new Error('Global missing after loading ' + dep.file));
      };
      s.onerror = function () {
        clearTimeout(timer);
        reject(new Error('Failed to load ' + dep.file));
      };

      (document.head || document.documentElement).appendChild(s);
    });
  }

  function loadViaFetch(dep) {
    var g = getGlobal();
    if (g[dep.globalName]) return Promise.resolve(true);

    var url = BASE_URL + dep.file + '?t=' + Date.now();
    return fetch(url, { mode: 'cors', cache: 'no-store' })
      .then(function (res) {
        if (!res || !res.ok) throw new Error('HTTP error loading ' + dep.file);
        return res.text();
      })
      .then(function (code) {
        (new Function(code))();
        if (!g[dep.globalName]) throw new Error('Global missing after evaluating ' + dep.file);
        return true;
      });
  }

  function ensureDependencies() {
    var g = getGlobal();
    var allLoaded = DEPENDENCIES.every(function (d) { return !!g[d.globalName]; });
    if (allLoaded) return Promise.resolve(g);

    if (_depsPromise) return _depsPromise;

    if (typeof document !== 'undefined') {
      _depsPromise = Promise.all(DEPENDENCIES.map(loadScriptTag))
        .then(function () { return g; });
    } else if (typeof importScripts === 'function') {
      try {
        var missing = DEPENDENCIES.filter(function (d) { return !g[d.globalName]; });
        missing.forEach(function (d) {
          importScripts(BASE_URL + d.file + '?t=' + Date.now());
        });
        _depsPromise = Promise.resolve(g);
      } catch (e) {
        _depsPromise = Promise.all(DEPENDENCIES.map(loadViaFetch))
          .then(function () { return g; });
      }
    } else if (typeof fetch === 'function') {
      _depsPromise = Promise.all(DEPENDENCIES.map(loadViaFetch))
        .then(function () { return g; });
    } else {
      return Promise.reject(new Error('No script loader available for ABV Auto-Draft.'));
    }

    _depsPromise = _depsPromise.catch(function (err) {
      _depsPromise = null;
      throw err;
    });
    return _depsPromise;
  }

  function loadEffectiveSettings(Storage) {
    var defaults = Storage.createDefaultSettings();

    // 1. Check roamingSettings (may hold saved config from the active add-in context)
    try {
      if (typeof Office !== 'undefined' && Office.context && Office.context.roamingSettings) {
        var raw = Office.context.roamingSettings.get(Storage.STORAGE_KEY);
        if (raw) {
          var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
          if (parsed && Array.isArray(parsed.projects) && parsed.projects.length > 0) {
            return {
              version: parsed.version || 1,
              general: Object.assign({}, defaults.general, parsed.general || {}),
              projects: parsed.projects
            };
          }
        }
      }
    } catch (e) {
      // fall through to localStorage / defaults
    }

    // 2. Fall back to Storage.loadSettings() (localStorage -> defaults)
    return Storage.loadSettings();
  }

  function showNotification(item, message, isError) {
    return new Promise(function (resolve) {
      if (!item || !item.notificationMessages || typeof item.notificationMessages.replaceAsync !== 'function') {
        resolve();
        return;
      }
      var msgType = isError
        ? Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage
        : Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage;
      var payload = {
        type: msgType,
        message: String(message || '').slice(0, 150)
      };
      if (!isError) {
        payload.icon = 'Icon.16x16';
        payload.persistent = false;
      }
      try {
        item.notificationMessages.replaceAsync('abvAutoDraftStatus', payload, function () {
          resolve();
        });
      } catch (e) {
        resolve();
      }
    });
  }

  function getCurrentSubject(item) {
    return new Promise(function (resolve) {
      if (!item || !item.subject || typeof item.subject.getAsync !== 'function') {
        resolve('');
        return;
      }
      item.subject.getAsync(function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) {
          resolve(String(res.value || '').trim());
        } else {
          resolve('');
        }
      });
    });
  }

  async function processAttachmentAutoDraft(item, event) {
    var targetItem = item || (typeof Office !== 'undefined' && Office.context && Office.context.mailbox && Office.context.mailbox.item);
    if (!targetItem) return { ok: false, reason: 'no_item' };

    var g = await ensureDependencies();
    var Storage = g.ABVStorage;
    var Reader = g.ABVXlsxReader;
    var Extractor = g.ABVExtractor;
    var Detector = g.ABVDetector;
    var TemplateEngine = g.ABVTemplateEngine;
    var Bridge = g.ABVOutlookBridge;

    var settings = loadEffectiveSettings(Storage);
    if (settings.general && settings.general.autoDetectOnAttach === false) {
      return { ok: false, reason: 'disabled' };
    }

    var attResult = await Bridge.fetchComposeAttachments();
    if (!attResult.available || !attResult.attachments || attResult.attachments.length === 0) {
      return { ok: false, reason: 'no_supported_attachments' };
    }

    var addedName = event && event.attachmentDetails && event.attachmentDetails.name
      ? String(event.attachmentDetails.name).trim().toLowerCase()
      : '';

    var candidates = attResult.attachments.filter(function (att) { return att && !att.error && att.content; });
    if (addedName) {
      var exact = candidates.filter(function (att) { return String(att.name || '').trim().toLowerCase() === addedName; });
      if (exact.length > 0) candidates = exact;
    }

    if (candidates.length === 0) {
      return { ok: false, reason: 'unreadable_attachments' };
    }

    var matched = null;
    var ambiguous = null;

    for (var i = 0; i < candidates.length; i++) {
      var att = candidates[i];
      var wb;
      try {
        wb = Reader.parseFile(att.name, att.content);
      } catch (parseErr) {
        continue;
      }

      var detection = Detector.detectProject(att.name, wb, settings.projects);
      if (detection && detection.status === 'matched' && detection.project) {
        matched = { att: att, workbook: wb, project: detection.project };
        break;
      }
      if (detection && detection.status === 'ambiguous' && !ambiguous) {
        ambiguous = { att: att, candidates: detection.candidates || [] };
      }
    }

    if (!matched) {
      if (ambiguous) {
        await showNotification(
          targetItem,
          'Multiple projects matched "' + ambiguous.att.name + '". Open ABV Submission Manager to select one.',
          false
        );
      }
      return { ok: false, reason: ambiguous ? 'ambiguous' : 'no_project_match' };
    }

    var project = matched.project;
    var filename = matched.att.name;
    var workbook = matched.workbook;

    var prelimExt = Extractor.extractShots(workbook, {
      worksheetName: project.worksheetName,
      headerRow: project.headerRow,
      shotColumn: project.shotColumn,
      versionColumn: project.versionColumn,
      shotPrefix: project.shotPrefix,
      stripExtensions: project.stripExtensions !== false,
      blankLineBetweenEpisodes: settings.general.blankLineBetweenEpisodes
    });

    var subType = Detector.detectSubmissionType(filename, workbook, project, prelimExt.shots);
    var effectiveStrip = (subType && subType.stripExtensions !== null && subType.stripExtensions !== undefined)
      ? subType.stripExtensions
      : (project.stripExtensions !== false);

    var finalExt = Extractor.extractShots(workbook, {
      worksheetName: project.worksheetName,
      headerRow: project.headerRow,
      shotColumn: project.shotColumn,
      versionColumn: project.versionColumn,
      shotPrefix: project.shotPrefix,
      stripExtensions: effectiveStrip,
      blankLineBetweenEpisodes: settings.general.blankLineBetweenEpisodes
    });

    var draft = TemplateEngine.generateEmailContent({
      filename: filename,
      project: project,
      submissionType: subType,
      extraction: finalExt,
      general: settings.general
    });

    var existingSubject = await getCurrentSubject(targetItem);
    var isSameDraft = existingSubject && draft.subject &&
      existingSubject.toLowerCase() === String(draft.subject).trim().toLowerCase();

    var applyRes = await Bridge.applyDraftToOutlook(draft, {
      preserveSignature: settings.general.preserveSignature !== false
    });

    var summary = 'ABV Auto-Draft: ' + project.name + ' (' + (subType ? (subType.label || subType.id) : 'VFX') +
      ', ' + (finalExt.shotCount || 0) + ' shots)';
    if (!applyRes.appliedTo) {
      summary += ' — add To recipients before sending.';
    }
    if (!isSameDraft || !applyRes.appliedTo) {
      await showNotification(targetItem, summary, false);
    }

    return {
      ok: true,
      project: project.name,
      submissionType: subType ? (subType.label || subType.id) : 'VFX',
      shotCount: finalExt.shotCount || 0,
      applied: applyRes
    };
  }

  getGlobal().abvProcessAttachmentAutoDraft = processAttachmentAutoDraft;
}(typeof self !== 'undefined' ? self : this));
