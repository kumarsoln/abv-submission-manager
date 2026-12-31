(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ABVStorage = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var STORAGE_KEY = 'abv_submission_manager_config_v1';

  var DEFAULT_BODY_TEMPLATE =
    '{greeting}\n\nWe have uploaded the following {submission_type} shots:\n\n{shot_list}\n\nThanks,';

  function createDefaultSettings() {
    return {
      version: 1,
      general: {
        stripExtensionsDefault: true,
        autoDetectOnAttach: true,
        preserveSignature: true,
        blankLineBetweenEpisodes: true,
        dateFormat: 'YYYY-MM-DD',
        defaultGreeting: 'Hi Team,',
        defaultSubjectTemplate: '{filename}',
        defaultBodyTemplate: DEFAULT_BODY_TEMPLATE
      },
      projects: [
        {
          id: 'proj_sfa',
          name: 'SFA',
          enabled: true,
          shotPrefix: 'SFA_',
          shotColumn: 'Version Name',
          versionColumn: '',
          worksheetName: '',
          headerRow: 0,
          stripExtensions: true,
          filenameRules: [
            { type: 'contains', value: 'SFA' }
          ],
          defaultGreeting: 'Hi Ricky and Emma,',
          greetingRules: [],
          submissionTypes: [
            {
              id: 'VFX',
              label: 'VFX',
              isDefault: true,
              matchKeywords: ['VFX'],
              to: [
                'ricky.macks@honeyvfx.com <ricky.macks@honeyvfx.com>',
                'emma.vivian@honeyvfx.com <emma.vivian@honeyvfx.com>',
                'chelsea.wynne@honeyvfx.com <chelsea.wynne@honeyvfx.com>',
                'sfaproduction@honeyvfx.com <sfaproduction@honeyvfx.com>',
                'sfaeditorial@honeyvfx.com <sfaeditorial@honeyvfx.com>'
              ],
              cc: [],
              subjectTemplate: 'ABV to SFAVFX | SHOTGUN : {filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded following shots for review\n\n{shot_list}',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'VZERO',
              label: 'VZERO',
              isDefault: false,
              matchKeywords: ['VZERO', 'V0', 'ZERO'],
              to: [
                'ricky.macks@honeyvfx.com <ricky.macks@honeyvfx.com>',
                'emma.vivian@honeyvfx.com <emma.vivian@honeyvfx.com>',
                'chelsea.wynne@honeyvfx.com <chelsea.wynne@honeyvfx.com>',
                'sfaproduction@honeyvfx.com <sfaproduction@honeyvfx.com>',
                'sfaeditorial@honeyvfx.com <sfaeditorial@honeyvfx.com>'
              ],
              cc: [],
              subjectTemplate: 'ABV to SFAVFX | SHOTGUN : {filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded following VZERO shots for review\n\n{shot_list}',
              greetingOverride: '',
              stripExtensions: null
            }
          ]
        },
        {
          id: 'proj_mech',
          name: 'MECH',
          enabled: true,
          shotPrefix: 'mech_',
          shotColumn: 'File Name',
          versionColumn: '',
          worksheetName: '',
          headerRow: 0,
          stripExtensions: true,
          filenameRules: [
            { type: 'contains', value: 'MECH' },
            { type: 'startsWith', value: 'ABS' }
          ],
          defaultGreeting: 'Hi Team,',
          greetingRules: [
            {
              matchType: 'filenameStartsWith',
              pattern: 'ABS',
              greeting: 'Hi CO3 Team,'
            }
          ],
          submissionTypes: [
            {
              id: 'VFX',
              label: 'VFX',
              isDefault: true,
              matchKeywords: ['VFX'],
              to: [
                'vfx.editor@billycampbell.net <vfx.editor@billycampbell.net>',
                'c.norrish@gmail.com <c.norrish@gmail.com>',
                'deborah_post@outlook.com <deborah_post@outlook.com>',
                'erider.film@gmail.com <erider.film@gmail.com>',
                'lmantini.tv@gmail.com <lmantini.tv@gmail.com>',
                'lorysimonetti13@gmail.com <lorysimonetti13@gmail.com>',
                'raph.hamm@gmail.com <raph.hamm@gmail.com>',
                'rashela.kokoshi@gmail.com <rashela.kokoshi@gmail.com>'
              ],
              cc: [],
              subjectTemplate: 'MECH_AB || {filename}',
              bodyTemplate: '{greeting}\n\nWe are uploading package **{filename}**, containing the following {shot_count} shots:\n\n{shot_list}',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'EXR',
              label: 'EXR',
              isDefault: false,
              matchKeywords: ['EXR'],
              to: [
                'vfx.editor@billycampbell.net <vfx.editor@billycampbell.net>',
                'c.norrish@gmail.com <c.norrish@gmail.com>',
                'deborah_post@outlook.com <deborah_post@outlook.com>',
                'erider.film@gmail.com <erider.film@gmail.com>',
                'lmantini.tv@gmail.com <lmantini.tv@gmail.com>',
                'lorysimonetti13@gmail.com <lorysimonetti13@gmail.com>',
                'raph.hamm@gmail.com <raph.hamm@gmail.com>',
                'rashela.kokoshi@gmail.com <rashela.kokoshi@gmail.com>'
              ],
              cc: [],
              subjectTemplate: 'MECH_AB || {filename}',
              bodyTemplate: '{greeting}\n\nWe are uploading package **{filename}**, containing the following {shot_count} shots:\n\n{shot_list}',
              greetingOverride: '',
              stripExtensions: false
            }
          ]
        },
        {
          id: 'proj_fk',
          name: 'FK',
          enabled: true,
          shotPrefix: 'FK_',
          shotColumn: 'Delivery Name',
          versionColumn: '',
          worksheetName: '',
          headerRow: 0,
          stripExtensions: true,
          filenameRules: [
            { type: 'contains', value: 'FK' }
          ],
          defaultGreeting: 'Hi Team,',
          greetingRules: [],
          submissionTypes: [
            {
              id: 'VFX',
              label: 'VFX',
              isDefault: true,
              matchKeywords: ['VFX'],
              to: [],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following VFX shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'VZERO',
              label: 'VZERO',
              isDefault: false,
              matchKeywords: ['VZERO'],
              to: [],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following VZERO shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'EXR',
              label: 'EXR',
              isDefault: false,
              matchKeywords: ['EXR'],
              to: [],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following EXR shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: false
            }
          ]
        },
        {
          id: 'proj_lm',
          name: 'LM',
          enabled: true,
          shotPrefix: 'LM_',
          shotColumn: 'Delivery Name',
          versionColumn: '',
          worksheetName: '',
          headerRow: 0,
          stripExtensions: true,
          filenameRules: [
            { type: 'contains', value: 'LM' }
          ],
          defaultGreeting: 'Hi Team,',
          greetingRules: [],
          submissionTypes: [
            {
              id: 'VFX',
              label: 'VFX',
              isDefault: true,
              matchKeywords: ['VFX'],
              to: [
                'Anthony J. Ceccomancini <acecco@hotmail.com>',
                'clint.beckwith@gmail.com <clint.beckwith@gmail.com>',
                'david@vandykevfx.com <david@vandykevfx.com>',
                'Kumar Gaurav <kumar@abvfxstudios.com>',
                'oconnor.blair14@gmail.com <oconnor.blair14@gmail.com>',
                'Travis H <avidchimp92lioness@gmail.com>'
              ],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following VFX shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'VZERO',
              label: 'VZERO',
              isDefault: false,
              matchKeywords: ['VZERO'],
              to: [
                'Anthony J. Ceccomancini <acecco@hotmail.com>',
                'clint.beckwith@gmail.com <clint.beckwith@gmail.com>',
                'david@vandykevfx.com <david@vandykevfx.com>',
                'Kumar Gaurav <kumar@abvfxstudios.com>',
                'oconnor.blair14@gmail.com <oconnor.blair14@gmail.com>',
                'Travis H <avidchimp92lioness@gmail.com>'
              ],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following VZERO shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: null
            },
            {
              id: 'EXR',
              label: 'EXR',
              isDefault: false,
              matchKeywords: ['EXR'],
              to: [
                'Anthony J. Ceccomancini <acecco@hotmail.com>',
                'clint.beckwith@gmail.com <clint.beckwith@gmail.com>',
                'david@vandykevfx.com <david@vandykevfx.com>',
                'Kumar Gaurav <kumar@abvfxstudios.com>',
                'oconnor.blair14@gmail.com <oconnor.blair14@gmail.com>',
                'Travis H <avidchimp92lioness@gmail.com>'
              ],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following EXR shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: false
            }
          ]
        },
        {
          id: 'proj_madison',
          name: 'Madison',
          enabled: false,
          shotPrefix: '',
          shotColumn: 'Version Name',
          versionColumn: '',
          worksheetName: '',
          headerRow: 0,
          stripExtensions: true,
          filenameRules: [
            { type: 'contains', value: 'Madison' }
          ],
          defaultGreeting: 'Hi Team,',
          greetingRules: [],
          submissionTypes: [
            {
              id: 'VFX',
              label: 'VFX',
              isDefault: true,
              matchKeywords: ['VFX'],
              to: [],
              cc: [],
              subjectTemplate: '{filename}',
              bodyTemplate: '{greeting}\n\nWe have uploaded the following VFX shots:\n\n{shot_list}\n\nThanks,',
              greetingOverride: '',
              stripExtensions: null
            }
          ]
        }
      ]
    };
  }

  function clone(obj) {
    return JSON.parse(JSON.stringify(obj));
  }

  function parseStoredSettings(raw, defaults) {
    if (!raw) return null;
    var parsed = typeof raw === 'string' ? JSON.parse(raw) : raw;
    if (parsed && Array.isArray(parsed.projects) && parsed.projects.length > 0) {
      return {
        version: parsed.version || 1,
        general: Object.assign({}, defaults.general, parsed.general || {}),
        projects: parsed.projects
      };
    }
    return null;
  }

  function loadSettings() {
    var defaults = createDefaultSettings();
    try {
      if (typeof localStorage !== 'undefined') {
        var fromLocal = parseStoredSettings(localStorage.getItem(STORAGE_KEY), defaults);
        if (fromLocal) return fromLocal;
      }
    } catch (e) {
      // ignore storage read error
    }
    try {
      if (typeof Office !== 'undefined' && Office.context && Office.context.roamingSettings) {
        var fromRoaming = parseStoredSettings(Office.context.roamingSettings.get(STORAGE_KEY), defaults);
        if (fromRoaming) {
          try {
            if (typeof localStorage !== 'undefined') {
              localStorage.setItem(STORAGE_KEY, JSON.stringify(fromRoaming, null, 2));
            }
          } catch (syncErr) {
            // ignore
          }
          return fromRoaming;
        }
      }
    } catch (e2) {
      // ignore roamingSettings read error
    }
    return defaults;
  }

  function saveSettings(settings) {
    var json = JSON.stringify(settings, null, 2);
    try {
      if (typeof localStorage !== 'undefined') {
        localStorage.setItem(STORAGE_KEY, json);
      }
    } catch (e) {
      // ignore
    }
    try {
      if (typeof Office !== 'undefined' && Office.context && Office.context.roamingSettings) {
        Office.context.roamingSettings.set(STORAGE_KEY, json);
        Office.context.roamingSettings.saveAsync();
      }
    } catch (e2) {
      // ignore
    }
    return settings;
  }

  function exportSettingsJson(settings) {
    return JSON.stringify(settings, null, 2);
  }

  function importSettingsJson(jsonText) {
    var parsed = JSON.parse(jsonText);
    if (!parsed || !Array.isArray(parsed.projects)) {
      throw new Error('Invalid settings JSON: missing "projects" array.');
    }
    var defaults = createDefaultSettings();
    return {
      version: parsed.version || 1,
      general: Object.assign({}, defaults.general, parsed.general || {}),
      projects: parsed.projects
    };
  }

  function resetToDefaults() {
    var defaults = createDefaultSettings();
    saveSettings(defaults);
    return defaults;
  }

  function parseEmailList(input) {
    if (Array.isArray(input)) {
      return input.map(function (s) { return String(s).trim(); }).filter(Boolean);
    }
    return String(input || '')
      .split(/[;,\n]+/)
      .map(function (s) { return s.trim(); })
      .filter(Boolean);
  }

  function parseEmailEntry(entry) {
    var raw = String(entry || '').trim();
    var match = /^(.*?)<([^<>]+)>$/.exec(raw);
    if (match) {
      var addr = match[2].trim();
      var name = match[1].trim().replace(/^["']|["']$/g, '');
      return { emailAddress: addr, displayName: name || addr };
    }
    return { emailAddress: raw, displayName: '' };
  }

  function isValidEmail(email) {
    var parsed = parseEmailEntry(email);
    return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(parsed.emailAddress);
  }

  return {
    STORAGE_KEY: STORAGE_KEY,
    DEFAULT_BODY_TEMPLATE: DEFAULT_BODY_TEMPLATE,
    createDefaultSettings: createDefaultSettings,
    loadSettings: loadSettings,
    saveSettings: saveSettings,
    exportSettingsJson: exportSettingsJson,
    importSettingsJson: importSettingsJson,
    resetToDefaults: resetToDefaults,
    parseEmailList: parseEmailList,
    parseEmailEntry: parseEmailEntry,
    isValidEmail: isValidEmail,
    clone: clone
  };
}));
