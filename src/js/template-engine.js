(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ABVTemplateEngine = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  function stripFileExtension(filename) {
    return String(filename || '').replace(/\.[^/.]+$/, '');
  }

  function formatDate(dateObj, format) {
    var d = dateObj || new Date();
    var yyyy = String(d.getFullYear());
    var mm = String(d.getMonth() + 1).padStart(2, '0');
    var dd = String(d.getDate()).padStart(2, '0');
    if (format === 'DD-MM-YYYY') return dd + '-' + mm + '-' + yyyy;
    if (format === 'MM/DD/YYYY') return mm + '/' + dd + '/' + yyyy;
    return yyyy + '-' + mm + '-' + dd;
  }

  function resolveGreeting(filename, project, submissionType, generalSettings) {
    if (submissionType && submissionType.greetingOverride && submissionType.greetingOverride.trim()) {
      return submissionType.greetingOverride.trim();
    }
    var rules = (project && project.greetingRules) || [];
    var fname = String(filename || '');
    for (var i = 0; i < rules.length; i++) {
      var rule = rules[i];
      var pat = String(rule.pattern || '').trim();
      if (!pat) continue;
      if (rule.matchType === 'filenameStartsWith') {
        if (fname.toLowerCase().indexOf(pat.toLowerCase()) === 0) {
          return rule.greeting;
        }
      } else if (rule.matchType === 'filenameContains') {
        if (fname.toLowerCase().indexOf(pat.toLowerCase()) !== -1) {
          return rule.greeting;
        }
      } else if (rule.matchType === 'filenameRegex') {
        try {
          if (new RegExp(pat, 'i').test(fname)) return rule.greeting;
        } catch (e) {}
      }
    }
    if (project && project.defaultGreeting && project.defaultGreeting.trim()) {
      return project.defaultGreeting.trim();
    }
    return (generalSettings && generalSettings.defaultGreeting) || 'Hi Team,';
  }

  function applyVariables(template, vars) {
    return String(template || '').replace(/\{([a-zA-Z0-9_]+)\}/g, function (match, key) {
      if (Object.prototype.hasOwnProperty.call(vars, key)) {
        return vars[key] !== undefined && vars[key] !== null ? String(vars[key]) : '';
      }
      return match;
    });
  }

  function escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function plainTextToHtml(text) {
    var baseStyle = 'font-family: Aptos, Calibri, Arial, sans-serif; font-size: 12pt; font-weight: normal;';
    var lines = String(text || '').split(/\r?\n/);
    var htmlLines = lines.map(function (line) {
      if (line.trim() === '') return '<div style="' + baseStyle + '"><br></div>';
      var escaped = escapeHtml(line).replace(/\*\*([^*]+)\*\*/g, '<strong style="font-family: Aptos, Calibri, Arial, sans-serif; font-size: 12pt; font-weight: bold;">$1</strong>');
      return '<div style="' + baseStyle + '">' + escaped + '</div>';
    }).join('');
    return '<div style="' + baseStyle + '">' + htmlLines + '</div>';
  }

  function generateEmailContent(params) {
    var filename = params.filename || '';
    var project = params.project;
    var submissionType = params.submissionType;
    var extraction = params.extraction || {};
    var general = params.general || {};

    var baseFilename = stripFileExtension(filename);
    var greeting = resolveGreeting(filename, project, submissionType, general);

    var vars = {
      filename: baseFilename,
      project: (project && project.name) || 'Unknown Project',
      submission_type: (submissionType && (submissionType.label || submissionType.id)) || 'VFX',
      shot_count: extraction.shotCount !== undefined ? extraction.shotCount : 0,
      date: formatDate(params.date || new Date(), general.dateFormat),
      episode: extraction.episodeSummary || '',
      shot_list: extraction.shotListText || '',
      greeting: greeting
    };

    var subjectTemplate =
      (submissionType && submissionType.subjectTemplate) ||
      general.defaultSubjectTemplate ||
      '{filename}';

    var bodyTemplate =
      (submissionType && submissionType.bodyTemplate) ||
      general.defaultBodyTemplate ||
      '{greeting}\n\nWe have uploaded the following {submission_type} shots:\n\n{shot_list}\n\nThanks,';

    var subject = applyVariables(subjectTemplate, vars).trim() || baseFilename;
    var bodyText = applyVariables(bodyTemplate, vars);

    return {
      to: (submissionType && Array.isArray(submissionType.to)) ? submissionType.to.slice() : [],
      cc: (submissionType && Array.isArray(submissionType.cc)) ? submissionType.cc.slice() : [],
      subject: subject,
      bodyText: bodyText,
      bodyHtml: plainTextToHtml(bodyText),
      greeting: greeting,
      variables: vars
    };
  }

  return {
    stripFileExtension: stripFileExtension,
    formatDate: formatDate,
    resolveGreeting: resolveGreeting,
    applyVariables: applyVariables,
    plainTextToHtml: plainTextToHtml,
    generateEmailContent: generateEmailContent
  };
}));
