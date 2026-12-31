(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.ABVOutlookBridge = factory();
  }
}(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  var state = {
    isOfficeReady: false,
    isOutlook: false,
    hostName: 'Standalone Browser',
    platform: 'Web',
    supportsAttachmentsApi: false,
    supportsAttachmentsEvent: false
  };

  function init(onReadyCallback, onAttachmentsChangedCallback) {
    if (typeof Office === 'undefined' || !Office.onReady) {
      state.isOfficeReady = true;
      state.isOutlook = false;
      if (onReadyCallback) onReadyCallback(state);
      return;
    }

    Office.onReady(function (info) {
      state.isOfficeReady = true;
      state.isOutlook = (info.host === Office.HostType.Outlook);
      state.hostName = info.host || 'Browser';
      state.platform = info.platform || 'Web';

      var item = Office.context && Office.context.mailbox && Office.context.mailbox.item;
      if (item) {
        state.supportsAttachmentsApi =
          typeof item.getAttachmentsAsync === 'function' &&
          typeof item.getAttachmentContentAsync === 'function';

        if (typeof item.addHandlerAsync === 'function' &&
            Office.EventType && Office.EventType.AttachmentsChanged) {
          try {
            item.addHandlerAsync(Office.EventType.AttachmentsChanged, function () {
              if (onAttachmentsChangedCallback) onAttachmentsChangedCallback();
            }, function (res) {
              state.supportsAttachmentsEvent = (res.status === Office.AsyncResultStatus.Succeeded);
            });
          } catch (e) {
            state.supportsAttachmentsEvent = false;
          }
        }
      }

      if (onReadyCallback) onReadyCallback(state);
    });
  }

  function isSupportedAttachmentName(name) {
    var lower = String(name || '').toLowerCase();
    return lower.endsWith('.csv') || lower.endsWith('.xlsx') || lower.endsWith('.xls');
  }

  function getAttachmentContent(item, attachment) {
    return new Promise(function (resolve, reject) {
      item.getAttachmentContentAsync(attachment.id, function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded && res.value) {
          resolve({
            id: attachment.id,
            name: attachment.name,
            size: attachment.size,
            format: res.value.format,
            content: res.value.content
          });
        } else {
          reject(new Error((res.error && res.error.message) || ('Failed to read attachment: ' + attachment.name)));
        }
      });
    });
  }

  function fetchComposeAttachments() {
    return new Promise(function (resolve, reject) {
      var item = typeof Office !== 'undefined' && Office.context && Office.context.mailbox && Office.context.mailbox.item;
      if (!item || typeof item.getAttachmentsAsync !== 'function') {
        resolve({ available: false, reason: 'Outlook compose attachment API is not available in this context.', attachments: [] });
        return;
      }

      item.getAttachmentsAsync(function (res) {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          reject(new Error((res.error && res.error.message) || 'Failed to list attachments.'));
          return;
        }
        var all = res.value || [];
        var matching = all.filter(function (att) {
          return !att.isInline && att.attachmentType === Office.MailboxEnums.AttachmentType.File && isSupportedAttachmentName(att.name);
        });

        Promise.all(matching.map(function (att) {
          return getAttachmentContent(item, att).catch(function (err) {
            return { id: att.id, name: att.name, size: att.size, error: err.message };
          });
        })).then(function (loaded) {
          resolve({ available: true, attachments: loaded });
        });
      });
    });
  }

  function parseRecipientObject(entry) {
    var raw = String(entry || '').trim();
    var match = /^(.*?)<([^<>]+)>$/.exec(raw);
    if (match) {
      var addr = match[2].trim();
      var name = match[1].trim().replace(/^["']|["']$/g, '');
      return name ? { emailAddress: addr, displayName: name } : { emailAddress: addr };
    }
    return { emailAddress: raw };
  }

  function setRecipientsAsync(fieldObj, emails) {
    return new Promise(function (resolve, reject) {
      if (!fieldObj || typeof fieldObj.setAsync !== 'function') {
        resolve(false);
        return;
      }
      var formatted = (emails || []).map(parseRecipientObject);
      fieldObj.setAsync(formatted, function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(true);
        else reject(new Error((res.error && res.error.message) || 'Failed to update recipients.'));
      });
    });
  }

  function setSubjectAsync(item, subject) {
    return new Promise(function (resolve, reject) {
      if (!item.subject || typeof item.subject.setAsync !== 'function') {
        resolve(false);
        return;
      }
      item.subject.setAsync(subject, function (res) {
        if (res.status === Office.AsyncResultStatus.Succeeded) resolve(true);
        else reject(new Error((res.error && res.error.message) || 'Failed to set subject.'));
      });
    });
  }

  function setBodyPreservingSignature(item, bodyHtml, preserveSignature) {
    return new Promise(function (resolve, reject) {
      var wrapped = '<div data-abv-generated="true" style="font-family: Aptos, Calibri, Arial, sans-serif; font-size: 12pt; font-weight: normal;">' + bodyHtml + '</div>';
      if (!preserveSignature) {
        item.body.setAsync(wrapped, { coercionType: Office.CoercionType.Html }, function (res) {
          if (res.status === Office.AsyncResultStatus.Succeeded) resolve(true);
          else reject(new Error((res.error && res.error.message) || 'Failed to set email body.'));
        });
        return;
      }

      item.body.getAsync(Office.CoercionType.Html, function (getRes) {
        if (getRes.status === Office.AsyncResultStatus.Succeeded) {
          var existing = getRes.value || '';
          // Remove previously inserted ABV block if re-applying, keeping Outlook signature intact
          var cleaned = existing.replace(/<div[^>]*data-abv-generated="true"[^>]*>[\s\S]*?<\/div>(?:\s*<br\s*\/?>)*/i, '');
          var combined = wrapped + '<br>' + cleaned;
          item.body.setAsync(combined, { coercionType: Office.CoercionType.Html }, function (setRes) {
            if (setRes.status === Office.AsyncResultStatus.Succeeded) resolve(true);
            else reject(new Error((setRes.error && setRes.error.message) || 'Failed to update email body.'));
          });
        } else if (typeof item.body.prependAsync === 'function') {
          item.body.prependAsync(wrapped + '<br>', { coercionType: Office.CoercionType.Html }, function (prepRes) {
            if (prepRes.status === Office.AsyncResultStatus.Succeeded) resolve(true);
            else reject(new Error((prepRes.error && prepRes.error.message) || 'Failed to prepend email body.'));
          });
        } else {
          reject(new Error((getRes.error && getRes.error.message) || 'Failed to read existing email body.'));
        }
      });
    });
  }

  function applyDraftToOutlook(draft, options) {
    var opts = options || {};
    var item = typeof Office !== 'undefined' && Office.context && Office.context.mailbox && Office.context.mailbox.item;
    if (!item) {
      return Promise.reject(new Error('Not running inside an Outlook compose window.'));
    }

    var toList = (draft.to || []).slice();
    var ccList = (draft.cc || []).slice();
    var sender = String((typeof Office !== 'undefined' && Office.context && Office.context.mailbox && Office.context.mailbox.userProfile && Office.context.mailbox.userProfile.emailAddress) || '').trim().toLowerCase();
    var KUMAR = 'kumar@abvfxstudios.com';
    var NISHI = 'nishi@abvfxstudios.com';
    function entryAddr(e) { return parseRecipientObject(e).emailAddress.toLowerCase(); }
    if (sender === KUMAR) {
      toList = toList.filter(function (e) { return entryAddr(e) !== KUMAR; });
      ccList = ccList.filter(function (e) { return entryAddr(e) !== KUMAR; });
      if (!ccList.some(function (e) { return entryAddr(e) === NISHI; })) {
        ccList.push(NISHI);
      }
    } else if (sender === NISHI) {
      toList = toList.filter(function (e) { return entryAddr(e) !== NISHI; });
      ccList = ccList.filter(function (e) { return entryAddr(e) !== NISHI; });
      if (!ccList.some(function (e) { return entryAddr(e) === KUMAR; })) {
        ccList.push(KUMAR);
      }
    }

    var tasks = [];
    if (toList.length > 0) {
      tasks.push(setRecipientsAsync(item.to, toList));
    }
    if (ccList.length > 0) {
      tasks.push(setRecipientsAsync(item.cc, ccList));
    }
    if (draft.subject !== undefined) {
      tasks.push(setSubjectAsync(item, draft.subject));
    }
    if (draft.bodyHtml !== undefined) {
      tasks.push(setBodyPreservingSignature(item, draft.bodyHtml, opts.preserveSignature !== false));
    }

    return Promise.all(tasks).then(function () {
      return {
        appliedTo: toList.length > 0,
        appliedCc: ccList.length > 0,
        appliedSubject: true,
        appliedBody: true
      };
    });
  }

  return {
    getState: function () { return state; },
    init: init,
    fetchComposeAttachments: fetchComposeAttachments,
    applyDraftToOutlook: applyDraftToOutlook
  };
}));
