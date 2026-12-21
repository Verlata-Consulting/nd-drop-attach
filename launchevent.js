/* ND Drop v2 – shared core. ES2015 only, no DOM at top level (classic Outlook JS runtime). */
var NDV2 = (function () {
  var ID_RX = /\d{4}-\d{4}-\d{4}/g;
  var IMG_RX = /<img\b[^>]*\balt\s*=\s*["']?ND:([^"'>]+)["']?[^>]*>/i;
  var MIME_EXT = {
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
    'application/msword': 'doc', 'application/pdf': 'pdf',
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': 'xlsx',
    'application/vnd.ms-excel': 'xls',
    'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
    'message/rfc822': 'eml', 'application/vnd.ms-outlook': 'msg', 'text/plain': 'txt'
  };

  /* ---------- storage (OfficeRuntime.storage → localStorage → roaming) ---------- */
  function hasORS() { return typeof OfficeRuntime !== 'undefined' && OfficeRuntime.storage; }
  function hasLS() { try { return typeof localStorage !== 'undefined' && localStorage; } catch (e) { return false; } }
  function getItem(k) {
    var p = hasORS() ? OfficeRuntime.storage.getItem(k).catch(function () { return null; }) : Promise.resolve(null);
    return p.then(function (v) {
      if (v) return v;
      if (hasLS()) { var l = localStorage.getItem(k); if (l) return l; }
      try { var r = Office.context.roamingSettings.get(k); if (r) return r; } catch (e) {}
      return null;
    });
  }
  function setItem(k, v, roam) {
    var ps = [];
    if (hasORS()) ps.push(OfficeRuntime.storage.setItem(k, v).catch(function () {}));
    if (hasLS()) { try { localStorage.setItem(k, v); } catch (e) {} }
    if (roam) {
      ps.push(new Promise(function (res) {
        try { Office.context.roamingSettings.set(k, v); Office.context.roamingSettings.saveAsync(function () { res(); }); }
        catch (e) { res(); }
      }));
    }
    return Promise.all(ps);
  }
  function removeEverywhere(k) {
    var ps = [];
    if (hasORS()) ps.push(OfficeRuntime.storage.removeItem(k).catch(function () {}));
    if (hasLS()) { try { localStorage.removeItem(k); } catch (e) {} }
    ps.push(new Promise(function (res) {
      try { Office.context.roamingSettings.remove(k); Office.context.roamingSettings.saveAsync(function () { res(); }); }
      catch (e) { res(); }
    }));
    return Promise.all(ps);
  }

  /* ---------- log (persisted so the pane can show what the background handler did) ---------- */
  var logChain = Promise.resolve();
  function log(msg) {
    var line = new Date().toISOString().substr(11, 12) + ' ' + msg;
    try { console.log('[ND-V2] ' + line); } catch (e) {}
    logChain = logChain.then(function () {
      return getItemLocal('ndv2_log').then(function (raw) {
        var arr = []; try { arr = JSON.parse(raw || '[]'); } catch (e) {}
        arr.push(line); if (arr.length > 300) arr = arr.slice(-300);
        return setLocal('ndv2_log', JSON.stringify(arr));
      });
    }).catch(function () {});
    return logChain;
  }
  function getItemLocal(k) {
    if (hasORS()) return OfficeRuntime.storage.getItem(k).catch(function () { return null; });
    return Promise.resolve(hasLS() ? localStorage.getItem(k) : null);
  }
  function setLocal(k, v) {
    if (hasORS()) return OfficeRuntime.storage.setItem(k, v).catch(function () {});
    if (hasLS()) { try { localStorage.setItem(k, v); } catch (e) {} }
    return Promise.resolve();
  }

  /* ---------- Office.js promise wrappers ---------- */
  function wrap(fn) {
    return new Promise(function (res, rej) {
      fn(function (r) { if (r.status === Office.AsyncResultStatus.Succeeded) res(r.value); else rej(new Error(r.error ? r.error.message : 'Office call failed')); });
    });
  }
  function getBodyHtml(item) { return wrap(function (cb) { item.body.getAsync(Office.CoercionType.Html, cb); }); }
  function setBodyHtml(item, html) { return wrap(function (cb) { item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, cb); }); }
  function addAttachment(item, b64, name) { return wrap(function (cb) { item.addFileAttachmentFromBase64Async(b64, name, { isInline: false }, cb); }); }
  function removeAttachment(item, id) { return wrap(function (cb) { item.removeAttachmentAsync(id, cb); }); }
  function notify(item, type, msg) {
    try {
      var T = Office.MailboxEnums.ItemNotificationMessageType;
      var d = { type: T[type], message: msg.substr(0, 150) };
      if (type === 'InformationalMessage') { d.icon = 'Icon16'; d.persistent = false; }
      item.notificationMessages.replaceAsync('ndDrop', d, function () {});
    } catch (e) {}
  }

  /* ---------- HTTP ---------- */
  function httpGet(url, headers, binary) {
    if (typeof fetch === 'function') {
      return fetch(url, { headers: headers }).then(function (r) {
        return (binary ? r.arrayBuffer() : r.text()).then(function (body) {
          return { status: r.status, ok: r.ok, body: body, type: r.headers.get('content-type') || '' };
        });
      });
    }
    return new Promise(function (res, rej) {
      var x = new XMLHttpRequest(); x.open('GET', url, true);
      Object.keys(headers).forEach(function (k) { x.setRequestHeader(k, headers[k]); });
      if (binary) x.responseType = 'arraybuffer';
      x.onload = function () { res({ status: x.status, ok: x.status >= 200 && x.status < 300, body: x.response, type: x.getResponseHeader('content-type') || '' }); };
      x.onerror = function () { rej(new Error('XHR network error')); };
      x.send();
    });
  }

  /* ---------- base64 (no btoa dependency) ---------- */
  var B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
  function toBase64(buf) {
    var b = new Uint8Array(buf), out = [], i, n;
    for (i = 0; i + 2 < b.length; i += 3) {
      n = (b[i] << 16) | (b[i + 1] << 8) | b[i + 2];
      out.push(B64[n >> 18 & 63] + B64[n >> 12 & 63] + B64[n >> 6 & 63] + B64[n & 63]);
    }
    var rem = b.length - i;
    if (rem === 1) { n = b[i] << 16; out.push(B64[n >> 18 & 63] + B64[n >> 12 & 63] + '=='); }
    else if (rem === 2) { n = (b[i] << 16) | (b[i + 1] << 8); out.push(B64[n >> 18 & 63] + B64[n >> 12 & 63] + B64[n >> 6 & 63] + '='); }
    return out.join('');
  }

  /* ---------- NetDocuments ---------- */
  function decodeXml(s) { return s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&'); }
  function parseInfo(text) {
    var name = null, ext = null;
    try {
      var j = JSON.parse(text), sa = j.standardAttributes || j.StandardAttributes || j;
      name = sa.name || sa.Name || null; ext = sa.extension || sa.Extension || null;
    } catch (e) {
      var m = text.match(/<name>([^<]*)<\/name>/i) || text.match(/\bname\s*=\s*"([^"]*)"/i);
      var x = text.match(/<extension>([^<]*)<\/extension>/i) || text.match(/\bextension\s*=\s*"([^"]*)"/i);
      name = m ? decodeXml(m[1]) : null; ext = x ? decodeXml(x[1]) : null;
    }
    return { name: name, ext: ext };
  }
  function safeName(s) { return s.replace(/[\\/:*?"<>|]/g, '_').trim(); }
  function fetchDoc(host, token, id) {
    var h = { Authorization: 'Bearer ' + token };
    var info = { name: null, ext: null };
    return httpGet(host + '/v1/Document/' + id + '/info', { Authorization: h.Authorization, Accept: 'application/json' }, false)
      .then(function (r) {
        log('  ' + id + ' info → HTTP ' + r.status);
        if (r.ok) info = parseInfo(r.body);
        return httpGet(host + '/v1/Document/' + id, h, true);
      })
      .then(function (r) {
        log('  ' + id + ' content → HTTP ' + r.status + ', ' + (r.body ? r.body.byteLength : 0) + ' bytes, ' + r.type);
        if (!r.ok) throw new Error('Download failed for ' + id + ' (HTTP ' + r.status + ')');
        var ext = info.ext || MIME_EXT[(r.type || '').split(';')[0].trim()] || 'bin';
        var base = info.name || ('ND ' + id);
        var fname = safeName(/\.[a-z0-9]{2,5}$/i.test(base) && base.toLowerCase().endsWith('.' + ext.toLowerCase()) ? base : base + '.' + ext);
        return { id: id, name: fname, b64: toBase64(r.body), bytes: r.body.byteLength };
      });
  }

  /* ---------- main processing ---------- */
  var busy = false;
  function processItem(item, inlineAttachmentId, source) {
    if (busy) { log(source + ': already processing – skipped'); return Promise.resolve('busy'); }
    busy = true;
    var html, ids, host, token, t0 = Date.now();
    return getBodyHtml(item)
      .then(function (h) {
        html = h;
        var m = html.match(IMG_RX);
        if (!m) { log(source + ': no ND marker image in body'); return 'none'; }
        ids = (m[1].match(ID_RX) || []).filter(function (v, i, a) { return a.indexOf(v) === i; });
        log(source + ': marker found, IDs = ' + ids.join(', '));
        if (!ids.length) return 'none';
        return Promise.all([getItem('ndv2_host'), getItem('ndv2_token')]).then(function (s) {
          host = (s[0] || '').replace(/\/+$/, ''); token = s[1];
          if (!host || !token) { notify(item, 'ErrorMessage', 'ND Drop: no API host/token saved. Open the ND Drop v2 pane and save them.'); throw new Error('missing host/token (storage not visible to this runtime?)'); }
          notify(item, 'ProgressIndicator', 'Attaching ' + ids.length + ' document(s) from NetDocuments…');
          var docs = [], chain = Promise.resolve();
          ids.forEach(function (id) { chain = chain.then(function () { return fetchDoc(host, token, id).then(function (d) { docs.push(d); }); }); });
          return chain.then(function () { return docs; });
        }).then(function (docs) {
          var chain = Promise.resolve();
          docs.forEach(function (d) {
            chain = chain.then(function () { return addAttachment(item, d.b64, d.name).then(function (aid) { log('  attached ' + d.name + ' (' + d.bytes + ' bytes) id=' + String(aid).substr(0, 20) + '…'); }); });
          });
          return chain.then(function () { return docs; });
        }).then(function (docs) {
          var cleaned = html.replace(IMG_RX, '');
          return setBodyHtml(item, cleaned).then(function () {
            log('  marker image removed from body');
            if (!inlineAttachmentId) return;
            return removeAttachment(item, inlineAttachmentId).then(
              function () { log('  inline attachment removed'); },
              function (e) { log('  inline attachment remove failed (may already be gone): ' + e.message); });
          }).then(function () {
            var secs = ((Date.now() - t0) / 1000).toFixed(1);
            notify(item, 'InformationalMessage', 'Attached from NetDocuments: ' + docs.map(function (d) { return d.name; }).join(', '));
            log(source + ': DONE in ' + secs + ' s');
            return 'done';
          });
        });
      })
      .catch(function (e) {
        log(source + ': ERROR ' + e.message);
        notify(item, 'ErrorMessage', 'ND Drop failed: ' + e.message);
        return 'error';
      })
      .then(function (r) { busy = false; return r; });
  }

  /* ---------- event handlers ---------- */
  function onNewMessageComposeHandler(event) {
    var d = Office.context.diagnostics || {};
    log('EVENT OnNewMessageCompose fired | host=' + d.hostName + ' ' + d.hostVersion + ' | fetch=' + (typeof fetch) + ' | ORS=' + !!hasORS() + ' | LS=' + !!hasLS());
    logChain.then(function () { event.completed(); }, function () { event.completed(); });
  }
  function onMessageAttachmentsChangedHandler(event) {
    var item = Office.context.mailbox.item, det = event.attachmentDetails || {};
    log('EVENT OnMessageAttachmentsChanged: status=' + event.attachmentStatus + ' name=' + det.name + ' type=' + det.attachmentType +
        ' contentType=' + det.contentType + ' isInline=' + det.isInline + ' size=' + det.size);
    var added = String(event.attachmentStatus).toLowerCase() === 'added';
    var looksInlineImage = det.isInline === true || /^image\//i.test(det.contentType || '') || /\.(png|gif|jpe?g)$/i.test(det.name || '');
    if (!added || !looksInlineImage) {
      log('  ignored (not an added inline image)');
      logChain.then(function () { event.completed(); }, function () { event.completed(); });
      return;
    }
    processItem(item, det.id, 'auto').then(function () { return logChain; }).then(function () { event.completed(); }, function () { event.completed(); });
  }

  return {
    log: log, getItem: getItem, setItem: setItem, removeEverywhere: removeEverywhere,
    processItem: processItem, fetchDoc: fetchDoc, getItemLocal: getItemLocal, setLocal: setLocal,
    onNewMessageComposeHandler: onNewMessageComposeHandler,
    onMessageAttachmentsChangedHandler: onMessageAttachmentsChangedHandler
  };
})();

function onNewMessageComposeHandler(e) { NDV2.onNewMessageComposeHandler(e); }
function onMessageAttachmentsChangedHandler(e) { NDV2.onMessageAttachmentsChangedHandler(e); }
if (typeof Office !== 'undefined' && Office.actions && Office.actions.associate) {
  Office.actions.associate('onNewMessageComposeHandler', onNewMessageComposeHandler);
  Office.actions.associate('onMessageAttachmentsChangedHandler', onMessageAttachmentsChangedHandler);
}
