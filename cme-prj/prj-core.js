/* CME PRJ-add-in: kernlogica. Werkt in Outlook (browser/WebView) en in Node (voor tests). */
(function (root) {
  "use strict";

  // ---------- Pure functies (testbaar) ----------
  var FOLDER_RE = /^(PRJ\d+)(?![A-Za-z0-9])/i;          // mapnaam "PRJ123" (of "PRJ123 Naam")
  var TAG_RE = /\[\s*PRJ\d+\s*\]/i;                        // [PRJ123] ergens in onderwerp

  function tagFromFolderName(name) {
    var m = FOLDER_RE.exec((name || "").trim());
    return m ? m[1].toUpperCase() : null;
  }
  function subjectHasAnyTag(subject) { return TAG_RE.test(subject || ""); }
  function subjectHasTag(subject, tag) {
    return (subject || "").toUpperCase().replace(/\s+/g, "").indexOf("[" + tag.toUpperCase() + "]") >= 0;
  }
  function addTag(subject, tag) { return "[" + tag + "] " + (subject || "").replace(/^\s+/, ""); }
  function replaceLeadingTag(subject, tag) {
    var s = (subject || "").replace(/^\s*\[\s*PRJ\d+\s*\]\s*/i, "");
    return addTag(s, tag);
  }
  function isExternalAddress(addr, internalDomains) {
    var m = /@([^@\s>]+)$/.exec((addr || "").trim());
    if (!m) return false;
    var d = m[1].toLowerCase();
    return !(internalDomains || []).some(function (i) { return d === i.toLowerCase() || d.endsWith("." + i.toLowerCase()); });
  }
  // Office conversationId (EWS) -> Graph conversationId (URL-safe base64)
  function toGraphConversationId(id) { return (id || "").replace(/\//g, "-").replace(/\+/g, "_"); }
  function odataQuote(s) { return String(s).replace(/'/g, "''"); }
  var sleep = function (ms) { return new Promise(function (r) { setTimeout(r, ms); }); };

  var pure = { tagFromFolderName: tagFromFolderName, subjectHasAnyTag: subjectHasAnyTag, subjectHasTag: subjectHasTag,
    addTag: addTag, replaceLeadingTag: replaceLeadingTag, isExternalAddress: isExternalAddress,
    toGraphConversationId: toGraphConversationId, odataQuote: odataQuote };
  if (typeof module !== "undefined" && module.exports) module.exports = pure;
  if (typeof Office === "undefined") return;     // in Node: stop hier

  // ---------- Auth (NAA via MSAL) ----------
  var cfg = root.PRJ_CONFIG;
  var pca = null;
  function log() { try { console.log.apply(console, ["[PRJ]"].concat([].slice.call(arguments))); } catch (e) {} }

  async function getToken(interactive) {
    if (!pca) {
      pca = await msal.createNestablePublicClientApplication({ auth: { clientId: cfg.clientId, authority: cfg.authority } });
    }
    var req = { scopes: cfg.scopes };
    try {
      return (await pca.acquireTokenSilent(req)).accessToken;
    } catch (e) {
      if (!interactive) throw e;
      return (await pca.acquireTokenPopup(req)).accessToken;
    }
  }

  async function graph(path, interactive) {
    var token = await getToken(interactive);
    var r = await fetch("https://graph.microsoft.com/v1.0" + path, { headers: { Authorization: "Bearer " + token } });
    if (r.status === 404) return null;
    if (!r.ok) throw new Error("Graph " + r.status + " " + path.split("?")[0]);
    return r.json();
  }

  // ---------- Map -> tag ----------
  var folderCache = {};
  // loop van map omhoog (submappen van PRJ123 tellen mee) tot een PRJ-map gevonden is
  async function tagForFolderId(folderId, interactive) {
    for (var i = 0; i < 6 && folderId; i++) {
      var f = folderCache[folderId];
      if (!f) {
        f = await graph("/me/mailFolders/" + encodeURIComponent(folderId) + "?$select=id,displayName,parentFolderId", interactive);
        if (!f) return null;
        folderCache[folderId] = f;
      }
      var tag = tagFromFolderName(f.displayName);
      if (tag) return tag;
      folderId = f.parentFolderId;
    }
    return null;
  }

  async function tagForMessages(query, interactive) {
    var res = await graph("/me/messages?$select=id,parentFolderId&$top=25&$filter=" + encodeURIComponent(query), interactive);
    if (!res || !res.value) return null;
    var seen = {};
    for (var m of res.value) {
      if (seen[m.parentFolderId]) continue;
      seen[m.parentFolderId] = 1;
      var t = await tagForFolderId(m.parentFolderId, interactive);
      if (t) return t;
    }
    return null;
  }

  // Zoek het projectnummer van de map waarin het oorspronkelijke bericht staat.
  async function lookupTagForCompose(item, interactive) {
    var irt = item.inReplyTo;
    for (var i = 0; i < 4 && !irt; i++) { await sleep(600); irt = item.inReplyTo; }
    if (irt) {
      var t = await tagForMessages("internetMessageId eq '" + odataQuote(irt) + "'", interactive);
      if (t) return { tag: t, via: "inReplyTo" };
    }
    var cid = item.conversationId;                    // fallback; leeg tot het concept is opgeslagen
    if (cid) {
      var t2 = await tagForMessages("conversationId eq '" + odataQuote(toGraphConversationId(cid)) + "'", interactive);
      if (t2) return { tag: t2, via: "conversationId" };
    }
    return { tag: null, via: irt ? "inReplyTo-not-found" : "no-inReplyTo" };
  }

  // ---------- Office.js promise-wrappers ----------
  function p(fn) { return new Promise(function (res, rej) { fn(function (r) { r.status === Office.AsyncResultStatus.Succeeded ? res(r.value) : rej(r.error); }); }); }
  var getSubject = function (item) { return p(function (cb) { item.subject.getAsync(cb); }); };
  var setSubject = function (item, s) { return p(function (cb) { item.subject.setAsync(s, cb); }); };
  var getComposeType = function (item) { return p(function (cb) { item.getComposeTypeAsync(cb); }); };
  function getRecipients(item) {
    return Promise.all(["to", "cc", "bcc"].map(function (k) {
      return item[k] && item[k].getAsync ? p(function (cb) { item[k].getAsync(cb); }) : Promise.resolve([]);
    })).then(function (a) { return [].concat.apply([], a); });
  }
  function withTimeout(promise, ms) {
    return Promise.race([promise, new Promise(function (_, rej) { setTimeout(function () { rej(new Error("timeout")); }, ms); })]);
  }

  // ---------- Hoofdacties ----------
  // Zet [PRJxxx] voor het onderwerp van een antwoord/doorsturen, als het nog geen tag heeft.
  async function autoTagCompose(item, interactive) {
    var ct = await getComposeType(item);
    var type = ct && ct.composeType;                  // newMail | reply | forward
    if (type === "newMail") return { status: "newmail" };
    var subject = (await getSubject(item)) || "";
    if (subjectHasAnyTag(subject)) return { status: "already-tagged" };
    var r = await lookupTagForCompose(item, interactive);
    if (!r.tag) return { status: "no-project-folder", via: r.via };
    // onderwerp opnieuw lezen: gebruiker kan inmiddels getypt hebben
    subject = (await getSubject(item)) || "";
    if (subjectHasTag(subject, r.tag)) return { status: "already-tagged" };
    await setSubject(item, addTag(subject, r.tag));
    return { status: "tagged", tag: r.tag, via: r.via };
  }

  async function listProjectFolders(interactive) {
    var out = {};
    async function walk(path, depth) {
      var res = await graph(path + "?$top=100&$select=id,displayName,childFolderCount", interactive);
      if (!res) return;
      var kids = [];
      for (var f of res.value) {
        var t = tagFromFolderName(f.displayName);
        if (t) out[t] = f.displayName;
        if (f.childFolderCount > 0 && depth < 3 && !t) kids.push(f.id);
      }
      for (var k of kids) await walk("/me/mailFolders/" + encodeURIComponent(k) + "/childFolders", depth + 1);
    }
    await walk("/me/mailFolders", 1);
    return Object.keys(out).sort(function (a, b) { return parseInt(a.slice(3), 10) - parseInt(b.slice(3), 10); });
  }

  root.PRJ = Object.assign({}, pure, { cfg: cfg, getToken: getToken, graph: graph, lookupTagForCompose: lookupTagForCompose,
    autoTagCompose: autoTagCompose, listProjectFolders: listProjectFolders, getSubject: getSubject, setSubject: setSubject,
    getComposeType: getComposeType, getRecipients: getRecipients, withTimeout: withTimeout, log: log });
})(typeof self !== "undefined" ? self : globalThis);
