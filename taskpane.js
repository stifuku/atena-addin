/* global Office, Atena */
(function () {
  "use strict";
  var KEY = "atenaMemory", MAX_BYTES = 28000;
  var CONTACTS_KEY = "atenaContacts";
  var rows = [], contacts = null, memory, ownDomain = "", busy = false;
  var $ = function (id) { return document.getElementById(id); };

  function status(text) { $("status").textContent = text; }

  // Office のコールバック型 API を Promise にする
  function call(target, method) {
    var args = Array.prototype.slice.call(arguments, 2);
    return new Promise(function (resolve, reject) {
      args.push(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value);
        else reject(r.error);
      });
      target[method].apply(target, args);
    });
  }

  Office.onReady(function () {
    var mailbox = Office.context.mailbox;
    var saved = Office.context.roamingSettings.get(KEY) || {};
    memory = { people: saved.people || {}, domains: saved.domains || {} };
    ownDomain = Atena.domainOf(mailbox.userProfile.emailAddress);
    // 共有ブラウザー環境でも他サイトと混ざらないよう、Office の区画キーを付ける
    CONTACTS_KEY = (Office.context.partitionKey || "") + CONTACTS_KEY;
    try { contacts = JSON.parse(localStorage.getItem(CONTACTS_KEY)); } catch (e) { contacts = null; }
    showContacts();
    $("csv").onchange = importCsv;
    $("forget").onclick = function () {
      try { localStorage.removeItem(CONTACTS_KEY); } catch (e) { return fail(e); }
      contacts = null;
      showContacts();
      status("取り込んだ連絡先を消しました。");
    };
    $("reload").onclick = load;
    $("insert").onclick = insert;
    if (Office.context.requirements.isSetSupported("Mailbox", "1.7")) {
      mailbox.item.addHandlerAsync(Office.EventType.RecipientsChanged, function (e) {
        if (e.changedRecipientFields.to) load();
      });
    }
    load();
  });

  function load() {
    return call(Office.context.mailbox.item.to, "getAsync").then(function (list) {
      // 入力途中の内容は、宛先が増減しても残す
      var before = {};
      rows.forEach(function (r) { before[r.recipient.emailAddress] = r; });
      rows = list.map(function (rec) {
        var old = before[rec.emailAddress];
        var g = old || Atena.guess(rec, memory, ownDomain, contacts);
        return { recipient: rec, company: g.company, name: g.name, on: old ? old.on : true };
      });
      render();
      status(rows.length ? "" : "「宛先」にメールアドレスを入れてください。");
    }).catch(fail);
  }

  function showContacts() {
    var n = contacts ? Object.keys(contacts.people).length : 0;
    $("count").textContent = n ? n + "件のメールアドレスを取り込み済みです。" : "まだ取り込んでいません。";
    $("forget").hidden = !n;
  }

  function importCsv() {
    var file = $("csv").files[0];
    if (!file) return;
    file.arrayBuffer().then(function (buf) {
      var text;
      try { text = new TextDecoder("utf-8", { fatal: true }).decode(buf); }
      catch (e) { text = new TextDecoder("shift_jis").decode(buf); }
      var book = Atena.parseContacts(text);
      var n = Object.keys(book.people).length;
      if (!n) throw new Error("取り込める連絡先がありません");
      localStorage.setItem(CONTACTS_KEY, JSON.stringify(book));
      contacts = book;
      rows = [];
      showContacts();
      return load().then(function () { status(n + "件のメールアドレスを取り込みました。"); });
    }).catch(fail).then(function () { $("csv").value = ""; });
  }

  function render() {
    var box = $("people");
    box.textContent = "";
    rows.forEach(function (row, i) {
      var set = document.createElement("fieldset");
      set.className = "person" + (row.on ? "" : " off");
      var who = document.createElement("label");
      who.className = "who";
      var check = document.createElement("input");
      check.type = "checkbox";
      check.checked = row.on;
      check.onchange = function () {
        row.on = check.checked;
        set.classList.toggle("off", !row.on);
        preview();
      };
      who.append(check, row.recipient.emailAddress || row.recipient.displayName);
      var fields = document.createElement("div");
      fields.className = "fields";
      [["company", "会社名"], ["name", "氏名"]].forEach(function (f) {
        var label = document.createElement("label");
        label.htmlFor = f[0] + i;
        label.textContent = f[1];
        var input = document.createElement("input");
        input.id = f[0] + i;
        input.value = row[f[0]];
        input.oninput = function () { row[f[0]] = input.value.trim(); preview(); };
        fields.append(label, input);
      });
      set.append(who, fields);
      box.append(set);
    });
    preview();
  }

  function lines() {
    return rows.filter(function (r) { return r.on; }).map(Atena.formatLine).filter(Boolean);
  }

  function preview() {
    var l = lines();
    $("preview").textContent = l.join("\n");
    $("insert").disabled = busy || !l.length;
  }

  function escapeHtml(s) {
    return s.replace(/[&<>"]/g, function (c) {
      return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c];
    });
  }

  function insert() {
    var l = lines(), body = Office.context.mailbox.item.body;
    var squash = function (s) { return s.replace(/\s+/g, ""); };
    busy = true;
    preview();
    call(body, "getAsync", Office.CoercionType.Text).then(function (text) {
      if (squash(text).indexOf(squash(l.join(""))) === 0) {
        status("同じ宛名がすでに入っています。");
        return;
      }
      return call(body, "getTypeAsync").then(function (type) {
        var html = type === Office.CoercionType.Html;
        var content = html
          ? l.map(function (s) { return "<div>" + escapeHtml(s) + "</div>"; }).join("") + "<div><br></div>"
          : l.join("\n") + "\n\n";
        return call(body, "prependAsync", content, { coercionType: type });
      }).then(function () {
        status("宛名を挿入しました。");
        return save();
      });
    }).catch(fail).then(function () { busy = false; preview(); });
  }

  function save() {
    rows.forEach(function (r) {
      if (r.on && Atena.formatLine(r)) Atena.remember(memory, r.recipient, r, ownDomain, contacts);
    });
    Atena.trim(memory, MAX_BYTES);
    Office.context.roamingSettings.set(KEY, memory);
    return call(Office.context.roamingSettings, "saveAsync").catch(function () {
      status("宛名は挿入しましたが、会社名と氏名を保存できませんでした。");
    });
  }

  function fail(e) {
    status("処理できませんでした。" + (e && e.message ? "（" + e.message + "）" : ""));
  }
})();
