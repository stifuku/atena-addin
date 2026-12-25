// 宛先の表示名・メールアドレスから「会社名」「氏名」を推定するロジック（Outlook 非依存）
(function (root) {
  "use strict";

  var COMPANY = /(株式会社|有限会社|合同会社|合資会社|合名会社|社団法人|財団法人|学校法人|医療法人|独立行政法人|協同組合|大学|病院|銀行|市役所|区役所|県庁)/;
  var COMPANY_WORD_ONLY = /^(株式会社|有限会社|合同会社|合資会社|合名会社)$/;
  var COMPANY_EN = /^(inc|ltd|corp|llc|co|corporation|limited)\.?,?$/i;
  var DEPARTMENT = /(営業|総務|人事|経理|財務|法務|企画|開発|技術|製造|購買|広報|システム|マーケティング|事業|業務|管理|支援|推進|品質|生産).*(部|課|室|係|グループ|チーム)$/;
  var FREE_MAIL = /^(gmail\.com|googlemail\.com|outlook\.(com|jp)|hotmail\.(com|co\.jp)|live\.jp|yahoo\.(co\.jp|com|ne\.jp)|ymail\.ne\.jp|icloud\.com|me\.com|docomo\.ne\.jp|ezweb\.ne\.jp|au\.com|softbank\.ne\.jp|i\.softbank\.jp|nifty\.com)$/;

  function domainOf(email) {
    return String(email || "").toLowerCase().split("@")[1] || "";
  }

  function hasCompany(s) {
    return COMPANY.test(s) || s.split(/\s+/).some(function (t) { return COMPANY_EN.test(t); });
  }

  function cleanName(s) {
    var tokens = s.split(/\s+/).filter(Boolean);
    var people = tokens.filter(function (t) { return !DEPARTMENT.test(t); });
    return people.join(" ").replace(/\s*(様|さん|殿|御中)$/, "").trim();
  }

  function parseDisplayName(displayName) {
    var s = String(displayName || "").normalize("NFKC")
      .replace(/^['"\s]+|['"\s]+$/g, "")
      .replace(/\(株\)/g, "株式会社").replace(/\(有\)/g, "有限会社").replace(/\(同\)/g, "合同会社");
    if (!s || s.indexOf("@") >= 0) return { company: "", name: "" };

    // 山田太郎（株式会社ABC） / 【株式会社ABC】山田太郎 / 山田太郎（Taro Yamada）
    var m = s.match(/^(.*?)\s*[(\[【<]([^)\]】>]*)[)\]】>]\s*(.*)$/);
    if (m) {
      var outer = (m[1] + " " + m[3]).trim();
      if (hasCompany(m[2]) && outer) return { company: m[2].trim(), name: cleanName(outer) };
      s = outer || m[2].trim();
    }

    // 山田太郎 / 株式会社ABC
    var parts = s.split(/\s*[\/|]\s*/).filter(Boolean);
    if (parts.length > 1) {
      for (var p = 0; p < parts.length; p++) {
        if (hasCompany(parts[p])) {
          var first = parseTokens(parts[p]);
          var others = parts.filter(function (_, i) { return i !== p; }).join(" ");
          return { company: first.company, name: cleanName(first.name + " " + others) };
        }
      }
      s = parts.join(" ");
    }
    return parseTokens(s);
  }

  function parseTokens(s) {
    var t = s.split(/\s+/).filter(Boolean);
    var i, lastEn = -1;
    for (i = 0; i < t.length; i++) if (COMPANY_EN.test(t[i])) lastEn = i;
    if (lastEn > 0) {
      return { company: t.slice(0, lastEn + 1).join(" "), name: cleanName(t.slice(lastEn + 1).join(" ")) };
    }
    for (i = 0; i < t.length; i++) {
      if (!COMPANY.test(t[i])) continue;
      var from = i, to = i + 1;
      if (COMPANY_WORD_ONLY.test(t[i])) {
        if (i === 0) to = Math.min(2, t.length); // 株式会社 ABC 山田
        else from = 0;                           // ABC 株式会社 山田
      }
      return {
        company: t.slice(from, to).join(from === i && to === i + 1 ? "" : " "),
        name: cleanName(t.slice(0, from).concat(t.slice(to)).join(" "))
      };
    }
    var en = s.match(/^([A-Za-z'\-]+),\s*([A-Za-z'\- .]+)$/); // Yamada, Taro
    return { company: "", name: cleanName(en ? en[2] + " " + en[1] : s) };
  }

  // memory = { people: { email: {c, n} }, domains: { domain: company } }
  // contacts = { people: { email: {c, n} }, domains: { domain: company } }（連絡先CSV由来）
  function guess(recipient, memory, ownDomain, contacts, ignorePerson) {
    var email = String(recipient.emailAddress || "").toLowerCase();
    var domain = domainOf(email);
    var saved = !ignorePerson && memory.people[email];
    if (saved) return { company: saved.c, name: saved.n };
    var parsed = parseDisplayName(recipient.displayName);
    var internal = domain && domain === ownDomain;
    var book = contacts || { people: {}, domains: {} };
    var contact = book.people[email] || { c: "", n: "" };
    return {
      company: internal ? "" : (contact.c || memory.domains[domain] || book.domains[domain] || parsed.company),
      name: contact.n || parsed.name
    };
  }

  // 入力内容を覚える。推定どおりの人は保存せず、容量を節約する
  function remember(memory, recipient, value, ownDomain, contacts) {
    var email = String(recipient.emailAddress || "").toLowerCase();
    var domain = domainOf(email);
    if (!email) return;
    if (value.company && domain && domain !== ownDomain && !FREE_MAIL.test(domain)) {
      memory.domains[domain] = value.company;
    }
    delete memory.people[email];
    var g = guess(recipient, memory, ownDomain, contacts, true);
    if (g.company !== value.company || g.name !== value.name) {
      memory.people[email] = { c: value.company, n: value.name };
    }
  }

  // Outlook の保存上限（32KB）に収まるよう、古いものから消す
  function trim(memory, maxBytes) {
    var size = function () { return new TextEncoder().encode(JSON.stringify(memory)).length; };
    ["people", "domains"].forEach(function (k) {
      var keys = Object.keys(memory[k]);
      while (size() > maxBytes && keys.length) delete memory[k][keys.shift()];
    });
  }

  function formatLine(v) {
    var c = v.company.trim(), n = v.name.trim();
    if (c && n) return c + "　" + n + "様";
    if (n) return n + "様";
    if (c) return c + "　御中";
    return "";
  }

  function parseCsv(text) {
    var out = [], row = [], cell = "", quoted = false;
    for (var i = 0; i < text.length; i++) {
      var ch = text[i];
      if (quoted) {
        if (ch !== '"') cell += ch;
        else if (text[i + 1] === '"') { cell += '"'; i++; }
        else quoted = false;
      } else if (ch === '"') quoted = true;
      else if (ch === ",") { row.push(cell); cell = ""; }
      else if (ch === "\n") { row.push(cell); out.push(row); row = []; cell = ""; }
      else if (ch !== "\r") cell += ch;
    }
    if (cell || row.length) { row.push(cell); out.push(row); }
    return out;
  }

  // Outlook の連絡先 CSV（日本語・英語の見出し）を読む
  function parseContacts(text) {
    var table = parseCsv(String(text).replace(/^\uFEFF/, ""));
    var head = (table.shift() || []).map(function (h) { return h.normalize("NFKC").trim(); });
    var find = function (re) { return head.findIndex(function (h) { return re.test(h); }); };
    var mails = head.map(function (h, i) {
      return /(e-?mail|メール)/i.test(h) && !/(type|display|種類|表示)/i.test(h) ? i : -1;
    }).filter(function (i) { return i >= 0; });
    var company = find(/^(company|company name|会社|会社名|勤務先)$/i);
    var last = find(/^(last name|surname|姓)$/i);
    var first = find(/^(first name|given name|名)$/i);
    var full = find(/^(display name|full name|name|表示名|氏名|名前)$/i);
    if (!mails.length || company < 0) throw new Error("メールアドレスと会社名の列が見つかりません");

    var book = { people: {}, domains: {} };
    table.forEach(function (r) {
      var at = function (i) { return i < 0 ? "" : String(r[i] || "").normalize("NFKC").trim(); };
      var c = at(company).replace(/\(株\)/g, "株式会社").replace(/\(有\)/g, "有限会社");
      var l = at(last), f = at(first);
      var latin = /^[\x00-\x7F]+$/.test(l + f);
      var n = cleanName([latin ? f : l, latin ? l : f].filter(Boolean).join(" ")) || parseDisplayName(at(full)).name;
      mails.forEach(function (i) {
        var email = at(i).toLowerCase(), domain = domainOf(email);
        if (!domain || (!c && !n)) return;
        book.people[email] = { c: c, n: n };
        if (c && !FREE_MAIL.test(domain) && !book.domains[domain]) book.domains[domain] = c;
      });
    });
    return book;
  }

  var api = { parseContacts: parseContacts, parseDisplayName: parseDisplayName, guess: guess, remember: remember, trim: trim, formatLine: formatLine, domainOf: domainOf };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.Atena = api;
})(this);
