/* Norma 43 (AEB Cuaderno 43) to Excel and CSV. Runs in the browser: the file is never uploaded. */
(function (root) {
  "use strict";
  var CURRENCY = { "978": "EUR", "840": "USD", "826": "GBP", "756": "CHF" };

  function decode(bytes) {
    try {
      return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
    } catch (e) {
      // Banks write cp850 or Latin-1. Only the enye matters here: 0xA5/0xA4 in cp850.
      return new TextDecoder("windows-1252").decode(bytes).replace(/\u00a5/g, "Ñ").replace(/\u00a4/g, "ñ");
    }
  }

  function lines(text) {
    text = text.replace(/^\ufeff/, "").replace(/\u001a/g, "");
    if (!/[\r\n]/.test(text.trim()) && text.length > 80) return text.match(/[\s\S]{1,80}/g);
    return text.split(/\r\n|\r|\n/);
  }

  function int(s, what, n) {
    if (!/^\d+$/.test(s)) throw new Error("Línea " + n + ": " + what + " no es un número.");
    return Number(s);
  }

  function day(s, n) {
    var y = 2000 + int(s.slice(0, 2), "la fecha", n), m = int(s.slice(2, 4), "la fecha", n), d = int(s.slice(4, 6), "la fecha", n);
    var t = new Date(Date.UTC(y, m - 1, d));
    if (t.getUTCMonth() !== m - 1 || t.getUTCDate() !== d) throw new Error("Línea " + n + ": fecha no válida (" + s + ").");
    return t.toISOString().slice(0, 10);
  }

  function signed(sign, amount, n) {
    if (sign !== "1" && sign !== "2") throw new Error("Línea " + n + ": falta el signo debe/haber.");
    return (sign === "1" ? -1 : 1) * int(amount, "el importe", n);
  }

  /* Amounts are kept in cents. Returns [{account, currency, holder, opening, closing, ok, rows}]. */
  function parse(text) {
    var accounts = [], acc = null, row = null;
    lines(text).forEach(function (raw, i) {
      var n = i + 1, r = raw.padEnd(80), code = r.slice(0, 2);
      if (!raw.trim()) return;
      if (code === "11") {
        acc = {
          account: r.slice(2, 6) + " " + r.slice(6, 10) + " " + r.slice(10, 20),
          from: day(r.slice(20, 26), n), to: day(r.slice(26, 32), n),
          opening: signed(r[32], r.slice(33, 47), n),
          currency: CURRENCY[r.slice(47, 50)] || r.slice(47, 50),
          holder: r.slice(51, 77).trim(), closing: null, ok: null, rows: [],
        };
        accounts.push(acc);
        row = null;
      } else if (code === "22") {
        if (!acc) throw new Error("Línea " + n + ": hay un movimiento antes de la cabecera de cuenta.");
        row = {
          date: day(r.slice(10, 16), n), value: day(r.slice(16, 22), n), common: r.slice(22, 24), own: r.slice(24, 27),
          amount: signed(r[27], r.slice(28, 42), n), document: r.slice(42, 52).replace(/^0+$/, "").trim(),
          ref1: r.slice(52, 64).replace(/^0+$/, "").trim(), ref2: r.slice(64, 80).trim(), concept: "",
        };
        acc.rows.push(row);
      } else if (code === "23") {
        // The two 38-character fields continue each other, so a word may be split between them.
        if (row) row.concept += r.slice(4, 80);
      } else if (code === "33") {
        if (!acc) throw new Error("Línea " + n + ": hay un final de cuenta sin cabecera.");
        acc.closing = signed(r[58], r.slice(59, 73), n);
        row = null;
      } else if (code !== "24" && code !== "88") {
        throw new Error("Línea " + n + ": no parece un fichero Norma 43 (registro «" + code + "»).");
      }
    });
    if (!accounts.length) throw new Error("No hemos encontrado ninguna cuenta. ¿Seguro que es un fichero Norma 43?");
    accounts.forEach(function (a) {
      var balance = a.opening;
      a.rows.forEach(function (m) {
        m.concept = m.concept.replace(/\s+/g, " ").trim();
        balance += m.amount;
        m.balance = balance;
      });
      a.ok = a.closing === null ? null : balance === a.closing;
    });
    return accounts;
  }

  var HEAD = ["Cuenta", "Fecha", "Fecha valor", "Concepto", "Importe", "Saldo", "Moneda", "Concepto común", "Concepto propio", "Documento", "Referencia 1", "Referencia 2"];

  function table(accounts) {
    var out = [];
    accounts.forEach(function (a) {
      a.rows.forEach(function (m) {
        out.push([a.account, m.date, m.value, m.concept, m.amount, m.balance, a.currency, m.common, m.own, m.document, m.ref1, m.ref2]);
      });
    });
    return out;
  }

  function euros(cents) {
    var s = String(Math.abs(cents)).padStart(3, "0");
    return (cents < 0 ? "-" : "") + s.slice(0, -2) + "." + s.slice(-2);
  }

  function csv(accounts) {
    function cell(v) {
      v = String(v);
      // A concept that starts like a formula would run when Excel opens the CSV.
      if (/^[=+@]/.test(v)) v = "'" + v;
      return /[";\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
    }
    var body = table(accounts).map(function (r) {
      return r.map(function (v, i) {
        if (i === 1 || i === 2) return v.split("-").reverse().join("/");
        if (i === 4 || i === 5) return euros(v).replace(".", ",");
        return cell(v);
      }).join(";");
    });
    return "\ufeff" + [HEAD.join(";")].concat(body).join("\r\n") + "\r\n";
  }

  var CRC = null;
  function crc32(b) {
    if (!CRC) {
      CRC = new Uint32Array(256);
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        CRC[n] = c >>> 0;
      }
    }
    var crc = 0xffffffff;
    for (var i = 0; i < b.length; i++) crc = CRC[(crc ^ b[i]) & 255] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  /* Uncompressed zip: enough for a spreadsheet, and no library to load. */
  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0;
    files.forEach(function (f) {
      var name = enc.encode(f[0]), data = enc.encode(f[1]), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(12, 33, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true); h.setUint16(26, name.length, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(14, 33, true);
      c.setUint32(16, crc, true); c.setUint32(20, data.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true); c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var size = central.reduce(function (s, p) { return s + p.length; }, 0);
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, size, true); e.setUint32(16, offset, true);
    var all = parts.concat(central, [new Uint8Array(e.buffer)]);
    var out = new Uint8Array(all.reduce(function (s, p) { return s + p.length; }, 0)), at = 0;
    all.forEach(function (p) { out.set(p, at); at += p.length; });
    return out;
  }

  function xlsx(accounts) {
    var X = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n', NS = "http://schemas.openxmlformats.org/";
    function esc(s) {
      return String(s).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    }
    function text(v, style) { return '<c t="inlineStr" s="' + style + '"><is><t xml:space="preserve">' + esc(v) + "</t></is></c>"; }
    function serial(iso) { return Date.parse(iso) / 86400000 + 25569; }
    var rows = table(accounts).map(function (r) {
      return "<row>" + r.map(function (v, i) {
        if (i === 1 || i === 2) return '<c s="2"><v>' + serial(v) + "</v></c>";
        if (i === 4 || i === 5) return '<c s="3"><v>' + euros(v) + "</v></c>";
        return text(v, 0);
      }).join("") + "</row>";
    }).join("");
    var widths = [24, 12, 12, 60, 14, 14, 9, 16, 16, 14, 16, 18].map(function (w, i) {
      return '<col min="' + (i + 1) + '" max="' + (i + 1) + '" width="' + w + '" customWidth="1"/>';
    }).join("");
    return zip([
      ["[Content_Types].xml", X + '<Types xmlns="' + NS + 'package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>'],
      ["_rels/.rels", X + '<Relationships xmlns="' + NS + 'package/2006/relationships"><Relationship Id="rId1" Type="' + NS + 'officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'],
      ["xl/workbook.xml", X + '<workbook xmlns="' + NS + 'spreadsheetml/2006/main" xmlns:r="' + NS + 'officeDocument/2006/relationships"><sheets><sheet name="Movimientos" sheetId="1" r:id="rId1"/></sheets></workbook>'],
      ["xl/_rels/workbook.xml.rels", X + '<Relationships xmlns="' + NS + 'package/2006/relationships"><Relationship Id="rId1" Type="' + NS + 'officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="' + NS + 'officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'],
      ["xl/styles.xml", X + '<styleSheet xmlns="' + NS + 'spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="164" formatCode="dd/mm/yyyy"/></numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'],
      ["xl/worksheets/sheet1.xml", X + '<worksheet xmlns="' + NS + 'spreadsheetml/2006/main"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>' + widths + "</cols><sheetData><row>" + HEAD.map(function (h) { return text(h, 1); }).join("") + "</row>" + rows + "</sheetData></worksheet>"],
    ]);
  }

  var api = { decode: decode, parse: parse, csv: csv, xlsx: xlsx, euros: euros };
  if (typeof module !== "undefined" && module.exports) { module.exports = api; return; }

  var doc = root.document, $ = function (id) { return doc.getElementById(id); }, urls = [];
  function show(file) {
    $("n43-error").textContent = "";
    $("n43-result").hidden = true;
    file.arrayBuffer().then(function (buf) {
      var accounts = parse(decode(new Uint8Array(buf)));
      var total = accounts.reduce(function (s, a) { return s + a.rows.length; }, 0);
      var bad = accounts.filter(function (a) { return a.ok === false; }), unknown = accounts.filter(function (a) { return a.ok === null; });
      $("n43-summary").textContent = total + " movimientos en " + accounts.length + (accounts.length === 1 ? " cuenta. " : " cuentas. ") +
        (bad.length ? "Atención: el saldo final no cuadra en " + bad.map(function (a) { return a.account; }).join(", ") + ". Revisa el fichero."
          : unknown.length ? "El fichero no trae saldo final, así que no hemos podido comprobarlo." : "Los saldos cuadran.");
      $("n43-rows").replaceChildren.apply($("n43-rows"), table(accounts).slice(0, 10).map(function (r) {
        var tr = doc.createElement("tr");
        [r[1].split("-").reverse().join("/"), r[3], euros(r[4]).replace(".", ","), euros(r[5]).replace(".", ",")].forEach(function (v) {
          tr.appendChild(doc.createElement("td")).textContent = v;
        });
        return tr;
      }));
      $("n43-more").textContent = total > 10 ? "Se muestran los 10 primeros; el archivo los incluye todos." : "";
      urls.forEach(function (u) { URL.revokeObjectURL(u); });
      var stem = file.name.replace(/\.[^.]*$/, "") || "norma43";
      urls = [["n43-xlsx", xlsx(accounts), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx"], ["n43-csv", csv(accounts), "text/csv;charset=utf-8", ".csv"]].map(function (d) {
        var u = URL.createObjectURL(new Blob([d[1]], { type: d[2] }));
        $(d[0]).href = u;
        $(d[0]).download = stem + d[3];
        return u;
      });
      $("n43-result").hidden = false;
    }).catch(function (e) { $("n43-error").textContent = e.message; });
  }
  $("n43-file").addEventListener("change", function (e) { if (e.target.files[0]) show(e.target.files[0]); });
})(typeof window === "undefined" ? null : window);
