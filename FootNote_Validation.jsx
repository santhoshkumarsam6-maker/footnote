#target "InDesign"

/*
  INDESIGN FOOTNOTE VALIDATOR  (v3)
  Compares the footnotes of the active InDesign document with a Word manuscript.
  Requires Windows + Microsoft Word (DOCX is read through Word automation).

  Whitespace rules
  - Text comparison ignores ONLY the spaces/tabs at the start of each paragraph.
  - Spaces between words (and tabs/line breaks inside a paragraph) are compared exactly.
  - Paragraph-leading spaces/tabs are checked and reported as their own issue type.
*/

(function () {
    if (app.documents.length === 0) {
        alert("Please open an InDesign document first.");
        return;
    }

    if ($.os.indexOf("Windows") === -1) {
        alert("This script needs Windows and Microsoft Word to read the DOCX file.");
        return;
    }

    var doc = app.activeDocument;
    var issues = [];
    var warnings = [];
    var wordNotes = [];
    var idNotes = [];
    var wordRule = 0;
    var wordStart = 1;
    var wordDeclaredCount = -1;
    var wordFileName = "";
    var logLines = [];
    var ignoreLead = ""; // characters ignored at the very start of a footnote (e.g. number suffix ".")
    var storyCounts = [];
    var orphans = [];
    var useFmt = false;       // compare character formatting (italic / bold / super / sub)
    var curPage = "-";        // page recorded on the next issue
    var curSeverity = "Error"; // "Error" or "Warning"

    var MIN_DUP_LENGTH = 25; // ignore short repeats such as "Ibid."

    // horizontal whitespace: space, tab, no-break space and the Unicode space family
    var HSPACE = "[ \\t\\u00A0\\u1680\\u2000-\\u200A\\u202F\\u205F\\u3000]";
    var leadRe = new RegExp("^" + HSPACE + "+");
    var runRe = new RegExp(HSPACE + "+", "g");

    // ---------------------------------
    // HELPERS
    // ---------------------------------

    function escapeHTML(s) {
        return String(s === undefined || s === null ? "" : s)
            .replace(/&/g, "&amp;")
            .replace(/</g, "&lt;")
            .replace(/>/g, "&gt;")
            .replace(/"/g, "&quot;");
    }

    // Parse raw footnote text into paragraphs. Markers and invisible formatting
    // characters are removed; all real whitespace is kept exactly as typed.
    function parseNote(raw) {
        var s = String(raw === undefined || raw === null ? "" : raw);

        s = s.replace(/\r\n/g, "\r");
        s = s.replace(/[\n\u000B\u2028]/g, "\u2028");   // any line break -> one line-break char
        s = s.replace(/\u2029/g, "\r");
        s = s.replace(/[\u00AD\u200B\u200C\u200D\uFEFF\uFFFC]/g, ""); // soft hyphen, zero-width, object marker
        s = s.replace(/\u2011/g, "-");                   // non-breaking hyphen
        s = s.replace(/[\u0000-\u0008\u000C\u000E-\u001F\u007F]/g, ""); // footnote markers, InDesign specials

        var parts = s.split("\r");
        while (parts.length > 0 && parts[parts.length - 1] === "") parts.pop();
        if (parts.length === 0) parts = [""];

        var paras = [];
        var bodies = [];
        for (var i = 0; i < parts.length; i++) {
            var m = leadRe.exec(parts[i]);
            var lead = m ? m[0] : "";
            var body = parts[i].substring(lead.length);

            // ignore marker punctuation (such as the "." after the footnote number) in the first paragraph
            if (i === 0 && ignoreLead && body.length > 0 && ignoreLead.indexOf(body.charAt(0)) !== -1) {
                var k0 = 0;
                while (k0 < body.length && ignoreLead.indexOf(body.charAt(k0)) !== -1) k0++;
                var rest = body.substring(k0);
                var m2 = leadRe.exec(rest);
                lead = m2 ? m2[0] : "";
                body = rest.substring(lead.length);
            }

            paras.push({ lead: lead, body: body });
            bodies.push(body);
        }

        var text = bodies.join("\u00B6");
        var loose = text.replace(runRe, " ").replace(/^ +| +$/g, "");

        return { paras: paras, text: text, loose: loose };
    }

    function startsOf(s) {
        return s.substring(0, 35);
    }

    function endsOf(s) {
        return s.substring(Math.max(0, s.length - 35));
    }

    // make whitespace visible for the report
    function vis(s) {
        return String(s)
            .replace(/\t/g, "\u2192")
            .replace(/ /g, "\u00B7")
            .replace(/\u00A0/g, "\u00B0")
            .replace(/\u2028/g, "\u21B5")
            .replace(/[\u1680\u2000-\u200A\u202F\u205F\u3000]/g, "\u2423");
    }

    function describeWS(s) {
        if (!s) return "none";
        var sp = 0, tb = 0, nb = 0, ot = 0;
        for (var i = 0; i < s.length; i++) {
            var c = s.charAt(i);
            if (c === " ") sp++;
            else if (c === "\t") tb++;
            else if (c === "\u00A0") nb++;
            else ot++;
        }
        var out = [];
        if (sp) out.push(sp + " space" + (sp > 1 ? "s" : ""));
        if (tb) out.push(tb + " tab" + (tb > 1 ? "s" : ""));
        if (nb) out.push(nb + " non-breaking space" + (nb > 1 ? "s" : ""));
        if (ot) out.push(ot + " other space" + (ot > 1 ? "s" : ""));
        return out.join(", ");
    }

    function addIssue(type, label, expected, actual, detail, detailHtml) {
        issues.push({
            type: type,
            label: label,
            expected: expected,
            actual: actual,
            detail: detail,
            detailHtml: detailHtml || "",
            page: curPage,
            severity: curSeverity
        });
    }

    // ---- word-level diff (red = missing/different text, green = spacing/formatting) ----

    var TOKEN_RE = new RegExp(HSPACE + "+|\\u2028|\\u00B6|[^ \\t\\u00A0\\u1680\\u2000-\\u200A\\u202F\\u205F\\u3000\\u2028\\u00B6]+", "g");
    var WS_TOKEN_RE = new RegExp("^(?:" + HSPACE + "+|\\u2028)$");

    function tokenize(t) {
        return t.match(TOKEN_RE) || [];
    }

    function isWSToken(t) {
        return WS_TOKEN_RE.test(t);
    }

    function diffTokens(a, b) {
        var pre = 0;
        while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++;
        var sa = a.length, sb = b.length;
        while (sa > pre && sb > pre && a[sa - 1] === b[sb - 1]) { sa--; sb--; }

        var ops = [];
        var i, j;
        for (i = 0; i < pre; i++) ops.push({ t: "eq", v: a[i] });

        var ma = a.slice(pre, sa);
        var mb = b.slice(pre, sb);
        var n = ma.length, m = mb.length;

        if (n * m > 400000) {
            for (i = 0; i < n; i++) ops.push({ t: "del", v: ma[i] });
            for (j = 0; j < m; j++) ops.push({ t: "ins", v: mb[j] });
        } else {
            var L = [];
            for (i = 0; i <= n; i++) {
                var row = [];
                for (j = 0; j <= m; j++) row.push(0);
                L.push(row);
            }
            for (i = n - 1; i >= 0; i--) {
                for (j = m - 1; j >= 0; j--) {
                    if (ma[i] === mb[j]) L[i][j] = L[i + 1][j + 1] + 1;
                    else L[i][j] = (L[i + 1][j] >= L[i][j + 1]) ? L[i + 1][j] : L[i][j + 1];
                }
            }
            i = 0; j = 0;
            while (i < n && j < m) {
                if (ma[i] === mb[j]) { ops.push({ t: "eq", v: ma[i] }); i++; j++; }
                else if (L[i + 1][j] >= L[i][j + 1]) { ops.push({ t: "del", v: ma[i] }); i++; }
                else { ops.push({ t: "ins", v: mb[j] }); j++; }
            }
            while (i < n) { ops.push({ t: "del", v: ma[i++] }); }
            while (j < m) { ops.push({ t: "ins", v: mb[j++] }); }
        }

        for (i = sa; i < a.length; i++) ops.push({ t: "eq", v: a[i] });
        return ops;
    }

    // mode "text": changed words in red; mode "space": spacing changes in green.
    function renderDiff(ops, mode) {
        var items = [];   // {k:"p", s:token} plain context, {k:"c", s:html} change
        var i = 0;
        var any = false;

        while (i < ops.length) {
            if (ops[i].t === "eq") {
                items.push({ k: "p", s: ops[i].v });
                i++;
                continue;
            }

            var dels = [], inss = [];
            while (i < ops.length && ops[i].t !== "eq") {
                if (ops[i].t === "del") dels.push(ops[i].v); else inss.push(ops[i].v);
                i++;
            }

            var spaceOnly = true;
            var q;
            for (q = 0; q < dels.length; q++) if (!isWSToken(dels[q])) spaceOnly = false;
            for (q = 0; q < inss.length; q++) if (!isWSToken(inss[q])) spaceOnly = false;

            var wTxt = dels.join("");
            var dTxt = inss.join("");

            if (spaceOnly && mode === "space") {
                any = true;
                items.push({ k: "c", s: '<span class="fmt">[Word: ' + escapeHTML(wTxt ? vis(wTxt) : "none") +
                    ' &rarr; InDesign: ' + escapeHTML(dTxt ? vis(dTxt) : "none") + ']</span>' });
            } else if (!spaceOnly && mode === "text") {
                any = true;
                var h = "";
                if (wTxt) h += '<span class="miss" title="In Word, missing or different in InDesign">' +
                    escapeHTML(vis(wTxt)) + '</span>';
                if (dTxt) h += '<span class="extra" title="In InDesign, not in Word">' +
                    escapeHTML(vis(dTxt)) + '</span>';
                items.push({ k: "c", s: h });
            } else {
                // change that belongs to the other mode: show as plain context
                items.push({ k: "p", s: dTxt || wTxt });
            }
        }

        if (!any) return { any: false, html: "" };

        // keep only a little context around each change
        var CTX = 8;
        var near = [];
        var x;
        for (x = 0; x < items.length; x++) near.push(false);
        for (x = 0; x < items.length; x++) {
            if (items[x].k === "c") {
                for (var y = Math.max(0, x - CTX); y <= Math.min(items.length - 1, x + CTX); y++) near[y] = true;
            }
        }

        var out = "";
        var skipping = false;
        for (x = 0; x < items.length; x++) {
            if (near[x]) {
                skipping = false;
                out += (items[x].k === "c") ? items[x].s : '<span class="ctx">' + escapeHTML(items[x].s) + '</span>';
            } else if (!skipping) {
                out += '<span class="ctx"> &hellip; </span>';
                skipping = true;
            }
        }
        return { any: true, html: out };
    }

    function buildDiffs(wText, dText) {
        var ops = diffTokens(tokenize(wText), tokenize(dText));
        return { text: renderDiff(ops, "text"), space: renderDiff(ops, "space") };
    }

    function nonEmptyParas(n) {
        var out = [];
        var emptyBefore = false;
        for (var k = 0; k < n.paras.length; k++) {
            if (n.paras[k].body === "") {
                emptyBefore = true;
            } else {
                out.push({ body: n.paras[k].body, emptyBefore: emptyBefore });
                emptyBefore = false;
            }
        }
        return out;
    }

    // ---- character formatting (italic / bold / superscript / subscript) ----

    var FMT_NAMES = ["Italic", "Bold", "Superscript", "Subscript"];
    var DROP_RE = /[\u00AD\u200B\u200C\u200D\uFEFF\uFFFC\u0000-\u0008\u000C\u000E-\u001F\u007F]/;
    var SPACE_RE = new RegExp("[\\s\\u00B6\\uE000-\\uE002]|" + HSPACE);

    function isWordChar(ch) {
        var c = ch.charCodeAt(0);
        if ((c >= 48 && c <= 57) || (c >= 65 && c <= 90) || (c >= 97 && c <= 122)) return true;
        if (c < 192) return false;
        if (c >= 0x2000 && c <= 0x206F) return false;   // general punctuation (quotes, dashes)
        if (c >= 0x3000 && c <= 0x303F) return false;
        if (c >= 0xE000 && c <= 0xF8FF) return false;
        return true;
    }

    // chars: [{c: "x", f: [italic, bold, super, sub]}] -> word tokens with formatting flags
    function fmtTokens(chars) {
        var tokens = [];
        var text = "";
        var cnt = [0, 0, 0, 0];
        var alnum = 0;

        function flush() {
            if (text !== "" && alnum > 0) {
                var a = 0, b = text.length - 1;
                while (a <= b && !isWordChar(text.charAt(a))) a++;
                while (b >= a && !isWordChar(text.charAt(b))) b--;
                var flags = [];
                for (var k = 0; k < 4; k++) flags.push(cnt[k] * 2 > alnum ? 1 : 0);
                tokens.push({ t: text.substring(a, b + 1), f: flags });
            }
            text = "";
            cnt = [0, 0, 0, 0];
            alnum = 0;
        }

        for (var i = 0; i < chars.length; i++) {
            var ch = chars[i].c;
            if (DROP_RE.test(ch)) continue;
            if (SPACE_RE.test(ch)) { flush(); continue; }
            text += ch;
            if (isWordChar(ch)) {
                alnum++;
                for (var k2 = 0; k2 < 4; k2++) if (chars[i].f[k2]) cnt[k2]++;
            }
        }
        flush();
        return tokens;
    }

    // Word text with embedded format markers (E010-E017) -> chars with flags
    function charsFromMarked(marked) {
        var out = [];
        var st = [0, 0, 0, 0];
        for (var i = 0; i < marked.length; i++) {
            var code = marked.charCodeAt(i);
            if (code >= 0xE010 && code <= 0xE017) {
                st[(code - 0xE010) >> 1] = ((code - 0xE010) & 1) === 0 ? 1 : 0;
            } else {
                out.push({ c: marked.charAt(i), f: [st[0], st[1], st[2], st[3]] });
            }
        }
        return out;
    }

    function compareFormat(w, d) {
        var a = [], b = [];
        var i;
        for (i = 0; i < w.fmt.length; i++) a.push(w.fmt[i].t);
        for (i = 0; i < d.fmt.length; i++) b.push(d.fmt[i].t);

        var ops = diffTokens(a, b);
        var missing = [[], [], [], []];
        var extra = [[], [], [], []];
        var iw = 0, id = 0;

        for (var o = 0; o < ops.length; o++) {
            if (ops[o].t === "del") { iw++; continue; }
            if (ops[o].t === "ins") { id++; continue; }
            for (var k = 0; k < 4; k++) {
                if (w.fmt[iw].f[k] && !d.fmt[id].f[k]) missing[k].push(w.fmt[iw].t);
                if (!w.fmt[iw].f[k] && d.fmt[id].f[k]) extra[k].push(d.fmt[id].t);
            }
            iw++; id++;
        }

        function build(list, cssClass, phrase) {
            var html = "", plain = "", any = false;
            for (var k = 0; k < 4; k++) {
                if (list[k].length === 0) continue;
                any = true;
                var words = list[k].join(" ");
                html += '<div><b>' + FMT_NAMES[k] + '</b> ' + phrase + ': <span class="' + cssClass + '">' +
                    escapeHTML(words) + '</span></div>';
                plain += FMT_NAMES[k] + ": " + words + "; ";
            }
            return { any: any, html: html, plain: plain };
        }

        return {
            missing: build(missing, "miss", "missing in InDesign"),
            extra: build(extra, "chg", "applied in InDesign only (not in Word)")
        };
    }

    function firstDiff(a, b) {
        var n = Math.min(a.length, b.length);
        var i = 0;
        while (i < n && a.charAt(i) === b.charAt(i)) i++;
        return i;
    }

    function snippet(s, pos, visible) {
        var from = Math.max(0, pos - 15);
        var piece = s.substring(from, pos + 25);
        if (visible) piece = vis(piece);
        return (from > 0 ? "..." : "") + piece + (pos + 25 < s.length ? "..." : "");
    }

    function removeFile(f) {
        try { if (f && f.exists) f.remove(); } catch (e) {}
    }

    function pad2(n) {
        return (n < 10 ? "0" : "") + n;
    }

    function makeLabel(w, d) {
        if (w && d) {
            return "Word #" + w.index +
                (w.index !== d.index ? " / InDesign #" + d.index : "");
        }
        if (w) return "Word #" + w.index;
        return "InDesign #" + d.index;
    }

    // ---------------------------------
    // USER INTERFACE
    // ---------------------------------

    var win = new Window("dialog", "InDesign Footnote Validator");
    win.orientation = "column";
    win.alignChildren = "fill";

    win.add("statictext", undefined,
        "Compare Word manuscript footnotes with the active InDesign document");

    var fileGroup = win.add("group");
    fileGroup.add("statictext", undefined, "Word Manuscript:");
    var fileText = fileGroup.add("edittext", undefined, "");
    fileText.characters = 35;
    var browse = fileGroup.add("button", undefined, "Browse");

    var ignoreGroup = win.add("group");
    ignoreGroup.add("statictext", undefined, "Ignore at start of footnote text (e.g. number suffix):");
    var ignoreText = ignoreGroup.add("edittext", undefined, ".");
    ignoreText.characters = 6;

    var optionsPanel = win.add("panel", undefined, "Validation Options");
    optionsPanel.orientation = "column";
    optionsPanel.alignChildren = "left";

    var optionDefs = [
        { key: "numbering", label: "Footnote numbering" },
        { key: "missing",   label: "Missing footnotes" },
        { key: "extra",     label: "Extra footnotes" },
        { key: "text",      label: "Footnote text mismatch (missing / different words - red)" },
        { key: "space",     label: "Formatting mismatch (spacing between words - green)" },
        { key: "lead",      label: "Paragraph-leading whitespace (spaces / tabs - green)" },
        { key: "end",       label: "Ending text mismatch" },
        { key: "count",     label: "Reference count validation" },
        { key: "empty",     label: "Empty footnotes" },
        { key: "dup",       label: "Duplicate footnote text" },
        { key: "orphan",    label: "Footnote paragraph without reference" },
        { key: "cont",      label: "Footnote paragraph without reference number (warning)" },
        { key: "fmt",       label: "Character formatting missing / changed (italic, bold, super/subscript) - slower" }
    ];

    var checks = {};
    for (var x = 0; x < optionDefs.length; x++) {
        var cb = optionsPanel.add("checkbox", undefined, optionDefs[x].label);
        cb.value = true;
        checks[optionDefs[x].key] = cb;
    }

    var status = win.add("statictext", undefined, "Ready to validate.");
    status.characters = 50;

    var logBox = win.add("edittext", undefined, "", { multiline: true, readonly: true, scrolling: true });
    logBox.preferredSize = [520, 120];

    function log(msg) {
        var n = new Date();
        var line = "[" + pad2(n.getHours()) + ":" + pad2(n.getMinutes()) + ":" + pad2(n.getSeconds()) + "] " + msg;
        logLines.push(line);
        try {
            logBox.text = logLines.join("\n");
            win.update();
        } catch (e) {}
    }

    var buttons = win.add("group");
    buttons.alignment = "right";
    var run = buttons.add("button", undefined, "Compare & Validate", { name: "ok" });
    var cancel = buttons.add("button", undefined, "Cancel", { name: "cancel" });

    browse.onClick = function () {
        var f = File.openDialog("Select Microsoft Word manuscript", "Word files:*.doc;*.docx");
        if (f) fileText.text = f.fsName;
    };

    cancel.onClick = function () {
        win.close();
    };

    // ---------------------------------
    // EXTRACT WORD FOOTNOTES (COM via VBScript)
    // ---------------------------------

    // builds a VBScript string expression that is safe for any characters
    function vbsStr(s) {
        var parts = [];
        var cur = "";
        for (var i = 0; i < s.length; i++) {
            var c = s.charCodeAt(i);
            if (c >= 32 && c < 127) {
                cur += (s.charAt(i) === '"') ? '""' : s.charAt(i);
            } else {
                if (cur) { parts.push('"' + cur + '"'); cur = ""; }
                parts.push("ChrW(" + (c > 32767 ? c - 65536 : c) + ")");
            }
        }
        if (cur || parts.length === 0) parts.push('"' + cur + '"');
        return parts.join(" & ");
    }

    function extractWord(file) {
        var tmp = Folder.temp.fsName;
        var tempVBS = new File(tmp + "/fnv_extract.vbs");
        var tempData = new File(tmp + "/fnv_data.txt");
        var tempErr = new File(tmp + "/fnv_error.txt");
        var tempDone = new File(tmp + "/fnv_done.txt");
        var tempDoc = new File(tmp + "/fnv_source" + (/\.doc$/i.test(file.name) ? ".doc" : ".docx"));

        removeFile(tempVBS);
        removeFile(tempData);
        removeFile(tempErr);
        removeFile(tempDone);
        removeFile(tempDoc);

        // work on an ASCII-named copy of the manuscript
        if (!file.copy(tempDoc.fsName)) {
            throw new Error("Could not copy the Word file to the temp folder.");
        }

        // Word whitespace is preserved with private-use placeholders:
        // E000 = tab, E001 = paragraph break, E002 = line break
        var vbs =
            'On Error Resume Next\r\n' +
            'Dim w, d, st, i, n, t, sec, pg, rule, startNo, fn\r\n' +
            'Dim docPath, dataPath, errPath, donePath, doFmt, stt(3)\r\n' +
            'doFmt = ' + (useFmt ? 1 : 0) + '\r\n' +
            'docPath = ' + vbsStr(tempDoc.fsName) + '\r\n' +
            'dataPath = ' + vbsStr(tempData.fsName) + '\r\n' +
            'errPath = ' + vbsStr(tempErr.fsName) + '\r\n' +
            'donePath = ' + vbsStr(tempDone.fsName) + '\r\n' +
            'Sub WriteFile(p, m)\r\n' +
            '  Dim f2, e2\r\n' +
            '  Set f2 = CreateObject("Scripting.FileSystemObject")\r\n' +
            '  Set e2 = f2.CreateTextFile(p, True)\r\n' +
            '  e2.Write m\r\n' +
            '  e2.Close\r\n' +
            'End Sub\r\n' +
            'Sub Finish()\r\n' +
            '  WriteFile donePath, "done"\r\n' +
            '  WScript.Quit 0\r\n' +
            'End Sub\r\n' +
            'Function Fl(v)\r\n' +
            '  If v = 0 Then\r\n' +
            '    Fl = 0\r\n' +
            '  ElseIf v = 9999999 Then\r\n' +
            '    Fl = 2\r\n' +
            '  Else\r\n' +
            '    Fl = 1\r\n' +
            '  End If\r\n' +
            'End Function\r\n' +
            'Function Mark(n0, n1, n2, n3)\r\n' +
            '  On Error Resume Next\r\n' +
            '  Dim k, r, nn(3)\r\n' +
            '  nn(0) = n0: nn(1) = n1: nn(2) = n2: nn(3) = n3\r\n' +
            '  r = ""\r\n' +
            '  For k = 0 To 3\r\n' +
            '    If stt(k) <> nn(k) Then\r\n' +
            '      If stt(k) = 1 Then r = r & ChrW(57361 + k * 2)\r\n' +
            '      If nn(k) = 1 Then r = r & ChrW(57360 + k * 2)\r\n' +
            '      stt(k) = nn(k)\r\n' +
            '    End If\r\n' +
            '  Next\r\n' +
            '  Mark = r\r\n' +
            'End Function\r\n' +
            'Function CleanPiece(t)\r\n' +
            '  t = Replace(t, vbTab, ChrW(57344))\r\n' +
            '  t = Replace(t, vbCr, ChrW(57345))\r\n' +
            '  t = Replace(t, vbLf, ChrW(57345))\r\n' +
            '  t = Replace(t, Chr(11), ChrW(57346))\r\n' +
            '  t = Replace(t, Chr(7), " ")\r\n' +
            '  t = Replace(t, Chr(2), "")\r\n' +
            '  t = Replace(t, Chr(30), "-")\r\n' +
            '  t = Replace(t, Chr(31), "")\r\n' +
            '  CleanPiece = t\r\n' +
            'End Function\r\n' +
            'Function FmtText(rng)\r\n' +
            '  On Error Resume Next\r\n' +
            '  Dim o, a0, a1, a2, a3, wds, nw, wi, wd, ch, ci, nc\r\n' +
            '  stt(0) = 0: stt(1) = 0: stt(2) = 0: stt(3) = 0\r\n' +
            '  o = ""\r\n' +
            '  a0 = Fl(rng.Font.Italic): a1 = Fl(rng.Font.Bold): a2 = Fl(rng.Font.Superscript): a3 = Fl(rng.Font.Subscript)\r\n' +
            '  If a0 <> 2 And a1 <> 2 And a2 <> 2 And a3 <> 2 Then\r\n' +
            '    o = Mark(a0, a1, a2, a3) & CleanPiece(rng.Text)\r\n' +
            '  Else\r\n' +
            '    Set wds = rng.Words\r\n' +
            '    nw = wds.Count\r\n' +
            '    For wi = 1 To nw\r\n' +
            '      Set wd = wds(wi)\r\n' +
            '      a0 = Fl(wd.Font.Italic): a1 = Fl(wd.Font.Bold): a2 = Fl(wd.Font.Superscript): a3 = Fl(wd.Font.Subscript)\r\n' +
            '      If a0 <> 2 And a1 <> 2 And a2 <> 2 And a3 <> 2 Then\r\n' +
            '        o = o & Mark(a0, a1, a2, a3) & CleanPiece(wd.Text)\r\n' +
            '      Else\r\n' +
            '        nc = wd.Characters.Count\r\n' +
            '        For ci = 1 To nc\r\n' +
            '          Set ch = wd.Characters(ci)\r\n' +
            '          o = o & Mark(Fl(ch.Font.Italic), Fl(ch.Font.Bold), Fl(ch.Font.Superscript), Fl(ch.Font.Subscript)) & CleanPiece(ch.Text)\r\n' +
            '        Next\r\n' +
            '      End If\r\n' +
            '    Next\r\n' +
            '  End If\r\n' +
            '  o = o & Mark(0, 0, 0, 0)\r\n' +
            '  FmtText = o\r\n' +
            'End Function\r\n' +
            'Set w = CreateObject("Word.Application")\r\n' +
            'If Err.Number <> 0 Then\r\n' +
            '  WriteFile errPath, "Cannot start Microsoft Word: " & Err.Description\r\n' +
            '  Finish\r\n' +
            'End If\r\n' +
            'w.Visible = False\r\n' +
            'w.DisplayAlerts = 0\r\n' +
            'Err.Clear\r\n' +
            'Set d = w.Documents.Open(docPath, False, True, False)\r\n' +
            'If Err.Number <> 0 Then\r\n' +
            '  WriteFile errPath, "Cannot open the Word file: " & Err.Description\r\n' +
            '  w.Quit 0\r\n' +
            '  Finish\r\n' +
            'End If\r\n' +
            'Set st = CreateObject("ADODB.Stream")\r\n' +
            'st.Type = 2\r\n' +
            'st.Charset = "utf-8"\r\n' +
            'st.Open\r\n' +
            'rule = d.Footnotes.NumberingRule\r\n' +
            'startNo = d.Footnotes.StartingNumber\r\n' +
            'n = d.Footnotes.Count\r\n' +
            'st.WriteText "#RULE" & vbTab & rule & vbTab & startNo & vbLf\r\n' +
            'st.WriteText "#COUNT" & vbTab & n & vbLf\r\n' +
            'For i = 1 To n\r\n' +
            '  Err.Clear\r\n' +
            '  Set fn = d.Footnotes(i)\r\n' +
            '  If doFmt = 1 Then\r\n' +
            '    t = FmtText(fn.Range)\r\n' +
            '  Else\r\n' +
            '    t = CleanPiece(fn.Range.Text)\r\n' +
            '  End If\r\n' +
            '  sec = 0\r\n' +
            '  pg = 0\r\n' +
            '  sec = fn.Reference.Sections(1).Index\r\n' +
            '  If rule = 2 Then pg = fn.Reference.Information(3)\r\n' +
            '  st.WriteText i & vbTab & sec & vbTab & pg & vbTab & t & vbLf\r\n' +
            'Next\r\n' +
            'Err.Clear\r\n' +
            'st.SaveToFile dataPath, 2\r\n' +
            'If Err.Number <> 0 Then WriteFile errPath, "Cannot save footnote data: " & Err.Description\r\n' +
            'st.Close\r\n' +
            'd.Close 0\r\n' +
            'w.Quit 0\r\n' +
            'Finish\r\n';

        // BINARY write = plain ASCII, no byte-order mark
        tempVBS.encoding = "BINARY";
        tempVBS.open("w");
        tempVBS.write(vbs);
        tempVBS.close();

        // launch with Windows Script Host and wait for the "done" marker file
        var launched = false;
        try {
            launched = tempVBS.execute();
        } catch (e) {
            launched = false;
        }

        try {
            if (!launched) {
                throw new Error("Could not launch the VBScript. Windows Script Host may be blocked on this PC.");
            }

            var waited = 0;
            var TIMEOUT = 600000; // 10 minutes for very large manuscripts
            while (!tempDone.exists && waited < TIMEOUT) {
                $.sleep(500);
                waited += 500;
            }

            if (tempErr.exists) {
                tempErr.encoding = "UTF-8";
                tempErr.open("r");
                var errText = tempErr.read();
                tempErr.close();
                throw new Error(errText);
            }

            if (!tempDone.exists || !tempData.exists) {
                throw new Error(
                    "Could not extract Word footnotes (no response from Windows Script Host).\n\n" +
                    "Check that Microsoft Word is installed, that .vbs files are not blocked " +
                    "on this PC, and that the DOCX opens normally in Word."
                );
            }

            tempData.encoding = "UTF-8";
            tempData.open("r");
            var content = tempData.read();
            tempData.close();

            content = content.replace(/^\uFEFF/, "");
            var lines = content.split(/\r\n|\n|\r/);

            for (var i = 0; i < lines.length; i++) {
                var line = lines[i].replace(/^\uFEFF/, "");
                if (!line) continue;

                var parts = line.split("\t");

                if (parts[0] === "#RULE") {
                    wordRule = parseInt(parts[1], 10) || 0;
                    wordStart = parseInt(parts[2], 10);
                    if (isNaN(wordStart)) wordStart = 1;
                    continue;
                }

                if (parts[0] === "#COUNT") {
                    wordDeclaredCount = parseInt(parts[1], 10);
                    continue;
                }

                if (parts.length >= 3) {
                    var marked = parts.slice(3).join("\t")
                        .replace(/\uE000/g, "\t")
                        .replace(/\uE001/g, "\r")
                        .replace(/\uE002/g, "\u2028");
                    var raw = marked.replace(/[\uE010-\uE017]/g, "");
                    var pn = parseNote(raw);

                    wordNotes.push({
                        index: parseInt(parts[0], 10),
                        section: parseInt(parts[1], 10) || 0,
                        page: parseInt(parts[2], 10) || 0,
                        paras: pn.paras,
                        text: pn.text,
                        loose: pn.loose,
                        fmt: useFmt ? fmtTokens(charsFromMarked(marked)) : null
                    });
                }
            }

            if (wordDeclaredCount >= 0 && wordDeclaredCount !== wordNotes.length) {
                warnings.push("Word reported " + wordDeclaredCount +
                    " footnotes but only " + wordNotes.length +
                    " could be read. Word may have failed part-way.");
            }

            // number each Word footnote the way Word displays it
            var counter = 0;
            var lastSec = null;
            var lastPage = null;
            for (var k = 0; k < wordNotes.length; k++) {
                var wn = wordNotes[k];
                if (wordRule === 1 && lastSec !== null && wn.section !== lastSec) counter = 0;
                if (wordRule === 2 && lastPage !== null && wn.page !== lastPage) counter = 0;
                counter++;
                wn.number = wordStart + counter - 1;
                lastSec = wn.section;
                lastPage = wn.page;
            }
        } finally {
            removeFile(tempDone);
            removeFile(tempVBS);
            removeFile(tempData);
            removeFile(tempErr);
            removeFile(tempDoc);
        }
    }

    // ---------------------------------
    // EXTRACT INDESIGN FOOTNOTES
    // ---------------------------------

    function getStoryKey(story, order) {
        var po = 999999;
        var top = 0;
        var left = 0;
        var pageName = "?";
        try {
            var frame = story.textContainers[0];
            var page = frame.parentPage;
            if (page !== null && page !== undefined) {
                po = page.documentOffset;
                pageName = page.name;
                var b = frame.geometricBounds;
                top = b[0];
                left = b[1];
            }
        } catch (e) {}
        return { story: story, po: po, top: top, left: left, order: order, pageName: pageName };
    }

    function extractInDesign() {
        var entries = [];

        for (var s = 0; s < doc.stories.length; s++) {
            var st = doc.stories[s];
            try {
                if (st.footnotes.length > 0) entries.push(getStoryKey(st, s));
            } catch (e) {}
        }

        // reading order: page, then top, then left; fall back to story order
        entries.sort(function (a, b) {
            if (a.po !== b.po) return a.po - b.po;
            if (a.top !== b.top) return a.top - b.top;
            if (a.left !== b.left) return a.left - b.left;
            return a.order - b.order;
        });

        var restart = "";
        var startAt = 1;
        var arabic = true;

        try { restart = String(doc.footnoteOptions.restartNumbering).toUpperCase(); } catch (e1) {}
        try { startAt = doc.footnoteOptions.startAt; } catch (e2) {}
        try {
            var style = String(doc.footnoteOptions.footnoteNumberingStyle).toUpperCase();
            if (style && style !== "UNDEFINED" && style.indexOf("ARABIC") === -1) arabic = false;
        } catch (e3) {}

        var byPage = restart.indexOf("PAGE") !== -1;
        var bySpread = restart.indexOf("SPREAD") !== -1;
        var byStory = restart.indexOf("STORY") !== -1;
        var bySection = restart.indexOf("SECTION") !== -1;

        if (!arabic) {
            warnings.push("InDesign footnote numbering style is not Arabic: numbering check skipped.");
        }

        var counter = 0;
        var lastKey = null;

        for (var e = 0; e < entries.length; e++) {
            var story = entries[e].story;
            var notes = story.footnotes;
            storyCounts.push({
                label: "Story " + (entries[e].order + 1),
                page: entries[e].pageName,
                count: notes.length
            });

            for (var n = 0; n < notes.length; n++) {
                var note = notes[n];
                var txt = "";

                try {
                    txt = note.texts[0].contents;
                } catch (e4) {
                    try { txt = note.contents; } catch (e5) { txt = ""; }
                }

                var pageName = "-";
                var key = "all";
                try {
                    var pg = note.storyOffset.parentTextFrames[0].parentPage;
                    pageName = pg.name;
                    if (byPage) key = "p" + pg.documentOffset;
                    else if (bySpread) key = "s" + pg.parent.index;
                    else if (bySection) key = "c" + pg.appliedSection.index;
                } catch (e6) {}

                if (byStory) key = "t" + entries[e].order;

                if (lastKey !== null && key !== lastKey) counter = 0;
                lastKey = key;
                counter++;

                var pn = parseNote(txt);

                // character styles + character formatting used inside this footnote
                var styleNames = [];
                var fmtChars = [];
                try {
                    var ranges = note.texts[0].textStyleRanges;
                    for (var r = 0; r < ranges.length; r++) {
                        var rg = ranges[r];
                        var nm = "?";
                        try { nm = String(rg.appliedCharacterStyle.name); } catch (e7a) {}
                        var known = false;
                        for (var z = 0; z < styleNames.length; z++) if (styleNames[z] === nm) known = true;
                        if (!known) styleNames.push(nm);

                        if (useFmt) {
                            var rtxt = "";
                            try { rtxt = String(rg.contents); } catch (e7b) { rtxt = ""; }
                            var fs = "";
                            try { fs = String(rg.fontStyle); } catch (e7c) {}
                            var ps = null;
                            try { ps = rg.position; } catch (e7d) {}
                            var it = /italic|oblique/i.test(fs) ? 1 : 0;
                            var bd = /bold|black|heavy/i.test(fs) ? 1 : 0;
                            var sp = (ps === Position.SUPERSCRIPT || ps === Position.OT_SUPERSCRIPT) ? 1 : 0;
                            var sb = (ps === Position.SUBSCRIPT || ps === Position.OT_SUBSCRIPT) ? 1 : 0;
                            for (var q = 0; q < rtxt.length; q++) {
                                fmtChars.push({ c: rtxt.charAt(q), f: [it, bd, sp, sb] });
                            }
                        }
                    }
                } catch (e7) {}

                idNotes.push({
                    page: pageName,
                    chars: styleNames,
                    fmt: useFmt ? fmtTokens(fmtChars) : null,
                    index: idNotes.length + 1,
                    number: arabic ? startAt + counter - 1 : null,
                    paras: pn.paras,
                    text: pn.text,
                    loose: pn.loose
                });
            }
        }
    }

    // ---------------------------------
    // FOOTNOTE PARAGRAPHS WITHOUT A REFERENCE
    // ---------------------------------

    function insideFootnote(t) {
        var p = t;
        for (var i = 0; i < 8; i++) {
            try { p = p.parent; } catch (e) { return false; }
            if (!p) return false;
            try { if (p.constructor.name === "Footnote") return true; } catch (e2) {}
        }
        return false;
    }

    function findOrphans() {
        var res = [];
        var style = null;

        try { style = doc.footnoteOptions.footnoteTextStyle; } catch (e) { style = null; }

        if (!style) {
            warnings.push("Could not read the footnote paragraph style: check for footnote paragraphs without reference skipped.");
            return res;
        }

        var sname = "";
        try { sname = String(style.name); } catch (e1) {}

        if (sname === "" || sname.charAt(0) === "[") {
            warnings.push("The footnote text style is \"" + sname + "\" (a default style), so footnote paragraphs " +
                "without reference cannot be detected reliably. Check skipped.");
            return res;
        }

        var oldInclude = null;
        try {
            try { oldInclude = app.findChangeTextOptions.includeFootnotes; } catch (e2) {}
            app.findTextPreferences = NothingEnum.NOTHING;
            app.changeTextPreferences = NothingEnum.NOTHING;
            try { app.findChangeTextOptions.includeFootnotes = false; } catch (e3) {}
            app.findTextPreferences.appliedParagraphStyle = style;

            var found = doc.findText();

            for (var f = 0; f < found.length; f++) {
                var item = found[f];
                if (insideFootnote(item)) continue;

                var raw = "";
                try { raw = item.contents; } catch (e4) { raw = ""; }
                var t = parseNote(raw).text;
                if (t === "") continue;

                var pageName = "?";
                try { pageName = item.parentTextFrames[0].parentPage.name; } catch (e5) {}

                res.push({ page: pageName, text: t.length > 120 ? t.substring(0, 120) + "..." : t });
            }
        } catch (e6) {
            warnings.push("Check for footnote paragraphs without reference failed: " + e6.message);
        } finally {
            try { app.findTextPreferences = NothingEnum.NOTHING; } catch (e7) {}
            try { app.changeTextPreferences = NothingEnum.NOTHING; } catch (e8) {}
            try { if (oldInclude !== null) app.findChangeTextOptions.includeFootnotes = oldInclude; } catch (e9) {}
        }

        return res;
    }

    // ---------------------------------
    // ALIGN WORD / INDESIGN FOOTNOTES
    // ---------------------------------

    // used only to pair footnotes; tolerant of spacing differences
    function same(w, d) {
        if (w.loose === d.loose) return true;
        var ws = startsOf(w.loose), ds = startsOf(d.loose);
        var we = endsOf(w.loose), de = endsOf(d.loose);
        return (ws !== "" && ws === ds) || (we !== "" && we === de);
    }

    function align() {
        var pairs = [];
        var i = 0;
        var j = 0;
        var LOOK = 8;

        while (i < wordNotes.length || j < idNotes.length) {
            if (i >= wordNotes.length) {
                pairs.push({ w: null, d: idNotes[j++] });
                continue;
            }
            if (j >= idNotes.length) {
                pairs.push({ w: wordNotes[i++], d: null });
                continue;
            }

            var w = wordNotes[i];
            var d = idNotes[j];

            if (same(w, d)) {
                pairs.push({ w: w, d: d });
                i++; j++;
                continue;
            }

            var found = false;
            var k;

            for (k = 1; k <= LOOK && j + k < idNotes.length; k++) {
                if (same(w, idNotes[j + k])) {
                    for (var a = 0; a < k; a++) pairs.push({ w: null, d: idNotes[j++] });
                    found = true;
                    break;
                }
            }
            if (found) continue;

            for (k = 1; k <= LOOK && i + k < wordNotes.length; k++) {
                if (same(wordNotes[i + k], d)) {
                    for (var b = 0; b < k; b++) pairs.push({ w: wordNotes[i++], d: null });
                    found = true;
                    break;
                }
            }
            if (found) continue;

            pairs.push({ w: w, d: d });
            i++; j++;
        }

        return pairs;
    }

    // ---------------------------------
    // VALIDATION
    // ---------------------------------

    function validate() {
        var on = {};
        for (var key in checks) {
            if (checks.hasOwnProperty(key)) on[key] = checks[key].value;
        }

        var pairs = align();
        var lastPage = "-";
        curSeverity = "Error";

        for (var p = 0; p < pairs.length; p++) {
            var w = pairs[p].w;
            var d = pairs[p].d;
            var label = makeLabel(w, d);

            if (d) { lastPage = d.page; curPage = d.page; }
            else { curPage = "near page " + lastPage; }

            if (!w) {
                if (on.extra) {
                    addIssue("Extra InDesign footnote", label, "", d.text,
                        "Footnote exists only in InDesign.");
                }
                if (on.empty && d.text === "") {
                    addIssue("Empty footnote", label, "", "", "InDesign footnote is empty.");
                }
                continue;
            }

            if (!d) {
                if (on.missing) {
                    addIssue("Missing InDesign footnote", label, w.text, "",
                        "Word footnote is missing in InDesign.");
                }
                continue;
            }

            if (on.numbering && d.number !== null && w.number !== d.number) {
                addIssue("Number mismatch", label, w.number, d.number,
                    "Displayed footnote number differs.");
            }

            // TEXT / SPACING: leading spaces/tabs of each paragraph ignored, everything else exact
            if (w.text !== d.text && (on.text || on.space)) {
                var diffs = buildDiffs(w.text, d.text);

                if (on.text && diffs.text.any) {
                    addIssue("Footnote text mismatch", label, w.text, d.text, "", diffs.text.html);
                }

                if (on.space && diffs.space.any) {
                    addIssue("Formatting mismatch (spacing)", label, vis(w.text), vis(d.text), "", diffs.space.html);
                }
            }

            // LEADING WHITESPACE: reported separately, per paragraph
            if (on.lead) {
                var np = Math.min(w.paras.length, d.paras.length);
                for (var k = 0; k < np; k++) {
                    var wl = w.paras[k].lead;
                    var dl = d.paras[k].lead;
                    if (wl !== dl) {
                        addIssue("Leading whitespace mismatch",
                            label + ", paragraph " + (k + 1),
                            wl === "" ? "(none)" : vis(wl),
                            dl === "" ? "(none)" : vis(dl),
                            "Start of paragraph " + (k + 1) + ": Word has " + describeWS(wl) +
                            "; InDesign has " + describeWS(dl) + ".");
                    }
                }
            }

            // CHARACTER FORMATTING: italic / bold / superscript / subscript present in Word but not in InDesign
            if (on.fmt && w.fmt && d.fmt) {
                var fr = compareFormat(w, d);

                if (fr.missing.any) {
                    addIssue("Character style missing in InDesign", label,
                        fr.missing.plain, "(not applied in InDesign)", "", fr.missing.html);
                }
                if (fr.extra.any) {
                    addIssue("Character style changed in InDesign", label,
                        "(not applied in Word)", fr.extra.plain, "", fr.extra.html);
                }
            }

            // footnote text split by a paragraph break (second paragraph has no reference number)
            if (on.cont) {
                var wNon = nonEmptyParas(w);
                var dNon = nonEmptyParas(d);

                if (dNon.length > wNon.length) {
                    for (var cp = wNon.length; cp < dNon.length; cp++) {
                        var par = dNon[cp];
                        var prev = dNon[cp - 1];
                        var info = "Paragraph " + (cp + 1) + " of this footnote has no footnote reference number. " +
                            "Word has " + wNon.length + " paragraph(s) for this footnote, InDesign has " + dNon.length + ".";

                        if (par.emptyBefore) info += " An empty paragraph (line space) comes before it.";

                        if (prev && /[A-Za-z]$/.test(prev.body) && /^[a-z]/.test(par.body)) {
                            info += " It looks like a word was split across the paragraph break (\u201C..." +
                                prev.body.substring(Math.max(0, prev.body.length - 6)) + "\u201D / \u201C" +
                                par.body.substring(0, 6) + "...\u201D).";
                        }

                        curSeverity = "Warning";
                        addIssue("Footnote paragraph without reference number", label,
                            "(same paragraph as the footnote above)", par.body, info);
                        curSeverity = "Error";
                    }
                }
            }

            if (on.end && endsOf(w.text) !== endsOf(d.text)) {
                addIssue("Ending text mismatch", label, endsOf(w.text), endsOf(d.text),
                    "Last 35 characters differ.");
            }

            if (on.empty && d.text === "") {
                addIssue("Empty footnote", label, w.text, "", "InDesign footnote is empty.");
            }
        }

        if (on.orphan) {
            for (var o = 0; o < orphans.length; o++) {
                curPage = orphans[o].page;
                addIssue("Footnote paragraph without reference",
                    "Page " + orphans[o].page,
                    "(a footnote reference in the text)",
                    orphans[o].text,
                    "This paragraph uses the footnote text style but is not linked to any footnote reference.");
            }
        }

        if (on.count && wordNotes.length !== idNotes.length) {
            curPage = "-";
            addIssue("Footnote reference count", "-", wordNotes.length, idNotes.length,
                "Word and InDesign footnote counts differ. This is a count comparison, " +
                "not proof of individual reference correspondence.");
        }

        if (on.dup) {
            var seen = {};
            for (var a = 0; a < idNotes.length; a++) {
                var t = idNotes[a].text;
                if (t.length < MIN_DUP_LENGTH) continue;
                var dk = "k_" + t;
                if (seen.hasOwnProperty(dk)) {
                    curPage = idNotes[a].page;
                    addIssue("Duplicate footnote text",
                        "InDesign #" + idNotes[a].index,
                        "First seen at InDesign #" + seen[dk], t,
                        "Identical footnote text appears more than once.");
                } else {
                    seen[dk] = idNotes[a].index;
                }
            }
        }
    }

    // ---------------------------------
    // HTML REPORT (saved next to the InDesign document)
    // ---------------------------------

    function pickReportFile() {
        var base = doc.name.replace(/\.indd$/i, "");
        var now = new Date();
        var stamp = now.getFullYear() + pad2(now.getMonth() + 1) + pad2(now.getDate()) +
            "_" + pad2(now.getHours()) + pad2(now.getMinutes()) + pad2(now.getSeconds());
        var fileName = base + "_footnote_report_" + stamp + ".html";

        var target = null;
        try {
            var docFile = doc.fullName;               // throws if the document was never saved
            target = new File(docFile.parent.fsName + "/" + fileName);
        } catch (e) {
            target = null;
        }

        if (target !== null) return target;

        alert("The InDesign document has not been saved yet, so please choose where to save the report.");
        var def = new File(Folder.desktop.fsName + "/" + fileName);
        try {
            return def.saveDlg("Save Footnote Validation HTML Report", "HTML files:*.html");
        } catch (e2) {
            return File.saveDialog("Save Footnote Validation HTML Report");
        }
    }

    function generateReport() {
        var reportFile = pickReportFile();
        if (!reportFile) return;

        if (!/\.html?$/i.test(reportFile.name)) {
            reportFile = new File(reportFile.fsName + ".html");
        }

        var html = "";
        html += '<!DOCTYPE html><html><head><meta charset="UTF-8">';
        html += '<title>Footnote Validation Report</title><style>';
        html += 'body{font-family:Arial,sans-serif;margin:25px;color:#222}';
        html += 'table{border-collapse:collapse;width:100%}';
        html += 'th,td{border:1px solid #ccc;padding:9px;text-align:left;vertical-align:top}';
        html += 'th{background:#263b50;color:#fff}';
        html += 'td.mono{font-family:Consolas,monospace;white-space:pre-wrap;word-break:break-word}';
        html += '.error{color:#b00020;font-weight:bold}';
        html += '.warnType{color:#b36b00;font-weight:bold}';
        html += '.fmtType{color:#1b7f2a;font-weight:bold}';
        html += '.miss{color:#b00020;font-weight:bold}';
        html += '.extra{color:#b00020;text-decoration:line-through}';
        html += '.fmt{color:#1b7f2a;font-weight:bold;background:#e3f5e6;padding:0 2px}';
        html += '.ctx{color:#555}';
        html += '.chg{color:#b00020;text-decoration:underline}';
        html += '.ok{color:green}';
        html += '.summary{background:#eee;padding:15px}';
        html += '.warn{background:#fff8e1;border:1px solid #f0c36d;padding:10px;margin:12px 0}';
        html += '.expected{background:#fff4e6}';
        html += '.actual{background:#ffecec}';
        html += '</style></head><body>';

        html += '<h1>InDesign Footnote Validation Report</h1>';
        html += '<div class="summary">';
        html += '<p><b>InDesign document:</b> ' + escapeHTML(doc.name) + '</p>';
        html += '<p><b>Word manuscript:</b> ' + escapeHTML(wordFileName) + '</p>';
        html += '<p><b>Word footnotes:</b> ' + wordNotes.length + '</p>';
        html += '<p><b>InDesign footnotes:</b> ' + idNotes.length + '</p>';
        html += '<p><b>Total issues:</b> ' + issues.length + '</p>';
        html += '<p><b>Generated:</b> ' + escapeHTML(new Date().toString()) + '</p>';
        html += '</div>';

        if (warnings.length) {
            html += '<div class="warn"><b>Warnings</b><ul>';
            for (var w = 0; w < warnings.length; w++) {
                html += '<li>' + escapeHTML(warnings[w]) + '</li>';
            }
            html += '</ul></div>';
        }

        var cdiff = wordNotes.length - idNotes.length;
        html += '<h2>Footnote Count Log</h2>';
        html += '<table style="width:auto"><tr><th>Source</th><th>Footnotes</th></tr>';
        html += '<tr><td>Word (' + escapeHTML(wordFileName) + ')</td><td>' + wordNotes.length + '</td></tr>';
        html += '<tr><td>InDesign (' + escapeHTML(doc.name) + ')</td><td>' + idNotes.length + '</td></tr>';
        html += '<tr><td><b>Difference</b></td><td class="' + (cdiff === 0 ? 'ok' : 'error') + '">' +
            (cdiff === 0 ? 'Match' : (cdiff > 0 ? '+' : '') + cdiff + ' (Word minus InDesign)') + '</td></tr>';
        html += '</table>';

        if (storyCounts.length) {
            html += '<h3>InDesign footnotes per story</h3>';
            html += '<table style="width:auto"><tr><th>Story</th><th>Starts on page</th><th>Footnotes</th></tr>';
            for (var sc = 0; sc < storyCounts.length; sc++) {
                html += '<tr><td>' + escapeHTML(storyCounts[sc].label) + '</td><td>' +
                    escapeHTML(storyCounts[sc].page) + '</td><td>' + storyCounts[sc].count + '</td></tr>';
            }
            html += '</table>';
        }

        html += '<h3>Run log</h3><pre style="background:#f6f6f6;padding:10px">' +
            escapeHTML(logLines.join("\n")) + '</pre>';

        html += '<h2>Validation Results</h2>';

        if (issues.length === 0) {
            html += '<h3 class="ok">No issues detected.</h3>';
        } else {
            html += '<table><tr><th>No.</th><th>Validation</th><th>Footnote</th><th>Page</th>';
            html += '<th>Expected (Word)</th><th>Actual (InDesign)</th><th>Details</th></tr>';

            for (var i = 0; i < issues.length; i++) {
                var q = issues[i];
                var cls = (q.type === "Leading whitespace mismatch" || q.type === "Formatting mismatch (spacing)")
                    ? "fmtType" : "error";
                if (q.severity === "Warning") cls = "warnType";
                html += '<tr><td>' + (i + 1) + '</td>';
                html += '<td class="' + cls + '">' + (q.severity === "Warning" ? "WARNING: " : "") + escapeHTML(q.type) + '</td>';
                html += '<td>' + escapeHTML(q.label) + '</td>';
                html += '<td>' + escapeHTML(q.page) + '</td>';
                html += '<td class="expected mono">' + escapeHTML(q.expected) + '</td>';
                html += '<td class="actual mono">' + escapeHTML(q.actual) + '</td>';
                html += '<td class="mono">' + (q.detailHtml ? q.detailHtml : escapeHTML(q.detail)) + '</td></tr>';
            }

            html += '</table>';
        }

        html += '<h2>Notes</h2>';
        html += '<p>Text comparison ignores only the spaces/tabs at the start of each paragraph; ';
        html += 'spacing between words is compared exactly. Paragraph-leading whitespace is ';
        html += 'reported separately as "Leading whitespace mismatch".</p>';
        html += '<p>Characters ignored at the start of each footnote: <b>' + escapeHTML(ignoreLead || "none") + '</b></p>';
        html += '<p>Colours: <span class="miss">red</span> = missing or different text (<span class="extra">struck-through red</span> = extra text only in InDesign); ';
        html += '<span class="fmt">green</span> = spacing difference. In character-style entries, <span class="miss">red</span> = style missing in InDesign and ';
        html += '<span class="chg">underlined red</span> = style applied in InDesign but not in Word.</p>';
        html += '<p>Whitespace symbols: \u00B7 = space, \u2192 = tab, \u00B0 = non-breaking space, ';
        html += '\u21B5 = line break, \u00B6 = paragraph break.</p>';
        html += '<p>Footnotes are paired in reading order, re-synchronising when a footnote is ';
        html += 'missing or extra. Page numbers, formatting and the linkage of individual ';
        html += 'reference markers are not validated.</p>';
        html += '</body></html>';

        reportFile.encoding = "UTF-8";
        if (!reportFile.open("w")) {
            alert("Could not write the report:\n" + reportFile.fsName +
                "\n\nThe folder may be read-only. Please choose another location.");
            var alt = File.saveDialog("Save Footnote Validation HTML Report");
            if (!alt) return;
            reportFile = alt;
            reportFile.encoding = "UTF-8";
            if (!reportFile.open("w")) return;
        }
        reportFile.write(html);
        reportFile.close();

        log("HTML report saved: " + reportFile.fsName);

        var logFile = new File(reportFile.fsName.replace(/\.html?$/i, "") + "_log.txt");
        logFile.encoding = "UTF-8";
        if (logFile.open("w")) {
            logFile.write(logLines.join("\r\n") + "\r\n");
            logFile.close();
        }

        alert("HTML report saved next to the InDesign document:\n" + reportFile.fsName +
            "\n\nWord footnotes: " + wordNotes.length +
            "\nInDesign footnotes: " + idNotes.length +
            "\nIssues found: " + issues.length +
            "\n\nLog file:\n" + logFile.fsName);

        try { reportFile.execute(); } catch (e) {}
    }

    // ---------------------------------
    // RUN
    // ---------------------------------

    run.onClick = function () {
        var wordFile = new File(fileText.text);

        if (!fileText.text || !wordFile.exists) {
            alert("Please select a valid Word manuscript.");
            return;
        }

        try {
            wordFileName = wordFile.name;
            wordNotes = [];
            idNotes = [];
            issues = [];
            warnings = [];
            logLines = [];
            storyCounts = [];
            orphans = [];
            logBox.text = "";

            ignoreLead = ignoreText.text.replace(/\s+/g, "");
            useFmt = checks.fmt.value;

            log("InDesign file: " + doc.name);
            log(ignoreLead
                ? "Ignoring these characters at the start of each footnote: " + ignoreLead
                : "No start-of-footnote characters ignored.");
            log(useFmt ? "Character formatting check ON (italic, bold, superscript, subscript)."
                       : "Character formatting check OFF.");
            log("Word file: " + wordFile.name);

            status.text = "Extracting Word footnotes (this can take a while)...";
            log("Reading Word footnotes...");
            extractWord(wordFile);
            log("Word footnote count: " + wordNotes.length);

            status.text = "Extracting InDesign footnotes...";
            log("Reading InDesign footnotes...");
            extractInDesign();
            log("InDesign footnote count: " + idNotes.length);
            for (var sc = 0; sc < storyCounts.length; sc++) {
                log("  " + storyCounts[sc].label + " (starts on page " + storyCounts[sc].page + "): " +
                    storyCounts[sc].count + " footnote(s)");
            }

            if (checks.orphan.value) {
                orphans = findOrphans();
                log("Footnote paragraphs without reference: " + orphans.length);
                for (var oi = 0; oi < orphans.length && oi < 25; oi++) {
                    log("  Page " + orphans[oi].page + ": " + orphans[oi].text.substring(0, 60));
                }
            }

            var markerStyle = "?";
            var textStyle = "?";
            try { markerStyle = String(doc.footnoteOptions.footnoteMarkerStyle.name); } catch (e8) {}
            try { textStyle = String(doc.footnoteOptions.footnoteTextStyle.name); } catch (e9) {}
            log("Footnote reference (marker) character style: " + markerStyle);
            log("Footnote text paragraph style: " + textStyle);
            log("Character styles used in each InDesign footnote:");
            for (var ci = 0; ci < idNotes.length; ci++) {
                log("  InDesign #" + idNotes[ci].index + " (page " + idNotes[ci].page + "): " +
                    (idNotes[ci].chars.length ? idNotes[ci].chars.join(", ") : "(none read)"));
            }

            var diff = wordNotes.length - idNotes.length;
            log(diff === 0
                ? "Counts MATCH (" + wordNotes.length + ")."
                : "Counts DIFFER: Word " + wordNotes.length + " vs InDesign " + idNotes.length +
                  " (difference " + (diff > 0 ? "+" : "") + diff + ").");

            status.text = "Comparing footnotes...";
            log("Comparing footnotes...");
            validate();
            log("Validation finished: " + issues.length + " issue(s).");
            for (var ii = 0; ii < issues.length; ii++) {
                var iq = issues[ii];
                var brief = "";
                if (/without reference|Extra|Empty|Missing/.test(iq.type) && iq.actual) {
                    brief = " | " + String(iq.actual).substring(0, 70);
                }
                log((iq.severity === "Warning" ? "WARNING" : "ERROR") + " | page " + iq.page + " | " +
                    iq.type + " | " + iq.label + brief);
            }

            win.close();
            generateReport();
        } catch (e) {
            alert("Validation error:\n" + e.message);
            status.text = "Ready to validate.";
        }
    };

    win.center();
    win.show();

})();
