// Builds a standalone single-sheet .xlsx that visually matches the source
// workbook exactly (fonts, fills, borders, number formats, conditional
// formatting, column widths, merges) by cloning the source sheet's raw XML
// and patching only cell *content* (values/formulas), leaving every style
// reference (`s="N"`) untouched and shipping the source's styles.xml/theme
// unmodified. This sidesteps SheetJS Community Edition's write-side
// limitation (it does not serialize `.s` back out, even with cellStyles:true
// passed to XLSX.write -- verified empirically against this exact workbook).
//
// Works in both Node (tests, via `global.JSZip = require("jszip")`) and the
// browser (JSZip already bundled as a global) -- no DOMParser dependency;
// cell patching is done via careful regex splicing of the worksheet XML,
// which is safe here because OOXML cell/formula text always has &,<,> escaped.

function escapeXmlText(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
}

function colLetterToNum(letters) {
  var n = 0;
  for (var i = 0; i < letters.length; i++) n = n * 26 + (letters.charCodeAt(i) - 64);
  return n;
}
function colOfAddr(addr) {
  var m = /^([A-Z]+)(\d+)$/.exec(addr);
  return m ? colLetterToNum(m[1]) : 0;
}

function cellReplacementXml(addr, sIdx, cellObj) {
  var sAttr = sIdx !== undefined ? ' s="' + sIdx + '"' : "";
  if (!cellObj) return null;
  if (typeof cellObj.f === "string") {
    var cachedNum = Number(cellObj.v);
    var vTag = cellObj.v !== undefined && cellObj.v !== null && isFinite(cachedNum) ? "<v>" + cachedNum + "</v>" : "";
    var bAttr = cellObj.t === "b" ? ' t="b"' : "";
    return '<c r="' + addr + '"' + sAttr + bAttr + '><f>' + escapeXmlText(cellObj.f) + "</f>" + vTag + "</c>";
  }
  if (cellObj.t === "z" || cellObj.v === undefined || cellObj.v === null || cellObj.v === "") {
    return '<c r="' + addr + '"' + sAttr + "/>";
  }
  if (cellObj.t === "s") {
    return '<c r="' + addr + '"' + sAttr + ' t="inlineStr"><is><t xml:space="preserve">' + escapeXmlText(cellObj.v) + "</t></is></c>";
  }
  if (cellObj.t === "b") {
    return '<c r="' + addr + '"' + sAttr + ' t="b"><v>' + (cellObj.v ? 1 : 0) + "</v></c>";
  }
  var num = Number(cellObj.v);
  if (!isFinite(num)) return '<c r="' + addr + '"' + sAttr + "/>";
  return '<c r="' + addr + '"' + sAttr + "><v>" + num + "</v></c>";
}

// Strips reference-only elements/attributes that would dangle once we drop
// the sheet's own _rels part (comments, printer settings, VML drawings,
// embedded objects, extension lists) -- none of these are part of the
// validated cell-value output, and the destination is always a one-time
// "Move or Copy" into the real workbook, not a file anyone keeps as-is.
function stripDanglingRefs(xml) {
  xml = xml.replace(/<legacyDrawing\b[^>]*\/>/g, "");
  xml = xml.replace(/<legacyDrawingHF\b[^>]*\/>/g, "");
  xml = xml.replace(/<drawing\b[^>]*\/>/g, "");
  xml = xml.replace(/<oleObjects>[\s\S]*?<\/oleObjects>/g, "");
  xml = xml.replace(/<controls>[\s\S]*?<\/controls>/g, "");
  xml = xml.replace(/<extLst>[\s\S]*?<\/extLst>/g, "");
  xml = xml.replace(/\scodeName="[^"]*"/g, "");
  // Blanket safety net: remove any remaining r:id attrs so nothing dangles.
  xml = xml.replace(/\s+r:id="[^"]*"/g, "");
  return xml;
}

function patchSheetXml(xml, newWs) {
  var seen = {};
  var cellRe = /<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
  var patched = xml.replace(cellRe, function (m) {
    var rMatch = /\br="([^"]+)"/.exec(m);
    if (!rMatch) return m;
    var addr = rMatch[1];
    seen[addr] = true;
    if (!Object.prototype.hasOwnProperty.call(newWs, addr)) return m;
    var sMatch = /\bs="([^"]+)"/.exec(m);
    var sIdx = sMatch ? sMatch[1] : undefined;
    var repl = cellReplacementXml(addr, sIdx, newWs[addr]);
    return repl === null ? m : repl;
  });

  var missing = Object.keys(newWs).filter(function (a) {
    if (seen[a] || !/^[A-Z]+\d+$/.test(a)) return false;
    var c = newWs[a];
    return c && (c.v !== undefined || typeof c.f === "string");
  });
  if (missing.length) {
    var byRow = {};
    missing.forEach(function (a) {
      var m = /^([A-Z]+)(\d+)$/.exec(a);
      (byRow[m[2]] = byRow[m[2]] || []).push(a);
    });
    Object.keys(byRow).forEach(function (row) {
      var re = new RegExp('(<row r="' + row + '"[^>]*>)([\\s\\S]*?)(<\\/row>)');
      patched = patched.replace(re, function (m, open, inner, close) {
        var newCellsXml = byRow[row]
          .map(function (a) { return cellReplacementXml(a, undefined, newWs[a]); })
          .filter(Boolean);
        var existingCells = inner.match(/<c\b[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) || [];
        var all = existingCells.concat(newCellsXml);
        all.sort(function (x, y) {
          return colOfAddr(/\br="([^"]+)"/.exec(x)[1]) - colOfAddr(/\br="([^"]+)"/.exec(y)[1]);
        });
        return open + all.join("") + close;
      });
    });
  }
  return patched;
}

// Guards against the exact corruption class discovered 2026-08-28: patching a
// cell that happens to be the ANCHOR of an Excel "shared formula" group
// (<f t="shared" ref="A1:A9" si="N">...</f>) replaces it with a plain
// standalone <f> and silently orphans every other cell in the group that
// only carries <f t="shared" si="N"/> with no literal formula of its own --
// Excel opens the file with a "we found a problem with some content" repair
// prompt. cellReplacementXml has no way to know about sibling cells, so this
// checks the *result* instead: any bare `si` reference must resolve to an
// anchor `si` still present somewhere in the same sheet. Thrown, not
// silently patched, because the caller (not this library) knows whether the
// safe fix is "also patch every other cell in the group" or "leave this
// cell alone and patch a different one instead."
function assertNoDanglingSharedFormulas(xml, context) {
  var anchors = {};
  var anchorRe = /<f t="shared" ref="[^"]*" si="(\d+)"/g, m;
  while ((m = anchorRe.exec(xml))) anchors[m[1]] = true;
  var refRe = /<f t="shared" si="(\d+)"\s*\/>/g;
  var dangling = {};
  while ((m = refRe.exec(xml))) {
    if (!anchors[m[1]]) dangling[m[1]] = true;
  }
  var danglingIds = Object.keys(dangling);
  if (danglingIds.length) {
    throw new Error(
      "Refusing to write " + (context || "sheet") + ": patching orphaned " + danglingIds.length +
      " shared-formula group(s) (si=" + danglingIds.join(",") +
      ") -- a patched cell was the anchor of a shared formula and other cells still reference it. " +
      "Patch every cell in the shared group (not just the anchor), or leave the anchor cell untouched."
    );
  }
}

function xmlEscapeAttr(s) {
  return String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

// masterArrayBuffer: ArrayBuffer of the uploaded master .xlsm/.xlsx.
// sourceSheetName: the tab whose XML/styling we clone (e.g. "Jul 2026").
// newSheetName: the label for the produced tab (e.g. "Aug 2026"; may equal
//   sourceSheetName for the Add-Recoveries in-place-patch case).
// newWs: the already-computed SheetJS-style cell map (from
//   ClaimsEngine.buildNewMonthSheet / applyRecoveriesToSheet).
async function buildStyledWorkbookXlsx(masterArrayBuffer, sourceSheetName, newSheetName, newWs) {
  var zip = await JSZip.loadAsync(masterArrayBuffer);

  var workbookXml = await zip.file("xl/workbook.xml").async("string");
  var sheetMatch = new RegExp('<sheet\\b[^>]*\\bname="' + sourceSheetName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + '"[^>]*/>').exec(workbookXml);
  if (!sheetMatch) throw new Error('Could not find sheet "' + sourceSheetName + '" in workbook.xml');
  var ridMatch = /r:id="([^"]+)"/.exec(sheetMatch[0]);
  if (!ridMatch) throw new Error('Sheet "' + sourceSheetName + '" has no r:id');
  var rid = ridMatch[1];

  var relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  var relRe = new RegExp('<Relationship\\b[^>]*\\bId="' + rid + '"[^>]*/>');
  var relMatch = relRe.exec(relsXml);
  if (!relMatch) throw new Error("Could not resolve r:id " + rid + " in workbook.xml.rels");
  var targetMatch = /Target="([^"]+)"/.exec(relMatch[0]);
  var sheetPath = "xl/" + targetMatch[1].replace(/^\/?xl\//, "").replace(/^\.?\//, "");
  // Target is typically "worksheets/sheetN.xml" (relative to xl/).
  if (!targetMatch[1].startsWith("worksheets")) sheetPath = "xl/" + targetMatch[1];
  else sheetPath = "xl/" + targetMatch[1];

  var sheetFile = zip.file(sheetPath);
  if (!sheetFile) throw new Error("Could not find worksheet part at " + sheetPath);
  var sheetXml = await sheetFile.async("string");

  sheetXml = patchSheetXml(sheetXml, newWs);
  sheetXml = stripDanglingRefs(sheetXml);

  var stylesXml = await zip.file("xl/styles.xml").async("string");
  var themeFile = zip.file("xl/theme/theme1.xml");
  var themeXml = themeFile ? await themeFile.async("string") : null;

  var out = new JSZip();
  out.file("[Content_Types].xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    (themeXml ? '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>' : "") +
    '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
    '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
    "</Types>");

  out.file("_rels/.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
    "</Relationships>");

  out.file("docProps/core.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    "<dc:title>" + xmlEscapeAttr(newSheetName) + "</dc:title>" +
    "</cp:coreProperties>");

  out.file("docProps/app.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    "<Application>Claims Commutation Check</Application>" +
    "</Properties>");

  var relEntries = [
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>',
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>',
  ];
  if (themeXml) relEntries.push('<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>');
  out.file("xl/_rels/workbook.xml.rels",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    relEntries.join("") + "</Relationships>");

  out.file("xl/workbook.xml",
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    "<sheets><sheet name=\"" + xmlEscapeAttr(newSheetName) + "\" sheetId=\"1\" r:id=\"rId1\"/></sheets>" +
    '<calcPr calcId="191029" fullCalcOnLoad="1"/>' +
    "</workbook>");

  out.file("xl/styles.xml", stylesXml);
  if (themeXml) out.file("xl/theme/theme1.xml", themeXml);
  out.file("xl/worksheets/sheet1.xml", sheetXml);

  return out.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

// ============================================================
// Direct-merge variants — unlike buildStyledWorkbookXlsx (which builds a
// throwaway standalone single-sheet file for a manual Move-or-Copy), these
// two edit the REAL master .xlsm's own zip in place: every other part
// (every other sheet, vbaProject.bin, styles, theme, defined names,
// external links, pivot caches, persons.xml, comments/printerSettings on
// OTHER sheets, etc.) passes through completely untouched. Only the parts
// listed below are read or written.
// ============================================================

// Resolves a sheet's zip-internal XML path (e.g. "xl/worksheets/sheet2.xml")
// and its position (0-based) in workbook.xml's <sheets> list, from its
// display name. Both insertSheetIntoWorkbook and patchSheetInPlace need
// this, so it's shared.
async function resolveSheetLocation(zip, sheetName) {
  var workbookXml = await zip.file("xl/workbook.xml").async("string");
  var sheetsBlock = /<sheets>([\s\S]*?)<\/sheets>/.exec(workbookXml);
  if (!sheetsBlock) throw new Error("Could not find <sheets> in workbook.xml");
  var sheetEls = sheetsBlock[1].match(/<sheet\b[^>]*\/>/g) || [];
  var nameRe = new RegExp('\\bname="' + sheetName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + '"');
  var idx = sheetEls.findIndex(function (el) { return nameRe.test(el); });
  if (idx < 0) throw new Error('Could not find sheet "' + sheetName + '" in workbook.xml');
  var ridMatch = /r:id="([^"]+)"/.exec(sheetEls[idx]);
  if (!ridMatch) throw new Error('Sheet "' + sheetName + '" has no r:id');
  var rid = ridMatch[1];

  var relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  var relRe = new RegExp('<Relationship\\b[^>]*\\bId="' + rid + '"[^>]*/>');
  var relMatch = relRe.exec(relsXml);
  if (!relMatch) throw new Error("Could not resolve r:id " + rid + " in workbook.xml.rels");
  var targetMatch = /Target="([^"]+)"/.exec(relMatch[0]);
  var sheetPath = "xl/" + targetMatch[1].replace(/^\/?xl\//, "").replace(/^\.?\//, "");

  return { workbookXml: workbookXml, sheetEls: sheetEls, sheetIndex: idx, sheetPath: sheetPath };
}

// Excel tolerates an incomplete calcChain.xml poorly when it's been hand-
// edited by a non-Excel tool (a common source of "we found a problem"
// repair prompts) -- the standard safe fix is to drop the part entirely and
// let Excel rebuild it silently on open, rather than try to keep it in sync
// ourselves. Only called when a new/patched formula cell was actually
// written, so files this pipeline never touches keep their calcChain as-is.
function stripCalcChain(zip, relsXml, ctXml) {
  if (zip.file("xl/calcChain.xml")) {
    zip.remove("xl/calcChain.xml");
    ctXml = ctXml.replace(/<Override PartName="\/xl\/calcChain\.xml"[^>]*\/>/, "");
    relsXml = relsXml.replace(/<Relationship\b[^>]*Target="calcChain\.xml"[^>]*\/>/, "");
  }
  return { relsXml: relsXml, ctXml: ctXml };
}

// Patches an EXISTING sheet's cells in place, inside the real master
// workbook's own zip -- used for the recoveries pass (phase 2), which never
// changes the sheet count. Nothing about workbook.xml/rels/Content_Types
// changes; only that one worksheet part (and, if it holds any formulas,
// calcChain.xml) is touched.
async function patchSheetInPlace(masterArrayBuffer, sheetName, newWs) {
  var zip = await JSZip.loadAsync(masterArrayBuffer);
  var loc = await resolveSheetLocation(zip, sheetName);
  var sheetFile = zip.file(loc.sheetPath);
  if (!sheetFile) throw new Error("Could not find worksheet part at " + loc.sheetPath);
  var sheetXml = await sheetFile.async("string");
  sheetXml = patchSheetXml(sheetXml, newWs);
  assertNoDanglingSharedFormulas(sheetXml, 'sheet "' + sheetName + '"');
  // No stripDanglingRefs here (unlike the standalone/insert paths): this
  // sheet's own _rels part, if it has one, still lives in the zip and is
  // still valid -- we're not dropping it, just patching cell values.
  zip.file(loc.sheetPath, sheetXml);

  var relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  var ctXml = await zip.file("[Content_Types].xml").async("string");
  var stripped = stripCalcChain(zip, relsXml, ctXml);
  zip.file("xl/_rels/workbook.xml.rels", stripped.relsXml);
  zip.file("[Content_Types].xml", stripped.ctXml);

  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

// Inserts a brand-new sheet into the real master workbook, cloned from
// sourceSheetName's styling/structure and patched with newWs -- the direct-
// merge replacement for the old "download a standalone tab, then manually
// Move-or-Copy it into the master" step. The new tab is placed immediately
// BEFORE sourceSheetName (matching this workbook's own newest-first month
// ordering: e.g. inserting "Aug 2026" lands it right before "Jul 2026").
async function insertSheetIntoWorkbook(masterArrayBuffer, sourceSheetName, newSheetName, newWs) {
  var zip = await JSZip.loadAsync(masterArrayBuffer);
  var loc = await resolveSheetLocation(zip, sourceSheetName);

  var sheetFile = zip.file(loc.sheetPath);
  if (!sheetFile) throw new Error("Could not find worksheet part at " + loc.sheetPath);
  var sheetXml = await sheetFile.async("string");
  sheetXml = patchSheetXml(sheetXml, newWs);
  sheetXml = stripDanglingRefs(sheetXml); // same treatment as the standalone clone -- see its comment
  assertNoDanglingSharedFormulas(sheetXml, 'new sheet "' + newSheetName + '" (cloned from "' + sourceSheetName + '")');

  // Pick identifiers that can't collide with anything already in the workbook.
  var maxSheetId = 0;
  loc.sheetEls.forEach(function (el) {
    var m = /sheetId="(\d+)"/.exec(el);
    if (m) maxSheetId = Math.max(maxSheetId, parseInt(m[1], 10));
  });
  var relsXml = await zip.file("xl/_rels/workbook.xml.rels").async("string");
  var maxRid = 0;
  var ridRe = /\bId="rId(\d+)"/g, ridM;
  while ((ridM = ridRe.exec(relsXml))) maxRid = Math.max(maxRid, parseInt(ridM[1], 10));
  var newRid = "rId" + (maxRid + 1);
  var maxSheetFileNum = 0;
  zip.forEach(function (path) {
    var m = /^xl\/worksheets\/sheet(\d+)\.xml$/.exec(path);
    if (m) maxSheetFileNum = Math.max(maxSheetFileNum, parseInt(m[1], 10));
  });
  var newSheetPath = "xl/worksheets/sheet" + (maxSheetFileNum + 1) + ".xml";
  var newSheetPartName = "/" + newSheetPath;

  // workbook.xml: splice the new <sheet> element in just before the source's.
  var newSheetEl = '<sheet name="' + xmlEscapeAttr(newSheetName) + '" sheetId="' + (maxSheetId + 1) + '" r:id="' + newRid + '"/>';
  var sheetEls = loc.sheetEls.slice();
  var insertAt = loc.sheetIndex;
  sheetEls.splice(insertAt, 0, newSheetEl);
  var workbookXml = loc.workbookXml.replace(/<sheets>([\s\S]*?)<\/sheets>/, "<sheets>" + sheetEls.join("") + "</sheets>");
  // Best-effort: keep the previously-active/first-visible tab pointing at the
  // same logical sheet now that everything from insertAt onward shifted by one.
  workbookXml = workbookXml.replace(/(<workbookView\b[^>]*\bactiveTab=")(\d+)(")/, function (m, pre, n, post) {
    return pre + (parseInt(n, 10) >= insertAt ? parseInt(n, 10) + 1 : parseInt(n, 10)) + post;
  });
  workbookXml = workbookXml.replace(/(<workbookView\b[^>]*\bfirstSheet=")(\d+)(")/, function (m, pre, n, post) {
    return pre + (parseInt(n, 10) >= insertAt ? parseInt(n, 10) + 1 : parseInt(n, 10)) + post;
  });

  // workbook.xml.rels: register the new sheet part.
  relsXml = relsXml.replace(
    /<\/Relationships>/,
    '<Relationship Id="' + newRid + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="' +
      newSheetPath.replace(/^xl\//, "") + '"/></Relationships>'
  );

  // [Content_Types].xml: declare the new part's content type.
  var ctXml = await zip.file("[Content_Types].xml").async("string");
  ctXml = ctXml.replace(
    /<\/Types>/,
    '<Override PartName="' + newSheetPartName + '" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
  );

  var stripped = stripCalcChain(zip, relsXml, ctXml);

  zip.file("xl/workbook.xml", workbookXml);
  zip.file("xl/_rels/workbook.xml.rels", stripped.relsXml);
  zip.file("[Content_Types].xml", stripped.ctXml);
  zip.file(newSheetPath, sheetXml);

  return zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
}

var __xlsxStyleCloneExports = {
  buildStyledWorkbookXlsx: buildStyledWorkbookXlsx, patchSheetXml: patchSheetXml, cellReplacementXml: cellReplacementXml,
  patchSheetInPlace: patchSheetInPlace, insertSheetIntoWorkbook: insertSheetIntoWorkbook,
};
if (typeof module !== "undefined") module.exports = __xlsxStyleCloneExports;
if (typeof window !== "undefined") window.XlsxStyleClone = __xlsxStyleCloneExports;
