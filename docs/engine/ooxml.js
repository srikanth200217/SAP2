/* global module */
(function (root, factory) {
  "use strict";
  const api = factory();
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.SAPOoxml = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  // ── XML escaping / unescaping ──────────────────────────────────────────────
  function escapeXml(str) {
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&apos;");
  }

  // Strip invalid XML 1.0 control chars (Excel rejects raw \x00-\x08, \x0B, \x0C, \x0E-\x1F)
  function sanitizeXmlText(str) {
    return String(str).replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, "");
  }

  function unescapeXml(str) {
    if (str.indexOf("&") === -1) return str;
    return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, function (_, ent) {
      if (ent === "amp") return "&";
      if (ent === "lt") return "<";
      if (ent === "gt") return ">";
      if (ent === "quot") return '"';
      if (ent === "apos") return "'";
      if (ent[0] === "#") {
        const code = ent[1] === "x" ? parseInt(ent.slice(2), 16) : parseInt(ent.slice(1), 10);
        return Number.isFinite(code) ? String.fromCodePoint(code) : _;
      }
      return _;
    });
  }

  function decodeExcelEscapes(str) {
    if (str.indexOf("_x") === -1) return str;
    return str.replace(/_x([0-9A-Fa-f]{4})_/g, function (_, hex) {
      return String.fromCharCode(parseInt(hex, 16));
    });
  }

  function getAttr(tagText, attrName) {
    const re = new RegExp(`(?:^|\\s)${attrName}="([^"]*)"`);
    const m = re.exec(tagText);
    return m ? unescapeXml(m[1]) : null;
  }

  // ── Column helpers ─────────────────────────────────────────────────────────
  function colLettersToIndex(letters) {
    let idx = 0;
    for (let i = 0; i < letters.length; i++) {
      idx = idx * 26 + (letters.charCodeAt(i) - 64);
    }
    return idx - 1; // 0-based
  }

  function indexToColLetters(index0) {
    let n = index0 + 1;
    let out = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function normalizeTargetPath(target) {
    let cleaned = target.replace(/^\/+/, "");
    if (!cleaned.startsWith("xl/")) {
      cleaned = "xl/" + cleaned;
    }
    return cleaned;
  }

  // ── Read workbook metadata & sharedStrings ─────────────────────────────────
  async function readWorkbookMeta(zip) {
    const wbFile = zip.file("xl/workbook.xml");
    if (!wbFile) {
      throw new Error("Invalid .xlsx file: missing xl/workbook.xml.");
    }
    const relsFile = zip.file("xl/_rels/workbook.xml.rels");
    if (!relsFile) {
      throw new Error("Invalid .xlsx file: missing xl/_rels/workbook.xml.rels.");
    }

    const wbXml = await wbFile.async("string");
    const relsXml = await relsFile.async("string");

    const ridToTarget = new Map();
    const relRe = /<Relationship\b([^>]*?)\/?>/g;
    let m;
    while ((m = relRe.exec(relsXml)) !== null) {
      const attrs = m[1];
      const id = getAttr(attrs, "Id");
      const target = getAttr(attrs, "Target");
      if (id && target) {
        ridToTarget.set(id, normalizeTargetPath(target));
      }
    }

    const sheets = [];
    const sheetRe = /<sheet\b([^>]*?)\/?>/g;
    while ((m = sheetRe.exec(wbXml)) !== null) {
      const attrs = m[1];
      const name = getAttr(attrs, "name");
      const sheetId = parseInt(getAttr(attrs, "sheetId") || "0", 10);
      const rid = getAttr(attrs, "r:id");
      const path = rid ? ridToTarget.get(rid) || null : null;
      if (name) {
        sheets.push({ name, sheetId, rid, path });
      }
    }

    return { wbXml, relsXml, sheets };
  }

  function extractTextRuns(xmlFragment) {
    // Handles both <t ...>text</t> and rich text <r>...<t ...>text</t></r>, ignoring <rPh> phonetic runs
    const cleaned = xmlFragment.replace(/<rPh\b[\s\S]*?<\/rPh>/g, "");
    let out = "";
    const tRe = /<t\b[^>]*>([\s\S]*?)<\/t>|<t\b[^>]*\/>/g;
    let tm;
    while ((tm = tRe.exec(cleaned)) !== null) {
      if (tm[1] !== undefined) {
        out += decodeExcelEscapes(unescapeXml(tm[1]));
      }
    }
    return out;
  }

  async function readSharedStrings(zip) {
    const ssFile = zip.file("xl/sharedStrings.xml");
    if (!ssFile) return [];
    const xml = await ssFile.async("string");
    const strings = [];
    const siRe = /<si\b[^>]*>([\s\S]*?)<\/si>|<si\b[^>]*\/>/g;
    let m;
    while ((m = siRe.exec(xml)) !== null) {
      strings.push(m[1] !== undefined ? extractTextRuns(m[1]) : "");
    }
    return strings;
  }

  // ── Fast sheet row reader (sparse, handles 20k+ rows effortlessly) ─────────
  function parseSheetRows(sheetXml, sharedStrings) {
    const rows = []; // { rowNum: number, cells: any[] }
    const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>|<row\b([^>]*)\/>/g;
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    const refLettersRe = /^([A-Z]+)/;

    let rm;
    while ((rm = rowRe.exec(sheetXml)) !== null) {
      const attrs = rm[1] !== undefined ? rm[1] : rm[3];
      const body = rm[2];
      const rowNum = parseInt(getAttr(attrs, "r") || String(rows.length + 1), 10);
      if (!body) continue;

      const cells = [];
      let nextCol = 0;
      let cm;
      cellRe.lastIndex = 0;
      while ((cm = cellRe.exec(body)) !== null) {
        const cAttrs = cm[1];
        const cBody = cm[2] || "";
        const ref = getAttr(cAttrs, "r");
        let colIdx = nextCol;
        if (ref) {
          const lm = refLettersRe.exec(ref);
          if (lm) colIdx = colLettersToIndex(lm[1]);
        }
        nextCol = colIdx + 1;

        const cType = getAttr(cAttrs, "t") || "n";
        let value = null;

        if (cType === "inlineStr") {
          const isMatch = /<is\b[^>]*>([\s\S]*?)<\/is>/.exec(cBody);
          value = isMatch ? extractTextRuns(isMatch[1]) : "";
        } else {
          const vMatch = /<v\b[^>]*>([\s\S]*?)<\/v>/.exec(cBody);
          if (vMatch) {
            const rawV = unescapeXml(vMatch[1]);
            if (cType === "s") {
              const sIdx = parseInt(rawV, 10);
              value = sIdx >= 0 && sIdx < sharedStrings.length ? sharedStrings[sIdx] : "";
            } else if (cType === "b") {
              value = rawV === "1" || rawV.toLowerCase() === "true";
            } else if (cType === "str" || cType === "e") {
              value = decodeExcelEscapes(rawV);
            } else {
              const num = Number(rawV);
              value = rawV !== "" && Number.isFinite(num) ? num : rawV;
            }
          }
        }

        if (value !== null) {
          cells[colIdx] = value;
        }
      }

      if (cells.length > 0) {
        rows.push({ rowNum, cells });
      }
    }

    return rows;
  }

  // ── Non-destructive style appender for xl/styles.xml ───────────────────────
  // Appends our minimal clean styles WITHOUT changing any existing index s="0..N-1"
  // so untouched original sheets stay pixel-for-pixel identical.
  function ensureStyles(stylesXml) {
    let xml = stylesXml;

    function countChildren(parentTag, childTag) {
      const re = new RegExp(`<${parentTag}\\b[^>]*>([\\s\\S]*?)<\\/${parentTag}>`);
      const m = re.exec(xml);
      if (!m) return 0;
      const body = m[1];
      const childRe = new RegExp(`<${childTag}\\b`, "g");
      const matches = body.match(childRe);
      return matches ? matches.length : 0;
    }

    function appendToSection(parentTag, itemsXml) {
      const selfCloseRe = new RegExp(`<${parentTag}\\b([^>]*)\\/>`);
      const openCloseRe = new RegExp(`<${parentTag}\\b([^>]*)>([\\s\\S]*?)<\\/${parentTag}>`);
      const itemCount = itemsXml.length;
      const joined = itemsXml.join("");

      const m = openCloseRe.exec(xml);
      if (m) {
        const oldAttrs = m[1];
        const body = m[2];
        const countMatch = /\bcount="(\d+)"/.exec(oldAttrs);
        const existingCount = countMatch ? parseInt(countMatch[1], 10) : 0;
        const newCount = existingCount + itemCount;
        const newAttrs = countMatch
          ? oldAttrs.replace(/\bcount="\d+"/, `count="${newCount}"`)
          : `${oldAttrs} count="${newCount}"`;
        xml = xml.slice(0, m.index) + `<${parentTag}${newAttrs}>${body}${joined}</${parentTag}>` + xml.slice(m.index + m[0].length);
        return existingCount;
      }

      const sm = selfCloseRe.exec(xml);
      if (sm) {
        xml = xml.slice(0, sm.index) + `<${parentTag} count="${itemCount}">${joined}</${parentTag}>` + xml.slice(sm.index + sm[0].length);
        return 0;
      }

      return 0;
    }

    const baseFonts = countChildren("fonts", "font");
    const fontBoldNavy = baseFonts + 0;
    const fontBold = baseFonts + 1;
    const fontItalicMuted = baseFonts + 2;

    appendToSection("fonts", [
      '<font><b/><sz val="11"/><color rgb="FF1F4E78"/><name val="Calibri"/></font>',
      '<font><b/><sz val="11"/><color rgb="FF000000"/><name val="Calibri"/></font>',
      '<font><i/><sz val="11"/><color rgb="FF334155"/><name val="Calibri"/></font>',
    ]);

    const baseFills = countChildren("fills", "fill");
    const fillHeaderBlue = baseFills + 0;
    const fillSection = baseFills + 1;

    appendToSection("fills", [
      '<fill><patternFill patternType="solid"><fgColor rgb="FFB8CCE4"/><bgColor rgb="FFB8CCE4"/></patternFill></fill>',
      '<fill><patternFill patternType="solid"><fgColor rgb="FFEDF2F7"/><bgColor rgb="FFEDF2F7"/></patternFill></fill>',
    ]);

    const baseBorders = countChildren("borders", "border");
    const borderBottomThin = baseBorders + 0;

    appendToSection("borders", [
      '<border><left/><right/><top/><bottom style="thin"><color rgb="FFCBD5E1"/></bottom><diagonal/></border>',
    ]);

    // 9 appended cellXfs entries
    const baseXfs = countChildren("cellXfs", "xf");
    const xfs = [
      // +0: Header left (blue fill, bold navy, left, vcenter)
      `<xf numFmtId="0" fontId="${fontBoldNavy}" fillId="${fillHeaderBlue}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`,
      // +1: Header right (blue fill, bold navy, right, vcenter)
      `<xf numFmtId="0" fontId="${fontBoldNavy}" fillId="${fillHeaderBlue}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>`,
      // +2: Bold left
      `<xf numFmtId="0" fontId="${fontBold}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`,
      // +3: Bold right
      `<xf numFmtId="0" fontId="${fontBold}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>`,
      // +4: Bold right + bottom border
      `<xf numFmtId="0" fontId="${fontBold}" fillId="0" borderId="${borderBottomThin}" xfId="0" applyFont="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>`,
      // +5: Normal right
      `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right" vertical="center"/></xf>`,
      // +6: Italic note left
      `<xf numFmtId="0" fontId="${fontItalicMuted}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`,
      // +7: Section header bold + light gray fill
      `<xf numFmtId="0" fontId="${fontBold}" fillId="${fillSection}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>`,
      // +8: Plain table fill (section gray fill, no font)
      `<xf numFmtId="0" fontId="0" fillId="${fillSection}" borderId="0" xfId="0" applyFill="1"/>`,
    ];

    appendToSection("cellXfs", xfs);

    return {
      stylesXml: xml,
      styleIds: {
        headerLeft: baseXfs + 0,
        headerRight: baseXfs + 1,
        boldLeft: baseXfs + 2,
        boldRight: baseXfs + 3,
        boldRightBorder: baseXfs + 4,
        right: baseXfs + 5,
        italicLeft: baseXfs + 6,
        sectionLeft: baseXfs + 7,
        sectionFill: baseXfs + 8,
      },
    };
  }

  // ── Cell XML builders ──────────────────────────────────────────────────────
  function textTagXml(text) {
    const clean = sanitizeXmlText(text);
    const needsPreserve = clean !== clean.trim() || /[\r\n\t]/.test(clean) || /  /.test(clean);
    return needsPreserve
      ? `<t xml:space="preserve">${escapeXml(clean)}</t>`
      : `<t>${escapeXml(clean)}</t>`;
  }

  function makeCellXml(ref, value, styleId, opts) {
    const sAttr = styleId !== undefined && styleId !== null ? ` s="${styleId}"` : "";
    if (opts && opts.richRuns) {
      const runsXml = opts.richRuns
        .map(function (run) {
          const bXml = run.bold ? '<b val="1"/>' : "";
          const cXml = run.color ? `<color rgb="${run.color}"/>` : "";
          return `<r><rPr>${bXml}${cXml}</rPr>${textTagXml(run.text)}</r>`;
        })
        .join("");
      return `<c r="${ref}"${sAttr} t="inlineStr"><is>${runsXml}</is></c>`;
    }

    if (opts && opts.formula !== undefined) {
      const fText = escapeXml(sanitizeXmlText(opts.formula));
      const cached = opts.cachedValue;
      if (cached === undefined || cached === null) {
        return `<c r="${ref}"${sAttr}><f>${fText}</f></c>`;
      }
      if (typeof cached === "string") {
        return `<c r="${ref}"${sAttr} t="str"><f>${fText}</f><v>${escapeXml(sanitizeXmlText(cached))}</v></c>`;
      }
      if (typeof cached === "boolean") {
        return `<c r="${ref}"${sAttr} t="b"><f>${fText}</f><v>${cached ? "1" : "0"}</v></c>`;
      }
      return `<c r="${ref}"${sAttr}><f>${fText}</f><v>${cached}</v></c>`;
    }

    if (value === null || value === undefined || value === "") {
      return styleId !== undefined && styleId !== null ? `<c r="${ref}"${sAttr}/>` : "";
    }

    if (typeof value === "boolean") {
      return `<c r="${ref}"${sAttr} t="b"><v>${value ? "1" : "0"}</v></c>`;
    }

    if (typeof value === "number" && Number.isFinite(value)) {
      return `<c r="${ref}"${sAttr}><v>${value}</v></c>`;
    }

    return `<c r="${ref}"${sAttr} t="inlineStr"><is>${textTagXml(value)}</is></c>`;
  }

  function buildWorksheetXml({ dimension, colWidths, rowsXml, autoFilterRef, freezeTopRow }) {
    const colsXml = colWidths && colWidths.length
      ? "<cols>" +
        colWidths
          .map(function (w, i) {
            return `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`;
          })
          .join("") +
        "</cols>"
      : "";

    const viewXml = freezeTopRow
      ? '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A1" sqref="A1"/></sheetView></sheetViews>'
      : '<sheetViews><sheetView workbookViewId="0"/></sheetViews>';

    const filterXml = autoFilterRef ? `<autoFilter ref="${escapeXml(autoFilterRef)}"/>` : "";

    return (
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<sheetPr><outlinePr summaryBelow="1" summaryRight="1"/><pageSetUpPr/></sheetPr>' +
      `<dimension ref="${escapeXml(dimension)}"/>` +
      viewXml +
      '<sheetFormatPr baseColWidth="8" defaultRowHeight="15"/>' +
      colsXml +
      `<sheetData>${rowsXml.join("")}</sheetData>` +
      filterXml +
      "</worksheet>"
    );
  }

  // ── Package updater: add/replace worksheets safely ─────────────────────────
  function updateWorkbookPackage(wbXml, relsXml, contentTypesXml, existingSheets, newSheetsSpec) {
    // Track existing worksheet paths, sheetIds, rIds
    const usedPaths = new Set(existingSheets.map((s) => s.path).filter(Boolean));
    let maxSheetId = existingSheets.reduce((acc, s) => Math.max(acc, s.sheetId || 0), 0);
    let maxSheetNum = 0;
    for (const p of usedPaths) {
      const m = /worksheets\/sheet(\d+)\.xml$/i.exec(p);
      if (m) maxSheetNum = Math.max(maxSheetNum, parseInt(m[1], 10));
    }

    let maxRid = 0;
    const ridRe = /\bId="rId(\d+)"/g;
    let rm;
    while ((rm = ridRe.exec(relsXml)) !== null) {
      maxRid = Math.max(maxRid, parseInt(rm[1], 10));
    }

    // Build final sheet list while preserving exact order for untouched/replaced sheets
    const replacements = new Map();
    const additions = [];
    for (const spec of newSheetsSpec) {
      const existing = existingSheets.find(
        (s) => s.name.trim().toLowerCase() === spec.name.trim().toLowerCase()
      );
      if (existing) {
        replacements.set(existing.name, spec);
      } else {
        additions.push(spec);
      }
    }

    const updatedFiles = new Map();
    let newWbXml = wbXml;
    let newRelsXml = relsXml;
    let newCtXml = contentTypesXml;

    const finalSheetOrder = [];
    const filterDefs = [];

    // 1) Process existing sheets (preserve or replace in-place)
    for (const s of existingSheets) {
      if (replacements.has(s.name)) {
        const spec = replacements.get(s.name);
        const targetPath = s.path || `xl/worksheets/sheet${++maxSheetNum}.xml`;
        updatedFiles.set(targetPath, spec.xml);
        const idx = finalSheetOrder.length;
        finalSheetOrder.push({ name: spec.name, idx });
        if (spec.autoFilterDef) {
          filterDefs.push({ localSheetId: idx, ref: spec.autoFilterDef });
        }
        // Update sheet name case in workbook.xml if it differed slightly
        if (s.name !== spec.name && s.rid) {
          const escOld = s.name.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
          newWbXml = newWbXml.replace(
            new RegExp(`(<sheet\\b[^>]*name=")${escOld}("[^>]*r:id="${s.rid}")`),
            `$1${escapeXml(spec.name)}$2`
          );
        }
      } else {
        finalSheetOrder.push({ name: s.name, idx: finalSheetOrder.length });
      }
    }

    // 2) Append brand-new sheets
    const addedSheetTags = [];
    const addedRelTags = [];
    const addedCtTags = [];

    for (const spec of additions) {
      maxSheetId += 1;
      maxSheetNum += 1;
      maxRid += 1;
      let targetPath = `xl/worksheets/sheet${maxSheetNum}.xml`;
      while (usedPaths.has(targetPath)) {
        maxSheetNum += 1;
        targetPath = `xl/worksheets/sheet${maxSheetNum}.xml`;
      }
      usedPaths.add(targetPath);

      const rid = `rId${maxRid}`;
      updatedFiles.set(targetPath, spec.xml);

      const idx = finalSheetOrder.length;
      finalSheetOrder.push({ name: spec.name, idx });
      if (spec.autoFilterDef) {
        filterDefs.push({ localSheetId: idx, ref: spec.autoFilterDef });
      }

      addedSheetTags.push(
        `<sheet name="${escapeXml(spec.name)}" sheetId="${maxSheetId}" r:id="${rid}"/>`
      );
      addedRelTags.push(
        `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="/${targetPath}"/>`
      );
      addedCtTags.push(
        `<Override PartName="/${targetPath}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      );
    }

    if (addedSheetTags.length > 0) {
      newWbXml = newWbXml.replace("</sheets>", addedSheetTags.join("") + "</sheets>");
    }
    if (addedRelTags.length > 0) {
      newRelsXml = newRelsXml.replace("</Relationships>", addedRelTags.join("") + "</Relationships>");
    }
    if (addedCtTags.length > 0) {
      newCtXml = newCtXml.replace("</Types>", addedCtTags.join("") + "</Types>");
    }

    // 3) Ensure fullCalcOnLoad="1" and calcMode="auto" on <calcPr>
    const calcPrTag = '<calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="1"/>';
    if (/<calcPr\b[^>]*\/>/.test(newWbXml)) {
      newWbXml = newWbXml.replace(/<calcPr\b[^>]*\/>/, calcPrTag);
    } else if (/<calcPr\b[\s\S]*?<\/calcPr>/.test(newWbXml)) {
      newWbXml = newWbXml.replace(/<calcPr\b[\s\S]*?<\/calcPr>/, calcPrTag);
    } else {
      newWbXml = newWbXml.replace("</workbook>", calcPrTag + "</workbook>");
    }

    // 4) Add/update _xlnm._FilterDatabase definedNames for replaced/added sheets
    if (filterDefs.length > 0) {
      const replacedIds = new Set(filterDefs.map((f) => String(f.localSheetId)));
      const newDefsXml = filterDefs
        .map(
          (f) =>
            `<definedName name="_xlnm._FilterDatabase" localSheetId="${f.localSheetId}" hidden="1">${escapeXml(f.ref)}</definedName>`
        )
        .join("");

      const dnMatch = /<definedNames\b[^>]*>([\s\S]*?)<\/definedNames>/.exec(newWbXml);
      if (dnMatch) {
        let body = dnMatch[1];
        // Drop old _FilterDatabase for the same localSheetId
        body = body.replace(/<definedName\b([^>]*)>[\s\S]*?<\/definedName>/g, function (full, attrs) {
          const name = getAttr(attrs, "name");
          const lid = getAttr(attrs, "localSheetId");
          if (name === "_xlnm._FilterDatabase" && lid !== null && replacedIds.has(lid)) {
            return "";
          }
          return full;
        });
        newWbXml = newWbXml.replace(dnMatch[0], `<definedNames>${body}${newDefsXml}</definedNames>`);
      } else {
        const calcPos = newWbXml.indexOf("<calcPr");
        const block = `<definedNames>${newDefsXml}</definedNames>`;
        if (calcPos !== -1) {
          newWbXml = newWbXml.slice(0, calcPos) + block + newWbXml.slice(calcPos);
        } else {
          newWbXml = newWbXml.replace("</workbook>", block + "</workbook>");
        }
      }
    }

    // Ensure r namespace exists on <workbook>
    if (!/xmlns:r=/.test(newWbXml)) {
      newWbXml = newWbXml.replace(
        "<workbook ",
        '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      );
    }

    return { newWbXml, newRelsXml, newCtXml, updatedFiles };
  }

  return {
    escapeXml,
    unescapeXml,
    colLettersToIndex,
    indexToColLetters,
    readWorkbookMeta,
    readSharedStrings,
    parseSheetRows,
    ensureStyles,
    makeCellXml,
    buildWorksheetXml,
    updateWorkbookPackage,
  };
});
