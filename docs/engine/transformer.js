/* global module, require */
(function (root, factory) {
  "use strict";
  if (typeof module !== "undefined" && module.exports) {
    module.exports = factory(
      require("./normalizer.js"),
      require("./ooxml.js")
    );
  } else {
    root.SAPTransformer = factory(root.SAPNormalizer, root.SAPOoxml);
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function (norm, ooxml) {
  "use strict";

  const R1_SHEET = "Object OSS note combination";
  const R2_SHEET = "Main Object list per type";
  const R3_SHEET = "Numbers for PPT";

  const R1_REQUIRED = [
    "SAP Note Number",
    "Object Name",
    "Object Type",
    "Functional Assessment",
    "Automated",
  ];
  const R2_REQUIRED = ["Object Name", "Object Type", "Functional Assessment"];
  const R3_ATC_REQUIRED = ["Object Name", "Object Type", "Functional Assessment"];
  const R3_OSS_REQUIRED = [
    "OSS Note Number",
    "No of Issues",
    "Scope",
    "SST Action",
    "Issue Type",
  ];

  const ATC_ALIASES = {
    "Functional Assessment": ["Functional Assessment", "Functional Assesment"],
  };

  const R2_GROUPS = [
    ["PROG", new Set(["PROG", "MODP", "SUBP"])],
    ["FUGR", new Set(["FUGR", "FUGS", "FUGX"])],
    ["CLAS", new Set(["CLAS", "INTF"])],
  ];

  const AFLE_ALIASES = ["Amount Field Length Extension (AFLE)", "Amount Length Field Extension"];
  const SFLE_ALIASES = ["Segment field length extension (SFLE)", "Segment field length extension"];
  const AUTO_ALIASES = ["Automatic", "Automatic + Manual", "Automatic+Manual", "Automated", "Automated+Manual"];
  const SEMI_ALIASES = ["Semi-Automatic", "Semi Automated"];
  const MANUAL_ALIASES = ["Manual"];
  const OBJ_LIST_ALIASES = ["Object List Number Field Length Extension", "Object List Number Field Extension"];

  function findSheet(sheets, targetName) {
    const key = targetName.trim().toLowerCase();
    return sheets.find((s) => s.name.trim().toLowerCase() === key) || null;
  }

  function isEmptyRow(cells) {
    if (!cells) return true;
    for (let i = 0; i < cells.length; i++) {
      if (!norm.isBlankValue(cells[i])) return false;
    }
    return true;
  }

  function resolveRequiredColumns(headers, requiredCols, aliasesMap) {
    const byNorm = new Map();
    for (let i = 0; i < headers.length; i++) {
      const h = norm.normalizeHeader(headers[i]).toLowerCase();
      if (!h) continue;
      if (!byNorm.has(h)) byNorm.set(h, []);
      byNorm.get(h).push(i);
    }

    const colMap = new Map();
    const missing = [];
    const duplicates = [];

    for (const canonical of requiredCols) {
      const candidates = (aliasesMap && aliasesMap[canonical]) || [canonical];
      let foundMatches = [];
      for (const cand of candidates) {
        const key = cand.trim().toLowerCase();
        if (byNorm.has(key)) {
          foundMatches = foundMatches.concat(byNorm.get(key));
        }
      }
      if (foundMatches.length === 0) {
        missing.push(canonical);
      } else if (foundMatches.length > 1) {
        duplicates.push(canonical);
      } else {
        colMap.set(canonical, foundMatches[0]);
      }
    }

    return { colMap, missing, duplicates };
  }

  function extractTable(parsedRows) {
    let headerIdx = -1;
    for (let i = 0; i < parsedRows.length; i++) {
      if (!isEmptyRow(parsedRows[i].cells)) {
        headerIdx = i;
        break;
      }
    }
    if (headerIdx === -1) {
      return { headers: [], dataRows: [], lastExcelRow: 2 };
    }
    const headers = parsedRows[headerIdx].cells.map((v) => norm.normalizeHeader(v));
    const dataRows = [];
    let lastExcelRow = 1;
    for (let i = headerIdx + 1; i < parsedRows.length; i++) {
      if (isEmptyRow(parsedRows[i].cells)) continue;
      dataRows.push(parsedRows[i].cells);
      lastExcelRow = parsedRows[i].rowNum;
    }
    return { headers, dataRows, lastExcelRow: Math.max(lastExcelRow, 2) };
  }

  function buildOutputFilename(originalFilename) {
    const clean = String(originalFilename || "workbook.xlsx").replace(/[\\/:*?"<>|]/g, "_");
    const stem = clean.toLowerCase().endsWith(".xlsx") ? clean.slice(0, -5) : clean;
    return `${stem || "workbook"}_updated.xlsx`;
  }

  function canonicalAssessment(val) {
    const normalized = norm.normalizeFixedWidth(val);
    if (normalized === null || normalized === undefined) return "";
    const low = String(normalized).trim().toLowerCase();
    if (low === "technical") return "Technical";
    if (low === "functional") return "Functional";
    return "";
  }

  function makeTupleKey(parts) {
    // Collision-safe serialization using JSON array encoding
    return JSON.stringify(parts);
  }

  function toNumber(value) {
    const n = norm.normalizeFixedWidth(value);
    if (n === null || n === undefined || typeof n === "boolean") return 0;
    return typeof n === "number" && Number.isFinite(n) ? n : 0;
  }

  function cleanNum(val) {
    return Number.isInteger(val) ? val : Math.round(val * 100) / 100;
  }

  function pctValue(num, den) {
    if (den === 0 || num === 0) return 0;
    const pct = (num / den) * 100;
    if (pct < 1) return "<1";
    return Math.round(pct);
  }

  function pctFormula(numRef, denRef) {
    return `IF(${denRef}=0,0,IF(${numRef}=0,0,IF(${numRef}/${denRef}*100<1,"<1",ROUND(${numRef}/${denRef}*100,0))))`;
  }

  function escapeExcelStr(value) {
    return String(value).replace(/"/g, '""');
  }

  function activeTerms(presentLabelsMap, aliases) {
    const matched = [];
    const seen = new Set();
    for (const alias of aliases) {
      const cf = alias.toLowerCase();
      if (presentLabelsMap.has(cf) && !seen.has(cf)) {
        matched.push(presentLabelsMap.get(cf));
        seen.add(cf);
      }
    }
    return matched.length > 0 ? matched : [aliases[0]];
  }

  function sumifFormula(critCol, sumCol, lastRow, sheetName, terms) {
    const sheetRef = `'${sheetName.replace(/'/g, "''")}'`;
    const critRange = `${sheetRef}!$${critCol}$2:$${critCol}$${lastRow}`;
    const sumRange = `${sheetRef}!$${sumCol}$2:$${sumCol}$${lastRow}`;
    return terms
      .map((t) => `SUMIF(${critRange},"${escapeExcelStr(t)}",${sumRange})`)
      .join("+");
  }

  function sumAliases(bucket, aliases) {
    let total = 0;
    const seen = new Set();
    for (const alias of aliases) {
      const cf = alias.toLowerCase();
      if (!seen.has(cf)) {
        total += bucket.get(cf) || 0;
        seen.add(cf);
      }
    }
    return total;
  }

  function calcColWidth(header, rows, colIdx, minW, maxW) {
    let maxLen = String(header).length;
    for (let i = 0; i < rows.length; i++) {
      const v = rows[i][colIdx];
      if (v !== null && v !== undefined) {
        const l = String(v).length;
        if (l > maxLen) maxLen = l;
      }
    }
    return Math.min(Math.max(maxLen + 3, minW || 12), maxW || 48);
  }

  // ── Inspect readiness without mutating anything ────────────────────────────
  function checkReadiness(sheets, atcTable, ossTable) {
    const errors = [];
    const warnings = [];
    const existingTargets = [];
    const sheetNames = sheets.map((s) => s.name);

    const atcSheet = findSheet(sheets, "ATC");
    const ossSheet = findSheet(sheets, "Unique OSS Notes");

    if (!atcSheet) {
      errors.push(
        `Required source sheet 'ATC' was not found. Available sheets: ${
          sheetNames.map((n) => `'${n}'`).join(", ") || "(none)"
        }.`
      );
    } else if (atcTable) {
      const { missing, duplicates } = resolveRequiredColumns(atcTable.headers, R1_REQUIRED, ATC_ALIASES);
      if (missing.length) {
        errors.push(`Sheet '${atcSheet.name}' is missing required column(s): ${missing.map((c) => `'${c}'`).join(", ")}.`);
      }
      if (duplicates.length) {
        errors.push(`Sheet '${atcSheet.name}' has duplicate required column header(s): ${duplicates.map((c) => `'${c}'`).join(", ")}.`);
      }
    }

    if (!ossSheet) {
      errors.push(
        `Required source sheet 'Unique OSS Notes' was not found for 'Numbers for PPT'. Available sheets: ${
          sheetNames.map((n) => `'${n}'`).join(", ") || "(none)"
        }.`
      );
    } else if (ossTable) {
      const { missing, duplicates } = resolveRequiredColumns(ossTable.headers, R3_OSS_REQUIRED);
      if (missing.length) {
        errors.push(`Sheet '${ossSheet.name}' is missing required column(s): ${missing.map((c) => `'${c}'`).join(", ")}.`);
      }
      if (duplicates.length) {
        errors.push(`Sheet '${ossSheet.name}' has duplicate required column header(s): ${duplicates.map((c) => `'${c}'`).join(", ")}.`);
      }
    }

    for (const target of [R1_SHEET, R2_SHEET, R3_SHEET]) {
      if (findSheet(sheets, target)) {
        existingTargets.push(target);
      }
    }
    if (existingTargets.length > 0) {
      warnings.push(`Existing sheet(s) detected: ${existingTargets.map((n) => `'${n}'`).join(", ")}.`);
    }

    return {
      ready: errors.length === 0,
      errors,
      warnings,
      targetSheetExists: existingTargets.length > 0,
      existingTargetSheets: existingTargets,
    };
  }

  // ── Requirement 1: Object OSS note combination ─────────────────────────────
  function buildR1Sheet(atcTable, styleIds) {
    const { colMap } = resolveRequiredColumns(atcTable.headers, R1_REQUIRED, ATC_ALIASES);
    const noteIdx = colMap.get("SAP Note Number");
    const nameIdx = colMap.get("Object Name");
    const typeIdx = colMap.get("Object Type");
    const faIdx = colMap.get("Functional Assessment");
    const autoIdx = colMap.get("Automated");

    const filtered = [];
    for (let i = 0; i < atcTable.dataRows.length; i++) {
      const row = atcTable.dataRows[i];
      const faCanon = canonicalAssessment(row[faIdx]);
      if (!faCanon) continue;

      filtered.push({
        origIdx: i,
        values: [
          norm.normalizeFixedWidth(row[noteIdx]),
          norm.normalizeFixedWidth(row[nameIdx]),
          norm.normalizeFixedWidth(row[typeIdx]),
          faCanon,
          norm.normalizeFixedWidth(row[autoIdx]),
        ],
      });
    }

    // Stable ascending sort: SAP Note Number (numeric-aware), then Object Name (A->Z)
    filtered.sort(function (a, b) {
      const nc = norm.compareNoteKeys(
        norm.sortKeyNoteNumber(a.values[0]),
        norm.sortKeyNoteNumber(b.values[0])
      );
      if (nc !== 0) return nc;
      const tc = norm.compareTextKeys(
        norm.sortKeyText(a.values[1]),
        norm.sortKeyText(b.values[1])
      );
      if (tc !== 0) return tc;
      return a.origIdx - b.origIdx;
    });

    // Collision-safe 4-tuple counting & deduplication (keeping first sorted row)
    const counts = new Map();
    const firstRow = new Map();
    const autoVariants = new Map();
    const uniqueOrder = [];

    for (const item of filtered) {
      const v = item.values;
      const key = makeTupleKey([
        norm.canonicalKeyPart(v[0]),
        norm.canonicalKeyPart(v[1]),
        norm.canonicalKeyPart(v[2]),
        norm.canonicalKeyPart(v[3]),
      ]);
      if (!counts.has(key)) {
        counts.set(key, 1);
        firstRow.set(key, v);
        autoVariants.set(key, new Set([norm.canonicalKeyPart(v[4])]));
        uniqueOrder.push(key);
      } else {
        counts.set(key, counts.get(key) + 1);
        autoVariants.get(key).add(norm.canonicalKeyPart(v[4]));
      }
    }

    const warnings = [];
    if (filtered.length === 0) {
      warnings.push("Zero rows matched Functional Assessment = 'Technical' or 'Functional' for 'Object OSS note combination'.");
    }
    const conflicts = [];
    for (const key of uniqueOrder) {
      if (autoVariants.get(key).size > 1) {
        const v = firstRow.get(key);
        conflicts.push(`(${v[0]}, ${v[1]})`);
      }
    }
    if (conflicts.length > 0) {
      const sample = conflicts.slice(0, 5).join(", ");
      const suffix = conflicts.length > 5 ? ` (+${conflicts.length - 5} more)` : "";
      warnings.push(
        `${conflicts.length} duplicate combination key(s) had conflicting 'Automated' values; kept the first sorted value: ${sample}${suffix}.`
      );
    }

    const outHeaders = [
      "SAP Note Number",
      "Object Name",
      "Object Type",
      "Functional Assessment",
      "Automated",
      "Occurrences",
    ];
    const outRows = uniqueOrder.map((key) => [...firstRow.get(key), counts.get(key)]);

    const rowsXml = [];
    const headerCells = outHeaders
      .map((h, ci) =>
        ooxml.makeCellXml(
          `${ooxml.indexToColLetters(ci)}1`,
          h,
          ci === 5 ? styleIds.headerRight : styleIds.headerLeft
        )
      )
      .join("");
    rowsXml.push(`<row r="1" ht="22" customHeight="1">${headerCells}</row>`);

    for (let ri = 0; ri < outRows.length; ri++) {
      const rNum = ri + 2;
      const r = outRows[ri];
      const cXml = r
        .map((val, ci) =>
          ooxml.makeCellXml(
            `${ooxml.indexToColLetters(ci)}${rNum}`,
            val,
            ci === 5 ? styleIds.right : undefined
          )
        )
        .join("");
      rowsXml.push(`<row r="${rNum}">${cXml}</row>`);
    }

    const lastRow = Math.max(outRows.length + 1, 1);
    const dim = `A1:F${lastRow}`;
    const colWidths = outHeaders.map((h, ci) => calcColWidth(h, outRows, ci, 14, 48));

    return {
      name: R1_SHEET,
      rowCount: outRows.length,
      warnings,
      autoFilterDef: `'${R1_SHEET}'!$A$1:$F$${lastRow}`,
      xml: ooxml.buildWorksheetXml({
        dimension: dim,
        colWidths,
        rowsXml,
        autoFilterRef: dim,
        freezeTopRow: true,
      }),
    };
  }

  // ── Requirement 2: Main Object list per type ───────────────────────────────
  function buildR2Sheet(atcTable, styleIds) {
    const { colMap } = resolveRequiredColumns(atcTable.headers, R2_REQUIRED, ATC_ALIASES);
    const nameIdx = colMap.get("Object Name");
    const typeIdx = colMap.get("Object Type");
    const faIdx = colMap.get("Functional Assessment");

    const seen = new Set();
    const deduped = [];
    for (let i = 0; i < atcTable.dataRows.length; i++) {
      const row = atcTable.dataRows[i];
      const faCanon = canonicalAssessment(row[faIdx]);
      if (!faCanon) continue;
      const nName = norm.normalizeFixedWidth(row[nameIdx]);
      const nType = norm.normalizeFixedWidth(row[typeIdx]);
      const key = makeTupleKey([
        norm.canonicalKeyPart(nName),
        norm.canonicalKeyPart(nType),
        faCanon.toLowerCase(),
      ]);
      if (!seen.has(key)) {
        seen.add(key);
        deduped.push({ objType: nType === null ? "" : String(nType).trim().toUpperCase(), fa: faCanon });
      }
    }

    const warnings = [];
    if (deduped.length === 0) {
      warnings.push("Zero rows matched Functional Assessment = 'Technical' or 'Functional' for 'Main Object list per type'.");
    }

    const allMapped = new Set();
    for (const [, members] of R2_GROUPS) {
      for (const m of members) allMapped.add(m);
    }
    const unmapped = new Set();
    for (const item of deduped) {
      if (item.objType && !allMapped.has(item.objType)) {
        unmapped.add(item.objType);
      }
    }
    if (unmapped.size > 0) {
      warnings.push(
        `Ignored unmapped Object Type(s) outside PROG/FUGR/CLAS: ${Array.from(unmapped).sort().join(", ")}.`
      );
    }

    const outHeaders = ["Object Type", "Technical Impact", "Functional Impact"];
    const outRows = R2_GROUPS.map(function ([groupName, members]) {
      let tech = 0;
      let func = 0;
      for (const item of deduped) {
        if (members.has(item.objType)) {
          if (item.fa === "Technical") tech += 1;
          else if (item.fa === "Functional") func += 1;
        }
      }
      return [groupName, tech, func];
    });

    const rowsXml = [];
    rowsXml.push(
      '<row r="1" ht="22" customHeight="1">' +
        ooxml.makeCellXml("A1", outHeaders[0], styleIds.headerLeft) +
        ooxml.makeCellXml("B1", outHeaders[1], styleIds.headerRight) +
        ooxml.makeCellXml("C1", outHeaders[2], styleIds.headerRight) +
        "</row>"
    );
    for (let i = 0; i < outRows.length; i++) {
      const rNum = i + 2;
      rowsXml.push(
        `<row r="${rNum}">` +
          ooxml.makeCellXml(`A${rNum}`, outRows[i][0], styleIds.boldLeft) +
          ooxml.makeCellXml(`B${rNum}`, outRows[i][1], styleIds.right) +
          ooxml.makeCellXml(`C${rNum}`, outRows[i][2], styleIds.right) +
          "</row>"
      );
    }

    return {
      name: R2_SHEET,
      rowCount: outRows.length,
      warnings,
      autoFilterDef: `'${R2_SHEET}'!$A$1:$C$4`,
      xml: ooxml.buildWorksheetXml({
        dimension: "A1:C4",
        colWidths: [16, 20, 20],
        rowsXml,
        autoFilterRef: "A1:C4",
        freezeTopRow: true,
      }),
    };
  }

  // ── Requirement 3: Numbers for PPT ─────────────────────────────────────────
  function buildR3Sheet(atcName, atcTable, ossName, ossTable, styleIds) {
    const atcMap = resolveRequiredColumns(atcTable.headers, R3_ATC_REQUIRED, ATC_ALIASES).colMap;
    const ossMap = resolveRequiredColumns(ossTable.headers, R3_OSS_REQUIRED).colMap;

    const objNameIdx = atcMap.get("Object Name");
    const objTypeIdx = atcMap.get("Object Type");
    const faIdx = atcMap.get("Functional Assessment");

    let atcIssueCount = 0;
    const uniqueS4h = new Set();
    const uniqueFunc = new Set();
    const uniqueTech = new Set();

    for (let i = 0; i < atcTable.dataRows.length; i++) {
      const row = atcTable.dataRows[i];
      const normName = norm.normalizeFixedWidth(row[objNameIdx]);
      if (normName !== null && normName !== undefined) {
        atcIssueCount += 1;
      }
      const faCanon = canonicalAssessment(row[faIdx]);
      if (!faCanon) continue;
      const pairKey = makeTupleKey([
        norm.canonicalKeyPart(normName),
        norm.canonicalKeyPart(norm.normalizeFixedWidth(row[objTypeIdx])),
      ]);
      uniqueS4h.add(pairKey);
      if (faCanon === "Functional") uniqueFunc.add(pairKey);
      else if (faCanon === "Technical") uniqueTech.add(pairKey);
    }

    const noteIdx = ossMap.get("OSS Note Number");
    const cntIdx = ossMap.get("No of Issues");
    const scopeIdx = ossMap.get("Scope");
    const sstIdx = ossMap.get("SST Action");
    const itypeIdx = ossMap.get("Issue Type");

    const uniqueNotes = new Set();
    let totalOssIssues = 0;
    const scopeSums = new Map();
    const sstSums = new Map();
    const itypeSums = new Map();
    const sstLabels = new Map();
    const itypeLabels = new Map();

    for (let i = 0; i < ossTable.dataRows.length; i++) {
      const row = ossTable.dataRows[i];
      const normNote = norm.normalizeFixedWidth(row[noteIdx]);
      if (normNote !== null && normNote !== undefined) {
        uniqueNotes.add(norm.canonicalKeyPart(normNote));
      }

      const cnt = toNumber(row[cntIdx]);
      totalOssIssues += cnt;

      const scopeVal = norm.normalizeFixedWidth(row[scopeIdx]);
      const scopeCf = scopeVal === null || scopeVal === undefined ? "" : String(scopeVal).trim().toLowerCase();
      scopeSums.set(scopeCf, (scopeSums.get(scopeCf) || 0) + cnt);

      const sstVal = norm.normalizeFixedWidth(row[sstIdx]);
      if (sstVal !== null && sstVal !== undefined) {
        const s = String(sstVal).trim();
        const cf = s.toLowerCase();
        if (!sstLabels.has(cf)) sstLabels.set(cf, s);
        sstSums.set(cf, (sstSums.get(cf) || 0) + cnt);
      }

      const itypeVal = norm.normalizeFixedWidth(row[itypeIdx]);
      if (itypeVal !== null && itypeVal !== undefined) {
        const s = String(itypeVal).trim();
        const cf = s.toLowerCase();
        if (!itypeLabels.has(cf)) itypeLabels.set(cf, s);
        itypeSums.set(cf, (itypeSums.get(cf) || 0) + cnt);
      }
    }

    const b2 = atcIssueCount;
    const b6 = totalOssIssues;
    const b3 = b2 - b6;
    const b5 = uniqueNotes.size;
    const b7 = scopeSums.get("na") || 0;
    const b8 = b6 - b7;
    const b9 = scopeSums.get("functional") || 0;
    const b10 = itypeSums.get("matnr") || 0;
    const b11 = sumAliases(itypeSums, AFLE_ALIASES);
    const b12 = itypeSums.get("data model changes") || 0;
    const b13 = itypeSums.get("obsolete") || 0;
    const b14 = sumAliases(itypeSums, OBJ_LIST_ALIASES);
    const b15 = sumAliases(itypeSums, SFLE_ALIASES);
    const b16 = sumAliases(sstSums, AUTO_ALIASES);
    const b17 = sumAliases(sstSums, SEMI_ALIASES);
    const b18 = sumAliases(sstSums, MANUAL_ALIASES);
    const b19 = b9;
    const f14 = b16 + b17 + b18;

    const atcObjCol = ooxml.indexToColLetters(objNameIdx);
    const ossNoteCol = ooxml.indexToColLetters(noteIdx);
    const ossCntCol = ooxml.indexToColLetters(cntIdx);
    const ossScopeCol = ooxml.indexToColLetters(scopeIdx);
    const ossSstCol = ooxml.indexToColLetters(sstIdx);
    const ossItypeCol = ooxml.indexToColLetters(itypeIdx);
    const atcLastRow = atcTable.lastExcelRow;
    const ossLastRow = ossTable.lastExcelRow;

    const afleTerms = activeTerms(itypeLabels, AFLE_ALIASES);
    const sfleTerms = activeTerms(itypeLabels, SFLE_ALIASES);
    const objlistTerms = activeTerms(itypeLabels, OBJ_LIST_ALIASES);
    const autoTerms = activeTerms(sstLabels, AUTO_ALIASES);
    const semiTerms = activeTerms(sstLabels, SEMI_ALIASES);
    const manualTerms = activeTerms(sstLabels, MANUAL_ALIASES);

    const ossRef = `'${ossName.replace(/'/g, "''")}'`;
    const atcRef = `'${atcName.replace(/'/g, "''")}'`;
    const ossNoteRange = `${ossRef}!$${ossNoteCol}$2:$${ossNoteCol}$${ossLastRow}`;

    const leftByRow = new Map([
      [2, { label: "Total number of Code Inspector Issues", f: `COUNTA(${atcRef}!$${atcObjCol}$2:$${atcObjCol}$${atcLastRow})`, cached: b2, note: "Total count of occurrences in ATC" }],
      [3, { label: "Total HCC/HPO Issues", f: "B2-B6", cached: cleanNum(b3), note: "= Total number of Code Inspector Issues - Total Occurrences Impacted for OSS Notes" }],
      [5, { label: "Total Number of OSS Notes Analysed", f: `SUMPRODUCT((${ossNoteRange}<>"")/COUNTIF(${ossNoteRange},${ossNoteRange}&""))`, cached: b5, note: `Count of unique OSS Note Numbers in ${ossName}` }],
      [6, { label: "Total Occurrences Impacted for OSS Notes", richRuns: [
        { bold: true, color: "FF000000", text: "Total " },
        { bold: true, color: "FFC55A11", text: "Occurrences" },
        { bold: true, color: "FF000000", text: " Impacted for OSS Notes" },
      ], f: `SUM(${ossRef}!$${ossCntCol}$2:$${ossCntCol}$${ossLastRow})`, cached: cleanNum(b6), note: "B2-B3" }],
      [7, { label: "Issues Not Relevant (NA under Scope)", f: sumifFormula(ossScopeCol, ossCntCol, ossLastRow, ossName, ["NA"]), cached: cleanNum(b7), note: `where Scope = "NA" in ${ossName} Tab` }],
      [8, { label: "S/4HANA CI Relevant Issues", f: "B6-B7", cached: cleanNum(b8), note: "B6-B7", boldTotal: true }],
      [9, { label: "Issues with Functional Impact", f: sumifFormula(ossScopeCol, ossCntCol, ossLastRow, ossName, ["Functional"]), cached: cleanNum(b9), pctF: pctFormula("B9", "B8"), pctC: pctValue(b9, b8), note: `where Scope = "Functional" in ${ossName} Tab` }],
      [10, { label: "Issues for Field Extension MATNR", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, ["MATNR"]), cached: cleanNum(b10), pctF: pctFormula("B10", "B8"), pctC: pctValue(b10, b8), note: `where Issue Type = "MATNR" in ${ossName} Tab` }],
      [11, { label: "Issues for Amount Field Length Extension", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, afleTerms), cached: cleanNum(b11), pctF: pctFormula("B11", "B8"), pctC: pctValue(b11, b8), note: `where Issue Type = "${afleTerms[0]}" in ${ossName} Tab` }],
      [12, { label: "Issues with Data Model Changes", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, ["Data Model Changes"]), cached: cleanNum(b12), pctF: pctFormula("B12", "B8"), pctC: pctValue(b12, b8), note: `where Issue Type = "Data Model Changes" in ${ossName} Tab` }],
      [13, { label: "Issues with Obsolete SAP Components", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, ["Obsolete"]), cached: cleanNum(b13), pctF: pctFormula("B13", "B8"), pctC: pctValue(b13, b8), note: `where Issue Type = "Obsolete" in ${ossName} Tab` }],
      [14, { label: "Issues for Object List Number Field Extension", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, objlistTerms), cached: cleanNum(b14), pctF: pctFormula("B14", "B8"), pctC: pctValue(b14, b8), note: `where Issue Type = "${objlistTerms[0]}" in ${ossName} Tab` }],
      [15, { label: "Issues for Segment field length extension", f: sumifFormula(ossItypeCol, ossCntCol, ossLastRow, ossName, sfleTerms), cached: cleanNum(b15), pctF: pctFormula("B15", "B8"), pctC: pctValue(b15, b8), note: `where Issue Type = "${sfleTerms[0]}" in ${ossName} Tab` }],
      [16, { label: "Automated (Incl Automatic, and Automatic+Manual cases)", f: sumifFormula(ossSstCol, ossCntCol, ossLastRow, ossName, autoTerms), cached: cleanNum(b16), pctF: pctFormula("B16", "B8"), pctC: pctValue(b16, b8), note: `where SST Action = "${autoTerms.join(" / ")}" in ${ossName} Tab` }],
      [17, { label: "Semi-Automated (MATNR + AFLE + Object List Number related)", f: sumifFormula(ossSstCol, ossCntCol, ossLastRow, ossName, semiTerms), cached: cleanNum(b17), pctF: pctFormula("B17", "B8"), pctC: pctValue(b17, b8), note: `where SST Action = "${semiTerms[0]}" in ${ossName} Tab` }],
      [18, { label: "Manual Corrections", f: sumifFormula(ossSstCol, ossCntCol, ossLastRow, ossName, manualTerms), cached: cleanNum(b18), pctF: pctFormula("B18", "B8"), pctC: pctValue(b18, b8), note: `where SST Action = "${manualTerms[0]}" in ${ossName} Tab` }],
      [19, { label: "Functional", f: sumifFormula(ossScopeCol, ossCntCol, ossLastRow, ossName, ["Functional"]), cached: cleanNum(b19), pctF: pctFormula("B19", "B8"), pctC: pctValue(b19, b8), note: `where Scope = "Functional" in ${ossName} Tab` }],
    ]);

    const rightByRow = new Map([
      [6, { label: "Total Issues (S4H)", f: "B8", cached: cleanNum(b8), note: "= S4H relevant issues", bold: true }],
      [7, { label: "Total No of Unique Objs (S4H)", val: uniqueS4h.size, note: "Unique (Object Name, Object Type) in ATC for Technical/Functional" }],
      [8, { label: "Functional Impact Issues", section: true }],
      [9, { label: "Count", f: "B9", cached: cleanNum(b9), note: "= Functional issues count total" }],
      [10, { label: "Percentage", f: pctFormula("F9", "F6"), cached: pctValue(b9, b8), note: "=F9/F6*100" }],
      [11, { label: "No of Unique Objs", val: uniqueFunc.size, note: "Unique (Object Name, Object Type) in ATC for Functional" }],
      [13, { label: "Technical Impact Issues", section: true }],
      [14, { label: "Count", f: "B16+B17+B18", cached: cleanNum(f14), note: "=Automatic + Semi-Automatic + Manual issues count" }],
      [15, { label: "Percentage", f: pctFormula("F14", "F6"), cached: pctValue(f14, b8), note: "=F14/F6*100" }],
      [16, { label: "No of Unique Objs", val: uniqueTech.size, note: "Unique (Object Name, Object Type) in ATC for Technical" }],
    ]);

    const rowsXml = [];
    rowsXml.push(
      '<row r="1" ht="22" customHeight="1">' +
        ooxml.makeCellXml("A1", "", styleIds.headerLeft) +
        ooxml.makeCellXml("B1", "Count", styleIds.headerRight) +
        ooxml.makeCellXml("C1", "Percentage", styleIds.headerRight) +
        ooxml.makeCellXml("D1", "Formulae", styleIds.headerLeft) +
        ooxml.makeCellXml("E1", "", styleIds.headerLeft) +
        ooxml.makeCellXml("F1", "Count", styleIds.headerRight) +
        ooxml.makeCellXml("G1", "Formulae", styleIds.headerLeft) +
        "</row>"
    );

    for (let rNum = 2; rNum <= 19; rNum++) {
      const L = leftByRow.get(rNum);
      const R = rightByRow.get(rNum);
      if (!L && !R) continue;
      let cells = "";
      if (L) {
        if (L.richRuns) {
          cells += ooxml.makeCellXml(`A${rNum}`, null, styleIds.boldLeft, { richRuns: L.richRuns });
        } else {
          cells += ooxml.makeCellXml(`A${rNum}`, L.label, styleIds.boldLeft);
        }
        cells += ooxml.makeCellXml(
          `B${rNum}`,
          null,
          L.boldTotal ? styleIds.boldRightBorder : styleIds.right,
          { formula: L.f, cachedValue: L.cached }
        );
        if (L.pctF !== undefined) {
          cells += ooxml.makeCellXml(`C${rNum}`, null, styleIds.right, {
            formula: L.pctF,
            cachedValue: L.pctC,
          });
        }
        cells += ooxml.makeCellXml(`D${rNum}`, L.note, styleIds.italicLeft);
      }
      if (R) {
        if (R.section) {
          cells += ooxml.makeCellXml(`E${rNum}`, R.label, styleIds.sectionLeft);
          cells += ooxml.makeCellXml(`F${rNum}`, null, styleIds.sectionFill);
          cells += ooxml.makeCellXml(`G${rNum}`, null, styleIds.sectionFill);
        } else {
          cells += ooxml.makeCellXml(`E${rNum}`, R.label, styleIds.boldLeft);
          if (R.f !== undefined) {
            cells += ooxml.makeCellXml(
              `F${rNum}`,
              null,
              R.bold ? styleIds.boldRight : styleIds.right,
              { formula: R.f, cachedValue: R.cached }
            );
          } else {
            cells += ooxml.makeCellXml(`F${rNum}`, R.val, styleIds.right);
          }
          cells += ooxml.makeCellXml(`G${rNum}`, R.note, styleIds.italicLeft);
        }
      }
      rowsXml.push(`<row r="${rNum}">${cells}</row>`);
    }

    const warnings = [];
    if (b3 < 0) {
      warnings.push(
        `Total HCC/HPO Issues (B2 - B6) is negative (${cleanNum(b3)}): ATC has ${b2} rows while Unique OSS Notes sums to ${cleanNum(b6)}.`
      );
    }

    return {
      name: R3_SHEET,
      rowCount: 23,
      warnings,
      xml: ooxml.buildWorksheetXml({
        dimension: "A1:G19",
        colWidths: [58, 12, 13, 74, 32, 12, 56],
        rowsXml,
        freezeTopRow: true,
      }),
    };
  }

  // ── Public API: inspect & transform in one clean in-memory pass ────────────
  async function inspectWorkbook(JSZipLib, arrayBuffer, filename) {
    let zip;
    try {
      zip = await JSZipLib.loadAsync(arrayBuffer);
    } catch {
      throw new Error("Unable to read workbook. Ensure it is a valid, unencrypted .xlsx file.");
    }

    const meta = await ooxml.readWorkbookMeta(zip);
    const sharedStrings = await ooxml.readSharedStrings(zip);

    const atcSheet = findSheet(meta.sheets, "ATC");
    const ossSheet = findSheet(meta.sheets, "Unique OSS Notes");

    let atcTable = null;
    if (atcSheet && atcSheet.path && zip.file(atcSheet.path)) {
      const atcXml = await zip.file(atcSheet.path).async("string");
      atcTable = extractTable(ooxml.parseSheetRows(atcXml, sharedStrings));
    }

    let ossTable = null;
    if (ossSheet && ossSheet.path && zip.file(ossSheet.path)) {
      const ossXml = await zip.file(ossSheet.path).async("string");
      ossTable = extractTable(ooxml.parseSheetRows(ossXml, sharedStrings));
    }

    const readiness = checkReadiness(meta.sheets, atcTable, ossTable);

    return {
      zip,
      meta,
      filename,
      outputFilename: buildOutputFilename(filename),
      atcSheet,
      ossSheet,
      atcTable,
      ossTable,
      readiness,
    };
  }

  async function transformInspected(inspected, options) {
    const replaceExisting = Boolean(options && options.replaceExisting);
    if (!inspected.readiness.ready) {
      throw new Error(inspected.readiness.errors.join(" "));
    }
    if (inspected.readiness.targetSheetExists && !replaceExisting) {
      throw new Error(
        `Sheet(s) already exist: ${inspected.readiness.existingTargetSheets.join(", ")}. Confirm replacement to continue.`
      );
    }

    const zip = inspected.zip;
    const stylesFile = zip.file("xl/styles.xml");
    const contentTypesFile = zip.file("[Content_Types].xml");
    if (!stylesFile || !contentTypesFile) {
      throw new Error("Invalid .xlsx file: missing xl/styles.xml or [Content_Types].xml.");
    }

    const stylesXml = await stylesFile.async("string");
    const contentTypesXml = await contentTypesFile.async("string");

    const { stylesXml: newStylesXml, styleIds } = ooxml.ensureStyles(stylesXml);

    const r1 = buildR1Sheet(inspected.atcTable, styleIds);
    const r2 = buildR2Sheet(inspected.atcTable, styleIds);
    const r3 = buildR3Sheet(
      inspected.atcSheet.name,
      inspected.atcTable,
      inspected.ossSheet.name,
      inspected.ossTable,
      styleIds
    );

    const pkg = ooxml.updateWorkbookPackage(
      inspected.meta.wbXml,
      inspected.meta.relsXml,
      contentTypesXml,
      inspected.meta.sheets,
      [r1, r2, r3]
    );

    zip.file("xl/styles.xml", newStylesXml);
    zip.file("xl/workbook.xml", pkg.newWbXml);
    zip.file("xl/_rels/workbook.xml.rels", pkg.newRelsXml);
    zip.file("[Content_Types].xml", pkg.newCtXml);
    for (const [path, xml] of pkg.updatedFiles.entries()) {
      zip.file(path, xml);
    }

    const XLSX_MIME =
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
    const isNode = typeof process !== "undefined" && Boolean(process.versions && process.versions.node);
    const outType = isNode ? "nodebuffer" : "blob";
    const outputData = await zip.generateAsync({
      type: outType,
      mimeType: XLSX_MIME,
      compression: "DEFLATE",
      compressionOptions: { level: 6 },
    });

    return {
      outputFilename: inspected.outputFilename,
      outputData,
      sheetsCreated: [r1.name, r2.name, r3.name],
      counts: {
        r1Rows: r1.rowCount,
        r2Rows: r2.rowCount,
        r3Rows: r3.rowCount,
      },
      warnings: [...r1.warnings, ...r2.warnings, ...r3.warnings],
    };
  }

  return {
    inspectWorkbook,
    transformInspected,
    buildOutputFilename,
  };
});
