/* global module */
(function (root, factory) {
  "use strict";
  const api = factory();
  if (typeof module !== "undefined" && module.exports) {
    module.exports = api;
  } else {
    root.SAPNormalizer = api;
  }
})(typeof globalThis !== "undefined" ? globalThis : this, function () {
  "use strict";

  const NUMERIC_RE = /^([+-]?)(\d+)(?:\.(\d+))?$/;
  const MAX_SAFE_EXCEL_INT_DIGITS = 15;

  function normalizeHeader(value) {
    if (value === null || value === undefined) return "";
    return String(value).replace(/\u00a0/g, " ").trim();
  }

  function normalizeFixedWidth(value) {
    if (value === null || value === undefined || typeof value === "boolean") {
      return value === undefined ? null : value;
    }

    if (typeof value === "number") {
      if (!Number.isFinite(value)) return value;
      return Object.is(value, -0) ? 0 : value;
    }

    const text = String(value).replace(/\u00a0/g, " ").trim();
    if (text === "") return null;

    const match = NUMERIC_RE.exec(text);
    if (match) {
      const sign = match[1];
      const intPart = match[2];
      const fracPart = match[3];
      const strippedInt = intPart.replace(/^0+/, "") || "0";
      const strippedFrac = fracPart !== undefined ? fracPart.replace(/0+$/, "") : "";

      if (strippedInt === "0" && strippedFrac === "") {
        return 0;
      }

      const effectiveSign = sign === "-" ? "-" : "";
      if (strippedFrac === "") {
        if (strippedInt.length <= MAX_SAFE_EXCEL_INT_DIGITS) {
          return parseInt(`${effectiveSign}${strippedInt}`, 10);
        }
        return `${effectiveSign}${strippedInt}`;
      }

      const numericStr = `${effectiveSign}${strippedInt}.${strippedFrac}`;
      if (strippedInt.length + strippedFrac.length <= MAX_SAFE_EXCEL_INT_DIGITS) {
        return parseFloat(numericStr);
      }
      return numericStr;
    }

    return text;
  }

  function canonicalKeyPart(value) {
    if (value === null || value === undefined) return "";
    if (typeof value === "boolean") return value ? "true" : "false";
    return String(value).trim().toLowerCase();
  }

  function sortKeyNoteNumber(value) {
    if (value === null || value === undefined || value === "") {
      return [2, 0, ""];
    }
    if (typeof value === "boolean") {
      return [1, 0, String(value).toLowerCase()];
    }
    if (typeof value === "number") {
      return [0, value, ""];
    }
    const text = String(value).trim();
    const match = NUMERIC_RE.exec(text);
    if (match) {
      const sign = match[1] === "-" ? "-" : "";
      const num = parseFloat(`${sign}${match[2]}.${match[3] || "0"}`);
      if (Number.isFinite(num)) {
        return [0, num, text.toLowerCase()];
      }
    }
    return [1, 0, text.toLowerCase()];
  }

  function sortKeyText(value) {
    if (value === null || value === undefined || value === "") {
      return [1, ""];
    }
    return [0, String(value).trim().toLowerCase()];
  }

  function compareNoteKeys(a, b) {
    if (a[0] !== b[0]) return a[0] - b[0];
    if (a[1] !== b[1]) return a[1] < b[1] ? -1 : 1;
    if (a[2] !== b[2]) return a[2] < b[2] ? -1 : 1;
    return 0;
  }

  function compareTextKeys(a, b) {
    if (a[0] !== b[0]) return a[0] - b[0];
    if (a[1] !== b[1]) return a[1] < b[1] ? -1 : 1;
    return 0;
  }

  function isBlankValue(value) {
    if (value === null || value === undefined) return true;
    if (typeof value === "string") return value.replace(/\u00a0/g, " ").trim() === "";
    return false;
  }

  return {
    normalizeHeader,
    normalizeFixedWidth,
    canonicalKeyPart,
    sortKeyNoteNumber,
    sortKeyText,
    compareNoteKeys,
    compareTextKeys,
    isBlankValue,
  };
});
