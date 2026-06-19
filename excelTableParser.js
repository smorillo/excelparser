import * as XLSX from "xlsx";

/**
 * Convertit une plage Excel (onglet + range de titre + range de contenu) en
 * tableau, entièrement côté client, à partir d'un workbook déjà chargé par
 * SheetJS (XLSX.read(...)).
 *
 * Reproduit exactement les règles du backend Java :
 * - 1ère colonne du contenu non vide -> ligne normale, devient la "valeur de
 *   groupe courante".
 * - 1ère colonne vide + cellule dans une fusion verticale -> on prend la
 *   valeur de la cellule fusionnée (haut de la fusion).
 * - 1ère colonne vide + ligne dans un regroupement Excel natif (Données >
 *   Grouper, niveau de plan > 0) -> on reprend la dernière valeur de groupe.
 * - 1ère colonne vide sans fusion ni regroupement -> arrêt complet de la
 *   lecture (cette ligne et les suivantes sont ignorées).
 *
 * @param {XLSX.WorkBook} workbook
 * @param {{sheetName: string, headerRange: string, contentRange: string}} params
 * @returns {{headers: string[], rows: (string|null)[][]}}
 */
export function parseExcelTable(workbook, { sheetName, headerRange, contentRange }) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet) {
    throw new Error(`Onglet introuvable : "${sheetName}"`);
  }

  const headerAddr = decodeRangeOrThrow(headerRange, "titre");
  const contentAddr = decodeRangeOrThrow(contentRange, "contenu");

  return {
    headers: extractHeaders(sheet, headerAddr),
    rows: extractContent(sheet, contentAddr),
  };
}

function decodeRangeOrThrow(range, label) {
  try {
    return XLSX.utils.decode_range(String(range).trim());
  } catch (e) {
    throw new Error(`Plage de ${label} invalide : "${range}" (format attendu : "A1:E2")`);
  }
}

// ------------------------------------------------------------------
// Lecture de cellule / fusions / regroupements
// ------------------------------------------------------------------

function getCellValue(sheet, r, c) {
  const cell = sheet[XLSX.utils.encode_cell({ r, c })];
  if (!cell) return null;
  if (cell.w !== undefined && cell.w !== null) {
    const text = String(cell.w).trim();
    return text === "" ? null : text;
  }
  if (cell.v === undefined || cell.v === null) return null;
  const text = String(cell.v).trim();
  return text === "" ? null : text;
}

/** Renvoie {r, c} de la cellule haut-gauche de la fusion contenant (r, c), ou null. */
function findMerge(sheet, r, c, { onlyVertical = false } = {}) {
  const merges = sheet["!merges"] || [];
  for (const merge of merges) {
    const spansRows = merge.s.r !== merge.e.r;
    if (onlyVertical && !spansRows) continue;
    if (r >= merge.s.r && r <= merge.e.r && c >= merge.s.c && c <= merge.e.c) {
      return { r: merge.s.r, c: merge.s.c };
    }
  }
  return null;
}

/** Valeur d'une cellule en repli sur la fusion (toutes orientations) si la cellule est vide. */
function getMergeAwareValue(sheet, r, c) {
  const direct = getCellValue(sheet, r, c);
  if (direct) return direct;
  const merge = findMerge(sheet, r, c);
  return merge ? getCellValue(sheet, merge.r, merge.c) : direct;
}

/** True si la ligne appartient à un regroupement Excel natif (niveau de plan > 0). */
function isOutlineGroupedRow(sheet, r) {
  const rows = sheet["!rows"];
  return Boolean(rows && rows[r] && rows[r].level > 0);
}

// ------------------------------------------------------------------
// En-têtes
// ------------------------------------------------------------------

function extractHeaders(sheet, range) {
  const headers = [];
  for (let c = range.s.c; c <= range.e.c; c++) {
    let label = "";
    let previous = null;
    for (let r = range.s.r; r <= range.e.r; r++) {
      const value = getMergeAwareValue(sheet, r, c);
      if (value && value !== previous) {
        label = label ? `${label} - ${value}` : value;
        previous = value;
      }
    }
    headers.push(label);
  }
  return headers;
}

// ------------------------------------------------------------------
// Contenu
// ------------------------------------------------------------------

function extractContent(sheet, range) {
  const result = [];
  const firstCol = range.s.c;
  const lastCol = range.e.c;
  let currentGroupValue = null;

  for (let r = range.s.r; r <= range.e.r; r++) {
    const rawFirstColValue = getCellValue(sheet, r, firstCol);
    const firstColEmpty = !rawFirstColValue;
    let effectiveFirstColValue;

    if (!firstColEmpty) {
      effectiveFirstColValue = rawFirstColValue;
      currentGroupValue = rawFirstColValue;
    } else {
      const merge = findMerge(sheet, r, firstCol, { onlyVertical: true });
      const mergedValue = merge ? getCellValue(sheet, merge.r, merge.c) : null;

      if (mergedValue) {
        effectiveFirstColValue = mergedValue;
        currentGroupValue = mergedValue;
      } else if (isOutlineGroupedRow(sheet, r) && currentGroupValue) {
        effectiveFirstColValue = currentGroupValue;
      } else {
        // Ni fusion, ni regroupement : on arrête complètement la lecture
        break;
      }
    }

    const rowValues = [];
    for (let c = firstCol; c <= lastCol; c++) {
      rowValues.push(c === firstCol ? effectiveFirstColValue : getCellValue(sheet, r, c));
    }
    result.push(rowValues);
  }

  return result;
}
