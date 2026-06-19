import { useEffect, useState } from "react";
import * as XLSX from "xlsx";
import { parseExcelTable } from "./excelTableParser";
import "./ExcelTableViewer.css";

/**
 * ExcelTableViewer (version 100% JS, sans backend)
 *
 * Récupère le fichier Excel depuis fileUrl, le parse entièrement dans le
 * navigateur (SheetJS) et affiche le résultat sous forme de tableau.
 *
 * Props :
 *  - fileUrl      (string) URL complète du fichier Excel (.xlsx / .xls)
 *  - fileName     (string) nom du fichier Excel placé dans le répertoire static de Docusaurus
 *  - sheetName    (string, requis) nom de l'onglet à lire
 *  - headerRange  (string, requis) plage du titre, ex. "A1:E2"
 *  - contentRange (string, requis) plage du contenu, ex. "A3:E100"
 *
 * Important : le fichier doit être accessible depuis le navigateur (CORS / même origine).
 */
export default function ExcelTableViewer({ fileName, fileUrl, sheetName, headerRange, contentRange }) {
  const [table, setTable] = useState(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState(null);

  useEffect(() => {
    const resolvedFileUrl = fileUrl || (fileName ? `/${encodeURI(fileName)}` : null);

    if (!resolvedFileUrl || !sheetName || !headerRange || !contentRange) {
      setTable(null);
      setError(null);
      return;
    }

    const controller = new AbortController();

    async function loadTable() {
      setLoading(true);
      setError(null);
      try {
        const response = await fetch(resolvedFileUrl, { signal: controller.signal });
        if (!response.ok) {
          throw new Error(`Impossible de récupérer le fichier (HTTP ${response.status})`);
        }

        const arrayBuffer = await response.arrayBuffer();
        const workbook = XLSX.read(arrayBuffer, { type: "array" });
        const result = parseExcelTable(workbook, { sheetName, headerRange, contentRange });
        setTable(result);
      } catch (err) {
        if (err.name !== "AbortError") {
          setError(err.message || "Une erreur inattendue est survenue.");
        }
      } finally {
        setLoading(false);
      }
    }

    loadTable();
    return () => controller.abort();
  }, [fileName, fileUrl, sheetName, headerRange, contentRange]);

  const resolvedFileUrl = fileUrl || (fileName ? `/${encodeURI(fileName)}` : null);

  if (!resolvedFileUrl || !sheetName || !headerRange || !contentRange) {
    return (
      <p className="etv-empty">
        fileName ou fileUrl, sheetName, headerRange et contentRange sont requis.
      </p>
    );
  }

  return (
    <div className="etv-container">
      {loading && <p className="etv-loading">Chargement du tableau...</p>}

      {error && <div className="etv-error">{error}</div>}

      {!loading && !error && table && (
        <div className="etv-table-wrapper">
          {table.rows.length === 0 ? (
            <p className="etv-empty">Aucune ligne n'a pu être extraite de la plage indiquée.</p>
          ) : (
            <table className="etv-table">
              <thead>
                <tr>
                  {table.headers.map((header, colIdx) => (
                    <th key={colIdx}>{header || `Colonne ${colIdx + 1}`}</th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {table.rows.map((row, rowIdx) => (
                  <tr key={rowIdx}>
                    {row.map((cell, colIdx) => (
                      <td key={colIdx}>{cell ?? ""}</td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          )}
        </div>
      )}
    </div>
  );
}
