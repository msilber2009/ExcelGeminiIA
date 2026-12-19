/* global Excel */
import type { WritePreview } from "../types";
import { MAX_READ_CELLS } from "./tools";

export type CellValue = string | number | boolean;

/**
 * Normalizes a 2D array coming from JSON tool args so numeric strings become numbers
 * while keeping formulas ('=...') and text intact.
 */
export function normalizeCellValue(val: unknown): CellValue {
  if (val === null || val === undefined) {
    return "";
  }
  if (typeof val === "number" || typeof val === "boolean") {
    return val;
  }
  const str = String(val);
  if (str.startsWith("=")) {
    return str;
  }
  if (/^-?\d+(\.\d+)?$/.test(str.trim()) && str.trim().length <= 15) {
    const num = Number(str.trim());
    if (Number.isFinite(num)) {
      return num;
    }
  }
  return str;
}

export function normalizeValuesMatrix(raw: unknown): CellValue[][] {
  if (!Array.isArray(raw) || raw.length === 0) {
    throw new Error("Le paramètre 'valeurs' doit être un tableau 2D non vide.");
  }
  const rows: CellValue[][] = [];
  let expectedCols = -1;
  for (let r = 0; r < raw.length; r += 1) {
    const row = raw[r];
    if (!Array.isArray(row)) {
      throw new Error(`La ligne ${r + 1} de 'valeurs' doit être un tableau.`);
    }
    if (expectedCols === -1) {
      expectedCols = row.length;
    } else if (row.length !== expectedCols) {
      throw new Error(
        `Toutes les lignes de 'valeurs' doivent avoir le même nombre de colonnes (ligne 1: ${expectedCols}, ligne ${r + 1}: ${row.length}).`
      );
    }
    rows.push(row.map(normalizeCellValue));
  }
  if (expectedCols <= 0) {
    throw new Error("Le tableau 2D 'valeurs' doit contenir au moins une colonne.");
  }
  return rows;
}

function countNonEmptyCells(values: unknown[][]): number {
  let count = 0;
  for (const row of values) {
    for (const cell of row) {
      if (cell !== null && cell !== undefined && String(cell).trim() !== "") {
        count += 1;
      }
    }
  }
  return count;
}

function formatPreviewRows(matrix: CellValue[][], maxRows = 6, maxCols = 6): string[][] {
  return matrix.slice(0, maxRows).map((row) =>
    row.slice(0, maxCols).map((cell) => {
      const s = String(cell);
      return s.length > 36 ? `${s.slice(0, 33)}...` : s;
    })
  );
}

function ensureExcelAvailable(): void {
  if (typeof Excel === "undefined" || typeof Excel.run !== "function") {
    throw new Error("Office.js Excel n'est pas disponible dans ce contexte.");
  }
}

export async function buildWritePreview(
  toolName: string,
  args: Record<string, unknown>
): Promise<WritePreview> {
  ensureExcelAvailable();

  if (toolName === "creer_feuille") {
    const nom = String(args.nom || "").trim();
    return {
      toolName,
      actionLabel: "Créer une feuille",
      sheetName: nom,
      overwriteCount: 0,
      details: `Nouvelle feuille nommée « ${nom} »`,
    };
  }

  const sheetName = String(args.feuille || "").trim();
  const rangeAddress = String(args.plage || "").trim();

  if (toolName === "ecrire_plage") {
    const matrix = normalizeValuesMatrix(args.valeurs);
    let overwriteCount = 0;
    try {
      overwriteCount = await Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(sheetName);
        const range = sheet.getRange(rangeAddress);
        range.load(["values", "rowCount", "columnCount"]);
        await context.sync();
        return countNonEmptyCells(range.values);
      });
    } catch {
      overwriteCount = 0;
    }

    const formulaCount = matrix
      .flat()
      .filter((v) => typeof v === "string" && v.startsWith("=")).length;
    const totalCells = matrix.length * matrix[0].length;
    const details = `${matrix.length} ligne(s) × ${matrix[0].length} colonne(s) (${totalCells} cellules${
      formulaCount > 0 ? `, dont ${formulaCount} formule(s)` : ""
    })`;

    return {
      toolName,
      actionLabel: "Écrire dans une plage",
      sheetName,
      rangeAddress,
      overwriteCount,
      previewRows: formatPreviewRows(matrix),
      details,
    };
  }

  if (toolName === "formater_plage") {
    const options = (args.options as Record<string, unknown>) || {};
    const parts: string[] = [];
    if (options.gras !== undefined) parts.push(`gras=${String(options.gras)}`);
    if (options.couleur_fond) parts.push(`fond=${String(options.couleur_fond)}`);
    if (options.couleur_texte) parts.push(`texte=${String(options.couleur_texte)}`);
    if (options.format_nombre) parts.push(`format=${String(options.format_nombre)}`);
    if (options.largeur_auto) parts.push("largeur auto");

    return {
      toolName,
      actionLabel: "Formater une plage",
      sheetName,
      rangeAddress,
      overwriteCount: 0,
      details: parts.length > 0 ? parts.join(" · ") : "Mise en forme",
    };
  }

  if (toolName === "creer_tableau") {
    const withHeaders = Boolean(args.avec_entetes);
    const nom = args.nom ? String(args.nom).trim() : "(nom auto)";
    return {
      toolName,
      actionLabel: "Créer un tableau Excel",
      sheetName,
      rangeAddress,
      overwriteCount: 0,
      details: `Tableau « ${nom} » · en-têtes : ${withHeaders ? "oui" : "non"}`,
    };
  }

  return {
    toolName,
    actionLabel: toolName,
    sheetName,
    rangeAddress,
    overwriteCount: 0,
  };
}

export async function executeExcelTool(
  toolName: string,
  args: Record<string, unknown>
): Promise<{ result: Record<string, unknown>; rangeLabel: string; summary: string }> {
  ensureExcelAvailable();

  switch (toolName) {
    case "lister_feuilles":
      return Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        const active = context.workbook.worksheets.getActiveWorksheet();
        sheets.load("items/name");
        active.load("name");
        await context.sync();

        const usedRanges = sheets.items.map((sheet) => {
          const used = sheet.getUsedRangeOrNullObject(true);
          used.load(["address", "rowCount", "columnCount"]);
          return { sheet, used };
        });
        await context.sync();

        const feuilles = usedRanges.map(({ sheet, used }) => ({
          nom: sheet.name,
          estActive: sheet.name === active.name,
          plageUtilisee: used.isNullObject ? null : used.address,
          lignes: used.isNullObject ? 0 : used.rowCount,
          colonnes: used.isNullObject ? 0 : used.columnCount,
          cellules: used.isNullObject ? 0 : used.rowCount * used.columnCount,
        }));

        return {
          result: {
            feuilleActive: active.name,
            feuilles,
          },
          rangeLabel: "Classeur",
          summary: `${feuilles.length} feuille(s) — active : ${active.name}`,
        };
      });

    case "lire_selection":
      return Excel.run(async (context) => {
        const range = context.workbook.getSelectedRange();
        const sheet = context.workbook.worksheets.getActiveWorksheet();
        sheet.load("name");
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();

        const cellCount = range.rowCount * range.columnCount;
        if (cellCount > MAX_READ_CELLS) {
          return {
            result: {
              erreur: `La sélection (${range.address}) contient ${cellCount} cellules, ce qui dépasse la limite de ${MAX_READ_CELLS}. Utilisez lire_plage sur une sous-plage plus petite.`,
            },
            rangeLabel: range.address,
            summary: `Sélection trop grande (${cellCount} cellules)`,
          };
        }

        range.load(["values", "formulas"]);
        await context.sync();

        return {
          result: {
            feuille: sheet.name,
            adresse: range.address,
            lignes: range.rowCount,
            colonnes: range.columnCount,
            valeurs: range.values,
            formules: range.formulas,
          },
          rangeLabel: range.address,
          summary: `Lu ${range.rowCount}×${range.columnCount} (${cellCount} cellules)`,
        };
      });

    case "lire_plage": {
      const feuille = String(args.feuille || "").trim();
      const plage = String(args.plage || "").trim();
      if (!feuille || !plage) {
        throw new Error("Les paramètres 'feuille' et 'plage' sont obligatoires.");
      }

      return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(feuille);
        const range = sheet.getRange(plage);
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();

        const cellCount = range.rowCount * range.columnCount;
        if (cellCount > MAX_READ_CELLS) {
          return {
            result: {
              erreur: `La plage ${feuille}!${plage} contient ${cellCount} cellules (limite : ${MAX_READ_CELLS}). Demandez une plage plus petite (par exemple par tranches de lignes).`,
            },
            rangeLabel: `${feuille}!${plage}`,
            summary: `Plage trop grande (${cellCount} cellules)`,
          };
        }

        range.load(["values", "formulas"]);
        await context.sync();

        return {
          result: {
            feuille,
            adresse: range.address,
            lignes: range.rowCount,
            colonnes: range.columnCount,
            valeurs: range.values,
            formules: range.formulas,
          },
          rangeLabel: `${feuille}!${plage}`,
          summary: `Lu ${range.rowCount}×${range.columnCount} (${cellCount} cellules)`,
        };
      });
    }

    case "lire_plage_utilisee": {
      const feuille = String(args.feuille || "").trim();
      if (!feuille) {
        throw new Error("Le paramètre 'feuille' est obligatoire.");
      }

      return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(feuille);
        const used = sheet.getUsedRangeOrNullObject(true);
        used.load(["address", "rowCount", "columnCount"]);
        await context.sync();

        if (used.isNullObject) {
          return {
            result: {
              feuille,
              vide: true,
              valeurs: [],
              formules: [],
            },
            rangeLabel: feuille,
            summary: "Feuille vide",
          };
        }

        const cellCount = used.rowCount * used.columnCount;
        if (cellCount > MAX_READ_CELLS) {
          return {
            result: {
              erreur: `La plage utilisée de '${feuille}' (${used.address}) contient ${cellCount} cellules (limite : ${MAX_READ_CELLS}). Utilisez lire_plage sur des sous-plages plus petites.`,
              adresse: used.address,
              lignes: used.rowCount,
              colonnes: used.columnCount,
            },
            rangeLabel: used.address,
            summary: `Trop grande (${cellCount} cellules)`,
          };
        }

        used.load(["values", "formulas"]);
        await context.sync();

        return {
          result: {
            feuille,
            adresse: used.address,
            lignes: used.rowCount,
            colonnes: used.columnCount,
            valeurs: used.values,
            formules: used.formulas,
          },
          rangeLabel: used.address,
          summary: `Lu ${used.rowCount}×${used.columnCount} (${cellCount} cellules)`,
        };
      });
    }

    case "ecrire_plage": {
      const feuille = String(args.feuille || "").trim();
      const plage = String(args.plage || "").trim();
      const matrix = normalizeValuesMatrix(args.valeurs);

      return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(feuille);
        const range = sheet.getRange(plage);
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();

        if (range.rowCount !== matrix.length || range.columnCount !== matrix[0].length) {
          return {
            result: {
              erreur: `Dimensions incompatibles : la plage ${feuille}!${plage} fait ${range.rowCount}×${range.columnCount}, mais 'valeurs' fait ${matrix.length}×${matrix[0].length}. Corrigez l'adresse de la plage ou la taille du tableau.`,
            },
            rangeLabel: `${feuille}!${plage}`,
            summary: "Erreur de dimensions",
          };
        }

        range.values = matrix;
        await context.sync();

        return {
          result: {
            ok: true,
            feuille,
            adresse: range.address,
            cellulesEcrites: matrix.length * matrix[0].length,
          },
          rangeLabel: `${feuille}!${plage}`,
          summary: `Écrit ${matrix.length}×${matrix[0].length} cellules`,
        };
      });
    }

    case "creer_feuille": {
      const nom = String(args.nom || "").trim();
      if (!nom) {
        throw new Error("Le paramètre 'nom' est obligatoire.");
      }

      return Excel.run(async (context) => {
        const existing = context.workbook.worksheets.getItemOrNullObject(nom);
        existing.load("name");
        await context.sync();

        if (!existing.isNullObject) {
          return {
            result: {
              erreur: `Une feuille nommée '${nom}' existe déjà.`,
            },
            rangeLabel: nom,
            summary: "Feuille déjà existante",
          };
        }

        const created = context.workbook.worksheets.add(nom);
        created.activate();
        created.load("name");
        await context.sync();

        return {
          result: {
            ok: true,
            feuille: created.name,
          },
          rangeLabel: created.name,
          summary: `Feuille « ${created.name} » créée`,
        };
      });
    }

    case "formater_plage": {
      const feuille = String(args.feuille || "").trim();
      const plage = String(args.plage || "").trim();
      const options = (args.options as Record<string, unknown>) || {};

      return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(feuille);
        const range = sheet.getRange(plage);

        if (typeof options.gras === "boolean") {
          range.format.font.bold = options.gras;
        }
        if (typeof options.couleur_fond === "string" && options.couleur_fond.trim()) {
          range.format.fill.color = options.couleur_fond.trim();
        }
        if (typeof options.couleur_texte === "string" && options.couleur_texte.trim()) {
          range.format.font.color = options.couleur_texte.trim();
        }
        if (typeof options.format_nombre === "string" && options.format_nombre.trim()) {
          range.numberFormat = [[options.format_nombre.trim()]];
        }
        if (options.largeur_auto === true) {
          range.format.autofitColumns();
        }

        await context.sync();

        return {
          result: {
            ok: true,
            feuille,
            plage,
          },
          rangeLabel: `${feuille}!${plage}`,
          summary: "Mise en forme appliquée",
        };
      });
    }

    case "creer_tableau": {
      const feuille = String(args.feuille || "").trim();
      const plage = String(args.plage || "").trim();
      const avecEntetes = Boolean(args.avec_entetes);
      const nom = typeof args.nom === "string" ? args.nom.trim() : "";

      return Excel.run(async (context) => {
        const sheet = context.workbook.worksheets.getItem(feuille);
        const table = sheet.tables.add(`${feuille}!${plage}`, avecEntetes);
        if (nom) {
          table.name = nom.replace(/\s+/g, "_");
        }
        table.load("name");
        await context.sync();

        return {
          result: {
            ok: true,
            nomTableau: table.name,
            feuille,
            plage,
          },
          rangeLabel: `${feuille}!${plage}`,
          summary: `Tableau « ${table.name} » créé`,
        };
      });
    }

    default:
      throw new Error(`Outil Excel inconnu : ${toolName}`);
  }
}
