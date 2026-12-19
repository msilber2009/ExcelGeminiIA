import type { LlmToolDefinition } from "../types";

export const MAX_READ_CELLS = 5000;

export const WRITE_TOOL_NAMES = new Set<string>([
  "ecrire_plage",
  "creer_feuille",
  "formater_plage",
  "creer_tableau",
]);

export function isWriteTool(toolName: string): boolean {
  return WRITE_TOOL_NAMES.has(toolName);
}

export const EXCEL_TOOL_DEFINITIONS: LlmToolDefinition[] = [
  {
    name: "lister_feuilles",
    description:
      "Liste toutes les feuilles du classeur Excel ouvert, avec la plage utilisée de chacune (adresse, nombre de lignes et colonnes) et le nom de la feuille active.",
    parameters: {
      type: "object",
      properties: {},
      required: [],
    },
  },
  {
    name: "lire_selection",
    description:
      "Lit l'adresse, la feuille, les valeurs et les formules de la sélection actuellement active dans Excel (limité à 5 000 cellules).",
    parameters: {
      type: "object",
      properties: {},
      required: [],
    },
  },
  {
    name: "lire_plage",
    description:
      "Lit les valeurs ET les formules d'une plage donnée (ex. A1:F50) sur une feuille donnée. Limité à 5 000 cellules par appel.",
    parameters: {
      type: "object",
      properties: {
        feuille: {
          type: "string",
          description: "Nom exact de la feuille Excel (ex. 'Dépenses').",
        },
        plage: {
          type: "string",
          description: "Adresse de la plage en notation A1 (ex. 'A1:F50').",
        },
      },
      required: ["feuille", "plage"],
    },
  },
  {
    name: "lire_plage_utilisee",
    description:
      "Lit l'intégralité de la plage utilisée d'une feuille (valeurs ET formules). Limité à 5 000 cellules ; au-delà, utilise lire_plage par blocs.",
    parameters: {
      type: "object",
      properties: {
        feuille: {
          type: "string",
          description: "Nom exact de la feuille Excel.",
        },
      },
      required: ["feuille"],
    },
  },
  {
    name: "ecrire_plage",
    description:
      "Écrit un tableau 2D de valeurs ou de formules dans une plage exacte. Toute chaîne commençant par '=' est écrite comme formule Excel EN SYNTAXE ANGLAISE avec virgules (ex. '=SUMIFS(Transactions!C2:C100, Transactions!B2:B100, A2)'). Le nombre de lignes et de colonnes de 'valeurs' doit correspondre exactement aux dimensions de 'plage'.",
    parameters: {
      type: "object",
      properties: {
        feuille: {
          type: "string",
          description: "Nom exact de la feuille cible.",
        },
        plage: {
          type: "string",
          description: "Adresse exacte de la plage cible (ex. 'A1:C5').",
        },
        valeurs: {
          type: "array",
          description:
            "Tableau 2D (lignes puis colonnes) contenant des chaînes, nombres ou booléens.",
          items: {
            type: "array",
            items: {
              type: "string",
              description: "Valeur de la cellule (chaîne, nombre ou formule commençant par '=').",
            },
          },
        },
      },
      required: ["feuille", "plage", "valeurs"],
    },
  },
  {
    name: "creer_feuille",
    description: "Crée une nouvelle feuille vide dans le classeur avec le nom demandé.",
    parameters: {
      type: "object",
      properties: {
        nom: {
          type: "string",
          description: "Nom de la nouvelle feuille (max 31 caractères, sans : \\ / ? * [ ]).",
        },
      },
      required: ["nom"],
    },
  },
  {
    name: "formater_plage",
    description:
      "Applique une mise en forme à une plage : gras, couleur de fond hexadécimale, format de nombre (notation US Office.js, ex. '#,##0.00 \"€\"' ou '0.0%'), largeur automatique des colonnes.",
    parameters: {
      type: "object",
      properties: {
        feuille: {
          type: "string",
          description: "Nom exact de la feuille.",
        },
        plage: {
          type: "string",
          description: "Adresse de la plage (ex. 'A1:D1' ou 'B2:B20').",
        },
        options: {
          type: "object",
          description: "Options de mise en forme à appliquer.",
          properties: {
            gras: {
              type: "boolean",
              description: "Mettre le texte en gras (true/false).",
            },
            couleur_fond: {
              type: "string",
              description: "Couleur de fond hexadécimale (ex. '#E8F0FE' ou '#1F4E79').",
            },
            couleur_texte: {
              type: "string",
              description: "Couleur de police hexadécimale (ex. '#FFFFFF').",
            },
            format_nombre: {
              type: "string",
              description:
                "Format numérique en notation US Office.js (ex. '#,##0.00 \"€\"', 'yyyy-mm-dd', '0.0%').",
            },
            largeur_auto: {
              type: "boolean",
              description: "Ajuster automatiquement la largeur des colonnes de la plage.",
            },
          },
        },
      },
      required: ["feuille", "plage", "options"],
    },
  },
  {
    name: "creer_tableau",
    description: "Convertit une plage de cellules en tableau Excel structuré.",
    parameters: {
      type: "object",
      properties: {
        feuille: {
          type: "string",
          description: "Nom exact de la feuille.",
        },
        plage: {
          type: "string",
          description: "Adresse de la plage à convertir (ex. 'A1:E25').",
        },
        avec_entetes: {
          type: "boolean",
          description: "true si la première ligne contient des en-têtes.",
        },
        nom: {
          type: "string",
          description: "Nom du tableau Excel (optionnel, sans espaces, ex. 'SyntheseMensuelle').",
        },
      },
      required: ["feuille", "plage", "avec_entetes"],
    },
  },
];
