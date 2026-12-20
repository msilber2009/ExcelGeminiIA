function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function renderInline(raw: string): string {
  // Protect inline code spans first so *, _, ~ inside `code` are not formatted
  const codePlaceholders: string[] = [];
  const withCodePlaceholders = escapeHtml(raw).replace(/`([^`]+)`/g, (_match, code: string) => {
    const idx = codePlaceholders.length;
    codePlaceholders.push(`<code>${code}</code>`);
    return `@@CODE${idx}@@`;
  });

  const formatted = withCodePlaceholders
    .replace(/\*\*\*([^*]+)\*\*\*/g, "<strong><em>$1</em></strong>")
    .replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>")
    .replace(/__([^_]+)__/g, "<strong>$1</strong>")
    .replace(/~~([^~]+)~~/g, "<del>$1</del>")
    .replace(/(^|[^*])\*([^*\n]+)\*(?!\*)/g, "$1<em>$2</em>")
    .replace(
      /\[([^\]]+)\]\((https?:\/\/[^\s)]+)\)/g,
      '<a href="$2" target="_blank" rel="noopener noreferrer">$1</a>'
    );

  return formatted.replace(
    /@@CODE(\d+)@@/g,
    (_m, idxStr: string) => codePlaceholders[Number(idxStr)] || ""
  );
}

function isHorizontalRule(line: string): boolean {
  return /^\s*(?:[-*_]\s*){3,}$/.test(line);
}

function isHeading(line: string): RegExpExecArray | null {
  return /^\s*(#{1,6})\s+(.+?)\s*#*$/.exec(line);
}

function isUnorderedListItem(line: string): boolean {
  return /^\s*[-*+•]\s+/.test(line);
}

function isOrderedListItem(line: string): boolean {
  return /^\s*\d+[.)]\s+/.test(line);
}

function isBlockquote(line: string): boolean {
  return /^\s*>\s?/.test(line);
}

function isTableSeparator(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed.includes("-")) return false;
  const stripped = trimmed.replace(/^\|/, "").replace(/\|$/, "");
  const cells = stripped.split("|").map((c) => c.trim());
  if (cells.length === 0) return false;
  return cells.every((cell) => /^:?-{2,}:?$/.test(cell));
}

function isTableStart(lines: string[], index: number): boolean {
  if (index + 1 >= lines.length) return false;
  const headerLine = lines[index];
  const sepLine = lines[index + 1];
  return headerLine.includes("|") && isTableSeparator(sepLine);
}

function parseTableRow(line: string): string[] {
  const trimmed = line.trim().replace(/^\|/, "").replace(/\|$/, "");
  return trimmed.split("|").map((cell) => cell.trim());
}

/**
 * Lightweight, XSS-safe Markdown renderer for chat responses.
 * Supports h1..h6 headings, bold/italic/strikethrough/links, inline & fenced code,
 * horizontal rules, blockquotes, unordered/ordered lists, and GFM tables.
 */
export function renderMarkdown(source: string): string {
  const lines = source.replace(/\r\n/g, "\n").split("\n");
  const out: string[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];

    // Fenced code block
    if (line.trim().startsWith("```")) {
      const codeLines: string[] = [];
      i += 1;
      while (i < lines.length && !lines[i].trim().startsWith("```")) {
        codeLines.push(lines[i]);
        i += 1;
      }
      if (i < lines.length) i += 1;
      out.push(`<pre><code>${escapeHtml(codeLines.join("\n"))}</code></pre>`);
      continue;
    }

    // Table (GFM)
    if (isTableStart(lines, i)) {
      const headers = parseTableRow(line);
      i += 2;
      const bodyRows: string[][] = [];
      while (
        i < lines.length &&
        lines[i].trim() !== "" &&
        lines[i].includes("|") &&
        !isHeading(lines[i]) &&
        !lines[i].trim().startsWith("```")
      ) {
        const row = parseTableRow(lines[i]);
        while (row.length < headers.length) row.push("");
        bodyRows.push(row.slice(0, Math.max(headers.length, row.length)));
        i += 1;
      }
      const thead = `<thead><tr>${headers.map((h) => `<th>${renderInline(h)}</th>`).join("")}</tr></thead>`;
      const tbody = `<tbody>${bodyRows
        .map((row) => `<tr>${row.map((cell) => `<td>${renderInline(cell)}</td>`).join("")}</tr>`)
        .join("")}</tbody>`;
      out.push(`<div class="md-table-wrap"><table class="md-table">${thead}${tbody}</table></div>`);
      continue;
    }

    // Headings (# to ######)
    const headingMatch = isHeading(line);
    if (headingMatch) {
      const hashCount = headingMatch[1].length;
      const tagLevel = Math.min(6, hashCount + 2); // # -> h3, ## -> h4, ### -> h5, ####..###### -> h6
      out.push(
        `<h${tagLevel} class="md-h${hashCount}">${renderInline(headingMatch[2])}</h${tagLevel}>`
      );
      i += 1;
      continue;
    }

    // Horizontal rule
    if (isHorizontalRule(line)) {
      out.push("<hr />");
      i += 1;
      continue;
    }

    // Blockquote
    if (isBlockquote(line)) {
      const quoteLines: string[] = [];
      while (i < lines.length && isBlockquote(lines[i])) {
        quoteLines.push(renderInline(lines[i].replace(/^\s*>\s?/, "")));
        i += 1;
      }
      out.push(`<blockquote>${quoteLines.join("<br>")}</blockquote>`);
      continue;
    }

    // Unordered list
    if (isUnorderedListItem(line)) {
      const items: string[] = [];
      while (i < lines.length && isUnorderedListItem(lines[i])) {
        const content = lines[i].replace(/^\s*[-*+•]\s+/, "");
        items.push(`<li>${renderInline(content)}</li>`);
        i += 1;
      }
      out.push(`<ul>${items.join("")}</ul>`);
      continue;
    }

    // Ordered list
    if (isOrderedListItem(line)) {
      const items: string[] = [];
      while (i < lines.length && isOrderedListItem(lines[i])) {
        const content = lines[i].replace(/^\s*\d+[.)]\s+/, "");
        items.push(`<li>${renderInline(content)}</li>`);
        i += 1;
      }
      out.push(`<ol>${items.join("")}</ol>`);
      continue;
    }

    // Blank line
    if (line.trim() === "") {
      i += 1;
      continue;
    }

    // Paragraph (stop cleanly before any block element including tables, h1..h6, hr, quotes, lists)
    const paraLines: string[] = [];
    while (
      i < lines.length &&
      lines[i].trim() !== "" &&
      !lines[i].trim().startsWith("```") &&
      !isTableStart(lines, i) &&
      !isHeading(lines[i]) &&
      !isHorizontalRule(lines[i]) &&
      !isBlockquote(lines[i]) &&
      !isUnorderedListItem(lines[i]) &&
      !isOrderedListItem(lines[i])
    ) {
      paraLines.push(renderInline(lines[i]));
      i += 1;
    }
    if (paraLines.length > 0) {
      out.push(`<p>${paraLines.join("<br>")}</p>`);
    }
  }

  return out.join("");
}
