function parseTemplateVariables(message) {
  const matches = String(message || "").match(/\{#(.*?)#\}/g) || [];
  return Array.from(new Set(matches.map((item) => item.replace("{#", "").replace("#}", "").trim())));
}

function normalizeRowWindow(fromRow, toRow, jobs) {
  const rowNumbers = jobs.map((job) => Number(job.rowNumber)).filter(Number.isFinite);
  const inferredFromRow = rowNumbers.length ? Math.min(...rowNumbers) : 2;
  const inferredToRow = rowNumbers.length ? Math.max(...rowNumbers) : 2;
  const safeFromRow = Math.max(2, Number(fromRow) || inferredFromRow);
  const safeToRow = Math.max(safeFromRow, Number(toRow) || inferredToRow);
  return { fromRow: safeFromRow, toRow: safeToRow };
}

module.exports = { parseTemplateVariables, normalizeRowWindow };
