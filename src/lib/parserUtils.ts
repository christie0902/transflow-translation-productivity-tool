import * as XLSX from 'xlsx';
import Papa from 'papaparse';

export interface TranslationRow {
  id: string;
  key?: string;
  source: string;
  translation: string;
  status: 'pending' | 'translating' | 'done' | 'error';
}

export interface ParsedData {
  headers: string[] | null;
  rawRows: string[][];
}

const SOURCE_LABELS = ['english', 'en', 'source', 'source text', 'original', 'to be translated'];
const EXCLUDE_LABELS = [
  'key', 'string key', 'id', 'note', 'notes', 'comment', 'context', 
  'developer note', 'max length', 'character limit', 'screenshot', 'resource name',
  'translator', 'date', 'vietnamese', 'vi', 'language keys'
];

const HEADER_KEYWORDS = [
  ...SOURCE_LABELS,
  ...EXCLUDE_LABELS,
  'normal items - hide'
];

const KEY_PATTERNS = [
  /^[a-z0-9_]+\.[a-z0-9_.]+$/i, // dot separated
  /^[a-z0-9]+_[a-z0-9_]+$/i,    // snake_case
  /^(title|description|label|placeholder|text|slug)$/i // common metadata keys
];

/**
 * Checks if a string looks like a technical key/identifier.
 */
export function isKey(text: string): boolean {
  const trimmed = text.trim();
  if (!trimmed) return false;
  if (trimmed.length > 150) return false;
  
  // Metadata words are keys even if they don't have special chars
  const isMetadataWord = /^(title|description|label|placeholder|text|slug|key|id)$/i.test(trimmed);
  if (isMetadataWord) return true;

  // If it has spaces, it's likely not a key unless it's a known metadata field
  if (trimmed.includes(' ')) return false;

  // Keys usually have dots, underscores, or are specific technical patterns
  const hasStructure = /[\._]/.test(trimmed);
  const isTechnicalId = /^[a-z0-9_-]+$/i.test(trimmed) && trimmed.length > 3 && /[a-z]/i.test(trimmed);
  const isCamelCase = /^[a-z]+[A-Z][a-z0-9]+/.test(trimmed);

  return hasStructure || isTechnicalId || isCamelCase;
}

/**
 * Checks if a row looks like a header or metadata row.
 */
export function isHeaderRow(row: string[]): boolean {
  const nonEmptyCells = row.filter(c => c.trim());
  if (nonEmptyCells.length === 0) return false;

  let headerMatchCount = 0;
  for (const cell of nonEmptyCells) {
    const c = cell.toLowerCase().trim();
    
    // Exact match is a very strong signal
    if (HEADER_KEYWORDS.some(kw => c === kw.toLowerCase())) {
      headerMatchCount++;
      continue;
    }
    
    // Substring match only for longer, specific keywords
    if (HEADER_KEYWORDS.some(kw => kw.length > 4 && c.includes(kw.toLowerCase()))) {
      headerMatchCount++;
    }
  }

  // A row is a header if:
  // 1. It has at least 2 header-like cells
  // 2. OR it's a single cell that exactly matches a header keyword
  // 3. OR more than 60% of cells are headers
  if (headerMatchCount >= 2) return true;
  if (nonEmptyCells.length === 1 && HEADER_KEYWORDS.some(kw => nonEmptyCells[0].toLowerCase().trim() === kw.toLowerCase())) return true;
  
  return (headerMatchCount / nonEmptyCells.length) >= 0.6;
}

/**
 * Detects the best source column index based on headers or content.
 */
export function detectSourceColumn(headers: string[] | null, rows: string[][], sourceLangName?: string): number {
  if (rows.length === 0 && (!headers || headers.length === 0)) return 0;

  // 1. Check headers if available
  if (headers && headers.length > 0) {
    const lowerHeaders = headers.map(h => h.toLowerCase().trim());
    
    if (sourceLangName) {
      const langIdx = lowerHeaders.findIndex(h => h.includes(sourceLangName.toLowerCase()));
      if (langIdx !== -1) return langIdx;
    }

    for (const label of SOURCE_LABELS) {
      const idx = lowerHeaders.findIndex(h => h === label || h.includes(label));
      if (idx !== -1) return idx;
    }

    const possibleIndices = lowerHeaders
      .map((h, i) => ({ h, i }))
      .filter(({ h }) => !EXCLUDE_LABELS.some(ex => h.includes(ex)))
      .map(({ i }) => i);

    if (possibleIndices.length > 0) return possibleIndices[0];
  }

  // 2. Heuristic based on content: find first column that isn't mostly keys
  const colCounts = new Array(rows[0]?.length || 0).fill(0);
  const keyCounts = new Array(rows[0]?.length || 0).fill(0);

  rows.slice(0, 20).forEach(row => {
    row.forEach((cell, i) => {
      if (cell.trim()) {
        colCounts[i]++;
        if (isKey(cell)) keyCounts[i]++;
      }
    });
  });

  let bestIdx = 0;
  let maxScore = -1;

  for (let i = 0; i < colCounts.length; i++) {
    // Score: high content, low key ratio
    const score = colCounts[i] - (keyCounts[i] * 2);
    if (score > maxScore) {
      maxScore = score;
      bestIdx = i;
    }
  }

  return bestIdx;
}

/**
 * Cleans raw grid data into structured translation rows.
 */
export function cleanParsedData(rawRows: string[][], sourceColIdx: number, skipFirstRow: boolean = false): TranslationRow[] {
  const rows: TranslationRow[] = [];
  const startIdx = skipFirstRow ? 1 : 0;
  
  for (let i = startIdx; i < rawRows.length; i++) {
    const row = rawRows[i];
    if (!row.some(cell => cell.trim())) continue; // Skip empty rows
    if (isHeaderRow(row)) continue;

    let key = '';
    let source = row[sourceColIdx] || '';

    // Look for key in columns before source
    for (let j = 0; j < sourceColIdx; j++) {
      if (row[j] && isKey(row[j])) {
        key = row[j].trim();
        break;
      }
    }

    // Handle split rows (Key on one line, Source on next)
    // Common in messy pastes where a key is followed by a newline then the value
    if (!source.trim() && key) {
      let nextRowIdx = i + 1;
      // Skip empty rows to find the next content row
      while (nextRowIdx < rawRows.length && !rawRows[nextRowIdx].some(c => c.trim())) {
        nextRowIdx++;
      }
      
      const nextRow = rawRows[nextRowIdx];
      if (nextRow && !isHeaderRow(nextRow)) {
        // Source could be in the same column or shifted to col 0 if the row is sparse
        const nextSource = nextRow[sourceColIdx] || nextRow[0];
        if (nextSource && !isKey(nextSource)) {
          source = nextSource;
          i = nextRowIdx; // Advance the main loop index
        }
      }
    }

    // If the "source" we found is actually a key, and we don't have a key yet,
    // treat it as a key and try to find source in next row (recursive-like)
    if (source && isKey(source) && !key) {
      key = source;
      source = '';
      // Try the "next row" logic again for this new key
      let nextRowIdx = i + 1;
      while (nextRowIdx < rawRows.length && !rawRows[nextRowIdx].some(c => c.trim())) {
        nextRowIdx++;
      }
      const nextRow = rawRows[nextRowIdx];
      if (nextRow && !isHeaderRow(nextRow)) {
        const nextSource = nextRow[sourceColIdx] || nextRow[0];
        if (nextSource && !isKey(nextSource)) {
          source = nextSource;
          i = nextRowIdx;
        }
      }
    }

    if (source && source.trim()) {
      // Final check: if source is a header keyword, skip it
      const lowerSource = source.toLowerCase().trim();
      if (HEADER_KEYWORDS.some(kw => lowerSource === kw.toLowerCase())) continue;
      
      rows.push({
        id: crypto.randomUUID(),
        key: key || undefined,
        source: source.trim(),
        translation: '',
        status: 'pending'
      });
    }
  }

  return rows;
}

/**
 * Parses tab-separated text or multi-line text from clipboard.
 */
export function parseClipboard(text: string): ParsedData {
  if (!text.trim()) return { headers: null, rawRows: [] };

  // Normalize: handle quoted cells and tabs
  const lines = text.split(/\r?\n/);
  const rawRows: string[][] = [];

  for (const line of lines) {
    if (!line.trim()) continue;
    // Simple tab split for now, but handle basic quotes if needed
    const cells = line.split('\t').map(c => {
      let trimmed = c.trim();
      if (trimmed.startsWith('"') && trimmed.endsWith('"')) {
        trimmed = trimmed.substring(1, trimmed.length - 1).replace(/""/g, '"');
      }
      return trimmed;
    });
    rawRows.push(cells);
  }

  let headers: string[] | null = null;
  if (rawRows.length > 0 && isHeaderRow(rawRows[0])) {
    headers = rawRows[0];
  }

  return { headers, rawRows };
}

/**
 * Parses files (.xlsx, .csv, .xliff, .xlf, .mqxliff)
 */
export async function parseFile(file: File): Promise<ParsedData> {
  const extension = file.name.split('.').pop()?.toLowerCase();

  if (extension === 'xlsx') {
    return parseExcel(file);
  } else if (extension === 'csv') {
    return parseCSV(file);
  } else  if (extension === 'xliff' || extension === 'xlf' || extension === 'mqxliff') {
    const rows = await parseXLIFF(file);
    const data = rows.map(r => [r]);
    return { headers: null, rawRows: data };
  }

  return { headers: null, rawRows: [] };
}

async function parseExcel(file: File): Promise<ParsedData> {
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data);
  const firstSheetName = workbook.SheetNames[0];
  const worksheet = workbook.Sheets[firstSheetName];
  const json = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });

  if (json.length === 0) return { headers: null, rawRows: [] };

  const rawRows = json as string[][];
  const headers = isHeaderRow(rawRows[0]) ? rawRows[0] : null;

  return { headers, rawRows };
}

async function parseCSV(file: File): Promise<ParsedData> {
  return new Promise((resolve) => {
    Papa.parse(file, {
      complete: (results) => {
        const rawRows = results.data as string[][];
        const headers = isHeaderRow(rawRows[0]) ? rawRows[0] : null;
        resolve({ headers, rawRows });
      },
      header: false,
    });
  });
}

async function parseXLIFF(file: File): Promise<string[]> {
  const text = await file.text();
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(text, "text/xml");
  const sourceNodes = xmlDoc.getElementsByTagName("source");
  
  const rows: string[] = [];
  for (let i = 0; i < sourceNodes.length; i++) {
    const content = sourceNodes[i].textContent?.trim();
    if (content) rows.push(content);
  }
  return rows;
}


