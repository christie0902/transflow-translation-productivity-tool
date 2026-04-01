import { useState, useEffect, useRef, ChangeEvent } from 'react';
import { 
  Upload, 
  Clipboard, 
  Trash2, 
  Download, 
  Copy, 
  Play, 
  Check, 
  AlertCircle,
  ChevronRight,
  Languages,
  Edit3,
  X,
  Columns
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import * as XLSX from 'xlsx';
import { cn } from '../lib/utils';
import { protectTags, restoreTags } from '../lib/tagUtils';
import { parseClipboard, parseFile, detectSourceColumn, cleanParsedData, type TranslationRow, type ParsedData } from '../lib/parserUtils';
import { translateBatch } from '../lib/translationService';

const LANGUAGES = [
  { code: 'en', name: 'English' },
  { code: 'vi', name: 'Vietnamese' },
  { code: 'ko', name: 'Korean' },
  { code: 'es', name: 'Spanish' },
  { code: 'fr', name: 'French' },
  { code: 'de', name: 'German' },
  { code: 'ja', name: 'Japanese' },
  { code: 'zh', name: 'Chinese' },
];

export default function TranslationTool() {
  const [rows, setRows] = useState<TranslationRow[]>([]);
  const [sourceLang, setSourceLang] = useState('en');
  const [targetLang, setTargetLang] = useState('vi');
  const [isProcessing, setIsProcessing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [copyStatus, setCopyStatus] = useState<'idle' | 'success'>('idle');
  const [rowCopyStatus, setRowCopyStatus] = useState<Record<string, boolean>>({});
  
  // Column Selection State
  const [pendingData, setPendingData] = useState<ParsedData | null>(null);
  const [selectedColumn, setSelectedColumn] = useState<number>(0);
  const [hasHeader, setHasHeader] = useState<boolean>(true);
  const [previewRows, setPreviewRows] = useState<TranslationRow[]>([]);
  
  // Row Selection State
  const [selectedRowIds, setSelectedRowIds] = useState<Set<string>>(new Set());

  const fileInputRef = useRef<HTMLInputElement>(null);

  const getSourceLangName = () => LANGUAGES.find(l => l.code === sourceLang)?.name || '';

  // Handle Paste
  useEffect(() => {
    const handleGlobalPaste = (e: ClipboardEvent) => {
      const target = e.target as HTMLElement;
      if (target.tagName === 'INPUT' || target.tagName === 'TEXTAREA') return;

      const text = e.clipboardData?.getData('text');
      if (text) {
        const parsed = parseClipboard(text);
        processParsedData(parsed);
      }
    };

    window.addEventListener('paste', handleGlobalPaste);
    return () => window.removeEventListener('paste', handleGlobalPaste);
  }, [sourceLang]);

  // Update preview when selection changes
  useEffect(() => {
    if (pendingData) {
      const cleaned = cleanParsedData(pendingData.rawRows, selectedColumn, hasHeader);
      setPreviewRows(cleaned);
    }
  }, [pendingData, selectedColumn, hasHeader]);

  const processParsedData = (data: ParsedData) => {
    if (data.rawRows.length === 0) return;

    // If it's single column, just add it
    if (data.rawRows[0].length === 1) {
      const cleaned = cleanParsedData(data.rawRows, 0, false);
      setRows(prev => [...prev, ...cleaned]);
      return;
    }

    // Multiple columns: detect best and ask user
    const detectedIdx = detectSourceColumn(data.headers, data.rawRows, getSourceLangName());
    setPendingData(data);
    setSelectedColumn(detectedIdx);
    setHasHeader(!!data.headers);
  };

  const finalizePendingData = () => {
    setRows(prev => [...prev, ...previewRows]);
    setPendingData(null);
    setPreviewRows([]);
  };

  const removePreviewRow = (id: string) => {
    setPreviewRows(prev => prev.filter(r => r.id !== id));
  };


  const handleFileUpload = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      const parsed = await parseFile(file);
      processParsedData(parsed);
    } catch (error) {
      console.error("File upload failed:", error);
    }
    
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const clearAll = () => {
    if (confirm("Clear all data?")) {
      setRows([]);
      setSelectedRowIds(new Set());
      setProgress(0);
    }
  };

  const deleteRow = (id: string) => {
    setRows(prev => prev.filter(r => r.id !== id));
    setSelectedRowIds(prev => {
      const next = new Set(prev);
      next.delete(id);
      return next;
    });
  };

  const deleteSelectedRows = () => {
    if (selectedRowIds.size === 0) return;
    if (confirm(`Delete ${selectedRowIds.size} selected rows?`)) {
      setRows(prev => prev.filter(r => !selectedRowIds.has(r.id)));
      setSelectedRowIds(new Set());
    }
  };

  const toggleRowSelection = (id: string) => {
    setSelectedRowIds(prev => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleAllSelection = () => {
    if (selectedRowIds.size === rows.length) {
      setSelectedRowIds(new Set());
    } else {
      setSelectedRowIds(new Set(rows.map(r => r.id)));
    }
  };

  const runTranslation = async () => {
    if (rows.length === 0) return;
    setIsProcessing(true);
    setProgress(0);

    const BATCH_SIZE = 25;
    const updatedRows = [...rows];
    
    // Filter rows that need translation
    const rowsToTranslate = updatedRows.filter(r => !r.translation);
    const totalToTranslate = rowsToTranslate.length;
    
    if (totalToTranslate === 0) {
      setIsProcessing(false);
      return;
    }

    for (let i = 0; i < totalToTranslate; i += BATCH_SIZE) {
      const batch = rowsToTranslate.slice(i, i + BATCH_SIZE);
      
      // Protect tags
      const protectedBatches = batch.map(r => protectTags(r.source));
      const textsToTranslate = protectedBatches.map(pb => pb.protected);
      
      try {
        const results = await translateBatch(sourceLang, targetLang, textsToTranslate);
        
        // Restore tags and update rows
        results.forEach((translatedText, idx) => {
          const originalRow = batch[idx];
          const pb = protectedBatches[idx];
          const finalTranslation = restoreTags(translatedText, pb.tags);
          
          const rowIndex = updatedRows.findIndex(r => r.id === originalRow.id);
          if (rowIndex !== -1) {
            updatedRows[rowIndex].translation = finalTranslation;
          }
        });

        setRows([...updatedRows]);
        setProgress(Math.min(100, Math.round(((i + BATCH_SIZE) / totalToTranslate) * 100)));
      } catch (error) {
        console.error("Batch translation failed:", error);
      }
    }

    setIsProcessing(false);
  };

  const updateTranslation = (id: string, value: string) => {
    setRows(prev => prev.map(r => r.id === id ? { ...r, translation: value } : r));
  };

  const copyToClipboard = (type: 'all' | 'translation') => {
    let text = '';
    if (type === 'all') {
      text = rows.map(r => `${r.key || ''}\t${r.source}\t${r.translation}`).join('\n');
    } else {
      text = rows.map(r => r.translation).join('\n');
    }

    navigator.clipboard.writeText(text).then(() => {
      setCopyStatus('success');
      setTimeout(() => setCopyStatus('idle'), 2000);
    });
  };

  const copyRowTranslation = (id: string, text: string) => {
    if (!text) return;
    navigator.clipboard.writeText(text).then(() => {
      setRowCopyStatus(prev => ({ ...prev, [id]: true }));
      setTimeout(() => setRowCopyStatus(prev => ({ ...prev, [id]: false })), 2000);
    });
  };

  const exportExcel = () => {
    const data = rows.map(r => ({ Key: r.key || '', Source: r.source, Translation: r.translation }));
    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Translations");
    XLSX.writeFile(wb, "translations.xlsx");
  };

  return (
    <div className="min-h-screen bg-[#F9FAFB] text-[#111827] font-sans">
      {/* Header */}
      <header className="sticky top-0 z-20 bg-white border-b border-gray-200 px-6 py-4 flex items-center justify-between shadow-sm">
        <div className="flex items-center gap-3">
          <div className="w-10 h-10 bg-indigo-600 rounded-lg flex items-center justify-center text-white">
            <Languages size={24} />
          </div>
          <div>
            <h1 className="text-xl font-bold tracking-tight">TransFlow</h1>
            <p className="text-xs text-gray-500 font-medium uppercase tracking-wider">Translator Productivity Tool</p>
          </div>
        </div>

        <div className="flex items-center gap-4">
          <div className="flex items-center bg-gray-100 rounded-full p-1 border border-gray-200">
            <select 
              value={sourceLang} 
              onChange={(e) => setSourceLang(e.target.value)}
              className="bg-transparent text-sm font-medium px-3 py-1 outline-none cursor-pointer hover:bg-white rounded-full transition-colors"
            >
              {LANGUAGES.map(l => <option key={l.code} value={l.code}>{l.name}</option>)}
            </select>
            <ChevronRight size={14} className="text-gray-400 mx-1" />
            <select 
              value={targetLang} 
              onChange={(e) => setTargetLang(e.target.value)}
              className="bg-transparent text-sm font-medium px-3 py-1 outline-none cursor-pointer hover:bg-white rounded-full transition-colors"
            >
              {LANGUAGES.map(l => <option key={l.code} value={l.code}>{l.name}</option>)}
            </select>
          </div>

          <div className="h-8 w-px bg-gray-200" />

          <button 
            onClick={clearAll}
            className="p-2 text-gray-500 hover:text-red-600 hover:bg-red-50 rounded-lg transition-colors"
            title="Clear All"
          >
            <Trash2 size={20} />
          </button>
        </div>
      </header>

      <main className="max-w-7xl mx-auto p-6 space-y-6">
        {/* Action Bar */}
        <div className="flex flex-wrap items-center justify-between gap-4 bg-white p-4 rounded-xl border border-gray-200 shadow-sm">
          <div className="flex items-center gap-2">
            <button 
              onClick={() => fileInputRef.current?.click()}
              className="flex items-center gap-2 px-4 py-2 bg-indigo-50 text-indigo-700 font-semibold rounded-lg hover:bg-indigo-100 transition-colors text-sm"
            >
              <Upload size={18} />
              Upload File
            </button>
            <input 
              type="file" 
              ref={fileInputRef} 
              onChange={handleFileUpload} 
              className="hidden" 
              accept=".xlsx,.csv,.xliff,.xlf,.mqxliff"
            />
            <div className="text-xs text-gray-400 font-mono px-3 py-2 border border-dashed border-gray-300 rounded-lg">
              OR PRESS <kbd className="bg-gray-100 px-1 rounded border border-gray-300">CTRL+V</kbd> TO PASTE
            </div>
          </div>

          <div className="flex items-center gap-2">
            <AnimatePresence>
              {selectedRowIds.size > 0 && (
                <motion.button
                  initial={{ opacity: 0, scale: 0.9 }}
                  animate={{ opacity: 1, scale: 1 }}
                  exit={{ opacity: 0, scale: 0.9 }}
                  onClick={deleteSelectedRows}
                  className="flex items-center gap-2 px-4 py-2 bg-red-50 text-red-600 font-bold rounded-lg hover:bg-red-100 transition-colors text-sm"
                >
                  <Trash2 size={18} />
                  Delete Selected ({selectedRowIds.size})
                </motion.button>
              )}
            </AnimatePresence>

            <AnimatePresence>
              {rows.length > 0 && (
                <motion.div 
                  initial={{ opacity: 0, x: 20 }}
                  animate={{ opacity: 1, x: 0 }}
                  exit={{ opacity: 0, x: 20 }}
                  className="flex items-center gap-2"
                >
                  <button 
                    onClick={runTranslation}
                    disabled={isProcessing}
                    className={cn(
                      "flex items-center gap-2 px-6 py-2 rounded-lg font-bold text-sm transition-all shadow-md",
                      isProcessing 
                        ? "bg-gray-100 text-gray-400 cursor-not-allowed" 
                        : "bg-indigo-600 text-white hover:bg-indigo-700 active:scale-95"
                    )}
                  >
                    {isProcessing ? (
                      <>
                        <div className="w-4 h-4 border-2 border-indigo-400 border-t-white rounded-full animate-spin" />
                        Translating... {progress}%
                      </>
                    ) : (
                      <>
                        <Play size={18} fill="currentColor" />
                        Translate All
                      </>
                    )}
                  </button>

                  <div className="h-8 w-px bg-gray-200 mx-2" />

                  <div className="flex bg-gray-50 rounded-lg p-1 border border-gray-200">
                    <button 
                      onClick={() => copyToClipboard('all')}
                      className="flex items-center gap-2 px-3 py-1.5 text-xs font-bold text-gray-600 hover:bg-white rounded-md transition-all"
                    >
                      {copyStatus === 'success' ? <Check size={14} className="text-green-600" /> : <Copy size={14} />}
                      Copy Table
                    </button>
                    <button 
                      onClick={() => copyToClipboard('translation')}
                      className="flex items-center gap-2 px-3 py-1.5 text-xs font-bold text-gray-600 hover:bg-white rounded-md transition-all border-l border-gray-200"
                    >
                      {copyStatus === 'success' ? <Check size={14} className="text-green-600" /> : <Copy size={14} />}
                      Copy Translations
                    </button>
                    <button 
                      onClick={exportExcel}
                      className="flex items-center gap-2 px-3 py-1.5 text-xs font-bold text-gray-600 hover:bg-white rounded-md transition-all border-l border-gray-200"
                    >
                      <Download size={14} />
                      Export XLSX
                    </button>
                  </div>
                </motion.div>
              )}
            </AnimatePresence>
          </div>
        </div>

        {/* Table Area */}
        <div className="bg-white rounded-xl border border-gray-200 shadow-sm overflow-hidden">
          {rows.length === 0 ? (
            <div className="flex flex-col items-center justify-center py-32 text-center">
              <div className="w-20 h-20 bg-gray-50 rounded-full flex items-center justify-center text-gray-300 mb-4">
                <Clipboard size={40} />
              </div>
              <h3 className="text-lg font-semibold text-gray-900">No content yet</h3>
              <p className="text-gray-500 max-w-xs mt-2">
                Paste text from memoQ/Excel or upload a file to get started.
              </p>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-sm">
                <thead>
                  <tr className="bg-gray-50 border-b border-gray-200">
                    <th className="w-12 py-3 px-4">
                      <input 
                        type="checkbox" 
                        checked={selectedRowIds.size === rows.length && rows.length > 0}
                        onChange={toggleAllSelection}
                        className="w-4 h-4 rounded border-gray-300 text-indigo-600 focus:ring-indigo-500"
                      />
                    </th>
                    <th className="w-12 py-3 px-2 text-left font-mono text-[10px] text-gray-400 uppercase tracking-widest">#</th>
                    <th className="w-1/4 py-3 px-4 text-left font-bold text-gray-400 uppercase tracking-wider">Key</th>
                    <th className="py-3 px-4 text-left font-bold text-gray-600 uppercase tracking-wider">Source Text</th>
                    <th className="py-3 px-4 text-left font-bold text-indigo-600 uppercase tracking-wider">Baseline Translation</th>
                    <th className="w-12 py-3 px-4"></th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-gray-100">
                  {rows.map((row, idx) => (
                    <tr 
                      key={row.id} 
                      className={cn(
                        "group transition-colors",
                        selectedRowIds.has(row.id) ? "bg-indigo-50/50" : "hover:bg-gray-50/50"
                      )}
                    >
                      <td className="py-4 px-4 align-top">
                        <input 
                          type="checkbox" 
                          checked={selectedRowIds.has(row.id)}
                          onChange={() => toggleRowSelection(row.id)}
                          className="w-4 h-4 rounded border-gray-300 text-indigo-600 focus:ring-indigo-500"
                        />
                      </td>
                      <td className="py-4 px-2 font-mono text-[11px] text-gray-400 align-top">{idx + 1}</td>
                      <td className="py-4 px-4 align-top">
                        <div className="font-mono text-[10px] text-indigo-600 bg-indigo-50/50 px-2 py-1 rounded border border-indigo-100 break-all">
                          {row.key || <span className="text-gray-300 italic">No Key</span>}
                        </div>
                      </td>
                      <td className="py-4 px-4 text-gray-800 align-top whitespace-pre-wrap leading-relaxed min-w-[250px]">
                        {row.source}
                      </td>
                      <td className="py-3 px-4 align-top min-w-[300px]">
                        <div className="relative group/cell">
                          <textarea
                            value={row.translation}
                            onChange={(e) => updateTranslation(row.id, e.target.value)}
                            placeholder={isProcessing ? "Translating..." : "Translation will appear here..."}
                            className={cn(
                              "w-full min-h-[80px] p-3 rounded-lg border bg-transparent resize-none focus:ring-2 focus:ring-indigo-500 focus:border-indigo-500 outline-none transition-all leading-relaxed",
                              row.translation ? "border-transparent bg-gray-50/50" : "border-dashed border-gray-200"
                            )}
                          />
                          <div className="absolute top-2 right-2 flex items-center gap-1 opacity-0 group-hover/cell:opacity-100 transition-opacity">
                            {row.translation && (
                              <button 
                                onClick={() => copyRowTranslation(row.id, row.translation)}
                                className="p-1.5 bg-white border border-gray-200 rounded shadow-sm text-gray-500 hover:text-indigo-600 transition-colors"
                                title="Copy translation"
                              >
                                {rowCopyStatus[row.id] ? <Check size={14} className="text-green-600" /> : <Copy size={14} />}
                              </button>
                            )}
                            <div className="p-1.5 text-gray-300">
                              <Edit3 size={14} />
                            </div>
                          </div>
                        </div>
                      </td>
                      <td className="py-4 px-4 align-top">
                        <button 
                          onClick={() => deleteRow(row.id)}
                          className="p-1.5 text-gray-300 hover:text-red-500 transition-colors"
                          title="Remove row"
                        >
                          <X size={18} />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>

        {/* Footer Info */}
        {rows.length > 0 && (
          <div className="flex items-center justify-between text-xs text-gray-400 font-medium uppercase tracking-widest px-2">
            <div className="flex items-center gap-4">
              <span>Total Rows: {rows.length}</span>
              <span>Translated: {rows.filter(r => r.translation).length}</span>
            </div>
            <div className="flex items-center gap-1 text-indigo-400">
              <AlertCircle size={12} />
              <span>Gemini Flash Engine (Literal Mode)</span>
            </div>
          </div>
        )}
      </main>

      {/* Column Selection Modal */}
      <AnimatePresence>
        {pendingData && (
          <div className="fixed inset-0 z-50 flex items-center justify-center p-6 bg-black/40 backdrop-blur-sm">
            <motion.div 
              initial={{ opacity: 0, scale: 0.95, y: 20 }}
              animate={{ opacity: 1, scale: 1, y: 0 }}
              exit={{ opacity: 0, scale: 0.95, y: 20 }}
              className="bg-white rounded-2xl shadow-2xl border border-gray-200 w-full max-w-2xl overflow-hidden"
            >
              <div className="px-6 py-4 border-b border-gray-100 flex items-center justify-between bg-indigo-50/50">
                <div className="flex items-center gap-3">
                  <div className="p-2 bg-indigo-600 text-white rounded-lg">
                    <Columns size={20} />
                  </div>
                  <h2 className="text-lg font-bold text-gray-900">Select Source Column</h2>
                </div>
                <button onClick={() => setPendingData(null)} className="text-gray-400 hover:text-gray-600">
                  <X size={20} />
                </button>
              </div>

              <div className="p-6 space-y-6">
                <div className="flex items-center justify-between bg-gray-50 p-4 rounded-xl border border-gray-100">
                  <div className="space-y-1">
                    <h3 className="text-sm font-bold text-gray-900">Header Row Present</h3>
                    <p className="text-xs text-gray-500">Treat the first row as headers and skip it.</p>
                  </div>
                  <button 
                    onClick={() => setHasHeader(!hasHeader)}
                    className={cn(
                      "relative inline-flex h-6 w-11 items-center rounded-full transition-colors focus:outline-none",
                      hasHeader ? "bg-indigo-600" : "bg-gray-200"
                    )}
                  >
                    <span className={cn(
                      "inline-block h-4 w-4 transform rounded-full bg-white transition-transform",
                      hasHeader ? "translate-x-6" : "translate-x-1"
                    )} />
                  </button>
                </div>

                <div className="space-y-2">
                  <label className="text-sm font-bold text-gray-700">Select Source Column</label>
                  <select 
                    value={selectedColumn}
                    onChange={(e) => setSelectedColumn(Number(e.target.value))}
                    className="w-full p-3 bg-white border border-gray-200 rounded-xl outline-none focus:ring-2 focus:ring-indigo-500 transition-all font-medium"
                  >
                    {pendingData.rawRows[0].map((cell, idx) => (
                      <option key={idx} value={idx}>
                        Column {idx + 1}: {cell || `(Empty)`}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="space-y-3">
                  <div className="flex items-center justify-between">
                    <h3 className="text-sm font-bold text-gray-700 uppercase tracking-wider">Extracted Rows Preview ({previewRows.length})</h3>
                    <p className="text-[10px] text-gray-400">Verify keys and source text before confirming</p>
                  </div>
                  <div className="bg-gray-50 rounded-xl border border-gray-100 overflow-hidden">
                    <div className="max-h-[300px] overflow-y-auto">
                      <table className="w-full text-xs">
                        <thead className="bg-gray-100/50 sticky top-0">
                          <tr>
                            <th className="py-2 px-3 text-left font-bold text-gray-500 w-1/3">Key</th>
                            <th className="py-2 px-3 text-left font-bold text-gray-500">Source Text</th>
                            <th className="w-8"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-gray-100">
                          {previewRows.length === 0 ? (
                            <tr>
                              <td colSpan={3} className="py-8 text-center text-gray-400 italic">
                                No valid data rows detected in this column.
                              </td>
                            </tr>
                          ) : (
                            previewRows.map((row) => (
                              <tr key={row.id} className="hover:bg-white transition-colors">
                                <td className="py-2 px-3 font-mono text-[10px] text-indigo-600 break-all">
                                  {row.key || <span className="text-gray-300 italic">None</span>}
                                </td>
                                <td className="py-2 px-3 text-gray-700 line-clamp-2">
                                  {row.source}
                                </td>
                                <td className="py-2 px-3">
                                  <button 
                                    onClick={() => removePreviewRow(row.id)}
                                    className="p-1 text-gray-300 hover:text-red-500"
                                  >
                                    <X size={14} />
                                  </button>
                                </td>
                              </tr>
                            ))
                          )}
                        </tbody>
                      </table>
                    </div>
                  </div>
                </div>
              </div>

              <div className="px-6 py-4 bg-gray-50 border-t border-gray-100 flex justify-end gap-3">
                <button 
                  onClick={() => setPendingData(null)}
                  className="px-4 py-2 text-sm font-bold text-gray-500 hover:text-gray-700"
                >
                  Cancel
                </button>
                <button 
                  onClick={finalizePendingData}
                  className="px-6 py-2 bg-indigo-600 text-white text-sm font-bold rounded-lg hover:bg-indigo-700 shadow-md active:scale-95 transition-all"
                >
                  Confirm & Extract
                </button>
              </div>
            </motion.div>
          </div>
        )}
      </AnimatePresence>
    </div>
  );
}

