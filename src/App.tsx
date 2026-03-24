import React, { useState, useCallback, useRef } from 'react';
import * as XLSX from 'xlsx';
import { 
  FileSpreadsheet, 
  Download, 
  Upload, 
  FileText, 
  AlertCircle, 
  CheckCircle2, 
  X,
  Table as TableIcon
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';

interface SheetData {
  name: string;
  csv: string;
  preview: any[][];
}

export default function App() {
  const [file, setFile] = useState<File | null>(null);
  const [sheets, setSheets] = useState<SheetData[]>([]);
  const [selectedSheetIndex, setSelectedSheetIndex] = useState<number>(0);
  const [isDragging, setIsDragging] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const processFile = async (file: File) => {
    setError(null);
    if (!file.name.match(/\.(xlsx|xls)$/)) {
      setError('Por favor, selecciona un archivo de Excel válido (.xlsx o .xls)');
      return;
    }

    try {
      const data = await file.arrayBuffer();
      const workbook = XLSX.read(data);
      
      const processedSheets: SheetData[] = workbook.SheetNames.map(name => {
        const worksheet = workbook.Sheets[name];
        const csv = XLSX.utils.sheet_to_csv(worksheet);
        const preview = XLSX.utils.sheet_to_json(worksheet, { header: 1 }) as any[][];
        return { name, csv, preview: preview.slice(0, 10) }; // Preview first 10 rows
      });

      setFile(file);
      setSheets(processedSheets);
      setSelectedSheetIndex(0);
    } catch (err) {
      console.error(err);
      setError('Error al procesar el archivo. Asegúrate de que no esté dañado.');
    }
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const droppedFile = e.dataTransfer.files[0];
    if (droppedFile) processFile(droppedFile);
  }, []);

  const onFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (selectedFile) processFile(selectedFile);
  };

  const downloadCsv = () => {
    if (sheets.length === 0) return;
    const currentSheet = sheets[selectedSheetIndex];
    const blob = new Blob([currentSheet.csv], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.setAttribute('href', url);
    link.setAttribute('download', `${file?.name.split('.')[0]}_${currentSheet.name}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  };

  const reset = () => {
    setFile(null);
    setSheets([]);
    setSelectedSheetIndex(0);
    setError(null);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  return (
    <div className="min-h-screen bg-[#F8FAFC] text-slate-900 font-sans selection:bg-emerald-100">
      {/* Header */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-5xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="bg-emerald-500 p-2 rounded-lg">
              <FileSpreadsheet className="text-white w-5 h-5" />
            </div>
            <h1 className="font-bold text-xl tracking-tight text-slate-800">Excel2CSV</h1>
          </div>
          <div className="text-xs font-medium text-slate-400 uppercase tracking-widest">
            Herramienta de Conversión
          </div>
        </div>
      </header>

      <main className="max-w-5xl mx-auto px-4 py-12">
        <motion.div 
          initial={{ opacity: 0, y: 20 }}
          animate={{ opacity: 1, y: 0 }}
          className="text-center mb-12"
        >
          <h2 className="text-4xl font-extrabold text-slate-900 mb-4 tracking-tight">
            Convierte tus hojas de cálculo en segundos
          </h2>
          <p className="text-lg text-slate-500 max-w-2xl mx-auto">
            Sube tu archivo de Microsoft Excel y descárgalo instantáneamente en formato CSV. 
            Seguro, rápido y directamente en tu navegador.
          </p>
        </motion.div>

        <AnimatePresence mode="wait">
          {!file ? (
            <motion.div
              key="uploader"
              initial={{ opacity: 0, scale: 0.95 }}
              animate={{ opacity: 1, scale: 1 }}
              exit={{ opacity: 0, scale: 0.95 }}
              className={`
                relative border-2 border-dashed rounded-3xl p-12 transition-all duration-300
                ${isDragging 
                  ? 'border-emerald-500 bg-emerald-50/50 scale-[1.02]' 
                  : 'border-slate-200 bg-white hover:border-emerald-400 hover:bg-slate-50/50'}
              `}
              onDragOver={(e) => { e.preventDefault(); setIsDragging(true); }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={onDrop}
              onClick={() => fileInputRef.current?.click()}
            >
              <input 
                type="file" 
                ref={fileInputRef}
                onChange={onFileChange}
                accept=".xlsx, .xls"
                className="hidden"
              />
              <div className="flex flex-col items-center gap-6 cursor-pointer">
                <div className={`
                  w-20 h-20 rounded-full flex items-center justify-center transition-colors duration-300
                  ${isDragging ? 'bg-emerald-500 text-white' : 'bg-slate-100 text-slate-400'}
                `}>
                  <Upload className="w-10 h-10" />
                </div>
                <div className="text-center">
                  <p className="text-xl font-semibold text-slate-700 mb-1">
                    Arrastra tu archivo aquí
                  </p>
                  <p className="text-slate-400">
                    o haz clic para buscar en tu equipo
                  </p>
                </div>
                <div className="flex gap-3">
                  <span className="px-3 py-1 bg-slate-100 text-slate-500 text-xs font-bold rounded-full uppercase tracking-wider">XLSX</span>
                  <span className="px-3 py-1 bg-slate-100 text-slate-500 text-xs font-bold rounded-full uppercase tracking-wider">XLS</span>
                </div>
              </div>
            </motion.div>
          ) : (
            <motion.div
              key="results"
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="space-y-8"
            >
              {/* File Info Card */}
              <div className="bg-white rounded-2xl border border-slate-200 p-6 flex items-center justify-between shadow-sm">
                <div className="flex items-center gap-4">
                  <div className="bg-emerald-100 p-3 rounded-xl">
                    <FileText className="text-emerald-600 w-6 h-6" />
                  </div>
                  <div>
                    <h3 className="font-bold text-slate-800">{file.name}</h3>
                    <p className="text-sm text-slate-400">{(file.size / 1024).toFixed(2)} KB</p>
                  </div>
                </div>
                <button 
                  onClick={reset}
                  className="p-2 hover:bg-slate-100 rounded-full text-slate-400 transition-colors"
                >
                  <X className="w-5 h-5" />
                </button>
              </div>

              {/* Sheet Selector */}
              {sheets.length > 1 && (
                <div className="flex flex-wrap gap-2">
                  {sheets.map((sheet, idx) => (
                    <button
                      key={idx}
                      onClick={() => setSelectedSheetIndex(idx)}
                      className={`
                        px-4 py-2 rounded-xl text-sm font-semibold transition-all
                        ${selectedSheetIndex === idx 
                          ? 'bg-emerald-500 text-white shadow-lg shadow-emerald-200' 
                          : 'bg-white border border-slate-200 text-slate-600 hover:border-emerald-300'}
                      `}
                    >
                      {sheet.name}
                    </button>
                  ))}
                </div>
              )}

              {/* Preview & Action */}
              <div className="bg-white rounded-3xl border border-slate-200 overflow-hidden shadow-sm">
                <div className="p-6 border-b border-slate-100 flex items-center justify-between bg-slate-50/50">
                  <div className="flex items-center gap-2 text-slate-600">
                    <TableIcon className="w-4 h-4" />
                    <span className="text-sm font-bold uppercase tracking-wider">Vista Previa</span>
                  </div>
                  <button
                    onClick={downloadCsv}
                    className="flex items-center gap-2 bg-slate-900 text-white px-6 py-3 rounded-xl font-bold hover:bg-emerald-600 transition-all active:scale-95 shadow-lg shadow-slate-200"
                  >
                    <Download className="w-4 h-4" />
                    Descargar CSV
                  </button>
                </div>
                
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="bg-slate-50">
                        {sheets[selectedSheetIndex].preview[0]?.map((_, i) => (
                          <th key={i} className="px-4 py-3 text-[10px] font-bold text-slate-400 uppercase tracking-widest border-b border-slate-100">
                            Col {i + 1}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      {sheets[selectedSheetIndex].preview.map((row, rowIndex) => (
                        <tr key={rowIndex} className="group hover:bg-emerald-50/30 transition-colors">
                          {row.map((cell, cellIndex) => (
                            <td key={cellIndex} className="px-4 py-3 text-sm text-slate-600 border-b border-slate-50 whitespace-nowrap">
                              {cell?.toString() || '-'}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                  {sheets[selectedSheetIndex].preview.length === 0 && (
                    <div className="p-12 text-center text-slate-400 italic">
                      Esta hoja está vacía
                    </div>
                  )}
                </div>
                <div className="p-4 bg-slate-50 text-[10px] text-slate-400 font-medium uppercase tracking-widest text-center">
                  Mostrando las primeras 10 filas
                </div>
              </div>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Error Message */}
        <AnimatePresence>
          {error && (
            <motion.div
              initial={{ opacity: 0, y: 10 }}
              animate={{ opacity: 1, y: 0 }}
              exit={{ opacity: 0, y: 10 }}
              className="mt-6 p-4 bg-rose-50 border border-rose-100 rounded-2xl flex items-center gap-3 text-rose-600"
            >
              <AlertCircle className="w-5 h-5 shrink-0" />
              <p className="text-sm font-medium">{error}</p>
            </motion.div>
          )}
        </AnimatePresence>

        {/* Features Grid */}
        {!file && (
          <div className="grid md:grid-cols-3 gap-8 mt-24">
            {[
              { 
                icon: <CheckCircle2 className="text-emerald-500" />, 
                title: "Privacidad Total", 
                desc: "Tus archivos nunca salen de tu navegador. El procesamiento es local." 
              },
              { 
                icon: <TableIcon className="text-emerald-500" />, 
                title: "Multisheet", 
                desc: "Soporte para archivos con múltiples hojas de trabajo." 
              },
              { 
                icon: <Download className="text-emerald-500" />, 
                title: "Descarga Directa", 
                desc: "Convierte y descarga en un solo clic sin esperas." 
              }
            ].map((feature, i) => (
              <div key={i} className="bg-white p-8 rounded-3xl border border-slate-100 shadow-sm hover:shadow-md transition-shadow">
                <div className="mb-4">{feature.icon}</div>
                <h4 className="font-bold text-slate-800 mb-2">{feature.title}</h4>
                <p className="text-sm text-slate-500 leading-relaxed">{feature.desc}</p>
              </div>
            ))}
          </div>
        )}
      </main>

      <footer className="max-w-5xl mx-auto px-4 py-12 border-t border-slate-200 mt-12 text-center">
        <p className="text-slate-400 text-sm">
          &copy; {new Date().getFullYear()} Excel2CSV. Herramienta gratuita de conversión.
        </p>
      </footer>
    </div>
  );
}
