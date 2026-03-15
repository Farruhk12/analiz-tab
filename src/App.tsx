import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';
import { GoogleGenAI } from '@google/genai';
import { Upload, Play, CheckCircle, AlertCircle, Loader2, Square, Download } from 'lucide-react';

const apiKey = process.env.GEMINI_API_KEY;
const ai = apiKey ? new GoogleGenAI({ apiKey }) : null;

export default function App() {
  const [data, setData] = useState<any[]>([]);
  const [analyzedData, setAnalyzedData] = useState<any[]>([]);
  const [isAnalyzing, setIsAnalyzing] = useState(false);
  const [progress, setProgress] = useState(0);
  const [error, setError] = useState<string | null>(null);
  const [customInstruction, setCustomInstruction] = useState('');
  const abortRef = useRef(false);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const bstr = evt.target?.result;
        const wb = XLSX.read(bstr, { type: 'binary' });
        const wsname = wb.SheetNames[0];
        const ws = wb.Sheets[wsname];
        const parsedData = XLSX.utils.sheet_to_json(ws);
        setData(parsedData);
        setAnalyzedData([]);
        setProgress(0);
        setError(null);
      } catch (err) {
        setError('Ошибка при чтении файла. Убедитесь, что это корректный Excel файл.');
      }
    };
    reader.readAsBinaryString(file);
  };

  const analyzeData = async () => {
    if (data.length === 0) return;
    const aiClient = ai;
    if (!aiClient) {
      setError('Добавьте GEMINI_API_KEY в файл .env для работы анализа.');
      return;
    }
    setIsAnalyzing(true);
    setProgress(0);
    setError(null);
    abortRef.current = false;
    
    const newAnalyzedData: any[] = [];

    try {
      for (let i = 0; i < data.length; i++) {
        if (abortRef.current) break;
        
        const row = data[i];
        
        const instructionBlock = customInstruction.trim()
          ? `\n\nДополнительный запрос пользователя (на что обратить особое внимание):\n${customInstruction.trim()}\n`
          : '';

        const prompt = `
          Ты — ИИ-ассистент для исправления научных медицинских данных. Твоя задача — НЕ ТОЛЬКО находить ошибки, но ОБЯЗАТЕЛЬНО ИСПРАВЛЯТЬ их в данных.
          
          КРИТИЧЕСКИ ВАЖНО: Если ты обнаружил ошибку (неправдоподобный вес, рост, окружности, даты, опечатки) — ты ОБЯЗАН исправить значение в JSON. ЗАПРЕЩЕНО оставлять ошибочные данные без изменений. Используй медицинские нормы и здравый смысл для расчёта правдоподобных значений.
          
          Примеры: если вес 11 кг для ребёнка 11 лет — исправь на реалистичный (~35-45 кг). Если окружность бедра 7 см — исправь на нормальную (~50-80 см). Если дата в неправильном формате — приведи к единому виду.
          ${instructionBlock}
          Входные данные (JSON):
          ${JSON.stringify(row)}
          
          Верни ТОЛЬКО исправленный JSON объект. Все ошибочные значения ДОЛЖНЫ быть заменены на исправленные. В "_ai_comment" кратко перечисли, что именно изменил (например: "Вес 11→38 кг, окружность бедра 7→72 см"). Если ошибок нет — "_ai_comment": "Ошибок не найдено".
          Только чистый JSON, без markdown и комментариев.
        `;

        const response = await aiClient.models.generateContent({
          model: 'gemini-2.0-flash',
          contents: prompt,
          config: {
            responseMimeType: 'application/json',
          }
        });

        let correctedRow = row;
        try {
          if (response.text) {
             correctedRow = JSON.parse(response.text);
          }
        } catch (e) {
          console.error('Ошибка парсинга ответа ИИ для строки', i, e);
          correctedRow = { ...row, _ai_comment: 'Ошибка ИИ при анализе строки' };
        }

        newAnalyzedData.push(correctedRow);
        setAnalyzedData([...newAnalyzedData]);
        setProgress(Math.round(((i + 1) / data.length) * 100));
      }
    } catch (err) {
      setError('Произошла ошибка во время анализа. Пожалуйста, попробуйте еще раз.');
      console.error(err);
    } finally {
      setIsAnalyzing(false);
      abortRef.current = false;
    }
  };

  const stopAnalysis = () => {
    abortRef.current = true;
  };

  const exportToExcel = () => {
    const exportData = data.map((row, index) => {
      const analyzedRow = analyzedData[index];
      return analyzedRow ? { ...analyzedRow } : { ...row };
    });
    const ws = XLSX.utils.json_to_sheet(exportData);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Исправленные данные');
    const fileName = `исправленные_данные_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
  };

  const columns = data.length > 0 ? Object.keys(data[0]) : [];
  const analyzedColumns = analyzedData.length > 0 ? Object.keys(analyzedData[0]) : [];
  
  // Ensure _ai_comment is at the end if it exists
  const allColumnsSet = new Set([...columns, ...analyzedColumns]);
  const allColumns = Array.from(allColumnsSet).sort((a, b) => {
    if (a === '_ai_comment') return 1;
    if (b === '_ai_comment') return -1;
    return 0;
  });

  return (
    <div className="min-h-screen bg-slate-50 p-8 font-sans">
      <div className="max-w-7xl mx-auto space-y-8">
        <header className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100">
          <h1 className="text-2xl font-semibold text-slate-800">Анализатор научных данных (Ожирение у детей)</h1>
          <p className="text-slate-500 mt-2">Загрузите Excel таблицу с результатами анкетирования для автоматической проверки и исправления ИИ.</p>
        </header>

        <div className="bg-white p-6 rounded-2xl shadow-sm border border-slate-100 space-y-6">
          <div>
            <label className="block text-sm font-medium text-slate-700 mb-2">
              Дополнительный запрос (на что ориентироваться при анализе)
            </label>
            <textarea
              value={customInstruction}
              onChange={(e) => setCustomInstruction(e.target.value)}
              placeholder="Например: особое внимание уделить полям роста и веса, проверить даты рождения на корректность..."
              className="w-full px-4 py-3 rounded-xl border border-slate-200 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-200 outline-none transition-colors resize-y min-h-[80px] text-slate-700 placeholder:text-slate-400"
              rows={3}
              disabled={isAnalyzing}
            />
          </div>
          <div className="flex items-center gap-4">
            <label className="relative cursor-pointer bg-indigo-50 hover:bg-indigo-100 text-indigo-600 px-6 py-3 rounded-xl font-medium transition-colors flex items-center gap-2">
              <Upload className="w-5 h-5" />
              <span>Загрузить Excel (.xlsx, .csv)</span>
              <input 
                type="file" 
                accept=".xlsx, .xls, .csv" 
                className="hidden" 
                onChange={handleFileUpload}
                disabled={isAnalyzing}
              />
            </label>
            
            {data.length > 0 && (
              <>
                <button
                  onClick={analyzeData}
                  disabled={isAnalyzing}
                  className="bg-emerald-500 hover:bg-emerald-600 disabled:bg-slate-300 text-white px-6 py-3 rounded-xl font-medium transition-colors flex items-center gap-2"
                >
                  {isAnalyzing ? <Loader2 className="w-5 h-5 animate-spin" /> : <Play className="w-5 h-5" />}
                  <span>{isAnalyzing ? 'Анализ...' : 'Запустить анализ'}</span>
                </button>
                {isAnalyzing && (
                  <button
                    onClick={stopAnalysis}
                    className="bg-red-500 hover:bg-red-600 text-white px-6 py-3 rounded-xl font-medium transition-colors flex items-center gap-2"
                  >
                    <Square className="w-5 h-5" />
                    <span>Остановить анализ</span>
                  </button>
                )}
                {analyzedData.length > 0 && !isAnalyzing && (
                  <button
                    onClick={exportToExcel}
                    className="bg-indigo-500 hover:bg-indigo-600 text-white px-6 py-3 rounded-xl font-medium transition-colors flex items-center gap-2"
                  >
                    <Download className="w-5 h-5" />
                    <span>Выгрузить в Excel</span>
                  </button>
                )}
              </>
            )}
          </div>

          {error && (
            <div className="bg-red-50 text-red-600 p-4 rounded-xl flex items-center gap-2">
              <AlertCircle className="w-5 h-5" />
              {error}
            </div>
          )}

          {isAnalyzing && (
            <div className="space-y-2">
              <div className="flex justify-between text-sm font-medium text-slate-600">
                <span>Прогресс анализа</span>
                <span>{progress}%</span>
              </div>
              <div className="w-full bg-slate-100 rounded-full h-2.5 overflow-hidden">
                <div 
                  className="bg-emerald-500 h-2.5 rounded-full transition-all duration-300" 
                  style={{ width: `${progress}%` }}
                ></div>
              </div>
            </div>
          )}
        </div>

        {data.length > 0 && (
          <div className="bg-white rounded-2xl shadow-sm border border-slate-100 overflow-hidden">
            <div className="p-6 border-b border-slate-100 flex justify-between items-center">
              <h2 className="text-lg font-semibold text-slate-800">Данные таблицы ({data.length} строк)</h2>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm text-left">
                <thead className="text-xs text-slate-500 uppercase bg-slate-50 border-b border-slate-100">
                  <tr>
                    <th className="px-6 py-4 font-medium">Статус</th>
                    {allColumns.map((col) => (
                      <th key={col} className="px-6 py-4 font-medium whitespace-nowrap">{col}</th>
                    ))}
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {data.map((row, index) => {
                    const analyzedRow = analyzedData[index];
                    const isAnalyzed = !!analyzedRow;
                    const hasWarning = analyzedRow && analyzedRow._ai_comment;
                    
                    const displayRow = isAnalyzed ? analyzedRow : row;

                    return (
                      <tr key={index} className={isAnalyzed ? (hasWarning ? 'bg-amber-50/50' : 'bg-emerald-50/30') : 'hover:bg-slate-50'}>
                        <td className="px-6 py-4">
                          {isAnalyzed ? (
                            hasWarning ? 
                              <AlertCircle className="w-5 h-5 text-amber-500" title="Есть замечания ИИ" /> : 
                              <CheckCircle className="w-5 h-5 text-emerald-500" title="Проверено" />
                          ) : (
                            <span className="w-2 h-2 rounded-full bg-slate-300 block m-1.5"></span>
                          )}
                        </td>
                        {allColumns.map((col) => {
                          const originalValue = row[col];
                          const newValue = displayRow[col];
                          const isChanged = isAnalyzed && originalValue !== newValue && col !== '_ai_comment';

                          return (
                            <td key={col} className="px-6 py-4 whitespace-nowrap">
                              {col === '_ai_comment' && newValue ? (
                                <span className="text-amber-600 text-xs font-medium">{newValue}</span>
                              ) : (
                                <div className="flex flex-col">
                                  <span className={isChanged ? 'text-emerald-600 font-medium' : 'text-slate-700'}>
                                    {newValue !== undefined ? String(newValue) : '-'}
                                  </span>
                                  {isChanged && (
                                    <span className="text-xs text-slate-400 line-through mt-0.5">
                                      {originalValue !== undefined ? String(originalValue) : '-'}
                                    </span>
                                  )}
                                </div>
                              )}
                            </td>
                          );
                        })}
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
