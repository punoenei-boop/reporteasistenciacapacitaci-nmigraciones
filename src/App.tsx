import React, { useState, useCallback, useMemo } from 'react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer,
  LineChart, Line, PieChart, Pie, Cell, AreaChart, Area
} from 'recharts';
import { 
  Upload, FileText, BarChart3, PieChart as PieChartIcon, 
  TrendingUp, Table as TableIcon, X, Filter, Download,
  ChevronRight, ChevronDown, Info
} from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { cn } from './lib/utils';
import { DataRow, ColumnMetadata, DashboardState } from './types';

const COLORS = ['#3b82f6', '#10b981', '#f59e0b', '#ef4444', '#8b5cf6', '#ec4899', '#06b6d4'];

export default function App() {
  const [state, setState] = useState<DashboardState | null>(null);
  const [isDragging, setIsDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const processData = (data: any[], fileName: string) => {
    if (!data || data.length === 0) {
      setError('El archivo está vacío o no tiene un formato válido.');
      return;
    }

    const columns: ColumnMetadata[] = Object.keys(data[0]).map(key => {
      const values = data.map(row => row[key]).filter(v => v !== null && v !== undefined && v !== '');
      const sample = values[0];
      const lowerKey = key.toLowerCase();
      
      // Palabras clave que indican que una columna no debe ser sumada (fechas, años, IDs)
      const isDateOrIdName = 
        lowerKey.includes('fecha') || lowerKey.includes('date') || 
        lowerKey.includes('año') || lowerKey.includes('year') || 
        lowerKey.includes('mes') || lowerKey.includes('month') ||
        lowerKey.includes('id') || lowerKey.includes('código') || lowerKey.includes('code');

      let type: 'number' | 'string' | 'date' | 'boolean' = 'string';
      
      if (sample instanceof Date) {
        type = 'date';
      } else if (typeof sample === 'string' && !isNaN(Date.parse(sample)) && isNaN(Number(sample))) {
        type = 'date';
      } else if (typeof sample === 'number') {
        // Si parece una fecha o ID por el nombre, lo tratamos como string para evitar sumas sin sentido
        type = isDateOrIdName ? 'string' : 'number';
      } else if (typeof sample === 'boolean') {
        type = 'boolean';
      } else if (typeof sample === 'string' && !isNaN(Number(sample))) {
        type = isDateOrIdName ? 'string' : 'number';
      }

      return {
        name: key,
        type,
        isUnique: new Set(values).size === values.length,
        sampleValues: values.slice(0, 5)
      };
    });

    setState({ data, columns, fileName });
    setLoading(false);
  };

  const handleFileUpload = (file: File) => {
    setLoading(true);
    setError(null);
    const reader = new FileReader();

    if (file.name.endsWith('.csv')) {
      Papa.parse(file, {
        header: true,
        dynamicTyping: true,
        skipEmptyLines: true,
        complete: (results) => processData(results.data, file.name),
        error: (err) => {
          setError(`Error al leer CSV: ${err.message}`);
          setLoading(false);
        }
      });
    } else if (file.name.endsWith('.xls') || file.name.endsWith('.xlsx')) {
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target?.result as ArrayBuffer);
          const workbook = XLSX.read(data, { type: 'array' });
          const firstSheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[firstSheetName];
          const jsonData = XLSX.utils.sheet_to_json(worksheet);
          processData(jsonData, file.name);
        } catch (err) {
          setError('Error al procesar el archivo Excel.');
          setLoading(false);
        }
      };
      reader.readAsArrayBuffer(file);
    } else {
      setError('Formato de archivo no soportado. Use .csv, .xls o .xlsx');
      setLoading(false);
    }
  };

  const onDrop = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
    const file = e.dataTransfer.files[0];
    if (file) handleFileUpload(file);
  }, []);

  const onDragOver = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(true);
  }, []);

  const onDragLeave = useCallback((e: React.DragEvent) => {
    e.preventDefault();
    setIsDragging(false);
  }, []);

  const reset = () => {
    setState(null);
    setError(null);
  };

  return (
    <div className="min-h-screen bg-[#f8fafc] text-slate-900 font-sans">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-10">
        <div className="max-w-7xl mx-auto px-4 h-16 flex items-center justify-between">
          <div className="flex items-center gap-2">
            <div className="bg-blue-600 p-2 rounded-lg">
              <BarChart3 className="text-white w-5 h-5" />
            </div>
            <h1 className="font-bold text-xl tracking-tight">Smart Dash</h1>
          </div>
          {state && (
            <button 
              onClick={reset}
              className="text-sm font-medium text-slate-500 hover:text-slate-800 transition-colors flex items-center gap-1"
            >
              <X className="w-4 h-4" />
              Cambiar archivo
            </button>
          )}
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 py-8">
        {!state ? (
          <div className="max-w-2xl mx-auto mt-12">
            <div className="text-center mb-10">
              <h2 className="text-4xl font-extrabold text-slate-900 mb-4">Analiza tus datos al instante</h2>
              <p className="text-lg text-slate-600">Sube un archivo Excel o CSV y generaremos un dashboard interactivo para ti.</p>
            </div>

            <div
              onDrop={onDrop}
              onDragOver={onDragOver}
              onDragLeave={onDragLeave}
              className={cn(
                "relative border-2 border-dashed rounded-2xl p-12 transition-all duration-200 flex flex-col items-center justify-center bg-white shadow-sm",
                isDragging ? "border-blue-500 bg-blue-50 scale-[1.02]" : "border-slate-300 hover:border-slate-400"
              )}
            >
              <input
                type="file"
                accept=".csv,.xls,.xlsx"
                onChange={(e) => e.target.files?.[0] && handleFileUpload(e.target.files[0])}
                className="absolute inset-0 w-full h-full opacity-0 cursor-pointer"
              />
              <div className="bg-blue-50 p-4 rounded-full mb-6">
                <Upload className="w-10 h-10 text-blue-600" />
              </div>
              <p className="text-xl font-semibold text-slate-800 mb-2">
                {loading ? "Procesando..." : "Arrastra tu archivo aquí"}
              </p>
              <p className="text-slate-500">o haz clic para seleccionar (CSV, XLSX, XLS)</p>
              
              {loading && (
                <div className="mt-6 w-full max-w-xs bg-slate-100 rounded-full h-2 overflow-hidden">
                  <motion.div 
                    initial={{ width: 0 }}
                    animate={{ width: "100%" }}
                    transition={{ duration: 1.5, repeat: Infinity }}
                    className="bg-blue-600 h-full"
                  />
                </div>
              )}
            </div>

            {error && (
              <motion.div 
                initial={{ opacity: 0, y: 10 }}
                animate={{ opacity: 1, y: 0 }}
                className="mt-6 p-4 bg-red-50 border border-red-200 rounded-xl text-red-700 flex items-center gap-3"
              >
                <Info className="w-5 h-5 flex-shrink-0" />
                <p>{error}</p>
              </motion.div>
            )}

            <div className="mt-16 grid grid-cols-1 md:grid-cols-3 gap-8">
              <div className="flex flex-col items-center text-center">
                <div className="bg-white p-3 rounded-xl shadow-sm mb-4 border border-slate-100">
                  <TrendingUp className="w-6 h-6 text-blue-600" />
                </div>
                <h3 className="font-bold mb-2">Tendencias Automáticas</h3>
                <p className="text-sm text-slate-500">Identificamos automáticamente las mejores visualizaciones para tus datos.</p>
              </div>
              <div className="flex flex-col items-center text-center">
                <div className="bg-white p-3 rounded-xl shadow-sm mb-4 border border-slate-100">
                  <Filter className="w-6 h-6 text-emerald-600" />
                </div>
                <h3 className="font-bold mb-2">Filtros Inteligentes</h3>
                <p className="text-sm text-slate-500">Explora tus datos con filtros dinámicos y segmentación.</p>
              </div>
              <div className="flex flex-col items-center text-center">
                <div className="bg-white p-3 rounded-xl shadow-sm mb-4 border border-slate-100">
                  <Download className="w-6 h-6 text-amber-600" />
                </div>
                <h3 className="font-bold mb-2">Exportación Fácil</h3>
                <p className="text-sm text-slate-500">Lleva tus insights a donde necesites con un solo clic.</p>
              </div>
            </div>
          </div>
        ) : (
          <Dashboard state={state} />
        )}
      </main>
    </div>
  );
}

function Dashboard({ state }: { state: DashboardState }) {
  const [activeTab, setActiveTab] = useState<'overview' | 'table'>('overview');
  const [selectedX, setSelectedX] = useState<string>(state.columns.find(c => c.type === 'string' || c.type === 'date')?.name || state.columns[0].name);
  const [selectedY, setSelectedY] = useState<string>(state.columns.find(c => c.type === 'number')?.name || state.columns[0].name);
  const [aggregation, setAggregation] = useState<'sum' | 'count' | 'avg'>('sum');

  const numericColumns = useMemo(() => state.columns.filter(c => c.type === 'number'), [state.columns]);
  const categoricalColumns = useMemo(() => state.columns.filter(c => c.type === 'string' || c.type === 'date'), [state.columns]);

  const stats = useMemo(() => {
    return numericColumns.map(col => {
      const values = state.data.map(r => Number(r[col.name])).filter(v => !isNaN(v));
      const sum = values.reduce((a, b) => a + b, 0);
      const avg = sum / values.length;
      return {
        name: col.name,
        sum: sum.toLocaleString(),
        avg: avg.toFixed(2),
        max: Math.max(...values).toLocaleString(),
        min: Math.min(...values).toLocaleString()
      };
    });
  }, [state.data, numericColumns]);

  const chartData = useMemo(() => {
    const groups: { [key: string]: { total: number, count: number } } = {};
    
    state.data.forEach(row => {
      const xVal = String(row[selectedX] || 'N/A');
      const yVal = Number(row[selectedY]) || 0;
      
      if (!groups[xVal]) {
        groups[xVal] = { total: 0, count: 0 };
      }
      groups[xVal].total += yVal;
      groups[xVal].count += 1;
    });

    const result = Object.entries(groups).map(([name, stats]) => {
      let value = stats.total;
      if (aggregation === 'count') value = stats.count;
      if (aggregation === 'avg') value = stats.total / stats.count;
      return { name, value };
    });

    // Sort by date if X is a date column, otherwise sort by value descending
    const isDate = state.columns.find(c => c.name === selectedX)?.type === 'date';
    
    if (isDate) {
      return result.sort((a, b) => new Date(a.name).getTime() - new Date(b.name).getTime()).slice(0, 30);
    }
    
    return result.sort((a, b) => b.value - a.value).slice(0, 15);
  }, [state.data, selectedX, selectedY, aggregation, state.columns]);

  return (
    <div className="space-y-8 animate-in fade-in duration-500">
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div>
          <div className="flex items-center gap-2 text-slate-500 text-sm mb-1">
            <FileText className="w-4 h-4" />
            <span>{state.fileName}</span>
            <span className="mx-1">•</span>
            <span>{state.data.length} filas</span>
          </div>
          <h2 className="text-3xl font-bold text-slate-900">Análisis de Datos</h2>
        </div>
        
        <div className="flex bg-white p-1 rounded-xl border border-slate-200 shadow-sm">
          <button
            onClick={() => setActiveTab('overview')}
            className={cn(
              "px-4 py-2 rounded-lg text-sm font-medium transition-all",
              activeTab === 'overview' ? "bg-blue-600 text-white shadow-md" : "text-slate-600 hover:bg-slate-50"
            )}
          >
            Dashboard
          </button>
          <button
            onClick={() => setActiveTab('table')}
            className={cn(
              "px-4 py-2 rounded-lg text-sm font-medium transition-all",
              activeTab === 'table' ? "bg-blue-600 text-white shadow-md" : "text-slate-600 hover:bg-slate-50"
            )}
          >
            Tabla de Datos
          </button>
        </div>
      </div>

      {activeTab === 'overview' ? (
        <div className="space-y-8">
          {/* Summary Cards */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
            <motion.div
              initial={{ opacity: 0, y: 20 }}
              animate={{ opacity: 1, y: 0 }}
              className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm"
            >
              <p className="text-sm font-medium text-slate-500 mb-1 truncate">Total de Registros</p>
              <h3 className="text-2xl font-bold text-slate-900">{state.data.length.toLocaleString()}</h3>
              <div className="mt-4 flex items-center justify-between text-xs text-slate-400 border-t pt-4">
                <span>Columnas: {state.columns.length}</span>
                <span>Filas: {state.data.length}</span>
              </div>
            </motion.div>
            {stats.slice(0, 3).map((stat, i) => (
              <motion.div
                key={stat.name}
                initial={{ opacity: 0, y: 20 }}
                animate={{ opacity: 1, y: 0 }}
                transition={{ delay: (i + 1) * 0.1 }}
                className="bg-white p-6 rounded-2xl border border-slate-200 shadow-sm"
              >
                <p className="text-sm font-medium text-slate-500 mb-1 truncate">{stat.name} (Total)</p>
                <h3 className="text-2xl font-bold text-slate-900">{stat.sum}</h3>
                <div className="mt-4 flex items-center justify-between text-xs text-slate-400 border-t pt-4">
                  <span>Promedio: {stat.avg}</span>
                  <span>Máx: {stat.max}</span>
                </div>
              </motion.div>
            ))}
          </div>

          {/* Main Chart Section */}
          <div className="grid grid-cols-1 lg:grid-cols-3 gap-8">
            <div className="lg:col-span-2 bg-white p-8 rounded-2xl border border-slate-200 shadow-sm">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4 mb-8">
                <h3 className="font-bold text-lg flex items-center gap-2">
                  <BarChart3 className="w-5 h-5 text-blue-600" />
                  Visualización Dinámica
                </h3>
                <div className="flex flex-wrap items-center gap-3">
                  <div className="flex flex-col">
                    <label className="text-[10px] uppercase font-bold text-slate-400 mb-1">Eje X (Categoría/Fecha)</label>
                    <select 
                      value={selectedX}
                      onChange={(e) => setSelectedX(e.target.value)}
                      className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500"
                    >
                      {categoricalColumns.map(c => <option key={c.name} value={c.name}>{c.name}</option>)}
                    </select>
                  </div>
                  <div className="flex flex-col">
                    <label className="text-[10px] uppercase font-bold text-slate-400 mb-1">Operación</label>
                    <select 
                      value={aggregation}
                      onChange={(e) => setAggregation(e.target.value as any)}
                      className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500 font-medium text-blue-600"
                    >
                      <option value="sum">Suma</option>
                      <option value="count">Contar (Actividades)</option>
                      <option value="avg">Promedio</option>
                    </select>
                  </div>
                  {aggregation !== 'count' && (
                    <div className="flex flex-col">
                      <label className="text-[10px] uppercase font-bold text-slate-400 mb-1">Eje Y (Valor)</label>
                      <select 
                        value={selectedY}
                        onChange={(e) => setSelectedY(e.target.value)}
                        className="bg-slate-50 border border-slate-200 rounded-lg px-3 py-1.5 text-sm outline-none focus:ring-2 focus:ring-blue-500"
                      >
                        {numericColumns.map(c => <option key={c.name} value={c.name}>{c.name}</option>)}
                      </select>
                    </div>
                  )}
                </div>
              </div>

              <div className="h-[400px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <BarChart data={chartData} margin={{ top: 10, right: 10, left: 0, bottom: 0 }}>
                    <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                    <XAxis 
                      dataKey="name" 
                      axisLine={false} 
                      tickLine={false} 
                      tick={{ fill: '#64748b', fontSize: 12 }}
                      dy={10}
                    />
                    <YAxis 
                      axisLine={false} 
                      tickLine={false} 
                      tick={{ fill: '#64748b', fontSize: 12 }}
                    />
                    <Tooltip 
                      contentStyle={{ backgroundColor: '#fff', borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                      cursor={{ fill: '#f8fafc' }}
                    />
                    <Bar dataKey="value" radius={[6, 6, 0, 0]}>
                      {chartData.map((_, index) => (
                        <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                      ))}
                    </Bar>
                  </BarChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="bg-white p-8 rounded-2xl border border-slate-200 shadow-sm">
              <h3 className="font-bold text-lg mb-6 flex items-center gap-2">
                <PieChartIcon className="w-5 h-5 text-emerald-600" />
                Distribución
              </h3>
              <div className="h-[300px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <PieChart>
                    <Pie
                      data={chartData.slice(0, 6)}
                      cx="50%"
                      cy="50%"
                      innerRadius={60}
                      outerRadius={80}
                      paddingAngle={5}
                      dataKey="value"
                    >
                      {chartData.slice(0, 6).map((_, index) => (
                        <Cell key={`cell-${index}`} fill={COLORS[index % COLORS.length]} />
                      ))}
                    </Pie>
                    <Tooltip 
                      contentStyle={{ backgroundColor: '#fff', borderRadius: '12px', border: 'none', boxShadow: '0 10px 15px -3px rgb(0 0 0 / 0.1)' }}
                    />
                  </PieChart>
                </ResponsiveContainer>
              </div>
              <div className="mt-6 space-y-3">
                {chartData.slice(0, 4).map((item, i) => (
                  <div key={item.name} className="flex items-center justify-between text-sm">
                    <div className="flex items-center gap-2">
                      <div className="w-3 h-3 rounded-full" style={{ backgroundColor: COLORS[i % COLORS.length] }} />
                      <span className="text-slate-600 truncate max-w-[120px]">{item.name}</span>
                    </div>
                    <span className="font-bold">{item.value.toLocaleString()}</span>
                  </div>
                ))}
              </div>
            </div>
          </div>

          {/* Secondary Charts */}
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-8">
             <div className="bg-white p-8 rounded-2xl border border-slate-200 shadow-sm">
                <h3 className="font-bold text-lg mb-6 flex items-center gap-2">
                  <TrendingUp className="w-5 h-5 text-amber-600" />
                  Tendencia de Área
                </h3>
                <div className="h-[300px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <AreaChart data={chartData}>
                      <defs>
                        <linearGradient id="colorValue" x1="0" y1="0" x2="0" y2="1">
                          <stop offset="5%" stopColor="#3b82f6" stopOpacity={0.3}/>
                          <stop offset="95%" stopColor="#3b82f6" stopOpacity={0}/>
                        </linearGradient>
                      </defs>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                      <XAxis dataKey="name" hide />
                      <YAxis hide />
                      <Tooltip />
                      <Area type="monotone" dataKey="value" stroke="#3b82f6" fillOpacity={1} fill="url(#colorValue)" />
                    </AreaChart>
                  </ResponsiveContainer>
                </div>
             </div>
             
             <div className="bg-white p-8 rounded-2xl border border-slate-200 shadow-sm">
                <h3 className="font-bold text-lg mb-6 flex items-center gap-2">
                  <TrendingUp className="w-5 h-5 text-purple-600" />
                  Evolución Lineal
                </h3>
                <div className="h-[300px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <LineChart data={chartData}>
                      <CartesianGrid strokeDasharray="3 3" vertical={false} stroke="#f1f5f9" />
                      <XAxis dataKey="name" hide />
                      <YAxis hide />
                      <Tooltip />
                      <Line type="monotone" dataKey="value" stroke="#8b5cf6" strokeWidth={3} dot={{ r: 4, fill: '#8b5cf6' }} activeDot={{ r: 6 }} />
                    </LineChart>
                  </ResponsiveContainer>
                </div>
             </div>
          </div>
        </div>
      ) : (
        <div className="bg-white rounded-2xl border border-slate-200 shadow-sm overflow-hidden">
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200">
                  {state.columns.map(col => (
                    <th key={col.name} className="px-6 py-4 text-xs font-bold text-slate-500 uppercase tracking-wider">
                      <div className="flex items-center gap-2">
                        {col.name}
                        <span className="text-[10px] bg-slate-200 text-slate-600 px-1.5 py-0.5 rounded">
                          {col.type}
                        </span>
                      </div>
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {state.data.slice(0, 100).map((row, i) => (
                  <tr key={i} className="hover:bg-slate-50 transition-colors">
                    {state.columns.map(col => (
                      <td key={col.name} className="px-6 py-4 text-sm text-slate-600 whitespace-nowrap">
                        {String(row[col.name])}
                      </td>
                    ))}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {state.data.length > 100 && (
            <div className="p-4 bg-slate-50 text-center text-sm text-slate-500 border-t border-slate-200">
              Mostrando las primeras 100 filas de {state.data.length}
            </div>
          )}
        </div>
      )}
    </div>
  );
}
