import React, { useState, useMemo, useEffect } from 'react';
import { LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, Legend, ResponsiveContainer, BarChart, Bar } from 'recharts';
import { TrendingUp, TrendingDown, Users, FileText, Eye, Plus, Trash2, Download, Calendar, BarChart3, CheckCircle2, X, Edit2 } from 'lucide-react';
import * as XLSX from 'xlsx';

const BRAND = { purple: '#a663cc', coral: '#ff8361', green: '#87d895', darkGray: '#393e41', gray: '#6b7280' };

const ACCOUNTS = ['GMC', 'EDUCA', 'MARIBEL', 'EGISTO'];
const ACCOUNT_COLORS = { GMC: '#a663cc', EDUCA: '#87d895', MARIBEL: '#ff8361', EGISTO: '#3b82f6' };
const METRICS = [
  { key: 'seguidores', label: 'Seguidores', icon: Users },
  { key: 'publicaciones', label: 'Publicaciones', icon: FileText },
  { key: 'impresiones', label: 'Impresiones', icon: Eye }
];

const Card = ({ children, className = "" }) => (
  <div className={`bg-white rounded-2xl shadow-sm border border-gray-200 ${className}`}>{children}</div>
);

const Button = ({ children, variant = "primary", size = "md", onClick, disabled, className = "" }) => {
  const sizes = { sm: "px-3 py-1.5 text-sm", md: "px-4 py-2 text-sm", lg: "px-6 py-3" };
  const styles = {
    primary: { backgroundColor: BRAND.purple, color: 'white' },
    secondary: { backgroundColor: '#f3f4f6', color: '#374151' },
    outline: { backgroundColor: 'white', border: `2px solid ${BRAND.purple}`, color: BRAND.purple },
    danger: { backgroundColor: '#ef4444', color: 'white' },
    success: { backgroundColor: BRAND.green, color: 'white' }
  };
  return (
    <button onClick={onClick} disabled={disabled} style={styles[variant]} 
      className={`inline-flex items-center justify-center gap-2 font-medium rounded-xl hover:opacity-90 disabled:opacity-50 ${sizes[size]} ${className}`}>
      {children}
    </button>
  );
};

const TrendBadge = ({ current, previous }) => {
  if (!previous) return null;
  const diff = current - previous;
  const pct = previous > 0 ? ((diff / previous) * 100).toFixed(1) : 0;
  const up = diff >= 0;
  return (
    <span className={`inline-flex items-center gap-1 text-xs font-medium ${up ? 'text-green-600' : 'text-red-500'}`}>
      {up ? <TrendingUp size={12} /> : <TrendingDown size={12} />}
      {up ? '+' : ''}{pct}%
    </span>
  );
};

// Modal para agregar/editar
const DataModal = ({ isOpen, onClose, onSave, editData, existingDates }) => {
  const [fecha, setFecha] = useState(new Date().toISOString().split('T')[0]);
  const [values, setValues] = useState({});
  const [error, setError] = useState(null);

  useEffect(() => {
    if (isOpen) {
      if (editData) {
        setFecha(editData.fecha);
        setValues({ ...editData });
      } else {
        setFecha(new Date().toISOString().split('T')[0]);
        const empty = {};
        ACCOUNTS.forEach(a => METRICS.forEach(m => empty[`${a}_${m.key}`] = ''));
        setValues(empty);
      }
      setError(null);
    }
  }, [isOpen, editData]);

  if (!isOpen) return null;

  const handleSave = () => {
    if (!editData && existingDates.includes(fecha)) {
      setError('Ya existe un registro para esta fecha');
      return;
    }
    const data = { fecha };
    ACCOUNTS.forEach(a => METRICS.forEach(m => {
      data[`${a}_${m.key}`] = parseInt(values[`${a}_${m.key}`]) || 0;
    }));
    onSave(data);
    onClose();
  };

  return (
    <div className="fixed inset-0 bg-black/50 flex items-center justify-center z-50 p-4" onClick={onClose}>
      <div className="bg-white rounded-2xl max-w-3xl w-full p-6 max-h-[90vh] overflow-y-auto" onClick={e => e.stopPropagation()}>
        <div className="flex justify-between items-center mb-6">
          <h3 className="text-xl font-bold" style={{ color: BRAND.darkGray }}>
            {editData ? 'Editar Registro' : 'Agregar Datos del Día'}
          </h3>
          <button onClick={onClose} className="p-2 hover:bg-gray-100 rounded-lg"><X size={20} /></button>
        </div>

        <div className="mb-6">
          <label className="block text-sm font-medium mb-2">Fecha</label>
          <input type="date" value={fecha} onChange={e => { setFecha(e.target.value); setError(null); }}
            disabled={!!editData}
            className="px-4 py-2 border rounded-xl focus:outline-none focus:ring-2 focus:ring-purple-300" />
          {error && <p className="text-red-500 text-sm mt-1">{error}</p>}
        </div>

        {METRICS.map(metric => (
          <div key={metric.key} className="mb-6">
            <div className="flex items-center gap-2 mb-3">
              <metric.icon size={18} style={{ color: BRAND.purple }} />
              <h4 className="font-semibold">{metric.label}</h4>
            </div>
            <div className="grid grid-cols-2 md:grid-cols-4 gap-3">
              {ACCOUNTS.map(account => (
                <div key={account}>
                  <label className="block text-xs font-medium mb-1" style={{ color: ACCOUNT_COLORS[account] }}>{account}</label>
                  <input type="number" min="0" placeholder="0"
                    value={values[`${account}_${metric.key}`] || ''}
                    onChange={e => setValues(prev => ({ ...prev, [`${account}_${metric.key}`]: e.target.value }))}
                    className="w-full px-3 py-2 border rounded-lg text-center focus:outline-none focus:ring-2 focus:ring-purple-300" />
                </div>
              ))}
            </div>
          </div>
        ))}

        <div className="flex gap-3 pt-4 border-t">
          <Button variant="secondary" onClick={onClose} className="flex-1">Cancelar</Button>
          <Button variant="success" onClick={handleSave} className="flex-1">
            <CheckCircle2 size={16} />{editData ? 'Guardar' : 'Agregar'}
          </Button>
        </div>
      </div>
    </div>
  );
};

// Exportar Excel
const exportExcel = (data) => {
  const wb = XLSX.utils.book_new();
  
  // Headers de dos niveles
  const h1 = ['', 'SEGUIDORES', '', '', '', 'PUBLICACIONES', '', '', '', 'IMPRESIONES', '', '', ''];
  const h2 = ['FECHA', ...ACCOUNTS, ...ACCOUNTS, ...ACCOUNTS];
  
  const rows = data.map(r => [
    r.fecha,
    ...ACCOUNTS.map(a => r[`${a}_seguidores`] || 0),
    ...ACCOUNTS.map(a => r[`${a}_publicaciones`] || 0),
    ...ACCOUNTS.map(a => r[`${a}_impresiones`] || 0)
  ]);
  
  const ws = XLSX.utils.aoa_to_sheet([h1, h2, ...rows]);
  ws['!merges'] = [
    { s: { r: 0, c: 1 }, e: { r: 0, c: 4 } },
    { s: { r: 0, c: 5 }, e: { r: 0, c: 8 } },
    { s: { r: 0, c: 9 }, e: { r: 0, c: 12 } }
  ];
  
  XLSX.utils.book_append_sheet(wb, ws, 'Datos');
  XLSX.writeFile(wb, `Social_Tracker_${new Date().toISOString().split('T')[0]}.xlsx`);
};

export default function App() {
  const [data, setData] = useState(() => {
    try { return JSON.parse(localStorage.getItem('social_tracker')) || []; } 
    catch { return []; }
  });
  const [view, setView] = useState('dashboard');
  const [modal, setModal] = useState({ open: false, edit: null });
  const [metric, setMetric] = useState('seguidores');
  const [toast, setToast] = useState(null);

  useEffect(() => { localStorage.setItem('social_tracker', JSON.stringify(data)); }, [data]);

  const notify = msg => { setToast(msg); setTimeout(() => setToast(null), 3000); };

  const sorted = useMemo(() => [...data].sort((a, b) => new Date(a.fecha) - new Date(b.fecha)), [data]);
  const latest = sorted[sorted.length - 1];
  const prev = sorted[sorted.length - 2];

  const chartData = useMemo(() => sorted.map(r => ({
    fecha: new Date(r.fecha).toLocaleDateString('es-MX', { day: '2-digit', month: 'short' }),
    ...r
  })), [sorted]);

  const handleSave = (newData) => {
    setData(prev => {
      const idx = prev.findIndex(d => d.fecha === newData.fecha);
      if (idx >= 0) {
        const updated = [...prev];
        updated[idx] = newData;
        notify('✅ Actualizado');
        return updated;
      }
      notify('✅ Agregado');
      return [...prev, newData];
    });
  };

  const handleDelete = (fecha) => {
    if (confirm('¿Eliminar registro?')) {
      setData(prev => prev.filter(d => d.fecha !== fecha));
      notify('Eliminado');
    }
  };

  const totals = latest ? {
    seguidores: ACCOUNTS.reduce((s, a) => s + (latest[`${a}_seguidores`] || 0), 0),
    publicaciones: ACCOUNTS.reduce((s, a) => s + (latest[`${a}_publicaciones`] || 0), 0),
    impresiones: ACCOUNTS.reduce((s, a) => s + (latest[`${a}_impresiones`] || 0), 0)
  } : null;

  return (
    <div className="min-h-screen bg-gray-50">
      {toast && (
        <div className="fixed top-4 right-4 z-50 px-4 py-3 rounded-xl shadow-lg bg-green-500 text-white flex items-center gap-2">
          <CheckCircle2 size={18} />{toast}
        </div>
      )}

      <header className="bg-white border-b sticky top-0 z-40">
        <div className="max-w-7xl mx-auto px-4 py-3 flex items-center justify-between">
          <div className="flex items-center gap-6">
            <div className="flex items-center gap-2">
              <div className="w-10 h-10 rounded-xl flex items-center justify-center" style={{ backgroundColor: BRAND.purple }}>
                <BarChart3 size={20} className="text-white" />
              </div>
              <span className="text-xl font-bold" style={{ color: BRAND.darkGray }}>Social Tracker</span>
            </div>
            <div className="hidden md:flex bg-gray-100 rounded-xl p-1">
              {['dashboard', 'historial'].map(v => (
                <button key={v} onClick={() => setView(v)}
                  className={`px-4 py-2 rounded-lg text-sm font-medium ${view === v ? 'bg-white shadow-sm' : ''}`}
                  style={{ color: view === v ? BRAND.purple : BRAND.gray }}>
                  {v.charAt(0).toUpperCase() + v.slice(1)}
                </button>
              ))}
            </div>
          </div>
          <div className="flex gap-2">
            <Button variant="outline" size="sm" onClick={() => exportExcel(sorted)} disabled={!data.length}>
              <Download size={16} />Excel
            </Button>
            <Button size="sm" onClick={() => setModal({ open: true, edit: null })}>
              <Plus size={16} />Agregar
            </Button>
          </div>
        </div>
      </header>

      {/* Sin datos */}
      {data.length === 0 && (
        <div className="max-w-xl mx-auto px-4 py-20 text-center">
          <BarChart3 size={60} className="mx-auto mb-6" style={{ color: BRAND.purple }} />
          <h2 className="text-2xl font-bold mb-3">¡Comienza a trackear!</h2>
          <p className="text-gray-500 mb-6">Agrega los datos del día para ver tus métricas</p>
          <Button size="lg" onClick={() => setModal({ open: true, edit: null })}>
            <Plus size={20} />Agregar primer registro
          </Button>
        </div>
      )}

      {/* Dashboard */}
      {data.length > 0 && view === 'dashboard' && (
        <>
          {/* Cards por cuenta */}
          <div className="max-w-7xl mx-auto px-4 py-4">
            <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
              {ACCOUNTS.map(account => (
                <Card key={account} className="p-4">
                  <div className="flex items-center justify-between mb-3">
                    <h3 className="font-bold" style={{ color: ACCOUNT_COLORS[account] }}>{account}</h3>
                    <div className="w-3 h-3 rounded-full" style={{ backgroundColor: ACCOUNT_COLORS[account] }} />
                  </div>
                  <div className="space-y-3">
                    <div>
                      <div className="flex justify-between text-xs text-gray-500 mb-1">
                        <span className="flex items-center gap-1"><Users size={12} />Seguidores</span>
                        <TrendBadge current={latest?.[`${account}_seguidores`]} previous={prev?.[`${account}_seguidores`]} />
                      </div>
                      <p className="text-xl font-bold">{(latest?.[`${account}_seguidores`] || 0).toLocaleString()}</p>
                    </div>
                    <div className="flex justify-between">
                      <div>
                        <p className="text-xs text-gray-500 flex items-center gap-1"><FileText size={10} />Publicaciones</p>
                        <p className="font-semibold">{latest?.[`${account}_publicaciones`] || 0}</p>
                      </div>
                      <div className="text-right">
                        <p className="text-xs text-gray-500 flex items-center gap-1 justify-end"><Eye size={10} />Impresiones</p>
                        <p className="font-semibold">{(latest?.[`${account}_impresiones`] || 0).toLocaleString()}</p>
                      </div>
                    </div>
                  </div>
                </Card>
              ))}
            </div>
          </div>

          {/* Totales */}
          {totals && (
            <div className="max-w-7xl mx-auto px-4 py-2">
              <div className="grid grid-cols-3 gap-4">
                {METRICS.map(m => (
                  <Card key={m.key} className="p-4 text-center">
                    <m.icon size={24} className="mx-auto mb-2" style={{ color: BRAND.purple }} />
                    <p className="text-2xl font-bold" style={{ color: BRAND.purple }}>{totals[m.key].toLocaleString()}</p>
                    <p className="text-xs text-gray-500">Total {m.label}</p>
                  </Card>
                ))}
              </div>
            </div>
          )}

          {/* Gráfica */}
          <div className="max-w-7xl mx-auto px-4 py-4">
            <Card className="p-6">
              <div className="flex flex-wrap items-center justify-between gap-4 mb-4">
                <h3 className="font-semibold" style={{ color: BRAND.darkGray }}>Tendencia</h3>
                <div className="flex gap-2">
                  {METRICS.map(m => (
                    <button key={m.key} onClick={() => setMetric(m.key)}
                      className={`px-3 py-1.5 rounded-lg text-sm font-medium ${metric === m.key ? 'text-white' : 'bg-gray-100'}`}
                      style={metric === m.key ? { backgroundColor: BRAND.purple } : {}}>
                      {m.label}
                    </button>
                  ))}
                </div>
              </div>
              {chartData.length > 1 ? (
                <ResponsiveContainer width="100%" height={300}>
                  <LineChart data={chartData}>
                    <CartesianGrid strokeDasharray="3 3" stroke="#e5e7eb" />
                    <XAxis dataKey="fecha" tick={{ fontSize: 11 }} />
                    <YAxis tick={{ fontSize: 11 }} />
                    <Tooltip />
                    <Legend />
                    {ACCOUNTS.map(a => (
                      <Line key={a} type="monotone" dataKey={`${a}_${metric}`} name={a}
                        stroke={ACCOUNT_COLORS[a]} strokeWidth={2} dot={{ r: 4 }} />
                    ))}
                  </LineChart>
                </ResponsiveContainer>
              ) : (
                <div className="h-64 flex items-center justify-center text-gray-400">
                  Agrega más días para ver tendencia
                </div>
              )}
            </Card>
          </div>

          {/* Comparativo */}
          {latest && (
            <div className="max-w-7xl mx-auto px-4 py-2 pb-8">
              <Card className="p-6">
                <h3 className="font-semibold mb-4" style={{ color: BRAND.darkGray }}>Comparativo (Último día)</h3>
                <ResponsiveContainer width="100%" height={200}>
                  <BarChart data={ACCOUNTS.map(a => ({
                    cuenta: a,
                    seguidores: latest[`${a}_seguidores`] || 0,
                    impresiones: latest[`${a}_impresiones`] || 0,
                    color: ACCOUNT_COLORS[a]
                  }))} layout="vertical">
                    <CartesianGrid strokeDasharray="3 3" />
                    <XAxis type="number" tick={{ fontSize: 10 }} />
                    <YAxis dataKey="cuenta" type="category" width={70} tick={{ fontSize: 11 }} />
                    <Tooltip />
                    <Bar dataKey="seguidores" name="Seguidores" fill={BRAND.purple} />
                    <Bar dataKey="impresiones" name="Impresiones" fill={BRAND.coral} />
                  </BarChart>
                </ResponsiveContainer>
              </Card>
            </div>
          )}
        </>
      )}

      {/* Historial */}
      {data.length > 0 && view === 'historial' && (
        <div className="max-w-7xl mx-auto px-4 py-4 pb-8">
          <Card>
            <div className="px-6 py-4 border-b flex justify-between">
              <h3 className="font-semibold">Historial</h3>
              <span className="text-sm px-3 py-1 rounded-full" style={{ backgroundColor: `${BRAND.purple}15`, color: BRAND.purple }}>
                {data.length} registros
              </span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr style={{ backgroundColor: `${BRAND.purple}08` }}>
                    <th rowSpan={2} className="px-3 py-2 text-left border-b">FECHA</th>
                    <th colSpan={4} className="px-2 py-2 text-center border-b border-l" style={{ color: BRAND.purple }}>SEGUIDORES</th>
                    <th colSpan={4} className="px-2 py-2 text-center border-b border-l" style={{ color: BRAND.green }}>PUBLICACIONES</th>
                    <th colSpan={4} className="px-2 py-2 text-center border-b border-l" style={{ color: BRAND.coral }}>IMPRESIONES</th>
                    <th rowSpan={2} className="px-3 py-2 text-center border-b border-l">ACC.</th>
                  </tr>
                  <tr style={{ backgroundColor: `${BRAND.purple}05` }}>
                    {[0,1,2].map(i => ACCOUNTS.map(a => (
                      <th key={`${i}-${a}`} className="px-2 py-1 text-center text-xs border-b" style={{ color: ACCOUNT_COLORS[a] }}>{a}</th>
                    )))}
                  </tr>
                </thead>
                <tbody>
                  {[...sorted].reverse().map(row => (
                    <tr key={row.fecha} className="border-b hover:bg-gray-50">
                      <td className="px-3 py-2 font-medium">{new Date(row.fecha).toLocaleDateString('es-MX')}</td>
                      {METRICS.map(m => ACCOUNTS.map(a => (
                        <td key={`${a}-${m.key}`} className="px-2 py-2 text-center">{(row[`${a}_${m.key}`] || 0).toLocaleString()}</td>
                      )))}
                      <td className="px-3 py-2 text-center">
                        <button onClick={() => setModal({ open: true, edit: row })} className="p-1 hover:bg-gray-100 rounded text-gray-500"><Edit2 size={14} /></button>
                        <button onClick={() => handleDelete(row.fecha)} className="p-1 hover:bg-gray-100 rounded text-gray-500"><Trash2 size={14} /></button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </Card>
        </div>
      )}

      <DataModal
        isOpen={modal.open}
        onClose={() => setModal({ open: false, edit: null })}
        onSave={handleSave}
        editData={modal.edit}
        existingDates={data.map(d => d.fecha)}
      />

      <footer className="border-t bg-white mt-8">
        <div className="max-w-7xl mx-auto px-4 py-4 flex justify-between items-center">
          <div className="flex items-center gap-2">
            <BarChart3 size={20} style={{ color: BRAND.purple }} />
            <span className="font-semibold">Social Tracker</span>
          </div>
          <p className="text-xs text-gray-400">© 2026</p>
        </div>
      </footer>
    </div>
  );
}
