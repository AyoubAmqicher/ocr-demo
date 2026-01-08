

import React, { useState, useRef } from 'react';
import { analyzePrescription } from './services/geminiService';
import { PrescriptionResult } from './types';
import * as XLSX from 'xlsx';

const App: React.FC = () => {
  const [image, setImage] = useState<string | null>(null);
  const [clientMessage, setClientMessage] = useState<string>('');
  const [result, setResult] = useState<PrescriptionResult | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      const reader = new FileReader();
      reader.onloadend = () => {
        setImage(reader.result as string);
        setResult(null);
        setError(null);
      };
      reader.readAsDataURL(file);
    }
  };

  const handleAnalyze = async () => {
    if (!image) return;
    setIsLoading(true);
    setError(null);
    try {
      const data = await analyzePrescription(image, clientMessage);
      setResult(data);
    } catch (err: any) {
      setError(err.message || "Une erreur est survenue");
    } finally {
      setIsLoading(false);
    }
  };

  const handleReset = () => {
    setImage(null);
    setClientMessage('');
    setResult(null);
    setError(null);
  };

  const exportToExcel = () => {
    if (!result) return;

    // Create headers with all fields in one row
    const headers = [
      'Patient',
      'Type de Verre',
      'Matière',
      'Traitement/Teinte',
      'Hauteur (mm)',
      'Écart Pupillaire (mm)',
      'OD - Sphère',
      'OD - Cylindre',
      'OD - Axe',
      'OD - Addition',
      'OD - Prisme',
      'OG - Sphère',
      'OG - Cylindre',
      'OG - Axe',
      'OG - Addition',
      'OG - Prisme',
      'Commentaires'
    ];

    // Create data row
    const dataRow = [
      result.order_info.patient_name || '',
      result.order_info.lens_type || '',
      result.order_info.material || '',
      result.order_info.tint_coating || '',
      result.measurements.mounting_height_mm || '',
      result.measurements.pupillary_distance_mm || '',
      result.correction.OD.sph || '',
      result.correction.OD.cyl || '',
      result.correction.OD.axis || '',
      result.correction.OD.add || '',
      result.correction.OD.prism || '',
      result.correction.OG.sph || '',
      result.correction.OG.cyl || '',
      result.correction.OG.axis || '',
      result.correction.OG.add || '',
      result.correction.OG.prism || '',
      result.order_info.comments || ''
    ];

    // Create worksheet data
    const wsData = [headers, dataRow];
    const ws = XLSX.utils.aoa_to_sheet(wsData);

    // Set column widths
    const colWidths = headers.map(h => ({ wch: Math.max(h.length + 2, 15) }));
    ws['!cols'] = colWidths;

    // Style the header row (first row) with blue background and white text
    const headerRange = XLSX.utils.decode_range(ws['!ref'] || 'A1');
    for (let col = headerRange.s.c; col <= headerRange.e.c; col++) {
      const cellAddress = XLSX.utils.encode_cell({ r: 0, c: col });
      if (!ws[cellAddress]) continue;

      ws[cellAddress].s = {
        fill: { fgColor: { rgb: "2874A6" } }, // Afaq Systems blue
        font: { bold: true, color: { rgb: "FFFFFF" }, sz: 11 },
        alignment: { horizontal: "center", vertical: "center" },
        border: {
          top: { style: "thin", color: { rgb: "000000" } },
          bottom: { style: "thin", color: { rgb: "000000" } },
          left: { style: "thin", color: { rgb: "000000" } },
          right: { style: "thin", color: { rgb: "000000" } }
        }
      };
    }

    // Style data row with borders
    for (let col = headerRange.s.c; col <= headerRange.e.c; col++) {
      const cellAddress = XLSX.utils.encode_cell({ r: 1, c: col });
      if (!ws[cellAddress]) continue;

      ws[cellAddress].s = {
        alignment: { horizontal: "left", vertical: "center" },
        border: {
          top: { style: "thin", color: { rgb: "CCCCCC" } },
          bottom: { style: "thin", color: { rgb: "CCCCCC" } },
          left: { style: "thin", color: { rgb: "CCCCCC" } },
          right: { style: "thin", color: { rgb: "CCCCCC" } }
        }
      };
    }

    // Create workbook and add worksheet
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Prescription');

    // Generate Excel file and download
    XLSX.writeFile(wb, `interlens_${result.order_info.patient_name || 'export'}_${Date.now()}.xlsx`);
  };

  return (
    <div className="min-h-screen pb-12 bg-slate-100">
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-4 py-4 flex items-center justify-between">
          <div className="flex items-center space-x-4">
            {/* Interlens Logo with dark background for visibility */}
            <div className="bg-gradient-to-r from-slate-800 to-slate-700 px-4 py-2 rounded-xl shadow-lg">
              <img src="/interlens-logo.png" alt="Interlens" className="h-10 object-contain" />
            </div>
            <div className="border-l-2 border-slate-200 pl-4">
              <h1 className="text-xl font-black text-slate-900 leading-none">Interlens</h1>
              <p className="text-[10px] text-slate-500 font-bold uppercase tracking-widest mt-1">Analyse Intelligente d'Ordonnances</p>
            </div>
          </div>
          <div className="flex items-center space-x-4">
            <div className="text-right">
              <p className="text-[9px] text-slate-400 uppercase tracking-wider">Powered by</p>
              <img src="/afaq-logo.jpg" alt="Afaq Systems" className="h-6 object-contain mt-1" />
            </div>
            <button onClick={handleReset} className="text-xs font-bold text-slate-400 uppercase tracking-widest hover:text-slate-600 ml-4">Réinitialiser</button>
          </div>
        </div>
      </header>

      <main className="max-w-7xl mx-auto px-4 mt-8 grid grid-cols-1 lg:grid-cols-12 gap-8">
        {/* INPUT SECTION */}
        <div className="lg:col-span-5 space-y-6">
          <div className="bg-white rounded-3xl shadow-sm border border-slate-200 p-6">
            <h2 className="text-sm font-black text-slate-400 uppercase tracking-widest mb-4 flex items-center">
              <svg className="w-4 h-4 mr-2" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M4 16l4.586-4.586a2 2 0 012.828 0L16 16m-2-2l1.586-1.586a2 2 0 012.828 0L20 14m-6-6h.01M6 20h12a2 2 0 002-2V6a2 2 0 00-2-2H6a2 2 0 00-2 2v12a2 2 0 002 2z" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round" /></svg>
              1. Image (Ordo / Notes)
            </h2>
            {!image ? (
              <div onClick={() => fileInputRef.current?.click()} className="border-2 border-dashed border-slate-200 rounded-2xl p-12 flex flex-col items-center justify-center cursor-pointer hover:border-blue-400 hover:bg-blue-50/30 transition-all">
                <svg className="w-12 h-12 text-slate-300 mb-4" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M12 4v16m8-8H4" strokeWidth="2" strokeLinecap="round" /></svg>
                <p className="font-bold text-slate-600 text-center">Sélectionner une photo</p>
                <input type="file" ref={fileInputRef} onChange={handleFileUpload} accept="image/*" className="hidden" />
              </div>
            ) : (
              <div className="relative rounded-2xl overflow-hidden border border-slate-100 shadow-inner">
                <img src={image} className="w-full h-auto max-h-[350px] object-contain" />
              </div>
            )}
          </div>

          <div className="bg-white rounded-3xl shadow-sm border border-slate-200 p-6">
            <h2 className="text-sm font-black text-slate-400 uppercase tracking-widest mb-4 flex items-center">
              <svg className="w-4 h-4 mr-2 text-green-500" fill="currentColor" viewBox="0 0 24 24"><path d="M12 2C6.48 2 2 6.48 2 12c0 1.74.45 3.39 1.25 4.83L2 22l5.35-1.21c1.39.73 2.97 1.21 4.65 1.21 5.52 0 10-4.48 10-10S17.52 2 12 2zm4.46 13.91c-.24.66-1.39 1.23-1.9 1.3-.46.06-.91.13-2.91-.65-2.58-1.01-4.23-3.64-4.36-3.81-.13-.17-1.05-1.4-1.05-2.67 0-1.27.67-1.89.91-2.14.24-.25.53-.31.7-.31h.5c.16 0 .37-.06.58.45.21.51.73 1.77.79 1.9.06.13.11.28.02.46-.09.18-.13.29-.27.46-.14.17-.3.38-.42.51-.14.14-.28.3-.12.58.16.28.71 1.17 1.52 1.89.81.72 1.49.94 1.77 1.08.28.14.45.11.62-.08.17-.19.73-.85.93-1.15.2-.29.4-.25.67-.15.27.1.1.28 1.72.82.16.08.27.13.33.24.06.11.06.65-.18 1.31z" /></svg>
              2. Message Client (WhatsApp)
            </h2>
            <textarea
              value={clientMessage}
              onChange={(e) => setClientMessage(e.target.value)}
              placeholder="Ex: Le client veut des verres Polycarbonate avec traitement BlueCut. Il dit que l'ordonnance est pour son fils."
              className="w-full h-32 p-4 bg-slate-50 border border-slate-200 rounded-2xl text-sm focus:ring-2 focus:ring-blue-500 focus:border-transparent outline-none transition-all resize-none"
            />
          </div>

          {image && (
            <button
              onClick={handleAnalyze}
              disabled={isLoading}
              className="w-full py-5 bg-gradient-to-r from-[#5DADE2] to-[#2874A6] hover:from-[#4A9DD4] hover:to-[#1F5F8B] text-white font-black rounded-3xl shadow-2xl shadow-blue-200 transform active:scale-[0.98] transition-all disabled:opacity-50"
            >
              {isLoading ? (
                <span className="flex items-center justify-center space-x-2">
                  <svg className="animate-spin h-5 w-5" viewBox="0 0 24 24"><circle className="opacity-25" cx="12" cy="12" r="10" stroke="currentColor" strokeWidth="4" fill="none"></circle><path className="opacity-75" fill="currentColor" d="M4 12a8 8 0 018-8V0C5.373 0 0 5.373 0 12h4zm2 5.291A7.962 7.962 0 014 12H0c0 3.042 1.135 5.824 3 7.938l3-2.647z"></path></svg>
                  <span>Analyse Multi-Sources...</span>
                </span>
              ) : "Fusionner & Extraire"}
            </button>
          )}

          {error && <div className="bg-rose-50 text-rose-700 p-4 rounded-2xl border border-rose-100 font-bold text-sm animate-pulse">{error}</div>}
        </div>

        {/* RESULTS SECTION */}
        <div className="lg:col-span-7">
          <div className={`bg-white rounded-3xl border border-slate-200 shadow-2xl overflow-hidden min-h-[600px] transition-all duration-500 ${!result && 'opacity-30 grayscale'}`}>
            <div className="p-6">
              <h2 className="text-sm font-black text-slate-400 uppercase tracking-widest mb-6 flex justify-between items-center">
                <span>Rapport de Commande Fusionné</span>
                {result && <span className="bg-blue-600 text-white px-3 py-1 rounded-full text-[10px] shadow-lg">ID: EXT-{Math.floor(Date.now() / 100000)}</span>}
              </h2>

              {result ? (
                <div className="space-y-6 animate-in fade-in slide-in-from-bottom-4 duration-700">
                  {/* Expert Dashboard Summary */}
                  <div className="bg-slate-900 text-white rounded-2xl p-6 relative overflow-hidden shadow-2xl">
                    <div className="absolute top-0 right-0 p-8 opacity-5">
                      <svg className="w-32 h-32" fill="currentColor" viewBox="0 0 24 24"><path d="M12 4.5C7 4.5 2.73 7.61 1 12c1.73 4.39 6 7.5 11 7.5s9.27-3.11 11-7.5c-1.73-4.39-6-7.5-11-7.5zM12 17c-2.76 0-5-2.24-5-5s2.24-5 5-5 5 2.24 5 5-2.24 5-5 5zm0-8c-1.66 0-3 1.34-3 3s1.34 3 3 3 3-1.34 3-3-1.34-3-3-3z" /></svg>
                    </div>

                    <div className="relative z-10 grid grid-cols-1 md:grid-cols-2 gap-6">
                      <div>
                        <label className="text-[9px] font-black text-blue-400 uppercase tracking-widest block mb-1">Dossier Patient</label>
                        <p className="text-2xl font-black uppercase tracking-tight">{result.order_info.patient_name || 'Inconnu'}</p>
                        {result.order_info.comments && (
                          <div className="mt-4 p-3 bg-white/5 border border-white/10 rounded-xl">
                            <label className="text-[8px] font-black text-slate-500 uppercase block mb-1">Notes Fusion</label>
                            <p className="text-xs text-slate-300 italic">"{result.order_info.comments}"</p>
                          </div>
                        )}
                      </div>
                      <div className="flex flex-wrap gap-2 content-start">
                        <Badge label="Type de Verre" value={result.order_info.lens_type} />
                        <Badge label="Matière" value={result.order_info.material} highlighted={clientMessage.length > 0} />
                        <Badge label="Traitement / Teinte" value={result.order_info.tint_coating} highlighted={clientMessage.length > 0} />
                      </div>
                    </div>
                  </div>

                  {/* Mounting Stats */}
                  <div className="grid grid-cols-2 gap-4">
                    <MeasurementBox label="Hauteur H" value={result.measurements.mounting_height_mm} unit="mm" icon="H" />
                    <MeasurementBox label="Écart P" value={result.measurements.pupillary_distance_mm} unit="mm" icon="P" />
                  </div>

                  {/* Correction Cards */}
                  <div className="space-y-4">
                    <CorrectionRow eye="OEIL DROIT (OD)" data={result.correction.OD} color="blue" />
                    <CorrectionRow eye="OEIL GAUCHE (OG)" data={result.correction.OG} color="purple" />
                  </div>


                  {/* Export to Excel */}
                  <div className="mt-6 border-t border-slate-100 pt-6">
                    <button
                      onClick={exportToExcel}
                      className="w-full py-3 bg-emerald-600 hover:bg-emerald-700 text-white font-bold rounded-2xl shadow-lg flex items-center justify-center space-x-2 transition-all"
                    >
                      <svg className="w-5 h-5" fill="none" stroke="currentColor" viewBox="0 0 24 24">
                        <path strokeLinecap="round" strokeLinejoin="round" strokeWidth="2" d="M12 10v6m0 0l-3-3m3 3l3-3m2 8H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" />
                      </svg>
                      <span>Exporter en Excel</span>
                    </button>
                  </div>
                </div>
              ) : (
                <div className="h-[500px] flex flex-col items-center justify-center text-slate-300 text-center px-12">
                  <div className="bg-slate-50 p-8 rounded-full mb-6">
                    <svg className="w-20 h-20 opacity-20" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path d="M11 5H6a2 2 0 00-2 2v11a2 2 0 002 2h11a2 2 0 002-2v-5m-1.414-9.414a2 2 0 112.828 2.828L11.828 15H9v-2.828l8.586-8.586z" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" /></svg>
                  </div>
                  <h3 className="font-black text-slate-400 uppercase tracking-widest text-sm mb-2">Prêt pour l'Analyse</h3>
                  <p className="text-xs text-slate-400 max-w-xs">Uploadez une image et collez le message client pour générer une commande optique certifiée.</p>
                </div>
              )}
            </div>
          </div>
        </div>
      </main>

      <footer className="max-w-7xl mx-auto px-4 mt-8 text-center">
        <p className="text-[10px] font-black text-slate-400 uppercase tracking-[0.2em]">© 2026 Afaq Systems — Intelligence Artificielle & Expertise IT</p>
      </footer>
    </div>
  );
};

const Badge = ({ label, value, highlighted = false }: { label: string, value: string | null, highlighted?: boolean }) => (
  <div className={`border px-3 py-2 rounded-xl transition-all ${highlighted ? 'bg-blue-600/10 border-blue-500/30' : 'bg-slate-800 border-slate-700 shadow-lg'}`}>
    <span className={`text-[8px] font-black uppercase block leading-none mb-1 ${highlighted ? 'text-blue-400' : 'text-slate-500'}`}>{label}</span>
    <span className="text-xs font-bold text-slate-100">{value || "—"}</span>
  </div>
);

const MeasurementBox = ({ label, value, unit, icon }: { label: string, value: number | null, unit: string, icon: string }) => (
  <div className="bg-white border border-slate-200 rounded-2xl p-4 flex items-center space-x-4 shadow-sm hover:shadow-md transition-shadow">
    <div className="w-12 h-12 rounded-2xl bg-slate-900 flex items-center justify-center text-white font-black text-xl shadow-inner">{icon}</div>
    <div>
      <p className="text-[9px] font-black text-slate-400 uppercase tracking-widest leading-none mb-1">{label}</p>
      <p className="text-2xl font-black text-slate-900">{value ? `${value}${unit}` : "—"}</p>
    </div>
  </div>
);

const CorrectionRow = ({ eye, data, color }: { eye: string, data: any, color: string }) => {
  const isBlue = color === 'blue';
  return (
    <div className={`rounded-3xl border overflow-hidden shadow-sm hover:shadow-md transition-shadow ${isBlue ? 'border-blue-100 bg-blue-50/20' : 'border-purple-100 bg-purple-50/20'}`}>
      <div className={`px-4 py-3 border-b flex items-center justify-between ${isBlue ? 'border-blue-100 bg-blue-100/40' : 'border-purple-100 bg-purple-100/40'}`}>
        <span className={`text-[10px] font-black uppercase tracking-widest ${isBlue ? 'text-blue-700' : 'text-purple-700'}`}>{eye}</span>
      </div>
      <div className="p-5 grid grid-cols-2 md:grid-cols-5 gap-4">
        <ValueCol label="Sph" value={data.sph} />
        <ValueCol label="Cyl" value={data.cyl} />
        <ValueCol label="Axe" value={data.axis} unit="°" />
        <ValueCol label="Add" value={data.add} />
        <ValueCol label="Prisme" value={data.prism} />
      </div>
    </div>
  );
};

const ValueCol = ({ label, value, unit = "" }: { label: string, value: any, unit?: string }) => {
  const isPos = String(value).includes('+');
  const isNeg = String(value).includes('-');
  const isNull = !value || value === "null" || value === "";

  return (
    <div className="bg-white/50 rounded-xl p-2 border border-black/5 flex flex-col items-center">
      <span className="text-[9px] font-black text-slate-400 uppercase tracking-tighter mb-1 leading-none">{label}</span>
      <span className={`text-lg font-black tracking-tight ${isNull ? 'text-slate-300' : isPos ? 'text-emerald-600' : isNeg ? 'text-rose-600' : 'text-slate-800'}`}>
        {isNull ? '—' : `${value}${unit}`}
      </span>
    </div>
  );
};

export default App;
