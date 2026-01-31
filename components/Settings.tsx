
import React, { useState, useEffect } from 'react';
import { OperationalBase, Vehicle, Driver, VehicleDocument } from '../types';
import ExcelJS from 'exceljs';
import * as XLSX from 'xlsx';

const colorPalettes = [
  { id: 'blue', name: 'Oceano', primary: '#2563eb', hover: '#1d4ed8', light: '#eff6ff', icon: '🔵' },
  { id: 'emerald', name: 'Floresta', primary: '#10b981', hover: '#059669', light: '#ecfdf5', icon: '🟢' },
  { id: 'rose', name: 'Rubi', primary: '#e11d48', hover: '#be123c', light: '#fff1f2', icon: '🔴' },
  { id: 'amber', name: 'Âmbar', primary: '#f59e0b', hover: '#d97706', light: '#fffbeb', icon: '🟠' },
  { id: 'indigo', name: 'Ametista', primary: '#6366f1', hover: '#4f46e5', light: '#eef2ff', icon: '🟣' },
  { id: 'slate', name: 'Ardósia', primary: '#334155', hover: '#1e293b', light: '#f8fafc', icon: '⚫' },
];

const availableAvatars = ['👨‍💼', '👩‍💼', '👷‍♂️', '👷‍♀️', '👮‍♂️', '👮‍♀️', '🚗', '🚛', '⚙️', '🛡️', '👤', '🏢'];

const translations: Record<string, any> = {
  'pt-br': {
    title: 'Configurações',
    sub: 'Personalize sua experiência no FROTA CONTREL',
    profile: 'Perfil do Gestor',
    role: 'Supervisão de Frota',
    edit: 'Editar Perfil',
    logout: 'Sair da Conta',
    appearance: 'Aparência Visual',
    themeSub: 'Escolha seu tema preferido',
    colorTitle: 'Paleta de Cores',
    colorSub: 'Defina a cor de destaque',
    langTitle: 'Região e Idioma',
    langSub: 'Defina o idioma da plataforma',
    backupTitle: 'Backup & Sincronização',
    backupSub: 'Exporte ou importe todos os dados do sistema',
    exportBtn: 'Exportar Banco de Dados',
    importBtn: 'Importar Planilha Master',
    importSuccess: 'Dados importados com sucesso! O sistema será reiniciado.',
    importError: 'Erro ao processar a planilha. Verifique se é uma planilha Master válida.',
    save: 'Salvar Alterações',
    cancel: 'Cancelar',
    editProfileTitle: 'Editar Perfil',
    nameLabel: 'Nome do Gestor',
    roleLabel: 'Cargo / Função',
    avatarLabel: 'Escolha seu Avatar'
  },
  'en': {
    title: 'Settings',
    sub: 'Customize your FROTA CONTREL experience',
    backupTitle: 'Backup & Sync',
    backupSub: 'Export or import all system data',
    exportBtn: 'Export Database',
    importBtn: 'Import Master Sheet',
    importSuccess: 'Data imported successfully!',
    importError: 'Error processing sheet. Check format.',
    save: 'Save Changes',
    cancel: 'Cancel'
  }
};

interface SettingsProps {
  language: string;
  setLanguage: (lang: string) => void;
  bases: OperationalBase[];
  setBases: (bases: OperationalBase[]) => void;
  vehicles: Vehicle[];
  drivers: Driver[];
}

export const Settings: React.FC<SettingsProps> = ({ language, setLanguage, bases, setBases, vehicles, drivers }) => {
  const [userName, setUserName] = useState(() => localStorage.getItem('fg_user_name') || 'Gestor Admin');
  const [userRole, setUserRole] = useState(() => localStorage.getItem('fg_user_role') || 'Supervisão de Frota');
  const [userAvatar, setUserAvatar] = useState(() => localStorage.getItem('fg_user_avatar') || '👨‍💼');
  const [isEditingProfile, setIsEditingProfile] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  
  const [theme, setTheme] = useState(() => localStorage.getItem('fg_theme') || 'light');
  const [accentId, setAccentId] = useState(() => localStorage.getItem('fg_accent_id') || 'blue');

  const t = translations[language] || translations['pt-br'];

  const [tempName, setTempName] = useState(userName);
  const [tempRole, setTempRole] = useState(userRole);
  const [tempAvatar, setTempAvatar] = useState(userAvatar);

  const VEHICLE_KEYS = ['id', 'plate', 'model', 'brand', 'year', 'type', 'fuelType', 'base', 'driverId', 'equipment', 'hasCobliCamera', 'hasTracker', 'hasSpareKey'];
  const DRIVER_KEYS = ['id', 'name', 'status'];
  const BASE_KEYS = ['id', 'name', 'country'];
  const DOC_KEYS = ['vId', 'id', 'type', 'expiryDate', 'status', 'hasART', 'isGuindauto', 'isHidroelevador'];

  const handleExportFullSystem = async () => {
    setIsProcessing(true);
    try {
      const workbook = new ExcelJS.Workbook();
      
      const vSheet = workbook.addWorksheet('VEICULOS');
      vSheet.columns = VEHICLE_KEYS.map(k => ({ header: k, key: k, width: 20 }));
      vehicles.forEach(v => {
        const rowData: any = {};
        VEHICLE_KEYS.forEach(k => rowData[k] = (v as any)[k]);
        vSheet.addRow(rowData);
      });

      const drSheet = workbook.addWorksheet('MOTORISTAS');
      drSheet.columns = DRIVER_KEYS.map(k => ({ header: k, key: k, width: 20 }));
      drivers.forEach(d => {
        const rowData: any = {};
        DRIVER_KEYS.forEach(k => rowData[k] = (d as any)[k]);
        drSheet.addRow(rowData);
      });

      const bSheet = workbook.addWorksheet('BASES');
      bSheet.columns = BASE_KEYS.map(k => ({ header: k, key: k, width: 20 }));
      bases.forEach(b => {
        const rowData: any = {};
        BASE_KEYS.forEach(k => rowData[k] = (b as any)[k]);
        bSheet.addRow(rowData);
      });

      const docSheet = workbook.addWorksheet('DOCUMENTOS');
      docSheet.columns = DOC_KEYS.map(k => ({ header: k, key: k, width: 20 }));
      vehicles.forEach(v => {
        v.documents.forEach(d => {
          const rowData: any = { vId: v.id };
          DOC_KEYS.filter(k => k !== 'vId').forEach(k => rowData[k] = (d as any)[k]);
          docSheet.addRow(rowData);
        });
      });

      const buffer = await workbook.xlsx.writeBuffer();
      const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `FROTA_CONTREL_MASTER_${new Date().toISOString().split('T')[0]}.xlsx`;
      a.click();
    } catch (e) {
      console.error(e);
    } finally {
      setIsProcessing(false);
    }
  };

  const handleImportFullSystem = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);
    try {
      // Uso de arrayBuffer direto para maior estabilidade mobile
      const arrayBuffer = await file.arrayBuffer();
      const data = new Uint8Array(arrayBuffer);
      const workbook = XLSX.read(data, { type: 'array', cellDates: true });
      
      const getSheetData = (sheetName: string, keys: string[]) => {
        const sheet = workbook.Sheets[sheetName];
        if (!sheet) return [];
        
        // Converte a aba em JSON bruto
        const rawJson: any[] = XLSX.utils.sheet_to_json(sheet, { defval: "" });
        
        return rawJson.map((row: any) => {
           const obj: any = {};
           // Mapeamento resiliente de chaves (ignora caixa e espaços extras)
           const rowKeys = Object.keys(row);
           
           keys.forEach(k => {
              const actualKeyInExcel = rowKeys.find(rk => rk.trim().toLowerCase() === k.toLowerCase());
              let val = actualKeyInExcel ? row[actualKeyInExcel] : undefined;
              
              // Normalização avançada de booleanos para Mobile
              if (val !== undefined) {
                const stringVal = String(val).toLowerCase().trim();
                if (['true', '1', 'sim', 'yes', 'vadeiro'].includes(stringVal)) {
                  val = true;
                } else if (['false', '0', 'não', 'no', 'falso'].includes(stringVal)) {
                  val = false;
                }
              }
              obj[k] = val;
           });
           return obj;
        });
      };

      const newVehiclesRaw = getSheetData('VEICULOS', VEHICLE_KEYS);
      const newDrivers = getSheetData('MOTORISTAS', DRIVER_KEYS);
      const newBases = getSheetData('BASES', BASE_KEYS);
      const allDocsRaw = getSheetData('DOCUMENTOS', DOC_KEYS);

      // Validação mínima de sanidade
      if (newVehiclesRaw.length === 0 && newDrivers.length === 0 && newBases.length === 0) {
        throw new Error("Planilha Master inválida ou campos mapeados estão vazios.");
      }

      // Reconstrói a hierarquia de documentos
      const processedVehicles = newVehiclesRaw.map(v => ({
        ...v,
        documents: allDocsRaw
          .filter(d => String(d.vId).trim() === String(v.id).trim())
          .map(({ vId, ...docData }) => docData as VehicleDocument)
      })) as Vehicle[];

      // Escrita segura no LocalStorage (Atomic Update)
      const storageBackup = {
        v: localStorage.getItem('frota_guard_v3'),
        d: localStorage.getItem('fg_drivers_v1'),
        b: localStorage.getItem('fg_bases_v2')
      };

      try {
        localStorage.setItem('frota_guard_v3', JSON.stringify(processedVehicles));
        localStorage.setItem('fg_drivers_v1', JSON.stringify(newDrivers));
        localStorage.setItem('fg_bases_v2', JSON.stringify(newBases));
        
        alert(t.importSuccess);
        // Recarregamento forçado para limpar memória e recarregar estados
        window.location.reload();
      } catch (storageError) {
        // Rollback em caso de erro de cota de armazenamento
        localStorage.setItem('frota_guard_v3', storageBackup.v || '[]');
        localStorage.setItem('fg_drivers_v1', storageBackup.d || '[]');
        localStorage.setItem('fg_bases_v2', storageBackup.b || '[]');
        throw storageError;
      }

    } catch (err) {
      console.error("Critical Import Error:", err);
      alert(t.importError);
    } finally {
      setIsProcessing(false);
    }
  };

  useEffect(() => {
    const root = window.document.documentElement;
    localStorage.setItem('fg_theme', theme);
    if (theme === 'dark' || (theme === 'auto' && window.matchMedia('(prefers-color-scheme: dark)').matches)) {
      root.classList.add('dark');
    } else {
      root.classList.remove('dark');
    }
  }, [theme]);

  useEffect(() => {
    const palette = colorPalettes.find(p => p.id === accentId) || colorPalettes[0];
    localStorage.setItem('fg_accent_id', accentId);
    localStorage.setItem('fg_accent_data', JSON.stringify({ primary: palette.primary, hover: palette.hover, light: palette.light }));
    const root = window.document.documentElement;
    root.style.setProperty('--brand-color', palette.primary);
    root.style.setProperty('--brand-color-hover', palette.hover);
    root.style.setProperty('--brand-color-light', palette.light);
  }, [accentId]);

  return (
    <div className="max-w-5xl mx-auto space-y-8 md:space-y-10 animate-in fade-in slide-in-from-bottom-6 duration-700 pb-20">
      <div className="flex flex-col">
        <h2 className="text-3xl md:text-4xl font-black text-slate-900 dark:text-white tracking-tighter uppercase">{t.title}</h2>
        <p className="text-[10px] md:text-sm text-slate-400 font-bold uppercase tracking-[0.2em] mt-2">{t.sub}</p>
      </div>

      <div className="grid grid-cols-1 lg:grid-cols-3 gap-8 md:gap-10">
        <div className="lg:col-span-1 space-y-6">
          {/* Perfil */}
          <div className="bg-white dark:bg-slate-900 p-8 rounded-[2.5rem] shadow-xl border border-slate-100 dark:border-slate-800 flex flex-col items-center text-center">
            <div className="relative mb-6">
              <div className="w-24 h-24 md:w-32 md:h-32 bg-brand rounded-[2rem] flex items-center justify-center text-4xl md:text-5xl shadow-2xl">
                {userAvatar}
              </div>
            </div>
            <h3 className="text-lg font-black text-slate-800 dark:text-white uppercase tracking-tight">{userName}</h3>
            <p className="text-[10px] font-black text-brand uppercase mt-1">{userRole}</p>
            <button onClick={() => setIsEditingProfile(true)} className="mt-6 w-full py-4 bg-brand text-white rounded-2xl font-black text-[10px] uppercase tracking-widest hover:opacity-90 transition-all shadow-lg">
              {t.edit}
            </button>
          </div>

          {/* Backup Mobile Friendly */}
          <div className="bg-slate-900 text-white p-8 rounded-[2.5rem] shadow-2xl space-y-6 relative overflow-hidden group">
            <div className="absolute -right-4 -top-4 opacity-10 text-6xl group-hover:rotate-12 transition-transform">📊</div>
            <div className="relative z-10">
              <h3 className="text-lg font-black uppercase tracking-tight">{t.backupTitle}</h3>
              <p className="text-[10px] text-slate-400 font-bold uppercase tracking-widest mt-1 mb-6">{t.backupSub}</p>
              
              <div className="space-y-4">
                <button 
                  onClick={handleExportFullSystem}
                  disabled={isProcessing}
                  className="w-full py-5 bg-white/10 hover:bg-white/20 border border-white/10 rounded-2xl font-black text-[10px] uppercase tracking-widest transition-all flex items-center justify-center gap-3 disabled:opacity-50"
                >
                  📤 {isProcessing ? 'Sincronizando...' : t.exportBtn}
                </button>
                
                <label className={`w-full py-5 bg-brand text-white rounded-2xl font-black text-[10px] uppercase tracking-widest shadow-xl transition-all flex items-center justify-center gap-3 hover:opacity-90 cursor-pointer text-center ${isProcessing ? 'pointer-events-none opacity-50' : ''}`}>
                  📥 {t.importBtn}
                  <input type="file" className="hidden" accept=".xlsx, .xls" onChange={handleImportFullSystem} disabled={isProcessing} />
                </label>
              </div>
            </div>
          </div>
        </div>

        <div className="lg:col-span-2 space-y-8">
           {/* Visual */}
           <div className="bg-white dark:bg-slate-900 p-8 md:p-10 rounded-[2.5rem] shadow-xl border border-slate-100 dark:border-slate-800">
            <div className="flex items-center gap-4 mb-8">
              <div className="w-10 h-10 bg-amber-50 dark:bg-amber-900/20 text-amber-500 rounded-xl flex items-center justify-center text-xl">🌓</div>
              <div>
                <h3 className="text-lg font-black text-slate-800 dark:text-white uppercase tracking-tight">{t.appearance}</h3>
                <p className="text-[10px] text-slate-400 font-black uppercase tracking-widest">{t.themeSub}</p>
              </div>
            </div>
            <div className="grid grid-cols-3 gap-3">
              {[
                { id: 'light', label: 'Claro', icon: '☀️' },
                { id: 'dark', label: 'Escuro', icon: '🌙' },
                { id: 'auto', label: 'Auto', icon: '💻' }
              ].map(item => (
                <button key={item.id} onClick={() => setTheme(item.id)} className={`p-4 rounded-2xl border-2 flex flex-col items-center gap-2 transition-all ${theme === item.id ? 'border-brand bg-brand/5' : 'border-slate-50 dark:border-slate-800 opacity-60'}`}>
                  <span className="text-2xl">{item.icon}</span>
                  <span className="text-[10px] font-black uppercase">{item.label}</span>
                </button>
              ))}
            </div>
          </div>

          {/* Paleta */}
          <div className="bg-white dark:bg-slate-900 p-8 md:p-10 rounded-[2.5rem] shadow-xl border border-slate-100 dark:border-slate-800">
            <div className="flex items-center gap-4 mb-8">
              <div className="w-10 h-10 bg-indigo-50 dark:bg-indigo-900/20 text-indigo-500 rounded-xl flex items-center justify-center text-xl">🎨</div>
              <h3 className="text-lg font-black text-slate-800 dark:text-white uppercase tracking-tight">{t.colorTitle}</h3>
            </div>
            <div className="grid grid-cols-3 gap-4">
              {colorPalettes.map(palette => (
                <button key={palette.id} onClick={() => setAccentId(palette.id)} className={`flex items-center gap-2 p-3 rounded-xl border-2 transition-all ${accentId === palette.id ? 'border-brand bg-brand/5' : 'border-slate-50 dark:border-slate-800'}`}>
                  <div className="w-6 h-6 rounded-lg" style={{ backgroundColor: palette.primary }}></div>
                  <span className="text-[10px] font-black uppercase truncate">{palette.name}</span>
                </button>
              ))}
            </div>
          </div>

          {/* Idioma */}
          <div className="bg-white dark:bg-slate-900 p-8 md:p-10 rounded-[2.5rem] shadow-xl border border-slate-100 dark:border-slate-800">
            <div className="flex items-center gap-4 mb-8">
              <div className="w-10 h-10 bg-emerald-50 dark:bg-emerald-900/20 text-emerald-500 rounded-xl flex items-center justify-center text-xl">🌍</div>
              <h3 className="text-lg font-black text-slate-800 dark:text-white uppercase tracking-tight">{t.langTitle}</h3>
            </div>
            <div className="space-y-3">
              {[
                { id: 'pt-br', label: 'Português', flag: '🇧🇷' },
                { id: 'en', label: 'English', flag: '🇺🇸' },
                { id: 'es', label: 'Español', flag: '🇪🇸' }
              ].map(lang => (
                <button key={lang.id} onClick={() => setLanguage(lang.id)} className={`w-full p-4 rounded-2xl border-2 flex items-center justify-between transition-all ${language === lang.id ? 'border-emerald-500 bg-emerald-50/20' : 'border-slate-50 dark:border-slate-800'}`}>
                  <span className="text-sm font-black uppercase">{lang.flag} {lang.label}</span>
                  {language === lang.id && <span className="text-emerald-500">✓</span>}
                </button>
              ))}
            </div>
          </div>
        </div>
      </div>

      {/* Modal Perfil */}
      {isEditingProfile && (
        <div className="fixed inset-0 z-[200] flex items-center justify-center bg-slate-900/90 backdrop-blur-md p-4 animate-in fade-in">
          <div className="bg-white dark:bg-slate-900 rounded-[3rem] shadow-2xl w-full max-w-lg p-10 space-y-8 border-4 border-brand/10">
            <h3 className="text-xl font-black text-slate-900 dark:text-white uppercase tracking-tight">{t.editProfileTitle}</h3>
            <div className="space-y-4">
              <input className="w-full h-14 bg-slate-50 dark:bg-slate-800 border-2 rounded-2xl px-5 font-bold" value={tempName} onChange={e => setTempName(e.target.value)} placeholder={t.nameLabel} />
              <input className="w-full h-14 bg-slate-50 dark:bg-slate-800 border-2 rounded-2xl px-5 font-bold" value={tempRole} onChange={e => setTempRole(e.target.value)} placeholder={t.roleLabel} />
              <div className="grid grid-cols-6 gap-2">
                {availableAvatars.map(av => (
                  <button key={av} onClick={() => setTempAvatar(av)} className={`w-10 h-10 flex items-center justify-center text-xl rounded-lg border-2 ${tempAvatar === av ? 'border-brand bg-brand/5' : 'border-slate-100 dark:border-slate-700'}`}>{av}</button>
                ))}
              </div>
            </div>
            <div className="flex gap-4">
              <button onClick={() => setIsEditingProfile(false)} className="flex-1 py-4 text-xs font-black uppercase text-slate-500">{t.cancel}</button>
              <button onClick={() => { localStorage.setItem('fg_user_name', tempName); localStorage.setItem('fg_user_role', tempRole); localStorage.setItem('fg_user_avatar', tempAvatar); setUserName(tempName); setUserRole(tempRole); setUserAvatar(tempAvatar); setIsEditingProfile(false); }} className="flex-[2] py-4 bg-brand text-white rounded-2xl font-black uppercase text-xs tracking-widest shadow-xl">Confirmar</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
