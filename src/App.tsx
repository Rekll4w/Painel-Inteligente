import {
  useEffect,
  useMemo,
  useRef,
  useState,
  type ChangeEvent,
  type ElementType,
  type ReactNode,
} from 'react';
import * as XLSX from 'xlsx';
import {
  ArcElement,
  BarElement,
  CategoryScale,
  Chart as ChartJS,
  Filler,
  Legend,
  LineElement,
  LinearScale,
  PointElement,
  Title,
  Tooltip,
} from 'chart.js';
import ChartDataLabels from 'chartjs-plugin-datalabels';
import { Bar, Line } from 'react-chartjs-2';
import {
  BarChart3,
  CalendarDays,
  ChevronDown,
  FileText,
  FolderOpen,
  Grid3X3,
  House,
  LineChart,
  Menu,
  Moon,
  RefreshCcw,
  Save,
  Share2,
  Sun,
  Trophy,
  Upload,
  X,
} from 'lucide-react';
import html2canvas from 'html2canvas';
import jsPDF from 'jspdf';
import { deflateRaw, inflateRaw } from 'pako';
import {
  SUPABASE_SAVED_VIEWS_TABLE,
  isSupabaseConfigured,
  supabase,
} from './lib/supabase';

ChartJS.register(
  CategoryScale,
  LinearScale,
  BarElement,
  LineElement,
  PointElement,
  ArcElement,
  Title,
  Tooltip,
  Legend,
  Filler,
  ChartDataLabels,
);

type ViewType = 'bar' | 'date' | 'line' | 'heatmap' | 'ranking';
type ThemeMode = 'dark' | 'light';

interface DashboardRecord {
  monitoriaId: string;
  operation: string;
  sourceOperation: string;
  monitorName: string;
  profile: string;
  hourLabel: string;
  dateKey: string;
  dateLabel: string;
  metaMes: number;
  metaDia: number;
  metaHora: number;
}

interface MonitorSeries {
  name: string;
  data: number[];
  total: number;
}

interface HeatmapRow {
  name: string;
  data: number[];
  total: number;
}

interface FilterOption {
  value: string;
  label: string;
  count: number;
}

interface OperationSummary {
  name: string;
  total: number;
  metaMes: number;
  metaDia: number;
  metaHora: number;
}

interface DataSourceState {
  mode: 'demo' | 'imported';
  fileName: string | null;
  details: string;
  warnings: string[];
  error: string | null;
}

interface SavedImportItem {
  id: string;
  fileName: string;
  importedAt: string;
  records: DashboardRecord[];
  source: DataSourceState;
  snapshot: {
    view: ViewType;
    selectedOp: string;
    selectedDate: string;
    selectedProfile: string;
    selectedMonitor: string;
    selectedTmmOperation: string;
  };
}

const sampleHours = ['08:00', '09:00', '10:00', '11:00', '12:00', '13:00', '14:00', '15:00', '16:00', '18:00'];
const demoDates = ['2025-03-03', '2025-03-04', '2025-03-05', '2025-03-06', '2025-03-07', '2025-03-10', '2025-03-11'];

const sampleOperations = [
  {
    name: 'Bradesco',
    metaMes: 344,
    metaDia: 8,
    metaHora: 1,
    monitors: [{ name: 'IVAN MENDES DA SILVA', data: [0, 0, 4, 6, 13, 1, 0, 4, 5, 2], total: 35 }],
  },
  {
    name: 'BRK',
    metaMes: 375,
    metaDia: 17,
    metaHora: 3,
    monitors: [{ name: 'NOELIA NUNES DE OLIVEIRA', data: [0, 3, 3, 1, 0, 2, 2, 1, 1, 0], total: 13 }],
  },
  {
    name: 'Caixa Antifraude',
    metaMes: 14,
    metaDia: 1,
    metaHora: 0,
    monitors: [{ name: 'DEOMAICK SANTOS SOUZA', data: [1, 0, 0, 0, 1, 0, 1, 0, 0, 0], total: 3 }],
  },
  {
    name: 'Claro AD',
    metaMes: 380,
    metaDia: 17,
    metaHora: 3,
    monitors: [{ name: 'YORRANE RODRIGUES DE CAMPOS', data: [0, 0, 0, 0, 0, 0, 8, 10, 0, 0], total: 18 }],
  },
  {
    name: 'Editoria Moderna',
    metaMes: 12,
    metaDia: 1,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [2, 1, 0, 0, 0, 0, 0, 0, 0, 0], total: 3 }],
  },
  {
    name: 'FEMSA',
    metaMes: 908,
    metaDia: 10,
    metaHora: 2,
    monitors: [
      { name: 'ADRIAN DE ALMEIDA DA SILVA', data: [0, 4, 0, 4, 5, 1, 3, 3, 0, 0], total: 20 },
      { name: 'BRUNA GRAZIELA DI CIANNI', data: [3, 5, 5, 4, 2, 0, 4, 2, 0, 0], total: 25 },
      { name: 'LETICIA PEREIRA NOBRE DA SILVA', data: [0, 1, 2, 7, 5, 0, 0, 0, 0, 0], total: 15 },
      { name: 'STEFANY REMI LIMA', data: [0, 0, 0, 1, 0, 0, 0, 0, 0, 0], total: 1 },
    ],
  },
  {
    name: 'Flex',
    metaMes: 4,
    metaDia: 0,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [0, 0, 0, 1, 0, 0, 0, 0, 0, 0], total: 1 }],
  },
  {
    name: 'Grupo MOK',
    metaMes: 14,
    metaDia: 1,
    metaHora: 0,
    monitors: [{ name: 'RALPH HORACIO DE LIMA', data: [1, 2, 0, 0, 0, 0, 0, 0, 0, 0], total: 3 }],
  },
  {
    name: 'Ipiranga',
    metaMes: 816,
    metaDia: 19,
    metaHora: 3,
    monitors: [
      { name: 'CHAKYRA PAMELA GOMES SILVA', data: [0, 2, 3, 1, 0, 2, 5, 2, 0, 0], total: 15 },
      { name: 'TAMIRIS BATISTA LIMA', data: [3, 1, 2, 5, 2, 0, 4, 5, 0, 0], total: 22 },
    ],
  },
  {
    name: 'JDE',
    metaMes: 20,
    metaDia: 1,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [0, 0, 0, 0, 1, 2, 1, 1, 0, 0], total: 5 }],
  },
  {
    name: 'SOFTYS',
    metaMes: 30,
    metaDia: 1,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [0, 0, 2, 1, 0, 0, 0, 0, 0, 0], total: 3 }],
  },
  {
    name: 'Sumup - N1',
    metaMes: 744,
    metaDia: 11,
    metaHora: 2,
    monitors: [
      { name: 'PEDRO HENRIQUE RUEL', data: [2, 1, 1, 0, 2, 2, 1, 0, 0, 0], total: 9 },
      { name: 'TAWANY DA SILVA RIBEIRO', data: [2, 2, 0, 2, 0, 1, 1, 3, 0, 0], total: 11 },
      { name: 'YASMIN VITORIA DE CARVALHO', data: [0, 4, 2, 0, 4, 2, 0, 3, 0, 0], total: 15 },
    ],
  },
  {
    name: 'Sumup - N2',
    metaMes: 140,
    metaDia: 6,
    metaHora: 1,
    monitors: [
      { name: 'PEDRO VASCONCELOS DE ALENCAR', data: [1, 1, 3, 1, 2, 0, 1, 1, 1, 0], total: 11 },
      { name: 'YASMIN VITORIA DE CARVALHO', data: [0, 0, 0, 0, 1, 0, 0, 0, 0, 0], total: 1 },
    ],
  },
  {
    name: 'Suzano',
    metaMes: 6,
    metaDia: 0,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [0, 1, 1, 0, 0, 0, 0, 0, 0, 0], total: 2 }],
  },
  {
    name: 'Svile',
    metaMes: 52,
    metaDia: 2,
    metaHora: 0,
    monitors: [{ name: 'TAINA RODRIGUES SOUZA', data: [0, 0, 0, 0, 0, 0, 1, 0, 0, 0], total: 1 }],
  },
  {
    name: 'Ultragaz',
    metaMes: 360,
    metaDia: 8,
    metaHora: 1,
    monitors: [
      { name: 'ALICIA KEITTY FLORES DA SILVA', data: [4, 4, 3, 2, 0, 2, 2, 1, 0, 0], total: 18 },
      { name: 'WELLINGTON LUIZ SABINO PEREIRA', data: [1, 3, 2, 1, 3, 0, 4, 2, 0, 0], total: 16 },
    ],
  },
  {
    name: 'VERO',
    metaMes: 50,
    metaDia: 2,
    metaHora: 0,
    monitors: [{ name: 'DEOMAICK SANTOS SOUZA', data: [0, 0, 0, 0, 0, 0, 0, 1, 0, 0], total: 1 }],
  },
  {
    name: 'Vibra Energia',
    metaMes: 186,
    metaDia: 8,
    metaHora: 1,
    monitors: [{ name: 'MARCIANA PEREIRA BARBOSA', data: [0, 1, 2, 1, 0, 1, 1, 1, 0, 0], total: 7 }],
  },
] as const;

const palette = [
  '#1d0334', '#441f60', '#430875', '#6d23ac', '#a34dec',
  '#d196ff', '#ff8206', '#282828', '#8c63b2', '#5a2a8c',
  '#7b4dc7', '#2b0c46', '#5f3e85', '#b184dd', '#f39a3d',
  '#3b3150', '#8b5cf6', '#c084fc', '#7c3aed', '#2f1b46',
];

// Tabela fixa de metas por operação (regra única para Meta mês, Meta dia e Meta hora quando houver arquivo importado)
const operationMetaTable: Record<string, { monitores: number; metaMes: number; diasUteis: number; metaDia: number; horasProdutivas: number; metaHora: number }> = {
  ALIGN: { monitores: 1, metaMes: 20, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  BRADESCO: { monitores: 2, metaMes: 344, diasUteis: 22, metaDia: 8, horasProdutivas: 6.5, metaHora: 1 },
  BRK: { monitores: 1, metaMes: 375, diasUteis: 22, metaDia: 17, horasProdutivas: 6.5, metaHora: 3 },
  'CAIXA ANTIFRAUDE': { monitores: 1, metaMes: 14, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  CLARO: { monitores: 8, metaMes: 2660, diasUteis: 22, metaDia: 15, horasProdutivas: 6.5, metaHora: 2 },
  'CLARO AD': { monitores: 1, metaMes: 380, diasUteis: 22, metaDia: 17, horasProdutivas: 6.5, metaHora: 3 },
  'DECOLAR RA': { monitores: 1, metaMes: 72, diasUteis: 22, metaDia: 3, horasProdutivas: 6.5, metaHora: 1 },
  'DECOLAR SAC': { monitores: 1, metaMes: 88, diasUteis: 22, metaDia: 4, horasProdutivas: 6.5, metaHora: 1 },
  DIGIMAIS: { monitores: 1, metaMes: 60, diasUteis: 22, metaDia: 3, horasProdutivas: 6.5, metaHora: 0 },
  FEMSA: { monitores: 4, metaMes: 908, diasUteis: 22, metaDia: 10, horasProdutivas: 6.5, metaHora: 2 },
  FLEX: { monitores: 1, metaMes: 4, diasUteis: 22, metaDia: 0, horasProdutivas: 6.5, metaHora: 0 },
  IPIRANGA: { monitores: 2, metaMes: 816, diasUteis: 22, metaDia: 19, horasProdutivas: 6.5, metaHora: 3 },
  JDE: { monitores: 1, metaMes: 20, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  'EDITORA MODERNA': { monitores: 1, metaMes: 12, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  MOK: { monitores: 1, metaMes: 14, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  'MOK GENERALI': { monitores: 1, metaMes: 100, diasUteis: 22, metaDia: 5, horasProdutivas: 6.5, metaHora: 1 },
  'OXXO N1': { monitores: 1, metaMes: 14, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  'OXXO N2': { monitores: 1, metaMes: 12, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  SAMSONITE: { monitores: 1, metaMes: 10, diasUteis: 22, metaDia: 0, horasProdutivas: 6.5, metaHora: 0 },
  SOFTYS: { monitores: 1, metaMes: 30, diasUteis: 22, metaDia: 1, horasProdutivas: 6.5, metaHora: 0 },
  SUHAI: { monitores: 1, metaMes: 36, diasUteis: 22, metaDia: 2, horasProdutivas: 6.5, metaHora: 0 },
  'SUMUP NIVEL 1': { monitores: 3, metaMes: 744, diasUteis: 22, metaDia: 11, horasProdutivas: 6.5, metaHora: 2 },
  'SUMUP NIVEL 2': { monitores: 1, metaMes: 140, diasUteis: 22, metaDia: 6, horasProdutivas: 6.5, metaHora: 1 },
  SUZANO: { monitores: 1, metaMes: 6, diasUteis: 22, metaDia: 0, horasProdutivas: 6.5, metaHora: 0 },
  SWILE: { monitores: 1, metaMes: 52, diasUteis: 22, metaDia: 2, horasProdutivas: 6.5, metaHora: 0 },
  ULTRAGAZ: { monitores: 2, metaMes: 360, diasUteis: 22, metaDia: 8, horasProdutivas: 6.5, metaHora: 1 },
  VERO: { monitores: 1, metaMes: 50, diasUteis: 22, metaDia: 2, horasProdutivas: 6.5, metaHora: 0 },
  'VIBRA ENERGIA': { monitores: 1, metaMes: 186, diasUteis: 22, metaDia: 8, horasProdutivas: 6.5, metaHora: 1 },
};

const operationMetaAliases: Record<string, string> = {
  'BRK SAC': 'BRK',
  'EDITORIA MODERNA': 'EDITORA MODERNA',
  MODERNA: 'EDITORA MODERNA',
  'GRUPO MOK': 'MOK',
  SVILE: 'SWILE',
  DECOLAR: 'DECOLAR RA',
  'DECOLAR RA': 'DECOLAR RA',
  'DECOLAR SAC': 'DECOLAR SAC',
  'SUMUP - N1': 'SUMUP NIVEL 1',
  'SUMUP N1': 'SUMUP NIVEL 1',
  'SUMUP - N2': 'SUMUP NIVEL 2',
  'SUMUP N2': 'SUMUP NIVEL 2',
};

const getFixedMetaForOperation = (operationName: string) => {
  const normalizedOperation = normalizeOperationKey(operationName);
  const directKey = Object.keys(operationMetaTable).find((key) => normalizeOperationKey(key) === normalizedOperation);
  if (directKey) return operationMetaTable[directKey];

  const aliasKey = Object.entries(operationMetaAliases).find(([alias]) => normalizeOperationKey(alias) === normalizedOperation)?.[1];
  if (!aliasKey) return null;

  return operationMetaTable[aliasKey] ?? null;
};

const staticOperationTmm: Record<string, string> = {
  'DECOLAR RA': '00:50:00',
  'DECOLAR SAC': '00:28:00',
  'DIGI+': '00:29:24',
  FEMSA: '00:26:33',
  'GRUPO MOK': '00:36:00',
  'MOK GENERALI': '00:49:00',
  LENOVO: '00:05:28',
  'SKY VC': '00:15:40',
  'SKY COBRANCA': '00:08:48',
  SOFTYS: '00:11:00',
  SUHAI: '00:17:25',
  'SUMUP N1': '00:42:00',
  'SUMUP BR EARLY LIFE': '00:30:08',
  'SUMUP PF/MEI': '00:24:24',
  'SUMUP PJTÃO': '00:25:44',
  'SUMUP RETENÇÃO': '00:29:04',
  'SUMUP COBRANCA': '00:10:00',
  'SUMUP FOLLOW THE SUN': '00:50:00',
  'SUMUP ACTIVATION': '00:50:00',
  VIBRA: '00:14:45',
  BRADESCO: '00:16:06',
  CLARO: '00:32:33',
  IPIRANGA: '00:32:10',
  'BRK SAC': '00:19:09',
  SVILE: '00:11:15',
  ULTRAGAZ: '00:24:37',
  ALIGN: '00:29:10',
  'CAIXA ANTIFRAUDE': '00:13:45',
  FLEX: '00:12:45',
  JDE: '00:19:55',
  MODERNA: '00:07:58',
  SAMSONITE: '00:11:03',
  SUZANO: '00:12:47',
  OXXO: '00:40:00',
};

const tmmOperationAliases: Record<string, string> = {
  BRADESCO: 'BRADESCO',
  BRK: 'BRK SAC',
  'BRK SAC': 'BRK SAC',
  'CAIXA ANTIFRAUDE': 'CAIXA ANTIFRAUDE',
  'CLARO AD': 'CLARO',
  CLARO: 'CLARO',
  'EDITORIA MODERNA': 'MODERNA',
  MODERNA: 'MODERNA',
  FEMSA: 'FEMSA',
  FLEX: 'FLEX',
  'GRUPO MOK': 'GRUPO MOK',
  IPIRANGA: 'IPIRANGA',
  JDE: 'JDE',
  SOFTYS: 'SOFTYS',
  'SUMUP - N1': 'SUMUP N1',
  'SUMUP N1': 'SUMUP N1',
  'SUMUP - N2': 'SUMUP PF/MEI',
  'SUMUP PF/MEI': 'SUMUP PF/MEI',
  SUZANO: 'SUZANO',
  SVILE: 'SVILE',
  ULTRAGAZ: 'ULTRAGAZ',
  VERO: 'SKY VC',
  'VIBRA ENERGIA': 'VIBRA',
  VIBRA: 'VIBRA',
};

const columnAliases = {
  monitoriaId: ['nummonitoria', 'numdamonitoria', 'numeromonitoria'],
  adjustedOperation: ['operacaoajustada', 'operacaoajustadafinal'],
  sourceOperation: ['operacao'],
  hour: ['horariomonitoria', 'horariodamonitoria', 'horamonitoria', 'horario'],
  date: ['dataajustada', 'datamonitoria', 'datadamonitoria', 'data', 'dtmonitoria', 'datadaregistro'],
  monitor: ['nomemonitor', 'nomedomonitor', 'monitor', 'nomeanalista', 'analista', 'usuario', 'responsavel'],
  profile: ['perfilmonitoria', 'perfil', 'perfilmonitoracao'],
  metaMes: ['metames', 'metamensal'],
  metaDia: ['metadia', 'metadiaria'],
  metaHora: ['metahora'],
};

const specialBaseSheetConfigs = {
  baseclaro: {
    operation: 'Claro',
    monitorFallback: 'Base Claro',
    monitorColumn: 'P',
    profileColumn: 'R',
    dateColumn: 'A',
    volumeMode: 'count',
  },
  basedecolar: {
    operation: 'Decolar',
    monitorFallback: 'Base Decolar',
    monitorColumn: 'D',
    profileColumn: 'FO',
    dateColumn: 'FQ',
    hourColumn: 'FS',
    volumeMode: 'count',
  },
  basesuhai: {
    operation: 'Suhai',
    monitorFallback: 'Base Suhai',
    monitorColumn: 'L',
    profileColumn: 'N',
    dateColumn: 'M',
    volumeColumn: 'H',
    volumeMode: 'sum',
  },
} as const;

const themeVars = {
  dark: {
    '--bg': '#1d0334',
    '--bg-soft': 'rgba(29,3,52,0.84)',
    '--surface': '#282828',
    '--surface-2': '#441f60',
    '--surface-3': '#2b0c46',
    '--border': '#6d23ac',
    '--accent': '#ff8206',
    '--accent-2': '#a34dec',
    '--accent-3': '#d196ff',
    '--text': '#ffffff',
    '--muted': '#d196ff',
    '--helper': '#b18bcf',
    '--grid': 'rgba(209,150,255,0.07)',
    '--shadow': '0 18px 40px rgba(0,0,0,0.28)',
    '--chart-border': '#282828',
  },
  light: {
    '--bg': '#f8f5fc',
    '--bg-soft': 'rgba(248,245,252,0.92)',
    '--surface': '#ffffff',
    '--surface-2': '#f4eefb',
    '--surface-3': '#ede4f8',
    '--border': '#d8c4ee',
    '--accent': '#ff8206',
    '--accent-2': '#6d23ac',
    '--accent-3': '#430875',
    '--text': '#1d0334',
    '--muted': '#744c97',
    '--helper': '#8262a4',
    '--grid': 'rgba(109,35,172,0.05)',
    '--shadow': '0 14px 34px rgba(68,31,96,0.10)',
    '--chart-border': '#ffffff',
  },
} satisfies Record<ThemeMode, Record<string, string>>;

const scaleStyle = (theme: ThemeMode) => ({
  ticks: {
    color: theme === 'dark' ? '#e8edf5' : '#102033',
    font: { family: 'DM Mono', size: 11 } as const,
  },
  grid: { color: theme === 'dark' ? 'rgba(255,255,255,0.04)' : 'rgba(16,32,51,0.08)' },
});

const axisTitleStyle = (theme: ThemeMode) => ({
  display: true,
  color: theme === 'dark' ? '#e8edf5' : '#102033',
  font: { family: 'DM Mono', size: 10 } as const,
});

const createDataLabelOptions = (theme: ThemeMode, anchor: 'end' | 'center' = 'end', align: 'top' | 'end' | 'center' = 'top') => ({
  display: true,
  color: theme === 'dark' ? '#e8edf5' : '#102033',
  anchor,
  align,
  clamp: true,
  clip: false,
  offset: anchor === 'center' ? 0 : 2,
  font: { family: 'DM Mono', size: 9, weight: '600' as const },
  formatter: (value: unknown) => {
    const numeric = Number(value ?? 0);
    return numeric > 0 ? numeric : '';
  },
});

const normalizeHeader = (value: string) =>
  value
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, '');

const pad = (value: number) => value.toString().padStart(2, '0');

const parseText = (value: unknown, fallback = '') => {
  const text = String(value ?? '').trim();
  return text || fallback;
};

const parseOperationName = (value: unknown, fallback = 'Sem Operação') => {
  const text = parseText(value, fallback);
  return text.replace(/\s+/g, ' ').trim() || fallback;
};

const parseNumeric = (value: unknown) => {
  if (typeof value === 'number' && Number.isFinite(value)) return value;
  const raw = String(value ?? '').trim();
  if (!raw) return 0;
  const normalized = raw.includes(',') && raw.includes('.')
    ? raw.replace(/\./g, '').replace(',', '.')
    : raw.replace(',', '.');
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : 0;
};

const formatDateLabel = (dateKey: string) => {
  const [year, month, day] = dateKey.split('-');
  if (!year || !month || !day) return dateKey;
  return `${day}/${month}/${year}`;
};

const buildDateInfo = (year: number, month: number, day: number) => {
  const key = `${year}-${pad(month)}-${pad(day)}`;
  return { key, label: formatDateLabel(key) };
};

const getEmptyDateInfo = () => ({ key: '__sem_data__', label: 'Sem data' });

const normalizeProfile = (value: unknown) => {
  const text = parseText(value);
  if (!text) return 'Sem perfil';
  const normalized = normalizeHeader(text);
  if (normalized.includes('supervis')) return 'Supervisão';
  if (normalized.includes('qualidade')) return 'Qualidade';
  return text;
};

const parseHourLabel = (value: unknown) => {
  if (value instanceof Date && !Number.isNaN(value.getTime())) return `${pad(value.getHours())}:00`;

  if (typeof value === 'number' && Number.isFinite(value)) {
    if (value >= 0 && value < 1) {
      const totalMinutes = Math.round(value * 24 * 60);
      const hour = Math.floor(totalMinutes / 60) % 24;
      return `${pad(hour)}:00`;
    }
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && typeof parsed.H === 'number') return `${pad(parsed.H)}:00`;
  }

  const raw = String(value ?? '').trim();
  if (!raw) return 'Sem Hora';
  if (normalizeHeader(raw) === 'semhora') return 'Sem Hora';

  const numericRaw = raw.replace(',', '.');
  const numericValue = Number(numericRaw);
  if (Number.isFinite(numericValue) && raw !== '') {
    if (numericValue >= 0 && numericValue < 1) {
      const totalMinutes = Math.round(numericValue * 24 * 60);
      const hour = Math.floor(totalMinutes / 60) % 24;
      return `${pad(hour)}:00`;
    }
    const parsedNumeric = XLSX.SSF.parse_date_code(numericValue);
    if (parsedNumeric && typeof parsedNumeric.H === 'number') return `${pad(parsedNumeric.H)}:00`;
  }

  const hourMatch = raw.match(/(?:^|\s)(\d{1,2}):(\d{2})(?::\d{2})?(?:$|\s)/);
  if (hourMatch) {
    const hour = Number(hourMatch[1]);
    if (hour >= 0 && hour <= 23) return `${pad(hour)}:00`;
  }

  const integerHour = raw.match(/^(\d{1,2})$/);
  if (integerHour) {
    const hour = Number(integerHour[1]);
    if (hour >= 0 && hour <= 23) return `${pad(hour)}:00`;
  }

  const parsedDate = new Date(raw);
  if (!Number.isNaN(parsedDate.getTime())) return `${pad(parsedDate.getHours())}:00`;

  return 'Sem Hora';
};

const parseDateInfo = (value: unknown) => {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    return buildDateInfo(value.getFullYear(), value.getMonth() + 1, value.getDate());
  }

  if (typeof value === 'number' && Number.isFinite(value)) {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed && parsed.y && parsed.m && parsed.d) return buildDateInfo(parsed.y, parsed.m, parsed.d);
  }

  const raw = String(value ?? '').trim();
  if (!raw) return getEmptyDateInfo();

  const isoMatch = raw.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) return buildDateInfo(Number(isoMatch[1]), Number(isoMatch[2]), Number(isoMatch[3]));

  const brMatch = raw.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (brMatch) {
    const year = Number(brMatch[3].length === 2 ? `20${brMatch[3]}` : brMatch[3]);
    return buildDateInfo(year, Number(brMatch[2]), Number(brMatch[1]));
  }

  const parsedDate = new Date(raw);
  if (!Number.isNaN(parsedDate.getTime())) {
    return buildDateInfo(parsedDate.getFullYear(), parsedDate.getMonth() + 1, parsedDate.getDate());
  }

  return { key: `raw:${raw}`, label: raw };
};

const getHourSortValue = (label: string) => {
  if (label === 'Sem Hora') return Number.MAX_SAFE_INTEGER - 1;
  const match = label.match(/^(\d{2}):(\d{2})$/);
  if (!match) return Number.MAX_SAFE_INTEGER;
  return Number(match[1]) * 60 + Number(match[2]);
};

const sortHourLabels = (hours: string[]) => [...hours].sort((a, b) => {
  const sortDiff = getHourSortValue(a) - getHourSortValue(b);
  return sortDiff !== 0 ? sortDiff : a.localeCompare(b);
});

const sortDateKeys = (dateKeys: string[]) => [...dateKeys].sort((a, b) => {
  if (a === '__sem_data__') return 1;
  if (b === '__sem_data__') return -1;
  if (a.startsWith('raw:') && !b.startsWith('raw:')) return 1;
  if (b.startsWith('raw:') && !a.startsWith('raw:')) return -1;
  return a.localeCompare(b);
});

const getLatestSavedViewDateLabel = (item: SavedImportItem) => {
  const validRecords = item.records.filter(
    (record) => record.dateKey && record.dateKey !== '__sem_data__' && !record.dateKey.startsWith('raw:'),
  );

  if (validRecords.length === 0) return 'Sem data';

  const latestRecord = validRecords.reduce((latest, current) => (
    current.dateKey > latest.dateKey ? current : latest
  ));

  return latestRecord.dateLabel;
};

const FILTER_DELIMITER = '|||';

const decodeFilterSelection = (value: string) => {
  if (!value || value === '__all__') return [];
  return value.split(FILTER_DELIMITER).map((item) => item.trim()).filter(Boolean);
};

const encodeFilterSelection = (values: string[]) => {
  const unique = [...new Set(values.map((item) => item.trim()).filter(Boolean))];
  return unique.length > 0 ? unique.join(FILTER_DELIMITER) : '__all__';
};

const matchesFilterSelection = (recordValue: string, selectedValue: string) => {
  const selectedItems = decodeFilterSelection(selectedValue);
  return selectedItems.length === 0 || selectedItems.includes(recordValue);
};

const getFilterSelectionLabel = (value: string, fallback: string) => {
  const selectedItems = decodeFilterSelection(value);
  if (selectedItems.length === 0) return fallback;
  if (selectedItems.length === 1) return selectedItems[0];
  if (selectedItems.length === 2) return selectedItems.join(', ');
  return `${selectedItems.length} selecionados`;
};

const sanitizeFilterSelection = (value: string, options: FilterOption[]) => {
  const allowed = new Set(options.map((option) => option.value));
  return encodeFilterSelection(decodeFilterSelection(value).filter((item) => allowed.has(item)));
};

const pickColumn = (headers: string[], aliases: string[]) => {
  const exact = headers.find((header) => aliases.includes(normalizeHeader(header)));
  if (exact) return exact;
  return headers.find((header) => {
    const normalized = normalizeHeader(header);
    return aliases.some((alias) => normalized.includes(alias) || alias.includes(normalized));
  });
};

const pickExactHeader = (headers: string[], alias: string) =>
  headers.find((header) => normalizeHeader(header) === alias);

const pickAdjustedOperationHeader = (headers: string[]) => {
  const exact = pickExactHeader(headers, 'operacaoajustada');
  if (exact) return exact;

  return headers.find((header) => {
    const normalized = normalizeHeader(header);
    return normalized.includes('operacaoajustada') || (normalized.includes('operacao') && normalized.includes('ajustada'));
  });
};

const getSpecialBaseSheetConfig = (sheetName: string) => {
  const normalizedSheetName = normalizeHeader(sheetName);
  return specialBaseSheetConfigs[normalizedSheetName as keyof typeof specialBaseSheetConfigs] ?? null;
};

const getColumnIndexFromLetter = (columnLetter: string) => {
  let index = 0;
  const normalized = columnLetter.trim().toUpperCase();

  for (let position = 0; position < normalized.length; position += 1) {
    index = index * 26 + (normalized.charCodeAt(position) - 64);
  }

  return Math.max(0, index - 1);
};

const shouldSkipSpecialBaseRow = (row: unknown[], dateColumnIndex: number) => {
  const dateCell = parseText(row[dateColumnIndex]);
  if (!dateCell) return true;

  const normalizedDateCell = normalizeHeader(dateCell);
  return normalizedDateCell === 'data' || normalizedDateCell === 'dataajustada';
};

const createDemoRecords = () => {
  let counter = 1;

  return sampleOperations.flatMap((operation, operationIndex) =>
    operation.monitors.flatMap((monitor, monitorIndex) =>
      monitor.data.flatMap((count, hourIndex) =>
        Array.from({ length: count }, (_, entryIndex) => {
          const dateKey = demoDates[(operationIndex * 3 + monitorIndex * 5 + hourIndex + entryIndex) % demoDates.length];
          return {
            monitoriaId: `SIM-${pad(counter++)}`,
            operation: parseOperationName(operation.name),
            sourceOperation: parseOperationName(operation.name),
            monitorName: monitor.name,
            profile: (operationIndex + monitorIndex + entryIndex) % 2 === 0 ? 'Qualidade' : 'Supervisão',
            hourLabel: sampleHours[hourIndex],
            dateKey,
            dateLabel: formatDateLabel(dateKey),
            metaMes: operation.metaMes,
            metaDia: operation.metaDia,
            metaHora: operation.metaHora,
          } satisfies DashboardRecord;
        }),
      ),
    ),
  );
};

const demoRecords = createDemoRecords();

const buildOperationSummaries = (records: DashboardRecord[]) => {
  const summary = new Map<string, OperationSummary>();

  records.forEach((record) => {
    const current = summary.get(record.operation);
    if (current) {
      current.total += 1;
      current.metaMes = Math.max(current.metaMes, record.metaMes);
      current.metaDia = Math.max(current.metaDia, record.metaDia);
      current.metaHora = Math.max(current.metaHora, record.metaHora);
      return;
    }

    summary.set(record.operation, {
      name: record.operation,
      total: 1,
      metaMes: record.metaMes,
      metaDia: record.metaDia,
      metaHora: record.metaHora,
    });
  });

  return [...summary.values()].sort((a, b) => b.total - a.total || a.name.localeCompare(b.name));
};

const buildCounts = (
  records: DashboardRecord[],
  labels: string[],
  selector: (record: DashboardRecord) => string,
) => {
  const counts = new Map<string, number>();
  labels.forEach((label) => counts.set(label, 0));

  records.forEach((record) => {
    const key = selector(record);
    if (!counts.has(key)) counts.set(key, 0);
    counts.set(key, (counts.get(key) ?? 0) + 1);
  });

  return labels.map((label) => counts.get(label) ?? 0);
};

const buildMonitorSeries = (records: DashboardRecord[], hours: string[]) => {
  const hourIndex = new Map(hours.map((hour, index) => [hour, index]));
  const monitors = new Map<string, MonitorSeries>();

  records.forEach((record) => {
    const key = record.monitorName || 'Sem monitor';
    const target = monitors.get(key) ?? {
      name: key,
      data: Array.from({ length: hours.length }, () => 0),
      total: 0,
    };

    target.total += 1;

    const index = hourIndex.get(record.hourLabel);
    if (typeof index === 'number') {
      target.data[index] += 1;
    }

    monitors.set(key, target);
  });

  return [...monitors.values()].sort((a, b) => b.total - a.total || a.name.localeCompare(b.name));
};

const buildDateHeatmapRows = (
  records: DashboardRecord[],
  dateKeys: string[],
  hours: string[],
  dateLabelMap: Map<string, string>,
) => {
  const dateIndex = new Map(dateKeys.map((key, index) => [key, index]));
  const hourIndex = new Map(hours.map((hour, index) => [hour, index]));
  const rows: HeatmapRow[] = dateKeys.map((key) => ({
    name: dateLabelMap.get(key) ?? key,
    data: Array.from({ length: hours.length }, () => 0),
    total: 0,
  }));

  records.forEach((record) => {
    const row = dateIndex.get(record.dateKey);
    const column = hourIndex.get(record.hourLabel);
    if (typeof row === 'number' && typeof column === 'number') {
      rows[row].data[column] += 1;
      rows[row].total += 1;
    }
  });

  return rows.filter((row) => row.total > 0);
};

const buildMonitorDateHeatmapRows = (
  records: DashboardRecord[],
  dateKeys: string[],
  monitorNames: string[],
) => {
  const dateIndex = new Map(dateKeys.map((key, index) => [key, index]));
  const monitorRows = new Map<string, HeatmapRow>();

  monitorNames.forEach((name) => {
    monitorRows.set(name, {
      name,
      data: Array.from({ length: dateKeys.length }, () => 0),
      total: 0,
    });
  });

  records.forEach((record) => {
    const row = monitorRows.get(record.monitorName || 'Sem monitor');
    const column = dateIndex.get(record.dateKey);
    if (row && typeof column === 'number') {
      row.data[column] += 1;
      row.total += 1;
    }
  });

  return monitorNames
    .map((name) => monitorRows.get(name))
    .filter((row): row is HeatmapRow => !!row && row.total > 0);
};

const buildOperationDateHeatmapRows = (
  records: DashboardRecord[],
  dateKeys: string[],
  operationNames: string[],
) => {
  const dateIndex = new Map(dateKeys.map((key, index) => [key, index]));
  const operationRows = new Map<string, HeatmapRow>();

  operationNames.forEach((name) => {
    operationRows.set(name, {
      name,
      data: Array.from({ length: dateKeys.length }, () => 0),
      total: 0,
    });
  });

  records.forEach((record) => {
    const row = operationRows.get(record.operation || 'Sem Operação');
    const column = dateIndex.get(record.dateKey);
    if (row && typeof column === 'number') {
      row.data[column] += 1;
      row.total += 1;
    }
  });

  return operationNames
    .map((name) => operationRows.get(name))
    .filter((row): row is HeatmapRow => !!row && row.total > 0);
};

const getMonitorColorFactory = (records: DashboardRecord[]) => {
  const monitorNames = [...new Set(records.map((record) => record.monitorName || 'Sem monitor'))];
  return (monitorName: string) => palette[monitorNames.indexOf(monitorName) % palette.length] ?? palette[0];
};

const normalizeOperationKey = (value: string) => normalizeHeader(value).toUpperCase();

const getTmmForOperation = (operationName: string) => {
  const normalizedOperation = normalizeOperationKey(operationName);
  const alias = tmmOperationAliases[normalizedOperation] ?? operationName;

  if (staticOperationTmm[alias]) return staticOperationTmm[alias];

  const directKey = Object.keys(staticOperationTmm).find((key) => normalizeOperationKey(key) === normalizedOperation);
  if (directKey) return staticOperationTmm[directKey];

  const aliasKey = Object.entries(tmmOperationAliases).find(([key]) => key === normalizedOperation)?.[1];
  return aliasKey ? staticOperationTmm[aliasKey] ?? 'N/D' : 'N/D';
};

const resolveTmmOptionForOperation = (operationName: string) => {
  const normalizedOperation = normalizeOperationKey(operationName);
  const alias = tmmOperationAliases[normalizedOperation];

  if (alias && staticOperationTmm[alias]) return alias;

  const directKey = Object.keys(staticOperationTmm).find((key) => normalizeOperationKey(key) === normalizedOperation);
  return directKey ?? null;
};

const resolveDecolarSpecialOperation = (row: unknown[]) => {
  const rowText = row
    .map((value) => String(value ?? '').trim())
    .filter(Boolean)
    .join(' | ')
    .toUpperCase();

  if (/\bSAC\b/.test(rowText)) return 'Decolar SAC';
  if (/RECLAME\s*AQUI/.test(rowText) || /\bRA\b/.test(rowText)) return 'Decolar RA';
  return 'Decolar RA';
};

const parseWorkbook = (buffer: ArrayBuffer) => {
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
  const warnings: string[] = [];
  const parsedRecords: DashboardRecord[] = [];
  let usedSheets = 0;

  workbook.SheetNames.forEach((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    const specialBaseConfig = getSpecialBaseSheetConfig(sheetName);

    if (specialBaseConfig) {
      const sheetRows = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '', raw: true });
      if (sheetRows.length === 0) return;

      usedSheets += 1;

      const dateColumnIndex = getColumnIndexFromLetter(specialBaseConfig.dateColumn);
      const monitorColumnIndex = getColumnIndexFromLetter(specialBaseConfig.monitorColumn);
      const profileColumnIndex = getColumnIndexFromLetter(specialBaseConfig.profileColumn);
      const hourColumnIndex = 'hourColumn' in specialBaseConfig && specialBaseConfig.hourColumn
        ? getColumnIndexFromLetter(specialBaseConfig.hourColumn)
        : null;
      const volumeColumnIndex = 'volumeColumn' in specialBaseConfig && specialBaseConfig.volumeColumn
        ? getColumnIndexFromLetter(specialBaseConfig.volumeColumn)
        : null;

      sheetRows.forEach((row, rowIndex) => {
        if (!Array.isArray(row)) return;
        if (shouldSkipSpecialBaseRow(row, dateColumnIndex)) return;

        const dateValue = row[dateColumnIndex];
        const dateInfo = parseDateInfo(dateValue);
        if (!dateValue || dateInfo.key === '__sem_data__') return;

        const volume = specialBaseConfig.volumeMode === 'sum'
          ? Math.max(0, Math.round(parseNumeric(volumeColumnIndex !== null ? row[volumeColumnIndex] : 0)))
          : 1;

        if (volume <= 0) return;

        const baseMonitorName = parseText(row[monitorColumnIndex], specialBaseConfig.monitorFallback);
        const normalizedProfile = normalizeProfile(row[profileColumnIndex]);
        const profile = specialBaseConfig.operation === 'Claro' && normalizedProfile === 'Sem perfil'
          ? 'Qualidade'
          : normalizedProfile;
        const hourLabel = hourColumnIndex !== null ? parseHourLabel(row[hourColumnIndex]) : 'Sem Hora';
        const resolvedOperation = specialBaseConfig.operation === 'Decolar'
          ? resolveDecolarSpecialOperation(row)
          : specialBaseConfig.operation;

        for (let entryIndex = 0; entryIndex < volume; entryIndex += 1) {
          parsedRecords.push({
            monitoriaId: `${normalizeHeader(sheetName)}-${rowIndex + 1}-${entryIndex + 1}`,
            operation: resolvedOperation,
            sourceOperation: resolvedOperation,
            monitorName: baseMonitorName,
            profile,
            hourLabel,
            dateKey: dateInfo.key,
            dateLabel: dateInfo.label,
            metaMes: 0,
            metaDia: 0,
            metaHora: 0,
          });
        }
      });

      if (specialBaseConfig.operation !== 'Decolar') {
        warnings.push(`A aba ${sheetName} foi lida pela regra especial da base. A visualização horária não se aplica a esta operação.`);
      }
      return;
    }

    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: '', raw: true });

    if (rows.length === 0) return;

    const headers = Object.keys(rows[0]);
    const mapping = {
      monitoriaId: pickColumn(headers, columnAliases.monitoriaId),
      adjustedOperation: pickAdjustedOperationHeader(headers),
      sourceOperation: pickExactHeader(headers, 'operacao'),
      hour: pickColumn(headers, columnAliases.hour),
      date: pickColumn(headers, columnAliases.date),
      monitor: pickColumn(headers, columnAliases.monitor),
      profile: pickColumn(headers, columnAliases.profile),
      metaMes: pickColumn(headers, columnAliases.metaMes),
      metaDia: pickColumn(headers, columnAliases.metaDia),
      metaHora: pickColumn(headers, columnAliases.metaHora),
    };

    if (!mapping.monitoriaId || !mapping.adjustedOperation) {
      warnings.push(`A aba ${sheetName} foi ignorada por nao conter NUM_MONITORIA e Operacao Ajustada.`);
      return;
    }

    usedSheets += 1;

    rows.forEach((row) => {
      const monitoriaId = parseText(row[mapping.monitoriaId ?? '']);
      if (!monitoriaId) return;

      const operation = parseOperationName(row[mapping.adjustedOperation ?? ''], 'Sem Operação');
      const sourceOperation = mapping.sourceOperation
        ? parseOperationName(row[mapping.sourceOperation], operation)
        : operation;
      const hourLabel = mapping.hour ? parseHourLabel(row[mapping.hour]) : 'Sem Hora';
      const dateInfo = mapping.date ? parseDateInfo(row[mapping.date]) : getEmptyDateInfo();

      parsedRecords.push({
        monitoriaId,
        operation,
        sourceOperation,
        monitorName: mapping.monitor ? parseText(row[mapping.monitor], 'Sem monitor') : 'Sem monitor',
        profile: mapping.profile ? normalizeProfile(row[mapping.profile]) : 'Sem perfil',
        hourLabel,
        dateKey: dateInfo.key,
        dateLabel: dateInfo.label,
        metaMes: mapping.metaMes ? parseNumeric(row[mapping.metaMes]) : 0,
        metaDia: mapping.metaDia ? parseNumeric(row[mapping.metaDia]) : 0,
        metaHora: mapping.metaHora ? parseNumeric(row[mapping.metaHora]) : 0,
      });
    });

    if (!mapping.hour) warnings.push(`A aba ${sheetName} nao possui Horario monitoria. Os registros foram marcados como Sem Hora.`);
    if (!mapping.date) warnings.push(`A aba ${sheetName} nao possui Data monitoria. Os registros foram agrupados como Sem data.`);
    if (!mapping.monitor) warnings.push(`A aba ${sheetName} nao possui NOME_MONITOR. As visualizacoes usam Sem monitor como legenda.`);
    if (!mapping.profile) warnings.push(`A aba ${sheetName} nao possui PERFIL_MONITORIA. O filtro de perfil usa Sem perfil.`);
    if (!mapping.sourceOperation) warnings.push(`A aba ${sheetName} nao possui OPERACAO. A contagem da segmentacao de operacoes usou Operacao Ajustada como fallback.`);
  });

  if (parsedRecords.length === 0) {
    throw new Error('Nenhum registro valido foi encontrado. Verifique se a planilha contem NUM_MONITORIA e Operacao Ajustada.');
  }

  return { records: parsedRecords, warnings, details: `${parsedRecords.length} linhas importadas de ${usedSheets} aba(s) valida(s).` };
};

const useThemePreference = () => {
  const [theme, setTheme] = useState<ThemeMode>(() => {
    const stored = localStorage.getItem('dashboard-theme');
    return stored === 'light' || stored === 'dark' ? stored : 'dark';
  });

  useEffect(() => {
    localStorage.setItem('dashboard-theme', theme);
  }, [theme]);

  return { theme, setTheme };
};

const HISTORY_STORAGE_KEY = 'dashboard-import-history';
const SHARED_SNAPSHOT_PARAM = 'snapshot';
const SHARED_REMOTE_PARAM = 'shared';
const SHARE_STATUS_READY = 'Visão salva e disponível no botão Carregar.';
const SHARE_STATUS_COPIED = 'Link compartilhável copiado para a área de transferência.';
const SHARE_STATUS_SHARED = 'Link compartilhável pronto para envio.';
const SHARE_STATUS_REMOTE_SHARED = 'Link do Supabase copiado para compartilhamento.';
const SHARE_STATUS_REMOTE_READY = 'Visão salva no Supabase e disponível para todos no botão Carregar.';
const SHARE_STATUS_REMOTE_LOADED = 'Visão compartilhada carregada a partir do Supabase.';
const SHARE_STATUS_LOCAL_ONLY = 'Visão salva localmente. Não foi possível publicar a versão compartilhada.';
const SHARE_STATUS_LOADED = 'Visão compartilhada carregada a partir do link.';
const SHARE_STATUS_COPY_FALLBACK = 'Link atualizado. Copie o URL completo desta página para compartilhar.';

interface SupabaseSavedViewRow {
  id: string;
  file_name: string;
  imported_at: string;
  payload: unknown;
}

type CompactSourceState = [DataSourceState['mode'], string | null, string, string[], string | null];
type CompactSnapshotState = [ViewType, string, string, string, string, string];
type LegacyCompactSnapshotState = [ViewType, string, string, string, string];
type CompactRecord = [string, string, string, string, string, string, string, string, number, number, number];
type LegacyCompactRecord = [string, string, string, string, string, string, string, number, number, number];
type CompactSavedImportItem = [string, string, string, CompactSourceState, CompactSnapshotState | LegacyCompactSnapshotState, CompactRecord[] | LegacyCompactRecord[]];

const isSavedImportItem = (value: unknown): value is SavedImportItem => {
  if (!value || typeof value !== 'object') return false;
  const item = value as SavedImportItem;
  return (
    typeof item.id === 'string'
    && typeof item.fileName === 'string'
    && typeof item.importedAt === 'string'
    && Array.isArray(item.records)
    && !!item.source
    && !!item.snapshot
  );
};

const upsertSavedView = (_items: SavedImportItem[], nextItem: SavedImportItem) => [nextItem];

const replaceLatestSavedView = (_items: SavedImportItem[], nextItem: SavedImportItem) => [nextItem];

const toCompactSavedView = (item: SavedImportItem): CompactSavedImportItem => [
  item.id,
  item.fileName,
  item.importedAt,
  [item.source.mode, item.source.fileName, item.source.details, item.source.warnings, item.source.error],
  [
    item.snapshot.view,
    item.snapshot.selectedOp,
    item.snapshot.selectedDate,
    item.snapshot.selectedProfile,
    item.snapshot.selectedMonitor,
    item.snapshot.selectedTmmOperation,
  ],
  item.records.map((record) => [
    record.monitoriaId,
    record.operation,
    record.sourceOperation,
    record.monitorName,
    record.profile,
    record.hourLabel,
    record.dateKey,
    record.dateLabel,
    record.metaMes,
    record.metaDia,
    record.metaHora,
  ]),
];

const fromCompactSavedView = (value: unknown): SavedImportItem | null => {
  if (!Array.isArray(value) || value.length !== 6) return null;

  const [id, fileName, importedAt, source, snapshot, records] = value as CompactSavedImportItem;
  if (
    typeof id !== 'string'
    || typeof fileName !== 'string'
    || typeof importedAt !== 'string'
    || !Array.isArray(source)
    || source.length !== 5
    || !Array.isArray(snapshot)
    || (snapshot.length !== 5 && snapshot.length !== 6)
    || !Array.isArray(records)
  ) {
    return null;
  }

  const restored: SavedImportItem = {
    id,
    fileName,
    importedAt,
    source: {
      mode: source[0],
      fileName: source[1],
      details: source[2],
      warnings: Array.isArray(source[3]) ? source[3] : [],
      error: source[4],
    },
    snapshot: {
      view: snapshot[0],
      selectedOp: snapshot[1],
      selectedDate: snapshot[2],
      selectedProfile: snapshot[3],
      selectedMonitor: snapshot.length === 6 ? snapshot[4] : '__all__',
      selectedTmmOperation: snapshot.length === 6 ? snapshot[5] : snapshot[4],
    },
    records: records.map((record) => {
      if (record.length === 11) {
        return {
          monitoriaId: record[0],
          operation: record[1],
          sourceOperation: record[2],
          monitorName: record[3],
          profile: record[4],
          hourLabel: record[5],
          dateKey: record[6],
          dateLabel: record[7],
          metaMes: record[8],
          metaDia: record[9],
          metaHora: record[10],
        };
      }

      return {
        monitoriaId: record[0],
        operation: record[1],
        sourceOperation: record[1],
        monitorName: record[2],
        profile: record[3],
        hourLabel: record[4],
        dateKey: record[5],
        dateLabel: record[6],
        metaMes: record[7],
        metaDia: record[8],
        metaHora: record[9],
      };
    }),
  };

  return isSavedImportItem(restored) ? restored : null;
};

const encodeBase64Url = (bytes: Uint8Array) => {
  let binary = '';
  const chunkSize = 0x8000;
  for (let index = 0; index < bytes.length; index += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(index, index + chunkSize));
  }

  return btoa(binary)
    .replace(/\+/g, '-')
    .replace(/\//g, '_')
    .replace(/=+$/g, '');
};

const decodeBase64Url = (payload: string) => {
  const normalized = payload.replace(/-/g, '+').replace(/_/g, '/');
  const padded = normalized + '='.repeat((4 - (normalized.length % 4 || 4)) % 4);
  const binary = atob(padded);
  const bytes = new Uint8Array(binary.length);

  for (let index = 0; index < binary.length; index += 1) {
    bytes[index] = binary.charCodeAt(index);
  }

  return bytes;
};

const encodeSavedViewToUrl = (item: SavedImportItem) => {
  try {
    const compact = toCompactSavedView(item);
    const json = JSON.stringify(compact);
    const compressed = deflateRaw(new TextEncoder().encode(json));
    return encodeBase64Url(compressed);
  } catch {
    return null;
  }
};

const decodeSavedViewFromUrl = (payload: string) => {
  try {
    const bytes = decodeBase64Url(payload);
    const restoredText = inflateRaw(bytes, { to: 'string' });
    const parsed = JSON.parse(restoredText) as unknown;
    return fromCompactSavedView(parsed);
  } catch {
    return null;
  }
};

const clearSharedSnapshotFromUrl = () => {
  if (typeof window === 'undefined') return;
  const url = new URL(window.location.href);
  const hashParams = new URLSearchParams(url.hash.replace(/^#/, ''));
  hashParams.delete(SHARED_SNAPSHOT_PARAM);
  hashParams.delete(SHARED_REMOTE_PARAM);
  url.hash = hashParams.toString();
  window.history.replaceState({}, '', url.toString());
};

const syncSavedViewToUrl = (item: SavedImportItem) => {
  if (typeof window === 'undefined') return false;
  const encoded = encodeSavedViewToUrl(item);
  if (!encoded) return false;

  try {
    const url = new URL(window.location.href);
    const hashParams = new URLSearchParams(url.hash.replace(/^#/, ''));
    hashParams.set(SHARED_SNAPSHOT_PARAM, encoded);
    url.hash = hashParams.toString();
    window.history.replaceState({}, '', url.toString());
    return true;
  } catch {
    return false;
  }
};

const getSavedViewFromUrl = () => {
  if (typeof window === 'undefined') return null;
  const hashParams = new URLSearchParams(window.location.hash.replace(/^#/, ''));
  const payload = hashParams.get(SHARED_SNAPSHOT_PARAM);
  return payload ? decodeSavedViewFromUrl(payload) : null;
};

const getRemoteSavedViewIdFromUrl = () => {
  if (typeof window === 'undefined') return null;
  const hashParams = new URLSearchParams(window.location.hash.replace(/^#/, ''));
  return hashParams.get(SHARED_REMOTE_PARAM);
};

const syncRemoteSavedViewToUrl = (remoteId: string) => {
  if (typeof window === 'undefined') return false;

  try {
    const url = new URL(window.location.href);
    const hashParams = new URLSearchParams(url.hash.replace(/^#/, ''));
    hashParams.delete(SHARED_SNAPSHOT_PARAM);
    hashParams.set(SHARED_REMOTE_PARAM, remoteId);
    url.hash = hashParams.toString();
    window.history.replaceState({}, '', url.toString());
    return true;
  } catch {
    return false;
  }
};

const mapSupabaseRowToSavedView = (row: SupabaseSavedViewRow): SavedImportItem | null => {
  if (isSavedImportItem(row.payload)) {
    return {
      ...row.payload,
      id: row.id,
      fileName: row.file_name || row.payload.fileName,
      importedAt: row.imported_at ? new Date(row.imported_at).toLocaleString('pt-BR') : row.payload.importedAt,
    };
  }

  const restoredCompact = fromCompactSavedView(row.payload);
  if (!restoredCompact) return null;

  return {
    ...restoredCompact,
    id: row.id,
    fileName: row.file_name || restoredCompact.fileName,
    importedAt: row.imported_at ? new Date(row.imported_at).toLocaleString('pt-BR') : restoredCompact.importedAt,
  };
};

const isSupabaseSavedViewId = (value: string) => /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i.test(value);

const Button = ({ active, onClick, children, icon: Icon }: { active: boolean; onClick: () => void; children: ReactNode; icon?: ElementType }) => (
  <button
    onClick={onClick}
    className={`inline-flex items-center gap-1.5 rounded-md border px-3 py-1.5 text-[10px] font-semibold uppercase tracking-[0.08em] transition-all ${active ? 'border-[var(--accent)] bg-[color:rgba(255,130,6,0.14)] text-[var(--accent)] shadow-[0_0_0_1px_rgba(255,130,6,0.12)]' : 'border-[var(--border)] bg-[var(--surface)] text-[var(--muted)] hover:border-[var(--accent)] hover:text-[var(--text)]'}`}
  >
    {Icon ? <Icon size={12} /> : null}
    {children}
  </button>
);

const MultiSelectField = ({
  label,
  value,
  onChange,
  options,
  allLabel,
}: {
  label: string;
  value: string;
  onChange: (value: string) => void;
  options: FilterOption[];
  allLabel: string;
}) => {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);
  const selectedItems = decodeFilterSelection(value);

  useEffect(() => {
    const handleOutsideClick = (event: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(event.target as Node)) {
        setOpen(false);
      }
    };

    if (open) {
      document.addEventListener('mousedown', handleOutsideClick);
    }

    return () => document.removeEventListener('mousedown', handleOutsideClick);
  }, [open]);

  const toggleItem = (itemValue: string) => {
    const next = new Set(selectedItems);
    if (next.has(itemValue)) next.delete(itemValue);
    else next.add(itemValue);
    onChange(encodeFilterSelection([...next]));
  };

  const selectAll = () => onChange(encodeFilterSelection(options.map((option) => option.value)));

  return (
    <div ref={containerRef} className="space-y-1.5">
      <label className="font-['Space Grotesk'] text-[9px] font-semibold uppercase tracking-[0.18em] text-[var(--muted)]">
        {label}
      </label>
      <div className="relative">
        <button
          type="button"
          onClick={() => setOpen((current) => !current)}
          className="flex min-h-[40px] w-full items-center justify-between rounded-xl border border-[var(--border)] bg-[var(--surface)] px-3 py-2 text-left text-[12px] text-[var(--text)] transition-colors hover:border-[var(--accent-3)]"
        >
          <span className="truncate pr-2">{getFilterSelectionLabel(value, allLabel)}</span>
          <div className="flex items-center gap-2">
            {selectedItems.length > 1 ? (
              <span className="inline-flex h-5 min-w-[22px] items-center justify-center rounded-full bg-[var(--surface-2)] px-1.5 text-[10px] font-['DM Mono'] text-[var(--accent)]">
                {selectedItems.length}
              </span>
            ) : null}
            <ChevronDown size={14} className={`shrink-0 text-[var(--muted)] transition-transform ${open ? 'rotate-180' : ''}`} />
          </div>
        </button>
        {open ? (
          <div className="absolute left-0 right-0 top-[calc(100%+6px)] z-30 overflow-hidden rounded-2xl border border-[var(--border)] bg-[var(--surface)] shadow-[var(--shadow)]">
            <div className="flex items-center justify-between border-b border-[var(--border)] px-3 py-2">
              <span className="text-[10px] uppercase tracking-[0.16em] text-[var(--muted)]">{label}</span>
              <div className="flex items-center gap-3 text-[10px]">
                <button type="button" className="text-[var(--helper)] hover:text-[var(--accent)]" onClick={selectAll}>Todos</button>
                <button type="button" className="text-[var(--accent)]" onClick={() => onChange('__all__')}>Limpar</button>
              </div>
            </div>
            <div className="max-h-64 overflow-y-auto py-1.5">
              {options.length > 0 ? options.map((option) => {
                const checked = selectedItems.includes(option.value);
                return (
                  <label key={option.value} className="flex cursor-pointer items-center gap-2.5 px-3 py-2 text-[12px] text-[var(--text)] hover:bg-[var(--surface-2)]">
                    <input
                      type="checkbox"
                      checked={checked}
                      onChange={() => toggleItem(option.value)}
                      className="h-3.5 w-3.5 rounded border-[var(--border)] bg-[var(--surface-2)] accent-[var(--accent)]"
                    />
                    <span className="min-w-0 flex-1 truncate">{option.label}</span>
                    <span className={`rounded-full px-1.5 py-0.5 font-['DM Mono'] text-[10px] ${checked ? 'bg-[var(--surface-2)] text-[var(--accent)]' : 'text-[var(--helper)]'}`}>{option.count}</span>
                  </label>
                );
              }) : <div className="px-3 py-3 text-[11px] text-[var(--helper)]">Nenhuma opção disponível</div>}
            </div>
          </div>
        ) : null}
      </div>
    </div>
  );
};

const ThemeToggle = ({ theme, onToggle }: { theme: ThemeMode; onToggle: () => void }) => (
  <button
    type="button"
    onClick={onToggle}
    className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text)] transition-all hover:border-[var(--accent)] hover:text-[var(--accent)]"
    aria-label="Alternar tema"
    title={theme === 'dark' ? 'Ativar modo claro' : 'Ativar modo escuro'}
  >
    {theme === 'dark' ? <Sun size={14} /> : <Moon size={14} />}
  </button>
);

const ViewCard = ({ title, children, accent = 'blue' }: { title: ReactNode; children: ReactNode; accent?: 'blue' | 'gold' | 'red' }) => {
  const accentClass = accent === 'gold'
    ? 'before:bg-[linear-gradient(90deg,var(--accent-3),transparent)]'
    : accent === 'red'
      ? 'before:bg-[linear-gradient(90deg,var(--accent-2),transparent)]'
      : 'before:bg-[linear-gradient(90deg,var(--accent),transparent)]';

  return (
    <div className={`analytics-panel relative overflow-hidden rounded-xl p-4 before:absolute before:left-0 before:right-0 before:top-0 before:h-px ${accentClass}`}>
      <div className="relative mb-4 flex items-center gap-2 font-['Montserrat'] text-[12px] font-semibold text-[var(--text)]">
        {title}
      </div>
      <div className="relative">{children}</div>
    </div>
  );
};

const EmptyState = ({ message }: { message: string }) => (
  <div className="text-[var(--muted)] text-sm py-10 text-center">{message}</div>
);

const ToolbarActionButton = ({
  icon: Icon,
  children,
  onClick,
  disabled = false,
  accent = false,
}: {
  icon: ElementType;
  children: ReactNode;
  onClick?: () => void;
  disabled?: boolean;
  accent?: boolean;
}) => (
  <button
    type="button"
    onClick={onClick}
    disabled={disabled}
    className={`inline-flex h-8 items-center gap-1.5 rounded-md border px-3 text-[11px] font-medium transition-colors ${accent ? 'border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)] text-[var(--accent)] hover:bg-[color:rgba(255,130,6,0.18)]' : 'border-[var(--border)] bg-transparent text-[var(--text)] hover:border-[var(--accent)] hover:text-[var(--accent)]'} disabled:cursor-not-allowed disabled:opacity-50`}
  >
    <Icon size={13} />
    <span className="hidden lg:inline">{children}</span>
  </button>
);

const DashboardTopBar = ({
  theme,
  onToggleTheme,
  source,
  onImport,
  onReset,
  onSaveCurrent,
  onLoadSaved,
  onShareCurrent,
  onExportCurrent,
  onGoHome,
  showHomePage,
  savedViews,
  shareStatus,
  totalGeral,
  totalOperacoes,
  mobileSidebarOpen,
  onToggleMobileSidebar,
}: {
  theme: ThemeMode;
  onToggleTheme: () => void;
  source: DataSourceState;
  onImport: (event: ChangeEvent<HTMLInputElement>) => void;
  onReset: () => void;
  onSaveCurrent: () => void;
  onLoadSaved: (item: SavedImportItem) => void;
  onShareCurrent: () => void | Promise<void>;
  onExportCurrent: () => void | Promise<void>;
  onGoHome: () => void;
  showHomePage: boolean;
  savedViews: SavedImportItem[];
  shareStatus: string | null;
  totalGeral: number;
  totalOperacoes: number;
  mobileSidebarOpen: boolean;
  onToggleMobileSidebar: () => void;
}) => {
  const latestSavedDateLabel = savedViews[0] ? getLatestSavedViewDateLabel(savedViews[0]) : null;

  return (
    <header className="sticky top-0 z-50 border-b border-[var(--border)] bg-[var(--bg-soft)] backdrop-blur-md">
      <div className="h-[3px] bg-[linear-gradient(90deg,var(--accent-2),var(--accent),var(--accent-3))]" />
      <div className="flex items-center gap-3 px-4 py-2.5">
        <div className="flex min-w-0 items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={onToggleMobileSidebar}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text)] xl:hidden"
          >
            {mobileSidebarOpen ? <X size={14} /> : <Menu size={14} />}
          </button>
          <div className="flex h-7 w-7 items-center justify-center rounded-md border border-[color:rgba(255,130,6,0.3)] bg-[color:rgba(255,130,6,0.08)] text-[var(--accent)]">
            <BarChart3 size={14} />
          </div>
          <div className="min-w-0 hidden sm:block">
            <div className="font-['Montserrat'] text-[16px] font-bold leading-none text-[var(--text)]">
              Dashboard <span className="text-[var(--accent)]">Inteligente</span>
            </div>
            <div className="mt-0.5 text-[10px] font-medium text-[var(--helper)]">
              Para equipes de atendimento e suporte
            </div>
          </div>
          <div className="hidden h-5 w-px bg-[var(--border)] sm:block" />
          <div className="hidden items-center gap-2 md:flex">
            <span className="rounded-md border border-[var(--border)] bg-[var(--surface)] px-2.5 py-1 text-[11px] text-[var(--helper)] executive-number">{totalGeral} registros</span>
            <span className="rounded-md border border-[var(--border)] bg-[var(--surface)] px-2.5 py-1 text-[11px] text-[var(--helper)] executive-number">{totalOperacoes} ops</span>
          </div>
        </div>

        <div className="flex-1" />

        <span className="hidden text-[10px] text-[var(--helper)] xl:block">xlsx · xls · csv · ods</span>

        <div className="flex items-center gap-1.5">
          <ToolbarActionButton icon={House} onClick={onGoHome} accent={showHomePage}>Home page</ToolbarActionButton>
          <label className="inline-flex h-8 cursor-pointer items-center gap-1.5 rounded-md border border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)] px-3 text-[11px] font-medium text-[var(--accent)] hover:bg-[color:rgba(255,130,6,0.18)]">
            <Upload size={13} />
            <span className="hidden sm:inline">Importar</span>
            <input type="file" accept=".xlsx,.xls,.csv,.ods" className="hidden" onChange={onImport} />
          </label>
          <ToolbarActionButton icon={Save} onClick={onSaveCurrent} disabled={source.mode !== 'imported'}>Salvar</ToolbarActionButton>
          <ToolbarActionButton icon={FolderOpen} onClick={() => savedViews[0] && onLoadSaved(savedViews[0])} disabled={savedViews.length === 0}>Carregar</ToolbarActionButton>
          <ToolbarActionButton icon={Share2} onClick={() => { void onShareCurrent(); }} disabled={source.mode !== 'imported'}>Compartilhar</ToolbarActionButton>
          <ToolbarActionButton icon={FileText} onClick={() => { void onExportCurrent(); }}>Exportar</ToolbarActionButton>
          <ToolbarActionButton icon={RefreshCcw} onClick={onReset} accent>Demo</ToolbarActionButton>
          <ThemeToggle theme={theme} onToggle={onToggleTheme} />
        </div>
      </div>
      {(latestSavedDateLabel || source.error || source.warnings.length > 0 || shareStatus) ? (
        <div className="flex flex-wrap items-center gap-3 border-t border-[var(--border)] px-4 py-2 text-[10px]">
          {latestSavedDateLabel ? <span className="text-[var(--helper)]">Atualizado até: <strong className="text-[var(--text)]">{latestSavedDateLabel}</strong></span> : null}
          {source.error ? <span className="text-[#cc4b5b]">{source.error}</span> : null}
          {!source.error && source.warnings.length > 0 ? <span className="text-[var(--accent)]">{source.warnings[0]}</span> : null}
          {shareStatus ? <span className="text-[var(--accent)]">{shareStatus}</span> : null}
        </div>
      ) : null}
    </header>
  );
};

const SidebarSummaryCard = ({ label, value, accent = 'var(--accent)' }: { label: string; value: string | number; accent?: string }) => (
  <div className="rounded-md border border-[var(--border)] bg-[var(--surface)] p-2 text-center">
    <div className="font-['DM Mono'] text-[18px] font-bold leading-none" style={{ color: accent }}>{value}</div>
    <div className="mt-1 text-[9px] uppercase tracking-[0.14em] text-[var(--muted)]">{label}</div>
  </div>
);

const TmmSidebarField = ({ selectedValue, onChange }: { selectedValue: string; onChange: (value: string) => void }) => {
  const orderedOptions = Object.keys(staticOperationTmm).sort((a, b) => a.localeCompare(b));
  return (
    <div className="space-y-1.5">
      <label className="font-['Montserrat'] text-[8px] font-semibold uppercase tracking-[0.18em] text-[var(--muted)]">TMM</label>
      <div className="relative">
        <select
          value={selectedValue}
          onChange={(event) => onChange(event.target.value)}
          className="w-full appearance-none rounded-md border border-[var(--border)] bg-[var(--surface)] px-3 py-2 pr-8 text-[12px] text-[var(--text)] focus:border-[var(--accent)] focus:outline-none"
        >
          <option value="">Todos os TMMs</option>
          {orderedOptions.map((option) => (
            <option key={option} value={option}>{option}</option>
          ))}
        </select>
        <ChevronDown size={14} className="pointer-events-none absolute right-2.5 top-1/2 -translate-y-1/2 text-[var(--muted)]" />
      </div>
    </div>
  );
};

const FilterSidebar = ({
  selectedOp,
  selectedDate,
  selectedProfile,
  selectedMonitor,
  onOpChange,
  onDateChange,
  onProfileChange,
  onMonitorChange,
  operationOptions,
  dateOptions,
  profileOptions,
  monitorOptions,
  selectedTmmOperation,
  onTmmOperationChange,
  totalGeral,
  operationsCount,
  monitorsCount,
  mobile = false,
  onClose,
}: {
  selectedOp: string;
  selectedDate: string;
  selectedProfile: string;
  selectedMonitor: string;
  onOpChange: (value: string) => void;
  onDateChange: (value: string) => void;
  onProfileChange: (value: string) => void;
  onMonitorChange: (value: string) => void;
  operationOptions: FilterOption[];
  dateOptions: FilterOption[];
  profileOptions: FilterOption[];
  monitorOptions: FilterOption[];
  selectedTmmOperation: string;
  onTmmOperationChange: (value: string) => void;
  totalGeral: number;
  operationsCount: number;
  monitorsCount: number;
  mobile?: boolean;
  onClose?: () => void;
}) => {
  const activeFilters = [selectedOp, selectedDate, selectedProfile, selectedMonitor].filter((value) => value !== '__all__').length;

  return (
    <aside className={`analytics-panel flex h-full min-h-0 flex-col overflow-hidden ${mobile ? 'w-full max-w-[340px] rounded-none border-y-0 border-l-0' : 'rounded-none border-y-0 border-l-0 xl:rounded-none xl:border-y-0 xl:border-l-0'}`}>
      <div className="flex items-center justify-between border-b border-[var(--border)] px-4 py-3">
        <div className="flex items-center gap-2 font-['Space Grotesk'] text-[14px] font-bold text-[var(--text)]">
          <Grid3X3 size={14} className="text-[var(--accent)]" />
          Filtros
        </div>
        <div className="flex items-center gap-2">
          {activeFilters > 0 ? <span className="inline-flex h-5 min-w-[20px] items-center justify-center rounded-full bg-[var(--accent)] px-1 text-[10px] font-bold text-[var(--bg)]">{activeFilters}</span> : null}
          {mobile && onClose ? (
            <button type="button" onClick={onClose} className="inline-flex h-7 w-7 items-center justify-center rounded-md border border-[var(--border)] bg-[var(--surface)] text-[var(--text)] hover:border-[var(--accent)] hover:text-[var(--accent)]">
              <X size={13} />
            </button>
          ) : null}
        </div>
      </div>

      <div className="flex-1 overflow-y-auto px-4 py-5">
        <div className="space-y-5">
          <MultiSelectField label="Operação" value={selectedOp} onChange={onOpChange} options={operationOptions} allLabel="Todas as Operações" />
          <MultiSelectField label="Data" value={selectedDate} onChange={onDateChange} options={dateOptions} allLabel="Todas as Datas" />
          <MultiSelectField label="Perfil" value={selectedProfile} onChange={onProfileChange} options={profileOptions} allLabel="Todos os Perfis" />
          <MultiSelectField label="Monitor" value={selectedMonitor} onChange={onMonitorChange} options={monitorOptions} allLabel="Todos os Monitores" />
          <TmmSidebarField selectedValue={selectedTmmOperation} onChange={onTmmOperationChange} />

          {activeFilters > 0 ? (
            <div className="space-y-2 border-t border-[var(--border)] pt-3">
              <div className="text-[10px] uppercase tracking-[0.18em] text-[var(--muted)]">Ativos</div>
              {selectedOp !== '__all__' ? <div className="text-[11px] font-medium text-[var(--accent)]">{getFilterSelectionLabel(selectedOp, 'Todas as Operações')}</div> : null}
              {selectedDate !== '__all__' ? <div className="text-[11px] font-medium text-[var(--accent-3)]">{getFilterSelectionLabel(selectedDate, 'Todas as Datas')}</div> : null}
              {selectedProfile !== '__all__' ? <div className="text-[11px] font-medium text-[#36b37e]">{getFilterSelectionLabel(selectedProfile, 'Todos os Perfis')}</div> : null}
              {selectedMonitor !== '__all__' ? <div className="text-[11px] font-medium text-[var(--accent-2)]">{getFilterSelectionLabel(selectedMonitor, 'Todos os Monitores')}</div> : null}
            </div>
          ) : null}
        </div>
      </div>

      <div className="border-t border-[var(--border)] p-4">
        <div className="mb-3 text-[10px] uppercase tracking-[0.18em] text-[var(--muted)]">Resumo</div>
        <div className="grid grid-cols-2 gap-2">
          <SidebarSummaryCard label="Total" value={totalGeral} />
          <SidebarSummaryCard label="Ops" value={operationsCount} accent="var(--accent)" />
          <SidebarSummaryCard label="Monitores" value={monitorsCount} accent="#6ee7a8" />
          <SidebarSummaryCard label="TMM" value={getTmmForOperation(selectedTmmOperation)} accent="var(--accent-2)" />
        </div>
      </div>
    </aside>
  );
};

const ExecutiveMetricCard = ({
  label,
  value,
  helper,
  tone,
}: {
  label: string;
  value: string | number;
  helper?: string;
  tone: 'accent' | 'violet' | 'gold' | 'green' | 'neutral' | 'pink';
}) => {
  const toneMap = {
    accent: 'var(--accent)',
    violet: 'var(--accent-3)',
    gold: '#f8b423',
    green: '#00d18f',
    neutral: '#d7d7df',
    pink: '#ff5ca8',
  } as const;

  return (
    <div className="rounded-xl border border-[var(--border)] bg-[var(--surface)] px-4 py-3 shadow-[var(--shadow)] card-hover">
      <div className="mb-3 h-[2px] w-full rounded-full opacity-80" style={{ background: toneMap[tone] }} />
      <div className="flex items-center gap-2 font-['Space Grotesk'] text-[10px] font-semibold uppercase tracking-[0.16em] text-[var(--muted)]">
        {label}
      </div>
      <div className="executive-number mt-2 text-[22px] font-bold leading-none" style={{ color: toneMap[tone] }}>{value}</div>
      <div className="mt-2 text-[11px] leading-snug text-[var(--helper)]">{helper ?? '—'}</div>
    </div>
  );
};

const DashboardOverviewPanel = ({
  totalGeral,
  totalOperacoes,
  peakHourLabel,
  peakHourCount,
  biggestOperationTotal,
  biggestOperationName,
  monitorsCount,
  selectedTmmOperation,
  volumeRealizado,
  metaMes,
  metaDia,
  metaHora,
  metaReal,
  view,
  onViewChange,
  scopeTitle,
}: {
  totalGeral: number;
  totalOperacoes: number;
  peakHourLabel: string;
  peakHourCount: number;
  biggestOperationTotal: number;
  biggestOperationName: string;
  monitorsCount: number;
  selectedTmmOperation: string;
  volumeRealizado: number;
  metaMes: number;
  metaDia: number;
  metaHora: number;
  metaReal: number;
  view: ViewType;
  onViewChange: (value: ViewType) => void;
  scopeTitle: string;
}) => {
  const monthlyProgress = metaMes > 0 ? Math.min(999, Math.round((volumeRealizado / metaMes) * 100)) : 0;

  return (
    <section className="space-y-3">
      <div className="grid gap-3 lg:grid-cols-3 2xl:grid-cols-6 sm:grid-cols-2">
        <ExecutiveMetricCard label="Total Geral" value={totalGeral} helper="monitorias" tone="accent" />
        <ExecutiveMetricCard label="Operações" value={totalOperacoes} helper="ativas" tone="neutral" />
        <ExecutiveMetricCard label="Pico Horário" value={peakHourLabel} helper={`${peakHourCount} mon.`} tone="gold" />
        <ExecutiveMetricCard label="Maior Op." value={biggestOperationTotal} helper={biggestOperationName} tone="green" />
        <ExecutiveMetricCard label="Monitores" value={monitorsCount} helper="ativos" tone="neutral" />
        <ExecutiveMetricCard label="TMM" value={getTmmForOperation(selectedTmmOperation)} helper="tempo médio" tone="pink" />
      </div>

      <div className="analytics-panel overflow-hidden rounded-xl">
        <div className="flex flex-col gap-3 border-b border-[var(--border)] px-4 py-3 xl:flex-row xl:items-center xl:justify-between">
          <div className="flex flex-wrap items-center gap-x-5 gap-y-2 text-[11px] leading-none text-[var(--helper)]">
            <span>Volume: <strong className="executive-number text-[var(--accent)]">{volumeRealizado}</strong></span>
            <span>Meta m: <strong className="executive-number text-[var(--accent-3)]">{metaMes.toLocaleString('pt-BR')}</strong></span>
            <span>Meta d: <strong className="executive-number text-[var(--accent-3)]">{metaDia.toLocaleString('pt-BR')}</strong></span>
            <span>Meta h: <strong className="executive-number text-[var(--accent-3)]">{metaHora.toLocaleString('pt-BR')}</strong></span>
            <span>Meta Real: <strong className="executive-number text-[#36b37e]">{metaReal.toLocaleString('pt-BR')}</strong></span>
          </div>
          <div className="flex min-w-[240px] items-center gap-2 xl:justify-end">
            <span className="text-[10px] uppercase tracking-[0.16em] text-[var(--muted)]">Meta mensal</span>
            <div className="h-2 flex-1 overflow-hidden rounded-full bg-[var(--surface-2)] shadow-inner">
              <div className="h-2 rounded-full bg-[linear-gradient(90deg,var(--accent-2),var(--accent))]" style={{ width: `${Math.min(monthlyProgress, 100)}%` }} />
            </div>
            <span className="executive-number text-[11px] font-bold text-[var(--accent)]">{monthlyProgress}%</span>
          </div>
        </div>

        <div className="flex flex-col gap-3 px-4 py-3 xl:flex-row xl:items-center xl:justify-between">
          <div className="flex flex-wrap gap-1.5">
            <Button active={view === 'date'} onClick={() => onViewChange('date')} icon={CalendarDays}>Data</Button>
            <Button active={view === 'line'} onClick={() => onViewChange('line')} icon={LineChart}>Hora</Button>
            <Button active={view === 'heatmap'} onClick={() => onViewChange('heatmap')} icon={Grid3X3}>Calor</Button>
            <Button active={view === 'ranking'} onClick={() => onViewChange('ranking')} icon={Trophy}>Ranking</Button>
            <Button active={view === 'bar'} onClick={() => onViewChange('bar')} icon={BarChart3}>Barras</Button>
          </div>
          <div className="truncate text-right text-[10px] text-[var(--helper)]">
            {scopeTitle}
          </div>
        </div>
      </div>
    </section>
  );
};

const StatFooterTile = ({ label, value, helper, active = false }: { label: string; value: string | number; helper?: string; active?: boolean }) => (
  <div className={`rounded-2xl border px-3 py-2 text-center ${active ? 'border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)]' : 'border-[var(--border)] bg-[var(--surface)]'}`}>
    <div className="text-[8px] uppercase tracking-[0.18em] text-[var(--helper)]">{label}</div>
    <div className={`mt-1 font-['Montserrat'] text-[28px] font-black leading-none ${active ? 'text-[var(--accent)]' : 'text-[var(--text)]'}`}>{value}</div>
    {helper ? <div className="mt-1 text-[10px] text-[var(--muted)]">{helper}</div> : null}
  </div>
);

const BarChartView = ({ monitors, hours, title, getColor, theme }: { monitors: MonitorSeries[]; hours: string[]; title: string; getColor: (monitorName: string) => string; theme: ThemeMode }) => {
  const totalsByHour = hours.map((_, index) => monitors.reduce((sum, monitor) => sum + (monitor.data[index] ?? 0), 0));
  const peakTotal = Math.max(...totalsByHour, 0);
  const peakHour = peakTotal > 0 ? hours[totalsByHour.indexOf(peakTotal)] : 'Sem hora';

  const chartData = {
    labels: hours,
    datasets: monitors.map((monitor) => {
      const color = getColor(monitor.name);
      return {
        label: monitor.name,
        data: monitor.data,
        backgroundColor: `${color}cc`,
        borderColor: color,
        borderWidth: 0,
        borderRadius: 4,
      };
    }),
  };

  const chartOptions: any = {
    responsive: true,
    maintainAspectRatio: false,
    animation: { duration: 350 },
    plugins: {
      legend: { display: false },
      tooltip: {
        callbacks: {
          title: (context: any) => `Horário: ${context[0]?.label ?? ''}`,
          label: (context: any) => ` ${context.dataset.label}: ${Number(context.raw ?? 0)} monitoria(s)`,
        },
      },
    },
    scales: {
      x: { ...scaleStyle(theme), stacked: true, title: { ...axisTitleStyle(theme), text: 'Horário' } },
      y: {
        ...scaleStyle(theme),
        stacked: true,
        title: { ...axisTitleStyle(theme), text: 'Volume' },
      },
    },
  };

  return (
    <div className="animate-fadeIn space-y-4">
      <ViewCard title={<><strong className="text-[var(--text)]">Distribuição Horária</strong> — {title}</>}>
        {monitors.length > 0 && hours.length > 0 ? (
          <>
            <div className="mb-4 flex flex-col gap-3 xl:flex-row xl:items-start xl:justify-between">
              <div className="flex flex-wrap gap-2">
                {monitors.map((monitor) => {
                  const color = getColor(monitor.name);
                  return (
                    <div key={monitor.name} className="flex items-center gap-2 rounded-full border border-[var(--border)] bg-[var(--surface)] px-3 py-1.5 text-[11px] text-[var(--text)] shadow-sm">
                      <span className="h-2 w-2 rounded-full" style={{ background: color }} />
                      <span className="max-w-[180px] truncate whitespace-nowrap text-[var(--helper)]">{monitor.name}</span>
                      <span className="executive-number text-[10px] font-semibold" style={{ color }}>{monitor.total}</span>
                    </div>
                  );
                })}
              </div>
              <div className="min-w-[150px] rounded-2xl border border-[color:rgba(255,130,6,0.28)] bg-[color:rgba(255,130,6,0.08)] px-4 py-3 text-right shadow-sm">
                <div className="text-[9px] uppercase tracking-[0.18em] text-[var(--muted)]">Pico</div>
                <div className="dashboard-shell-title executive-number mt-1 text-[30px] font-black leading-none text-[var(--accent)]">{peakHour}</div>
                <div className="mt-1 text-[12px] text-[var(--accent)]">{peakTotal} monitorias</div>
              </div>
            </div>
            <div className="relative h-[380px] rounded-2xl border border-[var(--border)] bg-[color:color-mix(in_srgb,var(--surface)_88%,transparent)] p-3">
              <Bar data={chartData} options={chartOptions} />
            </div>
          </>
        ) : (
          <EmptyState message="Nenhum dado disponível para a distribuição horária." />
        )}
      </ViewCard>
      {hours.length > 0 ? (
        <div className="grid gap-2 xl:grid-cols-10 md:grid-cols-5 sm:grid-cols-3">
          {hours.map((hour, index) => (
            <StatFooterTile key={hour} label={hour} value={totalsByHour[index]} active={hour === peakHour} />
          ))}
        </div>
      ) : null}
    </div>
  );
};

const DateLineView = ({ dates, totals, title, theme, metaDia }: { dates: string[]; totals: number[]; title: string; theme: ThemeMode; metaDia: number }) => {
  const average = totals.length ? Math.round(totals.reduce((sum, value) => sum + value, 0) / totals.length) : 0;
  const trend = totals.length > 1 ? totals[totals.length - 1] - totals[0] : 0;
  const maxY = Math.max(...totals, metaDia, 0);
  const chartData = {
    labels: dates,
    datasets: [
      ...(metaDia > 0 ? [{
        label: 'Meta Diária',
        data: dates.map(() => metaDia),
        borderColor: 'var(--accent)',
        backgroundColor: 'transparent',
        borderWidth: 1.5,
        borderDash: [5, 5],
        pointRadius: 0,
        fill: false,
        tension: 0,
      }] : []),
      {
        label: 'Volume',
        data: totals,
        borderColor: '#a34dec',
        backgroundColor: 'rgba(163,77,236,0.16)',
        borderWidth: 2.8,
        pointBackgroundColor: '#a34dec',
        pointRadius: 4,
        pointHoverRadius: 7,
        fill: true,
        tension: 0.35,
      },
    ],
  };

  const chartOptions: any = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { labels: { color: 'var(--muted)', font: { family: 'DM Mono', size: 10 } } },
      datalabels: {
        ...createDataLabelOptions(theme, 'end', 'top'),
        display: (context: any) => context.datasetIndex === chartData.datasets.length - 1,
      },
      tooltip: { callbacks: { label: (context: any) => ` ${context.dataset.label}: ${Number(context.raw ?? 0)} monitorias` } },
    },
    scales: {
      x: { ...scaleStyle(theme), title: { ...axisTitleStyle(theme), text: 'Data' } },
      y: { ...scaleStyle(theme), title: { ...axisTitleStyle(theme), text: 'Volume' }, suggestedMax: maxY + Math.max(10, Math.round(maxY * 0.2)) },
    },
  };

  return (
    <div className="animate-fadeIn space-y-4">
      <ViewCard accent="gold" title={<><strong className="text-[var(--text)]">Linha por Data</strong> — {title}</>}>
        {dates.length > 0 ? (
          <>
            <div className="mb-4 flex flex-col gap-3 lg:flex-row lg:items-end lg:justify-between">
              <div>
                <div className="text-[11px] leading-relaxed text-[var(--helper)]">Volume diário de monitorias ao longo do período, com acompanhamento visual da meta diária.</div>
              </div>
              <div className="flex gap-6 text-right">
                <div>
                  <div className="text-[10px] uppercase tracking-[0.16em] text-[var(--helper)]">Média diária</div>
                  <div className="dashboard-shell-title executive-number text-[26px] font-black text-[var(--accent-2)]">{average}</div>
                </div>
                <div>
                  <div className="text-[10px] uppercase tracking-[0.16em] text-[var(--helper)]">Tendência</div>
                  <div className={`dashboard-shell-title executive-number text-[26px] font-black ${trend >= 0 ? 'text-[#36b37e]' : 'text-[var(--accent-2)]'}`}>{trend >= 0 ? `↗ ${trend}` : `↘ ${Math.abs(trend)}`}</div>
                </div>
              </div>
            </div>
            <div className="relative h-[360px] rounded-2xl border border-[var(--border)] bg-[color:color-mix(in_srgb,var(--surface)_88%,transparent)] p-3">
              <Line data={chartData} options={chartOptions} />
            </div>
          </>
        ) : (
          <EmptyState message="Não há datas suficientes para montar a linha por data." />
        )}
      </ViewCard>
      {dates.length > 0 ? (
        <div className="grid gap-2 xl:grid-cols-7 md:grid-cols-4 sm:grid-cols-3">
          {dates.map((date, index) => {
            const performance = metaDia > 0 ? Math.round((totals[index] / metaDia) * 100) : 0;
            return (
              <div key={date} className={`rounded-xl border px-3 py-2 text-center ${totals[index] === Math.max(...totals) ? 'border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)]' : 'border-[var(--border)] bg-[var(--surface)]'}`}>
                <div className="text-[9px] text-[var(--helper)]">{date}</div>
                <div className="executive-number mt-1 text-[26px] font-bold leading-none text-[var(--accent-2)]">{totals[index]}</div>
                {metaDia > 0 ? <div className="mt-1 text-[10px] text-[var(--muted)]">{performance}%</div> : null}
              </div>
            );
          })}
        </div>
      ) : null}
    </div>
  );
};

const HourLineView = ({ hours, totals, title, theme }: { hours: string[]; totals: number[]; title: string; theme: ThemeMode }) => {
  const average = totals.length ? Math.round(totals.reduce((sum, value) => sum + value, 0) / totals.length) : 0;
  const peakTotal = Math.max(...totals, 0);
  const peakHour = peakTotal > 0 ? hours[totals.indexOf(peakTotal)] : 'Sem hora';

  const chartData = {
    labels: hours,
    datasets: [{
      label: 'Total por Horário',
      data: totals,
      borderColor: '#a34dec',
      backgroundColor: 'rgba(163,77,236,0.16)',
      borderWidth: 2.8,
      pointBackgroundColor: '#a34dec',
      pointRadius: 4,
      pointHoverRadius: 7,
      fill: true,
      tension: 0.35,
    }],
  };

  const chartOptions: any = {
    responsive: true,
    maintainAspectRatio: false,
    plugins: {
      legend: { display: false },
      datalabels: createDataLabelOptions(theme, 'end', 'top'),
      tooltip: { callbacks: { label: (context: any) => ` Volume: ${Number(context.raw ?? 0)} monitorias` } },
    },
    scales: {
      x: { ...scaleStyle(theme), title: { ...axisTitleStyle(theme), text: 'Horário' } },
      y: { ...scaleStyle(theme), title: { ...axisTitleStyle(theme), text: 'Volume' } },
    },
  };

  return (
    <div className="animate-fadeIn space-y-4">
      <ViewCard title={<><strong className="text-[var(--text)]">Linha por Hora</strong> — {title}</>}>
        {hours.length > 0 ? (
          <>
            <div className="mb-4 flex flex-col gap-3 lg:flex-row lg:items-end lg:justify-between">
              <div>
                <div className="text-[11px] leading-relaxed text-[var(--helper)]">Distribuição horária com leitura executiva dos picos ao longo do dia.</div>
              </div>
              <div className="flex gap-6 text-right">
                <div>
                  <div className="text-[10px] uppercase tracking-[0.16em] text-[var(--helper)]">Média</div>
                  <div className="dashboard-shell-title executive-number text-[26px] font-black text-[var(--accent-2)]">{average}</div>
                </div>
                <div>
                  <div className="text-[10px] uppercase tracking-[0.16em] text-[var(--helper)]">Pico</div>
                  <div className="dashboard-shell-title executive-number text-[26px] font-black text-[var(--accent)]">{peakHour}</div>
                </div>
              </div>
            </div>
            <div className="relative h-[360px] rounded-2xl border border-[var(--border)] bg-[color:color-mix(in_srgb,var(--surface)_88%,transparent)] p-3">
              <Line data={chartData} options={chartOptions} />
            </div>
          </>
        ) : (
          <EmptyState message="Não há horários suficientes para montar a linha por hora." />
        )}
      </ViewCard>
      {hours.length > 0 ? (
        <div className="grid gap-2 xl:grid-cols-10 md:grid-cols-5 sm:grid-cols-3">
          {hours.map((hour, index) => (
            <div key={hour} className={`rounded-xl border px-3 py-2 text-center ${hour === peakHour ? 'border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)]' : 'border-[var(--border)] bg-[var(--surface)]'}`}>
              <div className="text-[9px] text-[var(--helper)]">{hour}</div>
              <div className={`executive-number mt-1 text-[24px] font-bold leading-none ${hour === peakHour ? 'text-[var(--accent)]' : 'text-[var(--text)]'}`}>{totals[index]}</div>
            </div>
          ))}
        </div>
      ) : null}
    </div>
  );
};

const HeatmapTableCard = ({ title, rowLabel, columns, rows }: { title: ReactNode; rowLabel: string; columns: string[]; rows: HeatmapRow[] }) => {
  const maxValue = Math.max(...rows.flatMap((row) => row.data), 0);

  return (
    <ViewCard title={title}>
      {rows.length > 0 && columns.length > 0 ? (
        <>
          <div className="overflow-x-auto">
            <table className="w-full min-w-[680px] border-separate border-spacing-y-1.5">
              <thead>
                <tr>
                  <th className="px-2 py-1.5 text-left text-[10px] font-medium uppercase tracking-wider text-[var(--muted)]">{rowLabel}</th>
                  {columns.map((column) => (
                    <th key={column} className="px-1 py-1.5 text-center text-[10px] font-medium uppercase tracking-wider text-[var(--muted)]">{column}</th>
                  ))}
                  <th className="px-1 py-1.5 text-center text-[10px] font-medium uppercase tracking-wider text-[var(--muted)]">Total</th>
                </tr>
              </thead>
              <tbody>
                {rows.map((row) => (
                  <tr key={row.name}>
                    <td className="px-2 py-1.5 align-middle text-left text-[10px] whitespace-nowrap pr-4 text-[var(--muted)]">{row.name}</td>
                    {row.data.map((value, index) => {
                      if (value === 0) {
                        return (
                          <td key={`${row.name}-${columns[index]}`} className="h-11 min-w-[56px] px-1 text-center align-middle">
                            <div className="flex h-10 w-full items-center justify-center rounded-md text-[11px] text-[var(--helper)]">
                              —
                            </div>
                          </td>
                        );
                      }

                      const intensity = maxValue === 0 ? 0 : value / maxValue;
                      const alpha = 0.18 + intensity * 0.72;
                      const background = `linear-gradient(135deg, rgba(109,35,172,${Math.max(0.16, alpha - 0.08)}), rgba(163,77,236,${alpha}))`;
                      const textColor = intensity > 0.58 ? '#ffffff' : 'var(--accent-2)';

                      return (
                        <td key={`${row.name}-${columns[index]}`} className="h-11 min-w-[56px] px-1 text-center align-middle">
                          <div
                            className="flex h-10 w-full items-center justify-center rounded-md text-[11px] font-semibold transition-transform hover:scale-[1.05]"
                            style={{
                              background,
                              color: textColor,
                              boxShadow: 'inset 0 0 0 1px rgba(163,77,236,0.18)',
                            }}
                          >
                            {value}
                          </div>
                        </td>
                      );
                    })}
                    <td className="px-1 py-0.5 align-middle text-center">
                      <div className="flex min-h-[38px] items-center justify-center">
                        <span className="inline-flex min-h-[28px] min-w-[42px] items-center justify-center rounded-[10px] border border-[var(--border)] bg-[var(--surface-2)] px-2 py-0.5 text-[12px] font-['Montserrat'] font-semibold text-[var(--accent)]">
                          {row.total}
                        </span>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div className="mt-4 flex items-center gap-2 text-[10px] text-[var(--muted)]">
            <span>Baixo</span>
            <div className="h-2 w-[120px] rounded bg-gradient-to-r from-[color:rgba(109,35,172,0.18)] via-[color:rgba(109,35,172,0.5)] to-[color:rgba(163,77,236,0.92)]" />
            <span>Alto</span>
          </div>
        </>
      ) : (
        <EmptyState message="Nenhum dado disponível para este mapa de calor." />
      )}
    </ViewCard>
  );
};

const HeatmapView = ({ 
  monitorRows, 
  dateRows,
  monitorDateRows,
  operationDateRows,
  hours,
  dates,
  title,
  monitorRef,
  dateRef,
  onExportMonitor,
  onExportDate,
}: { 
  monitorRows: HeatmapRow[]; 
  dateRows: HeatmapRow[];
  monitorDateRows: HeatmapRow[];
  operationDateRows: HeatmapRow[];
  hours: string[];
  dates: string[];
  title: string;
  monitorRef?: React.RefObject<HTMLDivElement | null>;
  dateRef?: React.RefObject<HTMLDivElement | null>;
  onExportMonitor?: () => void;
  onExportDate?: () => void;
}) => (
  <div className="animate-fadeIn grid gap-5">
    <div>
      <div ref={monitorRef}>
        <HeatmapTableCard
          title={<><strong className="text-[var(--text)]">Mapa de Calor</strong> — Monitor × Horário · {title}</>}
          rowLabel="Monitor"
          columns={hours}
          rows={monitorRows.map((row) => ({ ...row, name: row.name }))}
        />
      </div>
      {onExportMonitor && (
        <div className="mt-3 flex justify-end">
          <button
            onClick={onExportMonitor}
            className="inline-flex items-center gap-1.5 rounded-md border border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)] px-3 py-1.5 text-[10px] font-semibold text-[var(--accent)] transition-opacity hover:opacity-80"
          >
            <FileText size={13} />
            PDF Monitor × Horário
          </button>
        </div>
      )}
    </div>
    <div>
      <div ref={dateRef}>
        <HeatmapTableCard
          title={<><strong className="text-[var(--text)]">Mapa de Calor</strong> — Data × Horário · {title}</>}
          rowLabel="Data"
          columns={hours}
          rows={dateRows}
        />
      </div>
      {onExportDate && (
        <div className="mt-3 flex justify-end">
          <button
            onClick={onExportDate}
            className="inline-flex items-center gap-1.5 rounded-md border border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)] px-3 py-1.5 text-[10px] font-semibold text-[var(--accent)] transition-opacity hover:opacity-80"
          >
            <FileText size={13} />
            PDF Data × Horário
          </button>
        </div>
      )}
    </div>
    <HeatmapTableCard
      title={<><strong className="text-[var(--text)]">Mapa de Calor</strong> — Monitor × Data · {title}</>}
      rowLabel="Monitor"
      columns={dates}
      rows={monitorDateRows}
    />
    <HeatmapTableCard
      title={<><strong className="text-[var(--text)]">Mapa de Calor</strong> — Operação × Data · {title}</>}
      rowLabel="Operação"
      columns={dates}
      rows={operationDateRows}
    />
  </div>
);

const RankingView = ({ 
  monitorSeries, 
  hours, 
  hourlyTotals, 
  chartDateLabels, 
  dateTotals, 
  title 
}: {
  monitorSeries: MonitorSeries[];
  hours: string[];
  hourlyTotals: number[];
  chartDateLabels: string[];
  dateTotals: number[];
  title: string;
}) => {
  const createRankingTable = (items: { name: string; total: number }[], label: string) => (
    <ViewCard title={<><strong className="text-[var(--text)]">Ranking</strong> — {label} · {title}</>}>
      {items.length > 0 ? (
        <table className="w-full border-collapse text-xs">
          <tbody>
            {items.slice(0, 15).map((item, index) => (
              <tr key={item.name} className="border-b border-[var(--border)] hover:bg-[var(--surface-2)] transition-colors">
                <td className="py-2.5 px-2 text-[var(--muted)] w-7 text-[11px]">#{index + 1}</td>
                <td className="py-2.5 px-2 text-[var(--text)]">
                  {item.name}
                  <div className="bg-[var(--border)] rounded h-1.5 mt-1">
                    <div className="h-1.5 rounded bg-gradient-to-r from-[var(--accent)] to-[var(--accent-2)]" style={{ width: `${((item.total / items[0].total) * 100).toFixed(0)}%` }} />
                  </div>
                </td>
                <td className="py-2.5 px-2 text-right">
                  <span className="inline-block bg-[var(--surface-2)] border border-[var(--border)] rounded-md px-2 py-0.5 text-[12px] text-[var(--accent)] font-['Montserrat'] font-semibold">
                    {item.total}
                  </span>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      ) : (
        <EmptyState message="Nenhum item disponível." />
      )}
    </ViewCard>
  );

  const monitorsRanked = monitorSeries.map(m => ({ name: m.name, total: m.total })).sort((a, b) => b.total - a.total);
  const hoursRanked = hours.map((h, i) => ({ name: h, total: hourlyTotals[i] })).sort((a, b) => b.total - a.total);
  const datesRanked = chartDateLabels.map((d, i) => ({ name: d, total: dateTotals[i] })).sort((a, b) => b.total - a.total);

  return (
    <div className="animate-fadeIn grid gap-5 lg:grid-cols-3">
      {createRankingTable(monitorsRanked, 'Monitores')}
      {createRankingTable(datesRanked, 'Datas')}
      {createRankingTable(hoursRanked, 'Horários')}
    </div>
  );
};

const CommercialWelcomePage = ({
  hasData,
  onImport,
  onLoadDemo,
  onOpenDashboard,
}: {
  hasData: boolean;
  onImport: (event: ChangeEvent<HTMLInputElement>) => void;
  onLoadDemo: () => void;
  onOpenDashboard: () => void;
}) => (
  <div className="flex min-h-[calc(100vh-170px)] items-center justify-center px-4 py-8">
    <div className="mx-auto flex w-full max-w-[980px] flex-col items-center text-center">
      <div className="mb-6 flex h-16 w-16 items-center justify-center rounded-2xl border border-[color:rgba(255,130,6,0.3)] bg-[color:rgba(255,130,6,0.08)] text-[var(--accent)] shadow-[var(--shadow)]">
        <BarChart3 size={30} />
      </div>
      <div className="max-w-[760px]">
        <h1 className="dashboard-shell-title text-[clamp(32px,4.6vw,58px)] font-black leading-[1.02] tracking-[-0.04em] text-[var(--text)]">
          Automatize seus <span className="text-[var(--accent)]">relatórios operacionais</span> em 24h
        </h1>
        <p className="mx-auto mt-5 max-w-[720px] text-[clamp(15px,1.7vw,20px)] leading-relaxed text-[var(--helper)]">
          Pare de perder horas montando planilhas e apresentações.<br className="hidden sm:block" />
          Receba dashboards automáticos todos os dias.
        </p>
      </div>

      <div className="mt-8 flex flex-wrap items-center justify-center gap-3">
        <label className="inline-flex h-11 cursor-pointer items-center gap-2 rounded-xl border border-[var(--accent)] bg-[color:rgba(255,130,6,0.12)] px-5 text-[14px] font-semibold text-[var(--accent)] shadow-[var(--shadow)] transition-colors hover:bg-[color:rgba(255,130,6,0.18)]">
          <Upload size={16} />
          Importar planilha
          <input type="file" accept=".xlsx,.xls,.csv,.ods" className="hidden" onChange={onImport} />
        </label>
        <button
          type="button"
          onClick={onLoadDemo}
          className="inline-flex h-11 items-center gap-2 rounded-xl border border-[var(--border)] bg-[var(--surface)] px-5 text-[14px] font-semibold text-[var(--text)] transition-colors hover:border-[var(--accent)] hover:text-[var(--accent)]"
        >
          <RefreshCcw size={16} />
          Carregar demonstração
        </button>
        {hasData ? (
          <button
            type="button"
            onClick={onOpenDashboard}
            className="inline-flex h-11 items-center gap-2 rounded-xl border border-[var(--border)] bg-[var(--surface)] px-5 text-[14px] font-semibold text-[var(--text)] transition-colors hover:border-[var(--accent)] hover:text-[var(--accent)]"
          >
            <LineChart size={16} />
            Acessar dashboard atual
          </button>
        ) : null}
      </div>

      <div className="mt-12 grid w-full gap-3 md:grid-cols-3">
        <div className="rounded-2xl border border-[var(--border)] bg-[var(--surface)] p-5 text-left shadow-[var(--shadow)]">
          <div className="text-[12px] font-bold uppercase tracking-[0.16em] text-[var(--accent)]">Mais velocidade</div>
          <div className="mt-2 text-[20px] font-black text-[var(--text)]">Menos horas em planilhas</div>
          <p className="mt-2 text-[13px] leading-relaxed text-[var(--helper)]">Transforme planilhas operacionais em painéis executivos prontos para acompanhar volume, picos, metas e produtividade.</p>
        </div>
        <div className="rounded-2xl border border-[var(--border)] bg-[var(--surface)] p-5 text-left shadow-[var(--shadow)]">
          <div className="text-[12px] font-bold uppercase tracking-[0.16em] text-[var(--accent-2)]">Mais clareza</div>
          <div className="mt-2 text-[20px] font-black text-[var(--text)]">Indicadores prontos para gestão</div>
          <p className="mt-2 text-[13px] leading-relaxed text-[var(--helper)]">Visualize datas, horários, monitores, operações e mapas de calor em um ambiente único, pronto para acompanhamento diário.</p>
        </div>
        <div className="rounded-2xl border border-[var(--border)] bg-[var(--surface)] p-5 text-left shadow-[var(--shadow)]">
          <div className="text-[12px] font-bold uppercase tracking-[0.16em] text-[var(--accent-3)]">Mais rotina</div>
          <div className="mt-2 text-[20px] font-black text-[var(--text)]">Relatórios recorrentes sem esforço</div>
          <p className="mt-2 text-[13px] leading-relaxed text-[var(--helper)]">Salve, recarregue e compartilhe visões operacionais rapidamente, reduzindo retrabalho e acelerando apresentações para a liderança.</p>
        </div>
      </div>
    </div>
  </div>
);

export default function App() {
  const [records, setRecords] = useState<DashboardRecord[]>(demoRecords);
  const [source, setSource] = useState<DataSourceState>({
    mode: 'demo',
    fileName: null,
    details: `${demoRecords.length} registros sintéticos prontos para análise.`,
    warnings: [],
    error: null,
  });
  const [savedViews, setSavedViews] = useState<SavedImportItem[]>([]);
  const [shareStatus, setShareStatus] = useState<string | null>(null);
  const [showHomePage, setShowHomePage] = useState(true);
  const [view, setView] = useState<ViewType>('bar');
  const [selectedOp, setSelectedOp] = useState('__all__');
  const [selectedDate, setSelectedDate] = useState('__all__');
  const [selectedProfile, setSelectedProfile] = useState('__all__');
  const [selectedMonitor, setSelectedMonitor] = useState('__all__');
  const [selectedTmmOperation, setSelectedTmmOperation] = useState('BRADESCO');
  const [mobileSidebarOpen, setMobileSidebarOpen] = useState(false);
  const { theme, setTheme } = useThemePreference();

  useEffect(() => {
    const root = document.documentElement;
    const vars = themeVars[theme];
    Object.entries(vars).forEach(([key, value]) => {
      root.style.setProperty(key, value);
    });
    root.dataset.theme = theme;
  }, [theme]);

  // Refs para exportação dos mapas de calor
  const monitorHeatmapRef = useRef<HTMLDivElement>(null);
  const dateHeatmapRef = useRef<HTMLDivElement>(null);
  const currentViewRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    let isMounted = true;

    const restoreItem = (item: SavedImportItem, status: string) => {
      if (!isMounted) return;
      setRecords(item.records);
      setSelectedOp(item.snapshot?.selectedOp ?? '__all__');
      setSelectedDate(item.snapshot?.selectedDate ?? '__all__');
      setSelectedProfile(item.snapshot?.selectedProfile ?? '__all__');
      setSelectedMonitor(item.snapshot?.selectedMonitor ?? '__all__');
      setSelectedTmmOperation(item.snapshot?.selectedTmmOperation ?? 'BRADESCO');
      setView(item.snapshot?.view ?? 'bar');
      setSource({ ...item.source, error: null });
      setShareStatus(status);
      setShowHomePage(false);
    };

    const loadInitialState = async () => {
      let nextSavedViews: SavedImportItem[] = [];

      try {
        const storedHistory = localStorage.getItem(HISTORY_STORAGE_KEY);
        if (storedHistory) {
          const parsedHistory = JSON.parse(storedHistory) as unknown;
          if (Array.isArray(parsedHistory)) {
            nextSavedViews = parsedHistory.filter(isSavedImportItem);
          }
        }
      } catch {
        nextSavedViews = [];
      }

      if (isSupabaseConfigured && supabase) {
        try {
          const { data } = await supabase
            .from(SUPABASE_SAVED_VIEWS_TABLE)
            .select('id, file_name, imported_at, payload')
            .order('imported_at', { ascending: false })
            .limit(8);

          const remoteItems = (data ?? [])
            .map((row) => mapSupabaseRowToSavedView(row as SupabaseSavedViewRow))
            .filter((item): item is SavedImportItem => !!item);

          [...remoteItems].reverse().forEach((item) => {
            nextSavedViews = upsertSavedView(nextSavedViews, item);
          });

          const remoteId = getRemoteSavedViewIdFromUrl();
          if (remoteId) {
            const { data: remoteRow } = await supabase
              .from(SUPABASE_SAVED_VIEWS_TABLE)
              .select('id, file_name, imported_at, payload')
              .eq('id', remoteId)
              .maybeSingle();

            const sharedRemoteView = remoteRow ? mapSupabaseRowToSavedView(remoteRow as SupabaseSavedViewRow) : null;
            if (sharedRemoteView) {
              nextSavedViews = upsertSavedView(nextSavedViews, sharedRemoteView);
              restoreItem(sharedRemoteView, SHARE_STATUS_REMOTE_LOADED);
            }
          }
        } catch {
          // fallback silencioso para histórico local
        }
      }

      const sharedView = getSavedViewFromUrl();
      if (sharedView) {
        nextSavedViews = upsertSavedView(nextSavedViews, sharedView);
        restoreItem(sharedView, SHARE_STATUS_LOADED);
      }

      if (isMounted) {
        setSavedViews(nextSavedViews);
      }
    };

    void loadInitialState();

    return () => {
      isMounted = false;
    };
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(savedViews));
    } catch {
      // ignorar falha de persistência local
    }
  }, [savedViews]);

  const getMonitorColor = useMemo(() => getMonitorColorFactory(records), [records]);

  const operationOptions = useMemo(() => {
    const scope = records.filter((record) =>
      matchesFilterSelection(record.dateKey, selectedDate)
      && matchesFilterSelection(record.profile, selectedProfile)
      && matchesFilterSelection(record.monitorName, selectedMonitor),
    );

    const allOperations = [...new Set(
      records
        .map((record) => (record.operation || '').trim())
        .filter(Boolean),
    )].sort((a, b) => a.localeCompare(b));

    const counts = new Map<string, number>();

    scope.forEach((record) => {
      const operationName = (record.operation || '').trim();
      if (!operationName) return;
      counts.set(operationName, (counts.get(operationName) ?? 0) + 1);
    });

    return allOperations.map((operationName) => ({
      value: operationName,
      label: operationName,
      count: counts.get(operationName) ?? 0,
    }));
  }, [records, selectedDate, selectedMonitor, selectedProfile]);

  const dateOptions = useMemo(() => {
    const scope = records.filter((record) =>
      matchesFilterSelection(record.operation, selectedOp)
      && matchesFilterSelection(record.profile, selectedProfile)
      && matchesFilterSelection(record.monitorName, selectedMonitor),
    );
    const counts = new Map<string, { label: string; count: number }>();
    scope.forEach((record) => {
      const current = counts.get(record.dateKey);
      if (current) {
        current.count += 1;
        return;
      }
      counts.set(record.dateKey, { label: record.dateLabel, count: 1 });
    });
    return sortDateKeys([...counts.keys()]).map((value) => ({ value, label: counts.get(value)?.label ?? value, count: counts.get(value)?.count ?? 0 }));
  }, [records, selectedMonitor, selectedOp, selectedProfile]);

  const profileOptions = useMemo(() => {
    const scope = records.filter((record) =>
      matchesFilterSelection(record.operation, selectedOp)
      && matchesFilterSelection(record.dateKey, selectedDate)
      && matchesFilterSelection(record.monitorName, selectedMonitor),
    );
    const counts = new Map<string, number>();
    scope.forEach((record) => counts.set(record.profile, (counts.get(record.profile) ?? 0) + 1));
    return [...counts.entries()].map(([value, count]) => ({ value, label: value, count })).sort((a, b) => b.count - a.count || a.label.localeCompare(b.label));
  }, [records, selectedDate, selectedMonitor, selectedOp]);

  const monitorOptions = useMemo(() => {
    const scope = records.filter((record) =>
      matchesFilterSelection(record.operation, selectedOp)
      && matchesFilterSelection(record.dateKey, selectedDate)
      && matchesFilterSelection(record.profile, selectedProfile),
    );

    const allMonitors = [...new Set(
      scope
        .map((record) => (record.monitorName || '').trim())
        .filter(Boolean),
    )].sort((a, b) => a.localeCompare(b));

    const counts = new Map<string, number>();
    scope.forEach((record) => {
      const monitorName = (record.monitorName || '').trim();
      if (!monitorName) return;
      counts.set(monitorName, (counts.get(monitorName) ?? 0) + 1);
    });

    return allMonitors.map((monitorName) => ({
      value: monitorName,
      label: monitorName,
      count: counts.get(monitorName) ?? 0,
    }));
  }, [records, selectedDate, selectedOp, selectedProfile]);

  useEffect(() => {
    const sanitized = sanitizeFilterSelection(selectedOp, operationOptions);
    if (sanitized !== selectedOp) setSelectedOp(sanitized);
  }, [operationOptions, selectedOp]);

  useEffect(() => {
    const sanitized = sanitizeFilterSelection(selectedDate, dateOptions);
    if (sanitized !== selectedDate) setSelectedDate(sanitized);
  }, [dateOptions, selectedDate]);

  useEffect(() => {
    const sanitized = sanitizeFilterSelection(selectedProfile, profileOptions);
    if (sanitized !== selectedProfile) setSelectedProfile(sanitized);
  }, [profileOptions, selectedProfile]);

  useEffect(() => {
    const sanitized = sanitizeFilterSelection(selectedMonitor, monitorOptions);
    if (sanitized !== selectedMonitor) setSelectedMonitor(sanitized);
  }, [monitorOptions, selectedMonitor]);

  useEffect(() => {
    const selectedOperations = decodeFilterSelection(selectedOp);
    if (selectedOperations.length !== 1) return;
    const syncedTmmOption = resolveTmmOptionForOperation(selectedOperations[0]);
    if (syncedTmmOption && syncedTmmOption !== selectedTmmOperation) {
      setSelectedTmmOperation(syncedTmmOption);
    }
  }, [selectedOp, selectedTmmOperation]);

  const dashboard = useMemo(() => {
    const filteredRecords = records.filter((record) =>
      matchesFilterSelection(record.operation, selectedOp)
      && matchesFilterSelection(record.dateKey, selectedDate)
      && matchesFilterSelection(record.profile, selectedProfile)
      && matchesFilterSelection(record.monitorName, selectedMonitor),
    );

    const totalGeral = filteredRecords.length;
    const totalOperacoes = new Set(filteredRecords.map((record) => record.operation)).size;

    const validHourRecords = filteredRecords.filter((record) => record.hourLabel !== 'Sem Hora');
    const validHourLabels = sortHourLabels([...new Set(validHourRecords.map((record) => record.hourLabel))]);
    const hourCounts = new Map<string, number>();
    validHourLabels.forEach((label) => hourCounts.set(label, 0));
    validHourRecords.forEach((record) => hourCounts.set(record.hourLabel, (hourCounts.get(record.hourLabel) ?? 0) + 1));

    const peakHour = validHourLabels.length > 0
      ? validHourLabels.map((label) => ({ label, total: hourCounts.get(label) ?? 0 })).sort((a, b) => b.total - a.total || getHourSortValue(a.label) - getHourSortValue(b.label))[0]
      : { label: 'Sem Hora', total: 0 };

    const topOperation = buildOperationSummaries(filteredRecords)[0] ?? {
      name: 'Sem Operação',
      total: 0,
      metaMes: 0,
      metaDia: 0,
      metaHora: 0,
    };

    const globalHours = sortHourLabels([...new Set(records.filter((record) => record.hourLabel !== 'Sem Hora').map((record) => record.hourLabel))]);
    const visibleHours = sortHourLabels([...new Set(filteredRecords.filter((record) => record.hourLabel !== 'Sem Hora').map((record) => record.hourLabel))]);
    const chartHours = visibleHours.length > 0 ? visibleHours : selectedOp === '__all__' ? globalHours : [];

    const dateLabelMap = new Map(records.map((record) => [record.dateKey, record.dateLabel]));
    const globalDateKeys = sortDateKeys([...new Set(records.map((record) => record.dateKey))]);
    const visibleDateKeys = sortDateKeys([...new Set(filteredRecords.map((record) => record.dateKey))]);
    const chartDateKeys = visibleDateKeys.length > 0 ? visibleDateKeys : globalDateKeys;
    const chartDateLabels = chartDateKeys.map((key) => dateLabelMap.get(key) ?? key);
    const chartMonitorNames = [...new Set(filteredRecords.map((record) => record.monitorName || 'Sem monitor'))].sort((a, b) => a.localeCompare(b));
    const chartOperationNames = [...new Set(filteredRecords.map((record) => record.operation || 'Sem Operação'))].sort((a, b) => a.localeCompare(b));

    const monitorSeries = buildMonitorSeries(filteredRecords, chartHours);
    const hourlyTotals = buildCounts(filteredRecords, chartHours, (record) => record.hourLabel);
    const dateTotals = buildCounts(filteredRecords, chartDateKeys, (record) => record.dateKey);
    const operationSummaries = buildOperationSummaries(filteredRecords);

    const selectedOperationNames = [...new Set(filteredRecords.map((record) => record.operation))];
    const totalsForSelectedOperations = selectedOperationNames.reduce((accumulator, operationName) => {
      const fixedMeta = getFixedMetaForOperation(operationName);

      if (source.mode === 'imported') {
        if (!fixedMeta) return accumulator;

        return {
          metaMes: accumulator.metaMes + fixedMeta.metaMes,
          metaDia: accumulator.metaDia + fixedMeta.metaDia,
          metaHora: accumulator.metaHora + fixedMeta.metaHora,
          monitores: accumulator.monitores + fixedMeta.monitores,
        };
      }

      const demoMeta = sampleOperations.find((operation) => normalizeOperationKey(operation.name) === normalizeOperationKey(operationName));
      if (!demoMeta) return accumulator;

      return {
        metaMes: accumulator.metaMes + demoMeta.metaMes,
        metaDia: accumulator.metaDia + demoMeta.metaDia,
        metaHora: accumulator.metaHora + demoMeta.metaHora,
        monitores: accumulator.monitores + demoMeta.monitors.length,
      };
    }, { metaMes: 0, metaDia: 0, metaHora: 0, monitores: 0 });

    const rankingItems = selectedOp === '__all__'
      ? operationSummaries.map((operation) => ({ name: operation.name, total: operation.total }))
      : monitorSeries.map((monitor) => ({ name: monitor.name, total: monitor.total }));

    const scopeParts = [
      getFilterSelectionLabel(selectedOp, 'Todas as Operações'),
      getFilterSelectionLabel(selectedDate, 'Todas as Datas'),
      getFilterSelectionLabel(selectedProfile, 'Todos os Perfis'),
      getFilterSelectionLabel(selectedMonitor, 'Todos os Monitores'),
    ];

    // Calcula o Meta Real: meta dia × número de monitores
const metaReal = totalsForSelectedOperations.metaDia * totalsForSelectedOperations.monitores;

return {
  filteredRecords,
  chartHours,
  chartDateKeys,
  chartDateLabels,
  chartMonitorNames,
  hourlyTotals,
  dateTotals,
  monitorSeries,
  monitorHeatmapRows: monitorSeries,
  dateHeatmapRows: buildDateHeatmapRows(filteredRecords, chartDateKeys, chartHours, dateLabelMap),
  monitorDateHeatmapRows: buildMonitorDateHeatmapRows(filteredRecords, chartDateKeys, chartMonitorNames),
  operationDateHeatmapRows: buildOperationDateHeatmapRows(filteredRecords, chartDateKeys, chartOperationNames),
  rankingItems,
  scopeTitle: scopeParts.join(' · '),
  rankLabel: selectedOp === '__all__' ? 'Operações' : 'Monitores',
  totalGeral,
  totalOperacoes,
  peakHourLabel: peakHour.label,
  peakHourCount: peakHour.total,
  biggestOperationTotal: topOperation.total,
  biggestOperationName: topOperation.name,
  operationsCount: new Set(filteredRecords.map((record) => record.operation)).size,
  monitorsCount: new Set(filteredRecords.map((record) => record.monitorName)).size,
  volumeRealizado: filteredRecords.length,
  ...totalsForSelectedOperations,
  metaReal,
};
  }, [dateOptions, records, selectedDate, selectedMonitor, selectedOp, selectedProfile]);

  const handleImport = async (event: ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    try {
      const buffer = await file.arrayBuffer();
      const parsed = parseWorkbook(buffer);
      const nextSource = { mode: 'imported', fileName: file.name, details: parsed.details, warnings: parsed.warnings, error: null } satisfies DataSourceState;
      const nextSavedItem = {
        id: `${file.name}-latest-import`,
        fileName: file.name,
        importedAt: new Date().toLocaleString('pt-BR'),
        records: parsed.records,
        source: nextSource,
        snapshot: {
          view: 'bar' as ViewType,
          selectedOp: '__all__',
          selectedDate: '__all__',
          selectedProfile: '__all__',
          selectedMonitor: '__all__',
          selectedTmmOperation: 'BRADESCO',
        },
      } satisfies SavedImportItem;

      setRecords(parsed.records);
      setSelectedOp('__all__');
      setSelectedDate('__all__');
      setSelectedProfile('__all__');
      setSelectedMonitor('__all__');
      setSelectedTmmOperation('BRADESCO');
      setView('bar');
      setSource(nextSource);
      setSavedViews((current) => replaceLatestSavedView(current, nextSavedItem));
      setShareStatus(null);
      setShowHomePage(false);
    } catch (error) {
      setSource((current) => ({ ...current, error: error instanceof Error ? error.message : 'Não foi possível importar a planilha.' }));
    } finally {
      event.target.value = '';
    }
  };

  const buildCurrentSavedItem = () => {
    if (source.mode !== 'imported' || !source.fileName) return null;

    return {
      id: `${source.fileName}-${Date.now()}`,
      fileName: source.fileName ?? 'arquivo-importado',
      importedAt: new Date().toLocaleString('pt-BR'),
      records,
      source: { ...source },
      snapshot: {
        view,
        selectedOp,
        selectedDate,
        selectedProfile,
        selectedMonitor,
        selectedTmmOperation,
      },
    } satisfies SavedImportItem;
  };

  const persistSavedItem = async (item: SavedImportItem) => {
    if (!isSupabaseConfigured || !supabase) return null;

    const { data, error } = await supabase
      .from(SUPABASE_SAVED_VIEWS_TABLE)
      .insert({
        file_name: item.fileName,
        imported_at: new Date().toISOString(),
        payload: item,
      })
      .select('id, file_name, imported_at, payload')
      .single();

    if (error) {
      throw error;
    }

    return data ? mapSupabaseRowToSavedView(data as SupabaseSavedViewRow) : null;
  };

  const restoreSavedItem = (item: SavedImportItem) => {
    setRecords(item.records);
    setSelectedOp(item.snapshot?.selectedOp ?? '__all__');
    setSelectedDate(item.snapshot?.selectedDate ?? '__all__');
    setSelectedProfile(item.snapshot?.selectedProfile ?? '__all__');
    setSelectedMonitor(item.snapshot?.selectedMonitor ?? '__all__');
    setSelectedTmmOperation(item.snapshot?.selectedTmmOperation ?? 'BRADESCO');
    setView(item.snapshot?.view ?? 'bar');
    setSource({ ...item.source, error: null });
    setShowHomePage(false);
  };

  const handleSaveCurrent = async () => {
    const nextItem = buildCurrentSavedItem();
    if (!nextItem) return;

    try {
      const remoteItem = await persistSavedItem(nextItem);
      if (remoteItem) {
        syncRemoteSavedViewToUrl(remoteItem.id);
        setSavedViews((current) => upsertSavedView(current, remoteItem));
        setShareStatus(SHARE_STATUS_REMOTE_READY);
        return;
      }
    } catch {
      // fallback local abaixo
    }

    const shared = syncSavedViewToUrl(nextItem);
    setShareStatus(shared ? SHARE_STATUS_READY : SHARE_STATUS_LOCAL_ONLY);
    setSavedViews((current) => upsertSavedView(current, nextItem));
  };

  const handleShareCurrent = async () => {
    const nextItem = buildCurrentSavedItem();
    if (!nextItem || typeof window === 'undefined') return;

    let itemToShare = nextItem;
    let shareUrl = window.location.href;
    let sharedBySupabase = false;

    if (isSupabaseConfigured && supabase) {
      try {
        const remoteItem = await persistSavedItem(nextItem);
        if (remoteItem) {
          itemToShare = remoteItem;
          setSavedViews((current) => upsertSavedView(current, remoteItem));
          syncRemoteSavedViewToUrl(remoteItem.id);
          shareUrl = window.location.href;
          sharedBySupabase = true;
        }
      } catch {
        sharedBySupabase = false;
      }
    }

    if (!sharedBySupabase) {
      const shared = syncSavedViewToUrl(nextItem);
      setSavedViews((current) => upsertSavedView(current, nextItem));

      if (!shared) {
        setShareStatus(SHARE_STATUS_LOCAL_ONLY);
        return;
      }

      shareUrl = window.location.href;
    }

    if (typeof navigator !== 'undefined' && 'share' in navigator) {
      try {
        await navigator.share({
          title: 'Dashboard Inteligente',
          text: `Visão salva: ${itemToShare.fileName}`,
          url: shareUrl,
        });
        setShareStatus(sharedBySupabase ? SHARE_STATUS_REMOTE_SHARED : SHARE_STATUS_SHARED);
        return;
      } catch (error) {
        if (error instanceof DOMException && error.name === 'AbortError') {
          setShareStatus(sharedBySupabase ? SHARE_STATUS_REMOTE_READY : SHARE_STATUS_READY);
          return;
        }
      }
    }

    try {
      await navigator.clipboard.writeText(shareUrl);
      setShareStatus(sharedBySupabase ? SHARE_STATUS_REMOTE_SHARED : SHARE_STATUS_COPIED);
    } catch {
      setShareStatus(SHARE_STATUS_COPY_FALLBACK);
    }
  };

  const handleLoadSaved = (item: SavedImportItem) => {
    restoreSavedItem(item);

    const isRemoteItem = isSupabaseConfigured && supabase && isSupabaseSavedViewId(item.id);
    const shared = isRemoteItem ? syncRemoteSavedViewToUrl(item.id) : syncSavedViewToUrl(item);

    setShareStatus(shared ? (isRemoteItem ? SHARE_STATUS_REMOTE_READY : SHARE_STATUS_READY) : SHARE_STATUS_LOCAL_ONLY);
  };

  const handleReset = () => {
    clearSharedSnapshotFromUrl();
    setRecords(demoRecords);
    setSelectedOp('__all__');
    setSelectedDate('__all__');
    setSelectedProfile('__all__');
    setSelectedMonitor('__all__');
    setView('bar');
    setShareStatus(null);
    setShowHomePage(false);
    setSource({ mode: 'demo', fileName: null, details: `${demoRecords.length} registros sintéticos prontos para análise.`, warnings: [], error: null });
  };

  // Funções de exportação PDF para mapas de calor
  const exportHeatmapSectionToPDF = async (element: HTMLDivElement | null, fileName: string) => {
    if (!element) return;

    const canvas = await html2canvas(element, {
      backgroundColor: theme === 'dark' ? '#1d0334' : '#ffffff',
      scale: 2.5,
      useCORS: true,
      logging: false,
    });

    const imgData = canvas.toDataURL('image/png');
    const pdf = new jsPDF('l', 'mm', 'a4');
    const pageWidth = pdf.internal.pageSize.getWidth();
    const pageHeight = pdf.internal.pageSize.getHeight();
    const margin = 10;
    const maxWidth = pageWidth - margin * 2;
    const maxHeight = pageHeight - margin * 2;

    let renderWidth = maxWidth;
    let renderHeight = (canvas.height * renderWidth) / canvas.width;

    if (renderHeight > maxHeight) {
      renderHeight = maxHeight;
      renderWidth = (canvas.width * renderHeight) / canvas.height;
    }

    const positionX = (pageWidth - renderWidth) / 2;
    const positionY = (pageHeight - renderHeight) / 2;

    pdf.addImage(imgData, 'PNG', positionX, positionY, renderWidth, renderHeight);
    pdf.save(`${fileName}-${new Date().toISOString().split('T')[0]}.pdf`);
  };

  const exportMonitorHeatmapToPDF = async () => {
    await exportHeatmapSectionToPDF(monitorHeatmapRef.current, 'mapa-monitor-horario');
  };

  const exportDateHeatmapToPDF = async () => {
    await exportHeatmapSectionToPDF(dateHeatmapRef.current, 'mapa-data-horario');
  };

  const exportCurrentViewToPDF = async () => {
    await exportHeatmapSectionToPDF(currentViewRef.current, `visao-${view}`);
  };

  return (
    <div className="h-screen overflow-hidden" style={themeVars[theme] as React.CSSProperties}>
      <div className="flex h-full flex-col overflow-hidden">
        <DashboardTopBar
          theme={theme}
          onToggleTheme={() => setTheme((current) => (current === 'dark' ? 'light' : 'dark'))}
          source={source}
          onImport={handleImport}
          onReset={handleReset}
          onSaveCurrent={handleSaveCurrent}
          onLoadSaved={handleLoadSaved}
          onShareCurrent={handleShareCurrent}
          onExportCurrent={exportCurrentViewToPDF}
          onGoHome={() => setShowHomePage(true)}
          showHomePage={showHomePage}
          savedViews={savedViews}
          shareStatus={shareStatus}
          totalGeral={dashboard.totalGeral}
          totalOperacoes={dashboard.totalOperacoes}
          mobileSidebarOpen={mobileSidebarOpen}
          onToggleMobileSidebar={() => setMobileSidebarOpen((current) => !current)}
        />

        <div className="flex flex-1 overflow-hidden">
          <div className="hidden xl:block w-[220px] shrink-0 border-r border-[var(--border)] bg-[var(--surface-3)]/60">
            <FilterSidebar
              selectedOp={selectedOp}
              selectedDate={selectedDate}
              selectedProfile={selectedProfile}
              selectedMonitor={selectedMonitor}
              onOpChange={setSelectedOp}
              onDateChange={setSelectedDate}
              onProfileChange={setSelectedProfile}
              onMonitorChange={setSelectedMonitor}
              operationOptions={operationOptions}
              dateOptions={dateOptions}
              profileOptions={profileOptions}
              monitorOptions={monitorOptions}
              selectedTmmOperation={selectedTmmOperation}
              onTmmOperationChange={setSelectedTmmOperation}
              totalGeral={dashboard.totalGeral}
              operationsCount={dashboard.operationsCount}
              monitorsCount={dashboard.monitorsCount}
            />
          </div>

          {mobileSidebarOpen ? (
            <div className="fixed inset-0 z-40 xl:hidden">
                <button
                  type="button"
                  className="absolute inset-0 bg-[color:rgba(18,12,28,0.28)] backdrop-blur-[2px] dark:bg-black/55"
                  onClick={() => setMobileSidebarOpen(false)}
                  aria-label="Fechar filtros"
                />
              <div className="relative z-10 h-full w-full max-w-[340px]">
                <FilterSidebar
                  mobile
                  onClose={() => setMobileSidebarOpen(false)}
                  selectedOp={selectedOp}
                  selectedDate={selectedDate}
                  selectedProfile={selectedProfile}
                  selectedMonitor={selectedMonitor}
                  onOpChange={setSelectedOp}
                  onDateChange={setSelectedDate}
                  onProfileChange={setSelectedProfile}
                  onMonitorChange={setSelectedMonitor}
                  operationOptions={operationOptions}
                  dateOptions={dateOptions}
                  profileOptions={profileOptions}
                  monitorOptions={monitorOptions}
                  selectedTmmOperation={selectedTmmOperation}
                  onTmmOperationChange={setSelectedTmmOperation}
                  totalGeral={dashboard.totalGeral}
                  operationsCount={dashboard.operationsCount}
                  monitorsCount={dashboard.monitorsCount}
                />
              </div>
            </div>
          ) : null}

          <main className="flex min-w-0 flex-1 flex-col overflow-hidden">
            <div className="flex-1 overflow-y-auto px-3 py-4 lg:px-4">
              {showHomePage ? (
                <CommercialWelcomePage
                  hasData={records.length > 0}
                  onImport={handleImport}
                  onLoadDemo={handleReset}
                  onOpenDashboard={() => setShowHomePage(false)}
                />
              ) : (
                <div className="mx-auto max-w-[1680px] space-y-4 pb-6">
                  <DashboardOverviewPanel
                    totalGeral={dashboard.totalGeral}
                    totalOperacoes={dashboard.totalOperacoes}
                    peakHourLabel={dashboard.peakHourLabel}
                    peakHourCount={dashboard.peakHourCount}
                    biggestOperationTotal={dashboard.biggestOperationTotal}
                    biggestOperationName={dashboard.biggestOperationName}
                    monitorsCount={dashboard.monitorsCount}
                    selectedTmmOperation={selectedTmmOperation}
                    volumeRealizado={dashboard.volumeRealizado}
                    metaMes={dashboard.metaMes}
                    metaDia={dashboard.metaDia}
                    metaHora={dashboard.metaHora}
                    metaReal={dashboard.metaReal}
                    view={view}
                    onViewChange={setView}
                    scopeTitle={dashboard.scopeTitle}
                  />

                  <div ref={currentViewRef} className="space-y-4">
                    {view === 'bar' ? (
                      <BarChartView monitors={dashboard.monitorSeries} hours={dashboard.chartHours} title={dashboard.scopeTitle} getColor={getMonitorColor} theme={theme} />
                    ) : null}

                    {view === 'date' ? (
                      <DateLineView dates={dashboard.chartDateLabels} totals={dashboard.dateTotals} title={dashboard.scopeTitle} theme={theme} metaDia={dashboard.metaDia} />
                    ) : null}

                    {view === 'line' ? (
                      <HourLineView hours={dashboard.chartHours} totals={dashboard.hourlyTotals} title={dashboard.scopeTitle} theme={theme} />
                    ) : null}

                    {view === 'heatmap' ? (
                      <HeatmapView 
                        monitorRows={dashboard.monitorHeatmapRows} 
                        dateRows={dashboard.dateHeatmapRows} 
                        monitorDateRows={dashboard.monitorDateHeatmapRows}
                        operationDateRows={dashboard.operationDateHeatmapRows}
                        hours={dashboard.chartHours} 
                        dates={dashboard.chartDateLabels}
                        title={dashboard.scopeTitle}
                        monitorRef={monitorHeatmapRef}
                        dateRef={dateHeatmapRef}
                        onExportMonitor={exportMonitorHeatmapToPDF}
                        onExportDate={exportDateHeatmapToPDF}
                      />
                    ) : null}

                    {view === 'ranking' ? (
                      <RankingView
                        monitorSeries={dashboard.monitorSeries}
                        hours={dashboard.chartHours}
                        hourlyTotals={dashboard.hourlyTotals}
                        chartDateLabels={dashboard.chartDateLabels}
                        dateTotals={dashboard.dateTotals}
                        title={dashboard.scopeTitle}
                      />
                    ) : null}
                  </div>
                </div>
              )}
            </div>
          </main>
        </div>
      </div>
    </div>
  );
}
