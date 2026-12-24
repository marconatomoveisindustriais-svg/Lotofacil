import React, { useEffect, useRef, useState } from 'react';
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  ArrowDownAZ,
  ArrowDownToLine,
  ArrowUpToLine,
  ArrowUpZA,
  BarChart3,
  BarChartHorizontal,
  Bold,
  BookOpen,
  Bot,
  Calculator,
  CheckCircle2,
  ChevronDown,
  CircleDot,
  Clipboard,
  ClipboardPaste,
  CloudDownload,
  Columns3,
  Copy,
  Download,
  Eraser,
  Eye,
  FileSpreadsheet,
  Filter,
  FilterX,
  FunctionSquare,
  GitBranch,
  Grid3X3,
  Highlighter,
  Italic,
  LayoutGrid,
  LineChart,
  Link2,
  ListChecks,
  Lock,
  Maximize2,
  Merge,
  MessageSquarePlus,
  PaintBucket,
  Paintbrush,
  PanelTop,
  Percent,
  PieChart,
  Plus,
  Printer,
  Redo2,
  RefreshCw,
  Rows3,
  Save,
  Scissors,
  Search,
  Sigma,
  Snowflake,
  SplitSquareHorizontal,
  Strikethrough,
  Table,
  TableProperties,
  Trash2,
  TrendingUp,
  Type,
  Underline,
  Undo2,
  Unlock,
  Upload,
  WrapText,
} from 'lucide-react';
import {
  CellStyle,
  ChartType,
  NumberFormatType,
  PageSetup,
  RibbonTab,
  Sheet,
  ThemeAccent,
} from '../types/spreadsheet';

interface RibbonProps {
  activeTab: RibbonTab;
  onSelectTab: (tab: RibbonTab) => void;
  workbookTitle: string;
  onRenameWorkbook: (title: string) => void;
  themeAccent: ThemeAccent;
  onChangeThemeAccent: (accent: ThemeAccent) => void;
  pageSetup: PageSetup;
  onChangePageSetup: (ps: PageSetup) => void;
  sheet: Sheet;
  activeCellStyle: CellStyle;
  canUndo: boolean;
  canRedo: boolean;
  formatPainterActive: boolean;
  showFormulaBar: boolean;
  showFormulas: boolean;
  tracePrecedents: boolean;
  zoom: number;
  onSaveNow: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onPrint: () => void;
  onExportXlsx: () => void;
  onOpenFileBackstage: () => void;
  onImportFile: () => void;
  onCut: () => void;
  onCopy: () => void;
  onPaste: () => void;
  onPasteValues: () => void;
  onToggleFormatPainter: () => void;
  onUpdateStyle: (patch: Partial<CellStyle>) => void;
  onApplyBorder: (preset: 'all' | 'outer' | 'bottom' | 'top' | 'none') => void;
  onToggleMerge: () => void;
  onAdjustDecimals: (delta: number) => void;
  onOpenConditionalModal: () => void;
  onFormatAsTable: (palette: 'sky' | 'ocean' | 'slate') => void;
  onInsertRow: () => void;
  onInsertCol: () => void;
  onDeleteRow: () => void;
  onDeleteCol: () => void;
  onAutoFitSelection: () => void;
  onAutoSum: (fn: 'SOMA' | 'MÉDIA' | 'CONT.NÚM' | 'MÁXIMO' | 'MÍNIMO') => void;
  onFillDown: () => void;
  onClear: (mode: 'all' | 'formats' | 'contents') => void;
  onSort: (dir: 'asc' | 'desc') => void;
  onToggleAutoFilter: () => void;
  onClearFilters: () => void;
  onOpenFindReplace: () => void;
  onInsertChart: (type: ChartType) => void;
  onOpenPivotModal: () => void;
  onRefreshPivot?: () => void;
  onOpenHyperlinkModal: () => void;
  onOpenCommentModal: () => void;
  onDeleteComment: () => void;
  onInsertSymbol: (sym: string) => void;
  onToggleGridlines: () => void;
  onToggleHeaders: () => void;
  onFreezePanes: (mode: 'none' | 'topRow' | 'firstCol' | 'selection') => void;
  onOpenFunctionModal: (category?: string) => void;
  onToggleShowFormulas: () => void;
  onToggleTracePrecedents: () => void;
  onRecalculate: () => void;
  onOpenValidationModal: () => void;
  onOpenTextToColsModal: () => void;
  onOpenRemoveDuplicatesModal: () => void;
  onOpenStatsModal: () => void;
  onToggleProtect: () => void;
  onToggleFormulaBar: () => void;
  onToggleFullscreen: () => void;
  onChangeZoom: (z: number) => void;
  aiPanelOpen: boolean;
  onToggleAiPanel: () => void;
  onOpenLotofacilModal: () => void;
  savedAtLabel?: string;
  isSaving?: boolean;
}

const FILL_SWATCHES = [
  { label: 'Vermelho', value: '#EF4444' },
  { label: 'Laranja', value: '#F97316' },
  { label: 'Amarelo', value: '#FACC15' },
  { label: 'Verde NVIDIA', value: '#76B900' },
  { label: 'Azul Celeste', value: '#0EA5E9' },
  { label: 'Índigo', value: '#6366F1' },
  { label: 'Vermelho Claro', value: '#FCA5A5' },
  { label: 'Laranja Claro', value: '#FDBA74' },
  { label: 'Amarelo Claro', value: '#FEF08A' },
  { label: 'Verde Claro', value: '#86EFAC' },
  { label: 'Azul Claro', value: '#7DD3FC' },
  { label: 'Lilás Claro', value: '#C4B5FD' },
  { label: 'Rosa Suave', value: '#FEE2E2' },
  { label: 'Pêssego Suave', value: '#FFEDD5' },
  { label: 'Creme', value: '#FEF9C3' },
  { label: 'Verde Menta', value: '#DCFCE7' },
  { label: 'Azul Gelo', value: '#E0F2FE' },
  { label: 'Lavanda', value: '#F3E8FF' },
  { label: 'Sem cor', value: '' },
  { label: 'Branco', value: '#FFFFFF' },
  { label: 'Cinza Claro', value: '#E2E8F0' },
  { label: 'Cinza Médio', value: '#94A3B8' },
  { label: 'Cinza Chumbo', value: '#334155' },
  { label: 'Preto', value: '#0F172A' },
];

const TEXT_SWATCHES = [
  { label: 'Padrão (Escuro)', value: '#0F172A' },
  { label: 'Grafite', value: '#334155' },
  { label: 'Cinza Médio', value: '#64748B' },
  { label: 'Cinza Claro', value: '#CBD5E1' },
  { label: 'Branco', value: '#FFFFFF' },
  { label: 'Verde NVIDIA', value: '#76B900' },
  { label: 'Vermelho', value: '#DC2626' },
  { label: 'Laranja', value: '#EA580C' },
  { label: 'Âmbar', value: '#CA8A04' },
  { label: 'Verde', value: '#16A34A' },
  { label: 'Azul Oceano', value: '#0284C7' },
  { label: 'Roxo', value: '#7C3AED' },
  { label: 'Vermelho Escuro', value: '#991B1B' },
  { label: 'Marrom', value: '#9A3412' },
  { label: 'Bronze', value: '#854D0E' },
  { label: 'Verde Escuro', value: '#166534' },
  { label: 'Azul Marinho', value: '#0C4A6E' },
  { label: 'Roxo Escuro', value: '#4C1D95' },
];

const ACCENT_HEADERS: Record<ThemeAccent, string> = {
  sky: 'bg-[#111111] border-[#2A2A2A]',
  ocean: 'bg-[#0E1311] border-[#26332B]',
  cobalt: 'bg-[#101214] border-[#292E33]',
  indigo: 'bg-[#121214] border-[#2E2E34]',
};

export const Ribbon: React.FC<RibbonProps> = (props) => {
  const {
    activeTab,
    onSelectTab,
    workbookTitle,
    onRenameWorkbook,
    themeAccent,
    onChangeThemeAccent,
    pageSetup,
    onChangePageSetup,
    sheet,
    activeCellStyle,
    canUndo,
    canRedo,
    formatPainterActive,
    showFormulaBar,
    showFormulas,
    tracePrecedents,
    zoom,
  } = props;

  const [openMenu, setOpenMenu] = useState<{ id: string; top: number; left: number } | null>(null);
  const [commandQuery, setCommandQuery] = useState('');
  const [editingTitle, setEditingTitle] = useState(false);
  const menuPopoverRef = useRef<HTMLDivElement>(null);

  const toggleMenu = (id: string, e: React.MouseEvent<HTMLElement>, menuWidth = 216) => {
    const rect = e.currentTarget.getBoundingClientRect();
    setOpenMenu((cur) =>
      cur?.id === id
        ? null
        : {
            id,
            top: Math.min(rect.bottom + 4, window.innerHeight - 240),
            left: Math.max(8, Math.min(rect.left, window.innerWidth - menuWidth - 8)),
          }
    );
  };
  const closeMenus = () => setOpenMenu(null);

  useEffect(() => {
    if (!openMenu) return;
    const handleOutside = (e: MouseEvent) => {
      const target = e.target as HTMLElement | null;
      if (menuPopoverRef.current && target && menuPopoverRef.current.contains(target)) {
        return;
      }
      if (target?.closest?.('[data-ribbon-menu-trigger="true"]')) {
        return;
      }
      setOpenMenu(null);
    };
    const handleEsc = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpenMenu(null);
    };
    window.addEventListener('mousedown', handleOutside);
    window.addEventListener('keydown', handleEsc);
    return () => {
      window.removeEventListener('mousedown', handleOutside);
      window.removeEventListener('keydown', handleEsc);
    };
  }, [openMenu]);

  const quickCommands = [
    { label: 'Soma Automática (SOMA)', run: () => props.onAutoSum('SOMA') },
    { label: 'Inserir Gráfico de Colunas', run: () => props.onInsertChart('column') },
    { label: 'Tabela Dinâmica', run: props.onOpenPivotModal },
    { label: 'Formatação Condicional', run: props.onOpenConditionalModal },
    { label: 'Validação de Dados (Lista)', run: props.onOpenValidationModal },
    { label: 'Localizar e Substituir', run: props.onOpenFindReplace },
    { label: 'Congelar Linha Superior', run: () => props.onFreezePanes('topRow') },
    { label: 'Ativar/Desativar Filtro', run: props.onToggleAutoFilter },
    { label: 'Remover Duplicadas', run: props.onOpenRemoveDuplicatesModal },
    { label: 'Exportar para Excel (.xlsx)', run: props.onExportXlsx },
  ].filter((c) => commandQuery && c.label.toLowerCase().includes(commandQuery.toLowerCase()));

  const tabs: { id: RibbonTab; label: string }[] = [
    { id: 'arquivo', label: 'Arquivo' },
    { id: 'inicio', label: 'Página Inicial' },
    { id: 'inserir', label: 'Inserir' },
    { id: 'layout', label: 'Layout da Página' },
    { id: 'formulas', label: 'Fórmulas' },
    { id: 'dados', label: 'Dados' },
    { id: 'revisao', label: 'Revisão' },
    { id: 'exibir', label: 'Exibir' },
  ];

  const IconBtn: React.FC<{
    onClick: () => void;
    title: string;
    active?: boolean;
    disabled?: boolean;
    children: React.ReactNode;
    label?: string;
  }> = ({ onClick, title, active, disabled, children, label }) => (
    <button
      type="button"
      disabled={disabled}
      title={title}
      onClick={() => {
        closeMenus();
        onClick();
      }}
      className={`flex items-center gap-1 rounded-md px-1.5 py-0.5 text-[11px] transition-colors whitespace-nowrap shrink-0 ${
        disabled
          ? 'cursor-not-allowed text-neutral-600'
          : active
          ? 'bg-[#76B900]/20 text-[#9FE800] ring-1 ring-[#76B900]/70'
          : 'text-neutral-200 hover:bg-[#2D2D2D] hover:text-white'
      }`}
    >
      {children}
      {label && <span className="font-medium">{label}</span>}
    </button>
  );

  const BigBtn: React.FC<{
    onClick: (e: React.MouseEvent<HTMLButtonElement>) => void;
    icon: React.ReactNode;
    label: string;
    active?: boolean;
    isMenuTrigger?: boolean;
  }> = ({ onClick, icon, label, active, isMenuTrigger }) => (
    <button
      type="button"
      data-ribbon-menu-trigger={isMenuTrigger ? 'true' : undefined}
      onClick={(e) => {
        if (!isMenuTrigger) closeMenus();
        onClick(e);
      }}
      className={`flex flex-col items-center justify-center gap-0.5 rounded-lg px-2 py-1 text-[10.5px] font-medium leading-tight transition-colors whitespace-nowrap shrink-0 ${
        active
          ? 'bg-[#76B900]/20 text-[#9FE800] ring-1 ring-[#76B900]/70'
          : 'text-neutral-200 hover:bg-[#2D2D2D] hover:text-white'
      }`}
    >
      <span className="text-[#76B900]">{icon}</span>
      <span>{label}</span>
    </button>
  );

  return (
    <header className="no-print select-none">
      {/* Top Window Bar (NVIDIA Dark + Signature Green) */}
      <div
        className={`flex items-center justify-between gap-3 border-b px-3 py-1 ${ACCENT_HEADERS[themeAccent]}`}
      >
        {/* Brand + Quick Access Toolbar */}
        <div className="flex items-center gap-3 shrink-0">
          <div className="flex items-center gap-2">
            <div className="flex h-7 w-7 items-center justify-center rounded-lg bg-[#76B900] text-[#0B0B0B] shadow-xs">
              <FileSpreadsheet className="h-4 w-4" strokeWidth={2} />
            </div>
            <span className="text-sm font-bold tracking-tight text-white whitespace-nowrap">
              AzulPlan
            </span>
          </div>

          <div className="h-4 w-px bg-[#2E2E2E]" />

          {/* Barra de Acesso Rápido */}
          <div className="flex items-center gap-0.5">
            <IconBtn onClick={props.onSaveNow} title="Salvar alterações (Ctrl+S)">
              <Save className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onClick={props.onUndo} disabled={!canUndo} title="Desfazer (Ctrl+Z)">
              <Undo2 className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onClick={props.onRedo} disabled={!canRedo} title="Refazer (Ctrl+Y)">
              <Redo2 className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
            <IconBtn onClick={props.onPrint} title="Imprimir (Ctrl+P)">
              <Printer className="h-3.5 w-3.5" strokeWidth={1.75} />
            </IconBtn>
          </div>
        </div>

        {/* Document Title */}
        <div className="flex min-w-0 items-center justify-center">
          {editingTitle ? (
            <input
              autoFocus
              defaultValue={workbookTitle}
              onBlur={(e) => {
                if (e.target.value.trim()) onRenameWorkbook(e.target.value.trim());
                setEditingTitle(false);
              }}
              onKeyDown={(e) => {
                if (e.key === 'Enter') {
                  const val = (e.target as HTMLInputElement).value.trim();
                  if (val) onRenameWorkbook(val);
                  setEditingTitle(false);
                } else if (e.key === 'Escape') {
                  setEditingTitle(false);
                }
              }}
              className="w-64 rounded-md border border-[#76B900] bg-[#1C1C1C] px-2.5 py-0.5 text-center text-xs font-semibold text-white outline-none"
            />
          ) : (
            <button
              type="button"
              onClick={() => setEditingTitle(true)}
              title="Clique para renomear o arquivo"
              className="truncate max-w-xs rounded-md px-2.5 py-0.5 text-xs font-semibold text-neutral-100 transition-colors hover:bg-[#242424]"
            >
              {workbookTitle}
            </button>
          )}
        </div>

        {/* Command Search + Export CTA */}
        <div className="flex items-center gap-3 shrink-0">
          <div className="relative hidden md:block">
            <Search className="absolute top-1.5 left-2.5 h-3.5 w-3.5 text-[#76B900]/80" />
            <input
              type="text"
              value={commandQuery}
              onChange={(e) => setCommandQuery(e.target.value)}
              placeholder="Pesquisar comando..."
              className="w-48 rounded-lg border border-[#333333] bg-[#1C1C1C] py-1 pr-2.5 pl-8 text-xs text-neutral-100 outline-none placeholder:text-neutral-500 focus:border-[#76B900] focus:bg-[#222222]"
            />
            {quickCommands.length > 0 && (
              <div className="absolute top-full right-0 z-50 mt-1 w-64 rounded-lg border border-[#383838] bg-[#1A1A1A] py-1 shadow-2xl">
                {quickCommands.map((cmd) => (
                  <button
                    key={cmd.label}
                    type="button"
                    onClick={() => {
                      cmd.run();
                      setCommandQuery('');
                    }}
                    className="block w-full px-3 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                  >
                    {cmd.label}
                  </button>
                ))}
              </div>
            )}
          </div>

          <button
            type="button"
            onClick={props.onOpenLotofacilModal}
            title="Importar resultados reais da Lotofácil da nuvem"
            className="flex items-center gap-1.5 rounded-lg border border-[#3A3A3A] bg-[#1C1C1C] px-3 py-1.5 text-xs font-semibold text-neutral-100 transition-colors hover:border-[#76B900]/60 hover:bg-[#262626] whitespace-nowrap shrink-0"
          >
            <CloudDownload className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
            Importar Lotofácil
          </button>

          <button
            type="button"
            onClick={props.onToggleAiPanel}
            className={`flex items-center gap-1.5 rounded-lg border px-3 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap shrink-0 ${
              props.aiPanelOpen
                ? 'border-[#76B900] bg-[#76B900]/20 text-[#9FE800] shadow-xs'
                : 'border-[#3A3A3A] bg-[#1C1C1C] text-neutral-100 hover:border-[#76B900]/60 hover:bg-[#262626]'
            }`}
          >
            <Bot className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
            Agente IA
          </button>

          <button
            type="button"
            onClick={props.onSaveNow}
            disabled={props.isSaving}
            title={
              props.savedAtLabel
                ? `Gravar todas as abas e alterações (última gravação às ${props.savedAtLabel}) — Ctrl+S`
                : 'Gravar todas as abas e alterações (Ctrl+S)'
            }
            className="flex items-center gap-1.5 rounded-lg border border-[#76B900]/70 bg-[#76B900]/15 px-3 py-1.5 text-xs font-bold text-[#9FE800] transition-colors hover:bg-[#76B900]/30 disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            <Save className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={2} />
            {props.isSaving ? 'Gravando...' : 'Gravar'}
          </button>

          <button
            type="button"
            onClick={props.onExportXlsx}
            className="flex items-center gap-1.5 rounded-lg bg-[#76B900] px-3 py-1.5 text-xs font-bold text-[#0B0B0B] shadow-xs transition-colors hover:bg-[#84CC00] whitespace-nowrap shrink-0"
          >
            <Download className="h-3.5 w-3.5" strokeWidth={2} />
            Exportar .xlsx
          </button>
        </div>
      </div>

      {/* Ribbon Tab Navigation Bar */}
      <nav className="flex items-center gap-0.5 border-b border-[#2E2E2E] bg-[#161616] px-3 pt-0.5">
        {tabs.map((tab) => {
          const isFile = tab.id === 'arquivo';
          const isActive = activeTab === tab.id;
          return (
            <button
              key={tab.id}
              type="button"
              onClick={() => {
                closeMenus();
                if (isFile) {
                  props.onOpenFileBackstage();
                } else {
                  onSelectTab(tab.id);
                }
              }}
              className={`rounded-t-md px-3 py-1 text-[11.5px] font-medium whitespace-nowrap transition-colors ${
                isFile
                  ? 'mr-1 bg-[#76B900] font-bold text-[#0B0B0B] hover:bg-[#84CC00]'
                  : isActive
                  ? 'border border-b-[#1F1F1F] border-[#383838] bg-[#1F1F1F] font-semibold text-[#76B900] -mb-px'
                  : 'text-neutral-300 hover:bg-[#242424] hover:text-white'
              }`}
            >
              {tab.label}
            </button>
          );
        })}
      </nav>

      {/* Ribbon Toolbar Content */}
      <div className="relative flex min-h-[62px] items-stretch gap-2 overflow-x-auto border-b border-[#333333] bg-[#1F1F1F] px-3 py-1">
        {/* === PÁGINA INICIAL === */}
        {activeTab === 'inicio' && (
          <>
            {/* Área de Transferência */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="flex items-center gap-0.5">
                <div className="relative">
                  <BigBtn
                    onClick={props.onPaste}
                    icon={<ClipboardPaste className="h-4 w-4" strokeWidth={1.75} />}
                    label="Colar"
                  />
                </div>
                <div className="flex flex-col gap-0.5">
                  <IconBtn onClick={props.onCut} title="Recortar (Ctrl+X)" label="Recortar">
                    <Scissors className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn onClick={props.onCopy} title="Copiar (Ctrl+C)" label="Copiar">
                    <Copy className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onToggleFormatPainter}
                    active={formatPainterActive}
                    title="Pincel de Formatação — copie o estilo da célula atual"
                    label="Pincel"
                  >
                    <Paintbrush className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Transferência
              </span>
            </div>

            {/* Fonte */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="flex flex-col justify-center gap-1">
                <div className="flex items-center gap-1">
                  <select
                    value={activeCellStyle.fontFamily || 'Plus Jakarta Sans'}
                    onChange={(e) => props.onUpdateStyle({ fontFamily: e.target.value })}
                    className="h-[22px] w-24 rounded border border-[#383838] bg-[#141414] px-1.5 text-[11px] text-neutral-100 outline-none focus:border-[#76B900]"
                  >
                    <option value="Plus Jakarta Sans">Jakarta Sans</option>
                    <option value="Arial">Arial</option>
                    <option value="JetBrains Mono">JetBrains Mono</option>
                    <option value="Georgia">Georgia</option>
                    <option value="Times New Roman">Times</option>
                  </select>
                  <select
                    value={activeCellStyle.fontSize || 12}
                    onChange={(e) => props.onUpdateStyle({ fontSize: Number(e.target.value) })}
                    className="tabular-nums h-[22px] w-11 rounded border border-[#383838] bg-[#141414] px-1 text-[11px] text-neutral-100 outline-none focus:border-[#76B900]"
                  >
                    {[9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28].map((sz) => (
                      <option key={sz} value={sz}>
                        {sz}
                      </option>
                    ))}
                  </select>
                </div>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ bold: !activeCellStyle.bold })}
                    active={!!activeCellStyle.bold}
                    title="Negrito (Ctrl+B)"
                  >
                    <Bold className="h-3.5 w-3.5" strokeWidth={2.2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ italic: !activeCellStyle.italic })}
                    active={!!activeCellStyle.italic}
                    title="Itálico (Ctrl+I)"
                  >
                    <Italic className="h-3.5 w-3.5" strokeWidth={2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ underline: !activeCellStyle.underline })}
                    active={!!activeCellStyle.underline}
                    title="Sublinhado (Ctrl+U)"
                  >
                    <Underline className="h-3.5 w-3.5" strokeWidth={2} />
                  </IconBtn>
                  <IconBtn
                    onClick={() =>
                      props.onUpdateStyle({ strikethrough: !activeCellStyle.strikethrough })
                    }
                    active={!!activeCellStyle.strikethrough}
                    title="Tachado"
                  >
                    <Strikethrough className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>

                  <div className="mx-0.5 h-4 w-px bg-[#333333]" />

                  {/* Bordas Dropdown */}
                  <div className="relative">
                    <button
                      type="button"
                      data-ribbon-menu-trigger="true"
                      onClick={(e) => toggleMenu('borders', e, 160)}
                      title="Bordas"
                      className={`flex items-center gap-0.5 rounded px-1.5 py-1 text-neutral-200 hover:bg-[#2D2D2D] ${
                        openMenu?.id === 'borders' ? 'bg-[#2D2D2D] ring-1 ring-[#76B900]/60' : ''
                      }`}
                    >
                      <Grid3X3 className="h-3.5 w-3.5" strokeWidth={1.75} />
                      <ChevronDown className="h-2.5 w-2.5 text-neutral-400" />
                    </button>
                    {openMenu?.id === 'borders' && (
                      <div
                        ref={menuPopoverRef}
                        style={{ top: openMenu.top, left: openMenu.left }}
                        className="fixed z-50 w-40 rounded-lg border border-[#383838] bg-[#1A1A1A] py-1 shadow-2xl"
                      >
                        {[
                          { id: 'all', label: 'Todas as bordas' },
                          { id: 'outer', label: 'Bordas externas' },
                          { id: 'bottom', label: 'Borda inferior' },
                          { id: 'top', label: 'Borda superior' },
                          { id: 'none', label: 'Sem borda' },
                        ].map((b) => (
                          <button
                            key={b.id}
                            type="button"
                            onClick={() => {
                              props.onApplyBorder(b.id as 'all' | 'outer' | 'bottom' | 'top' | 'none');
                              closeMenus();
                            }}
                            className="block w-full px-3 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                          >
                            {b.label}
                          </button>
                        ))}
                      </div>
                    )}
                  </div>

                  {/* Cor de Preenchimento */}
                  <div className="relative">
                    <button
                      type="button"
                      data-ribbon-menu-trigger="true"
                      onClick={(e) => toggleMenu('fill', e, 224)}
                      title="Cor de preenchimento (fundo da célula)"
                      className={`flex items-center gap-0.5 rounded px-1.5 py-0.5 text-neutral-200 hover:bg-[#2D2D2D] ${
                        openMenu?.id === 'fill' ? 'bg-[#2D2D2D] ring-1 ring-[#76B900]/60' : ''
                      }`}
                    >
                      <span className="flex flex-col items-center">
                        <PaintBucket className="h-3.5 w-3.5 text-neutral-100" strokeWidth={1.75} />
                        <span
                          style={{
                            backgroundColor: activeCellStyle.backgroundColor || '#76B900',
                          }}
                          className="mt-0.5 h-[3px] w-3.5 rounded-xs border border-neutral-500/70"
                        />
                      </span>
                      <ChevronDown className="h-2.5 w-2.5 text-neutral-400" />
                    </button>
                    {openMenu?.id === 'fill' && (
                      <div
                        ref={menuPopoverRef}
                        style={{ top: openMenu.top, left: openMenu.left }}
                        className="fixed z-50 w-56 rounded-lg border border-[#383838] bg-[#1A1A1A] p-2.5 shadow-2xl"
                      >
                        <p className="mb-2 text-[10.5px] font-semibold text-neutral-300">
                          Cor de preenchimento
                        </p>
                        <div className="grid grid-cols-6 gap-1.5">
                          {FILL_SWATCHES.map((sw) => {
                            const isSelected =
                              (activeCellStyle.backgroundColor || '').toUpperCase() ===
                              sw.value.toUpperCase();
                            return (
                              <button
                                key={sw.label}
                                type="button"
                                title={sw.label}
                                onClick={() => {
                                  props.onUpdateStyle({ backgroundColor: sw.value || undefined });
                                  closeMenus();
                                }}
                                style={{ backgroundColor: sw.value || '#FFFFFF' }}
                                className={`relative h-6 w-full rounded border transition-transform hover:scale-110 ${
                                  isSelected
                                    ? 'border-[#76B900] ring-2 ring-[#76B900]'
                                    : 'border-neutral-500'
                                }`}
                              >
                                {sw.value === '' && (
                                  <span
                                    aria-hidden="true"
                                    className="pointer-events-none absolute inset-0 flex items-center justify-center overflow-hidden"
                                  >
                                    <span className="h-[1.5px] w-6 -rotate-45 bg-rose-600" />
                                  </span>
                                )}
                              </button>
                            );
                          })}
                        </div>
                        <label className="mt-2.5 flex cursor-pointer items-center justify-between gap-2 rounded border border-[#333333] bg-[#242424] px-2 py-1 text-[11px] text-neutral-200 hover:border-[#76B900]/70">
                          <span>Outra cor...</span>
                          <input
                            type="color"
                            value={activeCellStyle.backgroundColor || '#76B900'}
                            onChange={(e) => {
                              props.onUpdateStyle({ backgroundColor: e.target.value });
                            }}
                            className="h-5 w-8 cursor-pointer rounded border-0 bg-transparent p-0"
                          />
                        </label>
                      </div>
                    )}
                  </div>

                  {/* Cor da Fonte */}
                  <div className="relative">
                    <button
                      type="button"
                      data-ribbon-menu-trigger="true"
                      onClick={(e) => toggleMenu('textcolor', e, 224)}
                      title="Cor da fonte (letra)"
                      className={`flex items-center gap-0.5 rounded px-1.5 py-0.5 text-neutral-200 hover:bg-[#2D2D2D] ${
                        openMenu?.id === 'textcolor' ? 'bg-[#2D2D2D] ring-1 ring-[#76B900]/60' : ''
                      }`}
                    >
                      <span className="flex flex-col items-center">
                        <Type className="h-3.5 w-3.5 text-neutral-100" strokeWidth={1.75} />
                        <span
                          style={{
                            backgroundColor: activeCellStyle.color || '#EF4444',
                          }}
                          className="mt-0.5 h-[3px] w-3.5 rounded-xs border border-neutral-500/70"
                        />
                      </span>
                      <ChevronDown className="h-2.5 w-2.5 text-neutral-400" />
                    </button>
                    {openMenu?.id === 'textcolor' && (
                      <div
                        ref={menuPopoverRef}
                        style={{ top: openMenu.top, left: openMenu.left }}
                        className="fixed z-50 w-56 rounded-lg border border-[#383838] bg-[#1A1A1A] p-2.5 shadow-2xl"
                      >
                        <p className="mb-2 text-[10.5px] font-semibold text-neutral-300">
                          Cor da fonte
                        </p>
                        <div className="grid grid-cols-6 gap-1.5">
                          {TEXT_SWATCHES.map((sw) => {
                            const isSelected =
                              (activeCellStyle.color || '#0F172A').toUpperCase() ===
                              sw.value.toUpperCase();
                            return (
                              <button
                                key={sw.label}
                                type="button"
                                title={sw.label}
                                onClick={() => {
                                  props.onUpdateStyle({ color: sw.value });
                                  closeMenus();
                                }}
                                style={{ backgroundColor: sw.value }}
                                className={`h-6 w-full rounded border transition-transform hover:scale-110 ${
                                  isSelected
                                    ? 'border-[#76B900] ring-2 ring-[#76B900]'
                                    : 'border-neutral-500'
                                }`}
                              />
                            );
                          })}
                        </div>
                        <label className="mt-2.5 flex cursor-pointer items-center justify-between gap-2 rounded border border-[#333333] bg-[#242424] px-2 py-1 text-[11px] text-neutral-200 hover:border-[#76B900]/70">
                          <span>Outra cor...</span>
                          <input
                            type="color"
                            value={activeCellStyle.color || '#0F172A'}
                            onChange={(e) => {
                              props.onUpdateStyle({ color: e.target.value });
                            }}
                            className="h-5 w-8 cursor-pointer rounded border-0 bg-transparent p-0"
                          />
                        </label>
                      </div>
                    )}
                  </div>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Fonte
              </span>
            </div>

            {/* Alinhamento */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="flex flex-col justify-center gap-1">
                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'top' })}
                    active={activeCellStyle.verticalAlign === 'top'}
                    title="Alinhar em cima"
                  >
                    <ArrowUpToLine className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'middle' })}
                    active={activeCellStyle.verticalAlign === 'middle'}
                    title="Alinhar no meio"
                  >
                    <Rows3 className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ verticalAlign: 'bottom' })}
                    active={activeCellStyle.verticalAlign === 'bottom'}
                    title="Alinhar embaixo"
                  >
                    <ArrowDownToLine className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <div className="mx-0.5 h-3.5 w-px bg-[#333333]" />
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ wrapText: !activeCellStyle.wrapText })}
                    active={!!activeCellStyle.wrapText}
                    title="Quebrar texto automaticamente"
                    label="Quebrar"
                  >
                    <WrapText className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'left' })}
                    active={activeCellStyle.horizontalAlign === 'left'}
                    title="Alinhar à esquerda"
                  >
                    <AlignLeft className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'center' })}
                    active={activeCellStyle.horizontalAlign === 'center'}
                    title="Centralizar"
                  >
                    <AlignCenter className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ horizontalAlign: 'right' })}
                    active={activeCellStyle.horizontalAlign === 'right'}
                    title="Alinhar à direita"
                  >
                    <AlignRight className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <div className="mx-0.5 h-3.5 w-px bg-[#333333]" />
                  <IconBtn
                    onClick={props.onToggleMerge}
                    title="Mesclar e Centralizar"
                    label="Mesclar"
                  >
                    <Merge className="h-3.5 w-3.5 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Alinhamento
              </span>
            </div>

            {/* Número */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="flex flex-col justify-center gap-1">
                <select
                  value={activeCellStyle.numberFormat || 'general'}
                  onChange={(e) =>
                    props.onUpdateStyle({ numberFormat: e.target.value as NumberFormatType })
                  }
                  className="h-[22px] w-28 rounded border border-[#383838] bg-[#141414] px-1.5 text-[11px] text-neutral-100 outline-none focus:border-[#76B900]"
                >
                  <option value="general">Geral</option>
                  <option value="number">Número (1.000,00)</option>
                  <option value="currency">Moeda (R$)</option>
                  <option value="accounting">Contábil (R$)</option>
                  <option value="percent">Porcentagem (%)</option>
                  <option value="date">Data (DD/MM/AAAA)</option>
                  <option value="text">Texto</option>
                </select>

                <div className="flex items-center gap-0.5">
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ numberFormat: 'currency', decimals: 2 })}
                    active={activeCellStyle.numberFormat === 'currency'}
                    title="Formato Moeda R$"
                    label="R$"
                  >
                    <span className="sr-only">R$</span>
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onUpdateStyle({ numberFormat: 'percent', decimals: 1 })}
                    active={activeCellStyle.numberFormat === 'percent'}
                    title="Estilo de Porcentagem"
                  >
                    <Percent className="h-3.5 w-3.5" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onAdjustDecimals(1)}
                    title="Aumentar casas decimais"
                    label=".00"
                  >
                    <span className="text-[10px] text-[#76B900]">+</span>
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onAdjustDecimals(-1)}
                    title="Diminuir casas decimais"
                    label=".0"
                  >
                    <span className="text-[10px] text-neutral-400">-</span>
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Número
              </span>
            </div>

            {/* Estilo */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="flex items-center gap-0.5">
                <BigBtn
                  onClick={props.onOpenConditionalModal}
                  icon={<Highlighter className="h-4 w-4" strokeWidth={1.75} />}
                  label="Condicional"
                />
                <div className="relative">
                  <BigBtn
                    isMenuTrigger
                    active={openMenu?.id === 'tableStyle'}
                    onClick={(e) => toggleMenu('tableStyle', e, 192)}
                    icon={<Table className="h-4 w-4" strokeWidth={1.75} />}
                    label="Tabela"
                  />
                  {openMenu?.id === 'tableStyle' && (
                    <div
                      ref={menuPopoverRef}
                      style={{ top: openMenu.top, left: openMenu.left }}
                      className="fixed z-50 w-48 rounded-lg border border-[#383838] bg-[#1A1A1A] p-2 shadow-2xl"
                    >
                      <p className="mb-1.5 text-[10px] font-semibold text-neutral-400">
                        Formatar seleção como tabela
                      </p>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('sky');
                          closeMenus();
                        }}
                        className="mb-1 flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                      >
                        <span className="h-3 w-5 rounded bg-sky-500" />
                        Azul Celeste
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('ocean');
                          closeMenus();
                        }}
                        className="mb-1 flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                      >
                        <span className="h-3 w-5 rounded bg-blue-700" />
                        Azul Oceano
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          props.onFormatAsTable('slate');
                          closeMenus();
                        }}
                        className="flex w-full items-center gap-2 rounded px-2 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                      >
                        <span className="h-3 w-5 rounded bg-slate-700" />
                        Ardósia Minimal
                      </button>
                    </div>
                  )}
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Estilo
              </span>
            </div>

            {/* Células */}
            <div className="flex flex-col justify-between border-r border-[#333333] pr-2">
              <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                <IconBtn onClick={props.onInsertRow} title="Inserir linha acima" label="Linha">
                  <Plus className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onInsertCol} title="Inserir coluna à esquerda" label="Coluna">
                  <Columns3 className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onDeleteRow} title="Excluir linha" label="Excl. Lin.">
                  <Trash2 className="h-3 w-3 text-rose-400" strokeWidth={1.75} />
                </IconBtn>
                <IconBtn onClick={props.onAutoFitSelection} title="Autoajustar largura" label="Ajustar">
                  <Maximize2 className="h-3 w-3 text-neutral-400" strokeWidth={1.75} />
                </IconBtn>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Células
              </span>
            </div>

            {/* Edição */}
            <div className="flex flex-col justify-between pr-1">
              <div className="flex items-center gap-0.5">
                <div className="relative">
                  <BigBtn
                    isMenuTrigger
                    active={openMenu?.id === 'autosum'}
                    onClick={(e) => toggleMenu('autosum', e, 160)}
                    icon={<Sigma className="h-4 w-4" strokeWidth={1.75} />}
                    label="AutoSoma"
                  />
                  {openMenu?.id === 'autosum' && (
                    <div
                      ref={menuPopoverRef}
                      style={{ top: openMenu.top, left: openMenu.left }}
                      className="fixed z-50 w-40 rounded-lg border border-[#383838] bg-[#1A1A1A] py-1 shadow-2xl"
                    >
                      {(['SOMA', 'MÉDIA', 'CONT.NÚM', 'MÁXIMO', 'MÍNIMO'] as const).map((fn) => (
                        <button
                          key={fn}
                          type="button"
                          onClick={() => {
                            props.onAutoSum(fn);
                            closeMenus();
                          }}
                          className="block w-full px-3 py-1.5 text-left text-xs text-neutral-200 hover:bg-[#76B900]/20 hover:text-white"
                        >
                          {fn}
                        </button>
                      ))}
                    </div>
                  )}
                </div>

                <div className="grid grid-cols-2 gap-x-1 gap-y-0.5">
                  <IconBtn onClick={props.onFillDown} title="Preencher para baixo" label="Preencher">
                    <ArrowDownToLine className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onToggleAutoFilter}
                    active={!!sheet.autoFilter?.enabled}
                    title="Ativar/Desativar Filtro"
                    label="Filtrar"
                  >
                    <Filter className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={() => props.onClear('contents')}
                    title="Limpar conteúdo da seleção"
                    label="Limpar"
                  >
                    <Eraser className="h-3 w-3 text-neutral-400" strokeWidth={1.75} />
                  </IconBtn>
                  <IconBtn
                    onClick={props.onOpenFindReplace}
                    title="Localizar e Substituir (Ctrl+F)"
                    label="Localizar"
                  >
                    <Search className="h-3 w-3 text-[#76B900]" strokeWidth={1.75} />
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[9.5px] leading-none text-neutral-400">
                Edição
              </span>
            </div>
          </>
        )}

        {/* === INSERIR === */}
        {activeTab === 'inserir' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenPivotModal}
                  icon={<TableProperties className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tabela Dinâmica"
                />
                <BigBtn
                  onClick={() => props.onFormatAsTable('sky')}
                  icon={<Table className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tabela"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Tabelas</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onInsertChart('column')}
                  icon={<BarChart3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Colunas"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('bar')}
                  icon={<BarChartHorizontal className="h-4 w-4" strokeWidth={1.75} />}
                  label="Barras"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('line')}
                  icon={<LineChart className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linha"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('area')}
                  icon={<TrendingUp className="h-4 w-4" strokeWidth={1.75} />}
                  label="Área"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('pie')}
                  icon={<PieChart className="h-4 w-4" strokeWidth={1.75} />}
                  label="Pizza"
                />
                <BigBtn
                  onClick={() => props.onInsertChart('doughnut')}
                  icon={<CircleDot className="h-4 w-4" strokeWidth={1.75} />}
                  label="Rosca"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Gráficos</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenHyperlinkModal}
                  icon={<Link2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Link"
                />
                <BigBtn
                  onClick={props.onOpenCommentModal}
                  icon={<MessageSquarePlus className="h-4 w-4" strokeWidth={1.75} />}
                  label="Comentário"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Links e Notas</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                {['✓', '→', '±', '°', '€', 'R$'].map((sym) => (
                  <button
                    key={sym}
                    type="button"
                    onClick={() => props.onInsertSymbol(sym)}
                    className="rounded-md border border-[#383838] bg-[#161616] px-2.5 py-1.5 text-xs font-medium text-neutral-200 hover:border-[#76B900] hover:bg-[#282828] hover:text-white"
                  >
                    {sym}
                  </button>
                ))}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Símbolos</span>
            </div>
          </>
        )}

        {/* === LAYOUT DA PÁGINA === */}
        {activeTab === 'layout' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1.5">
                {(
                  [
                    { id: 'sky', label: 'Celeste', color: '#0EA5E9' },
                    { id: 'ocean', label: 'Oceano', color: '#0284C7' },
                    { id: 'cobalt', label: 'Cobalto', color: '#2563EB' },
                    { id: 'indigo', label: 'Índigo', color: '#4F46E5' },
                  ] as const
                ).map((t) => (
                  <button
                    key={t.id}
                    type="button"
                    onClick={() => onChangeThemeAccent(t.id)}
                    className={`flex flex-col items-center gap-1 rounded-lg border px-2.5 py-1.5 text-[11px] font-medium transition-colors ${
                      themeAccent === t.id
                        ? 'border-[#76B900] bg-[#76B900]/20 text-[#9FE800]'
                        : 'border-[#383838] text-neutral-300 hover:bg-[#2A2A2A]'
                    }`}
                  >
                    <span className="h-3.5 w-6 rounded" style={{ backgroundColor: t.color }} />
                    <span>{t.label}</span>
                  </button>
                ))}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Tema de Cores</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-2">
                <div className="flex flex-col gap-1">
                  <label className="text-[10px] font-medium text-neutral-400">Orientação</label>
                  <select
                    value={pageSetup.orientation}
                    onChange={(e) =>
                      onChangePageSetup({
                        ...pageSetup,
                        orientation: e.target.value as 'portrait' | 'landscape',
                      })
                    }
                    className="rounded border border-[#383838] bg-[#141414] px-2 py-1 text-xs text-neutral-100 outline-none focus:border-[#76B900]"
                  >
                    <option value="landscape">Paisagem</option>
                    <option value="portrait">Retrato</option>
                  </select>
                </div>
                <div className="flex flex-col gap-1">
                  <label className="text-[10px] font-medium text-neutral-400">Margens</label>
                  <select
                    value={pageSetup.margins}
                    onChange={(e) =>
                      onChangePageSetup({
                        ...pageSetup,
                        margins: e.target.value as 'normal' | 'narrow' | 'wide',
                      })
                    }
                    className="rounded border border-[#383838] bg-[#141414] px-2 py-1 text-xs text-neutral-100 outline-none focus:border-[#76B900]"
                  >
                    <option value="normal">Normal</option>
                    <option value="narrow">Estreita</option>
                    <option value="wide">Larga</option>
                  </select>
                </div>
                <BigBtn
                  onClick={props.onPrint}
                  icon={<Printer className="h-4 w-4" strokeWidth={1.75} />}
                  label="Imprimir"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Configurar Página</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-2">
                <BigBtn
                  onClick={props.onToggleGridlines}
                  active={sheet.showGridlines}
                  icon={<Grid3X3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linhas Grade"
                />
                <BigBtn
                  onClick={props.onToggleHeaders}
                  active={sheet.showHeaders}
                  icon={<LayoutGrid className="h-4 w-4" strokeWidth={1.75} />}
                  label="Títulos A-Z"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Opções de Planilha</span>
            </div>
          </>
        )}

        {/* === FÓRMULAS === */}
        {activeTab === 'formulas' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onOpenFunctionModal()}
                  icon={<FunctionSquare className="h-4 w-4" strokeWidth={1.75} />}
                  label="Inserir Função"
                />
                <BigBtn
                  onClick={() => props.onAutoSum('SOMA')}
                  icon={<Sigma className="h-4 w-4" strokeWidth={1.75} />}
                  label="AutoSoma"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Financeira')}
                  icon={<Calculator className="h-4 w-4" strokeWidth={1.75} />}
                  label="Financeira"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Lógica')}
                  icon={<CheckCircle2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Lógica"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Texto')}
                  icon={<Type className="h-4 w-4" strokeWidth={1.75} />}
                  label="Texto"
                />
                <BigBtn
                  onClick={() => props.onOpenFunctionModal('Pesquisa')}
                  icon={<BookOpen className="h-4 w-4" strokeWidth={1.75} />}
                  label="Pesquisa"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Biblioteca de Funções</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleTracePrecedents}
                  active={tracePrecedents}
                  icon={<GitBranch className="h-4 w-4" strokeWidth={1.75} />}
                  label="Precedentes"
                />
                <BigBtn
                  onClick={props.onToggleShowFormulas}
                  active={showFormulas}
                  icon={<Eye className="h-4 w-4" strokeWidth={1.75} />}
                  label="Mostrar Fórmulas"
                />
                <BigBtn
                  onClick={props.onRecalculate}
                  icon={<RefreshCw className="h-4 w-4" strokeWidth={1.75} />}
                  label="Recalcular"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Auditoria e Cálculo</span>
            </div>
          </>
        )}

        {/* === DADOS === */}
        {activeTab === 'dados' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onImportFile}
                  icon={<Upload className="h-4 w-4" strokeWidth={1.75} />}
                  label="Importar XLSX/CSV"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Obter Dados</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onSort('asc')}
                  icon={<ArrowDownAZ className="h-4 w-4" strokeWidth={1.75} />}
                  label="Classif. A-Z"
                />
                <BigBtn
                  onClick={() => props.onSort('desc')}
                  icon={<ArrowUpZA className="h-4 w-4" strokeWidth={1.75} />}
                  label="Classif. Z-A"
                />
                <BigBtn
                  onClick={props.onToggleAutoFilter}
                  active={!!sheet.autoFilter?.enabled}
                  icon={<Filter className="h-4 w-4" strokeWidth={1.75} />}
                  label="Filtro"
                />
                <BigBtn
                  onClick={props.onClearFilters}
                  icon={<FilterX className="h-4 w-4" strokeWidth={1.75} />}
                  label="Limpar Filtro"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Classificar e Filtrar</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenValidationModal}
                  icon={<ListChecks className="h-4 w-4" strokeWidth={1.75} />}
                  label="Validação de Dados"
                />
                <BigBtn
                  onClick={props.onOpenTextToColsModal}
                  icon={<SplitSquareHorizontal className="h-4 w-4" strokeWidth={1.75} />}
                  label="Texto p/ Colunas"
                />
                <BigBtn
                  onClick={props.onOpenRemoveDuplicatesModal}
                  icon={<Clipboard className="h-4 w-4" strokeWidth={1.75} />}
                  label="Remover Duplicadas"
                />
                {sheet.pivotMeta && props.onRefreshPivot && (
                  <BigBtn
                    onClick={props.onRefreshPivot}
                    icon={<RefreshCw className="h-4 w-4" strokeWidth={1.75} />}
                    label="Atualizar Dinâmica"
                  />
                )}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Ferramentas de Dados</span>
            </div>
          </>
        )}

        {/* === REVISÃO === */}
        {activeTab === 'revisao' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenStatsModal}
                  icon={<BookOpen className="h-4 w-4" strokeWidth={1.75} />}
                  label="Estatísticas"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Revisão de Dados</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onOpenCommentModal}
                  icon={<MessageSquarePlus className="h-4 w-4" strokeWidth={1.75} />}
                  label="Novo Comentário"
                />
                <BigBtn
                  onClick={props.onDeleteComment}
                  icon={<Trash2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Excluir Nota"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Comentários</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleProtect}
                  active={sheet.protected}
                  icon={
                    sheet.protected ? (
                      <Lock className="h-4 w-4" strokeWidth={1.75} />
                    ) : (
                      <Unlock className="h-4 w-4" strokeWidth={1.75} />
                    )
                  }
                  label={sheet.protected ? 'Desproteger Planilha' : 'Proteger Planilha'}
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Proteção</span>
            </div>
          </>
        )}

        {/* === EXIBIR === */}
        {activeTab === 'exibir' && (
          <>
            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={props.onToggleFullscreen}
                  icon={<Maximize2 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Tela Inteira"
                />
                <BigBtn
                  onClick={props.onPrint}
                  icon={<Printer className="h-4 w-4" strokeWidth={1.75} />}
                  label="Visualizar Impressão"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Modos de Exibição</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-2">
                <BigBtn
                  onClick={props.onToggleFormulaBar}
                  active={showFormulaBar}
                  icon={<PanelTop className="h-4 w-4" strokeWidth={1.75} />}
                  label="Barra Fórmulas"
                />
                <BigBtn
                  onClick={props.onToggleGridlines}
                  active={sheet.showGridlines}
                  icon={<Grid3X3 className="h-4 w-4" strokeWidth={1.75} />}
                  label="Linhas Grade"
                />
                <BigBtn
                  onClick={props.onToggleHeaders}
                  active={sheet.showHeaders}
                  icon={<LayoutGrid className="h-4 w-4" strokeWidth={1.75} />}
                  label="Títulos"
                />
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Mostrar</span>
            </div>

            <div className="flex flex-col justify-between border-r border-[#333333] pr-3">
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => props.onChangeZoom(100)}
                  className="rounded-lg border border-[#76B900]/50 bg-[#76B900]/15 px-3 py-2 text-xs font-semibold text-[#9FE800] hover:bg-[#76B900]/25"
                >
                  100% ({zoom}%)
                </button>
                <div className="flex flex-col gap-0.5">
                  <IconBtn onClick={() => props.onChangeZoom(Math.min(150, zoom + 15))} title="Mais zoom" label="Ampliar" >
                    <Plus className="h-3 w-3 text-[#76B900]" />
                  </IconBtn>
                  <IconBtn onClick={() => props.onChangeZoom(Math.max(60, zoom - 15))} title="Menos zoom" label="Reduzir">
                    <span className="text-xs font-bold text-neutral-400">-</span>
                  </IconBtn>
                </div>
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Zoom</span>
            </div>

            <div className="flex flex-col justify-between pr-2">
              <div className="flex items-center gap-1">
                <BigBtn
                  onClick={() => props.onFreezePanes('topRow')}
                  active={sheet.freezePane.rows === 1 && sheet.freezePane.cols === 0}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Linha 1"
                />
                <BigBtn
                  onClick={() => props.onFreezePanes('firstCol')}
                  active={sheet.freezePane.cols === 1 && sheet.freezePane.rows === 0}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Col. A"
                />
                <BigBtn
                  onClick={() => props.onFreezePanes('selection')}
                  icon={<Snowflake className="h-4 w-4" strokeWidth={1.75} />}
                  label="Congelar Seleção"
                />
                {(sheet.freezePane.rows > 0 || sheet.freezePane.cols > 0) && (
                  <BigBtn
                    onClick={() => props.onFreezePanes('none')}
                    icon={<Eraser className="h-4 w-4" strokeWidth={1.75} />}
                    label="Descongelar"
                  />
                )}
              </div>
              <span className="mt-0.5 text-center text-[10px] text-neutral-400">Janela</span>
            </div>
          </>
        )}
      </div>
    </header>
  );
};
