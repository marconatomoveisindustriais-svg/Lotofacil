import 'dotenv/config';
import express from 'express';
import fs from 'fs/promises';
import path from 'path';
import { fileURLToPath } from 'url';
import {
  GoogleGenAI,
  ThinkingLevel,
  Type,
} from '@google/genai';
import type { Content, FunctionDeclaration } from '@google/genai';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT) || 3000;

interface AgentHistoryItem {
  role: 'user' | 'assistant';
  text: string;
}

interface SheetContextPayload {
  workbookTitle: string;
  activeSheetName: string;
  activeCell: string;
  selection: string;
  tableMarkdown: string;
  otherSheetsSummary: string;
}

interface CollectedActions {
  setCells: Array<{
    cell: string;
    value: string;
    bold?: boolean;
    numberFormat?: string;
    backgroundColor?: string;
    textColor?: string;
  }>;
  createChart?: {
    title: string;
    chartType: string;
    labelRange: string;
    dataRange: string;
  };
  addConditionalRule?: {
    range: string;
    ruleType: string;
    value: string;
    preset: string;
  };
  sortColumn?: {
    column: string;
    direction: 'asc' | 'desc';
  };
  createSheet?: {
    name: string;
    cells: Array<{
      cell: string;
      value: string;
      bold?: boolean;
      numberFormat?: string;
      backgroundColor?: string;
      textColor?: string;
    }>;
    chart?: {
      title: string;
      chartType: string;
      labelRange: string;
      dataRange: string;
    };
  };
  selectRange?: string;
}

const setCellsTool: FunctionDeclaration = {
  name: 'set_cells',
  description:
    'Escreve valores, cabeçalhos, fórmulas (iniciadas com =) e estilos em células da planilha ativa.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      cells: {
        type: Type.ARRAY,
        description: 'Lista de células a preencher ou atualizar.',
        items: {
          type: Type.OBJECT,
          properties: {
            cell: { type: Type.STRING, description: 'Endereço A1 da célula, ex: M1, M2, E16.' },
            value: {
              type: Type.STRING,
              description: 'Texto, número ou fórmula iniciada com = (use ; como separador).',
            },
            bold: { type: Type.BOOLEAN, description: 'Se true, aplica negrito.' },
            numberFormat: {
              type: Type.STRING,
              description: 'Formato: general, number, currency, percent, date ou text.',
            },
            backgroundColor: {
              type: Type.STRING,
              description: 'Cor de fundo hex opcional, ex: #E0F2FE para cabeçalho.',
            },
            textColor: {
              type: Type.STRING,
              description: 'Cor de texto hex opcional, ex: #0C4A6E.',
            },
          },
          required: ['cell', 'value'],
        },
      },
    },
    required: ['cells'],
  },
};

const createChartTool: FunctionDeclaration = {
  name: 'create_chart',
  description: 'Cria um gráfico flutuante interativo na planilha ativa a partir de intervalos A1.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      title: { type: Type.STRING, description: 'Título claro do gráfico.' },
      chartType: {
        type: Type.STRING,
        description: 'Tipo do gráfico: column, line, area ou pie.',
      },
      labelRange: {
        type: Type.STRING,
        description: 'Intervalo A1 dos rótulos/categorias, ex: B2:B15 ou A2:A7.',
      },
      dataRange: {
        type: Type.STRING,
        description: 'Intervalo A1 dos valores numéricos, ex: J2:J15 ou D2:D7.',
      },
    },
    required: ['title', 'chartType', 'labelRange', 'dataRange'],
  },
};

const addConditionalRuleTool: FunctionDeclaration = {
  name: 'add_conditional_rule',
  description: 'Aplica formatação condicional a um intervalo A1 para destacar valores.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      range: { type: Type.STRING, description: 'Intervalo A1 alvo, ex: M2:M15.' },
      ruleType: {
        type: Type.STRING,
        description: 'Condição: greaterThan, lessThan, equal, contains ou duplicate.',
      },
      value: { type: Type.STRING, description: 'Valor ou texto de comparação.' },
      preset: {
        type: Type.STRING,
        description: 'Cor de destaque: sky (azul), mint (verde), amber (amarelo), rose (vermelho).',
      },
    },
    required: ['range', 'ruleType', 'value', 'preset'],
  },
};

const sortColumnTool: FunctionDeclaration = {
  name: 'sort_column',
  description: 'Classifica as linhas da tabela ativa com base em uma coluna.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      column: { type: Type.STRING, description: 'Letra da coluna, ex: E ou J.' },
      direction: { type: Type.STRING, description: 'asc (crescente) ou desc (decrescente).' },
    },
    required: ['column', 'direction'],
  },
};

const createSheetTool: FunctionDeclaration = {
  name: 'create_sheet',
  description:
    'Cria uma nova aba/planilha com dados, fórmulas (inclusive referenciando outras abas) e gráfico opcional.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      name: { type: Type.STRING, description: 'Nome da nova aba.' },
      cells: {
        type: Type.ARRAY,
        items: {
          type: Type.OBJECT,
          properties: {
            cell: { type: Type.STRING },
            value: { type: Type.STRING },
            bold: { type: Type.BOOLEAN },
            numberFormat: { type: Type.STRING },
            backgroundColor: { type: Type.STRING },
            textColor: { type: Type.STRING },
          },
          required: ['cell', 'value'],
        },
      },
      chart: {
        type: Type.OBJECT,
        properties: {
          title: { type: Type.STRING },
          chartType: { type: Type.STRING },
          labelRange: { type: Type.STRING },
          dataRange: { type: Type.STRING },
        },
        required: ['title', 'chartType', 'labelRange', 'dataRange'],
      },
    },
    required: ['name', 'cells'],
  },
};

const selectRangeTool: FunctionDeclaration = {
  name: 'select_range',
  description: 'Seleciona e foca um intervalo A1 na planilha ativa para o usuário visualizar.',
  parameters: {
    type: Type.OBJECT,
    properties: {
      range: { type: Type.STRING, description: 'Intervalo A1, ex: M1:M16.' },
    },
    required: ['range'],
  },
};

const ALL_TOOLS = [
  {
    functionDeclarations: [
      setCellsTool,
      createChartTool,
      addConditionalRuleTool,
      sortColumnTool,
      createSheetTool,
      selectRangeTool,
    ],
  },
];

function getGeminiClient() {
  const apiKey = process.env.GEMINI_API_KEY;
  if (!apiKey) {
    throw new Error(
      'GEMINI_API_KEY não configurada no servidor. Verifique o painel Settings > Secrets.'
    );
  }
  return new GoogleGenAI({
    apiKey,
    httpOptions: {
      headers: {
        'User-Agent': 'aistudio-build',
      },
    },
  });
}

const LOTOFACIL_API_BASE = 'https://loteriascaixa-api.herokuapp.com/api/lotofacil';
const CAIXA_LOTOFACIL_API = 'https://servicebus2.caixa.gov.br/portaldeloterias/api/lotofacil';

interface NormalizedLotofacilContest {
  concurso: number;
  data: string;
  dezenas: number[];
  dezenasOrdemSorteio: number[];
  acumulou: boolean;
  ganhadores15: number;
  premio15: number;
  ganhadores14: number;
  premio14: number;
  valorArrecadado: number;
  valorEstimadoProximoConcurso: number;
  proximoConcurso: number | null;
  dataProximoConcurso: string | null;
  local: string;
}

async function fetchJsonWithTimeout<T>(url: string, timeoutMs = 15000): Promise<T> {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const resp = await fetch(url, {
      signal: controller.signal,
      headers: {
        Accept: 'application/json',
        'User-Agent': 'Mozilla/5.0 (compatible; AzulPlan/1.0)',
      },
      cache: 'no-store',
    });
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status} ao consultar ${url}`);
    }
    const text = await resp.text();
    if (text.trim().startsWith('<')) {
      throw new Error(`Resposta HTML inesperada de ${url}`);
    }
    return JSON.parse(text) as T;
  } finally {
    clearTimeout(timer);
  }
}

function normalizeLotofacilRaw(raw: Record<string, unknown>): NormalizedLotofacilContest | null {
  const concurso = Number(raw.concurso ?? raw.numero);
  if (!Number.isFinite(concurso) || concurso <= 0) return null;

  const data = String(raw.data ?? raw.dataApuracao ?? '').trim();
  const rawDezenas = Array.isArray(raw.dezenas)
    ? raw.dezenas
    : Array.isArray(raw.listaDezenas)
    ? raw.listaDezenas
    : [];
  const dezenas = rawDezenas
    .map((d) => Number(d))
    .filter((n) => Number.isFinite(n) && n >= 1 && n <= 25)
    .sort((a, b) => a - b);

  if (dezenas.length < 15) return null;

  const rawOrdem = Array.isArray(raw.dezenasOrdemSorteio)
    ? raw.dezenasOrdemSorteio
    : Array.isArray(raw.dezenasSorteadasOrdemSorteio)
    ? raw.dezenasSorteadasOrdemSorteio
    : rawDezenas;
  const dezenasOrdemSorteio = rawOrdem
    .map((d) => Number(d))
    .filter((n) => Number.isFinite(n) && n >= 1 && n <= 25);

  const premiacoes = Array.isArray(raw.premiacoes)
    ? (raw.premiacoes as Array<Record<string, unknown>>)
    : Array.isArray(raw.listaRateioPremio)
    ? (raw.listaRateioPremio as Array<Record<string, unknown>>)
    : [];

  const faixa15 = premiacoes.find(
    (p) => Number(p.faixa) === 1 || /15\s*acertos/i.test(String(p.descricao ?? p.descricaoFaixa ?? ''))
  );
  const faixa14 = premiacoes.find(
    (p) => Number(p.faixa) === 2 || /14\s*acertos/i.test(String(p.descricao ?? p.descricaoFaixa ?? ''))
  );

  const ganhadores15 = Number(faixa15?.ganhadores ?? faixa15?.numeroDeGanhadores ?? 0) || 0;
  const premio15 = Number(faixa15?.valorPremio ?? 0) || 0;
  const ganhadores14 = Number(faixa14?.ganhadores ?? faixa14?.numeroDeGanhadores ?? 0) || 0;
  const premio14 = Number(faixa14?.valorPremio ?? 0) || 0;

  return {
    concurso,
    data,
    dezenas: dezenas.slice(0, 15),
    dezenasOrdemSorteio: dezenasOrdemSorteio.slice(0, 15),
    acumulou: Boolean(raw.acumulou ?? raw.acumulado),
    ganhadores15,
    premio15,
    ganhadores14,
    premio14,
    valorArrecadado: Number(raw.valorArrecadado ?? 0) || 0,
    valorEstimadoProximoConcurso: Number(raw.valorEstimadoProximoConcurso ?? 0) || 0,
    proximoConcurso: raw.proximoConcurso != null ? Number(raw.proximoConcurso) || null : null,
    dataProximoConcurso: raw.dataProximoConcurso ? String(raw.dataProximoConcurso) : null,
    local: String(raw.local ?? raw.localSorteio ?? '').trim(),
  };
}

async function fetchLatestLotofacil(): Promise<NormalizedLotofacilContest> {
  let raw: Record<string, unknown> | null = null;
  try {
    raw = await fetchJsonWithTimeout<Record<string, unknown>>(`${LOTOFACIL_API_BASE}/latest`, 12000);
  } catch {
    raw = await fetchJsonWithTimeout<Record<string, unknown>>(CAIXA_LOTOFACIL_API, 12000);
  }
  const normalized = raw ? normalizeLotofacilRaw(raw) : null;
  if (!normalized) {
    throw new Error('Não foi possível interpretar o último resultado da Lotofácil.');
  }
  return normalized;
}

async function createServer() {
  const app = express();
  app.use(express.json({ limit: '25mb', type: ['application/json', 'text/plain'] }));

  const dataDir = path.resolve(__dirname, '.data');
  const workbookFile = path.join(dataDir, 'workbook.json');

  app.get('/api/workbook', async (_req, res) => {
    try {
      const raw = await fs.readFile(workbookFile, 'utf-8');
      const parsed = JSON.parse(raw) as { workbook?: unknown; updatedAt?: number };
      if (!parsed || !parsed.workbook) {
        res.json({ workbook: null, updatedAt: 0 });
        return;
      }
      res.json({
        workbook: parsed.workbook,
        updatedAt: typeof parsed.updatedAt === 'number' ? parsed.updatedAt : 0,
      });
    } catch (err: unknown) {
      const code = (err as NodeJS.ErrnoException)?.code;
      if (code === 'ENOENT') {
        res.json({ workbook: null, updatedAt: 0 });
        return;
      }
      console.error('Read workbook error:', err);
      res.status(500).json({ error: 'Falha ao ler planilha salva no servidor.' });
    }
  });

  app.post('/api/workbook', async (req, res) => {
    try {
      const body = req.body as { workbook?: { sheets?: unknown[] }; updatedAt?: number };
      if (!body?.workbook || !Array.isArray(body.workbook.sheets) || body.workbook.sheets.length === 0) {
        res.status(400).json({ error: 'Estrutura de planilha inválida para gravação.' });
        return;
      }
      const updatedAt = typeof body.updatedAt === 'number' ? body.updatedAt : Date.now();
      await fs.mkdir(dataDir, { recursive: true });
      const tmpFile = `${workbookFile}.tmp`;
      await fs.writeFile(
        tmpFile,
        JSON.stringify({ workbook: body.workbook, updatedAt }),
        'utf-8'
      );
      await fs.rename(tmpFile, workbookFile);
      res.json({ ok: true, updatedAt });
    } catch (err: unknown) {
      console.error('Save workbook error:', err);
      res.status(500).json({ error: 'Falha ao gravar planilha no servidor.' });
    }
  });

  app.post('/api/ai-agent', async (req, res) => {
    try {
      const { message, history = [], sheetContext } = req.body as {
        message: string;
        history?: AgentHistoryItem[];
        sheetContext: SheetContextPayload;
      };

      if (!message || typeof message !== 'string') {
        res.status(400).json({ error: 'Mensagem inválida.' });
        return;
      }

      const ai = getGeminiClient();

      const systemInstruction = `Você é o Agente Gemini especialista em planilhas e controle de estoque do AzulPlan (compatível com Excel PT-BR).
Você interage com o usuário, analisa dados reais da planilha e EXECUTA ações reais chamando suas ferramentas (set_cells, create_chart, add_conditional_rule, sort_column, create_sheet, select_range).

REGRAS CRÍTICAS:
1. NUNCA diga que criou fórmulas, colunas, gráficos ou formatações sem realmente chamar a ferramenta correspondente! Se o usuário pediu gráfico, CHAME create_chart. Se pediu fórmula/coluna, CHAME set_cells.
2. Sempre que chamar ferramentas, escreva também um texto de resposta claro para o usuário na mesma resposta explicando o que foi analisado e feito.
3. Fórmulas do AzulPlan:
   - Sempre comece com '='.
   - Use funções em Português: SOMA, MÉDIA, CONT.NÚM, CONT.VALORES, CONT.SE, SOMASE, SOMASES, MÁXIMO, MÍNIMO, SE, SEERRO, E, OU, PROCV, PROCX, ÍNDICE, CORRESP, ARRED, CONCAT, HOJE.
   - Separe argumentos com ponto e vírgula ';'. Ex: =SE(E2<=G2;G2*2-E2;0) ou =SOMASE(C2:C15;A2;J2:J15).
   - Para números decimais literais dentro de fórmulas, use ponto '.'. Ex: 1.15.
   - Para referenciar outra aba com espaço no nome, use aspas simples: 'Estoque Atual'!A2:D15.
4. Ao criar uma nova coluna calculada (ex: coluna M):
   - Coloque o cabeçalho na linha 1 (M1) com bold: true, backgroundColor: "#E0F2FE", textColor: "#0C4A6E".
   - Preencha todas as linhas de dados (M2..M15, etc.) com a fórmula correspondente e adicione o total na linha de totais se existir.
5. Para perguntas apenas analíticas, responda diretamente com os números reais calculados a partir dos dados da tabela, de forma clara, objetiva e amigável em português.`;

      const contextBlock = `Arquivo: ${sheetContext.workbookTitle}
Aba ativa: "${sheetContext.activeSheetName}" | Célula ativa: ${sheetContext.activeCell} | Seleção atual: ${sheetContext.selection}

DADOS DA ABA ATIVA (${sheetContext.activeSheetName}):
${sheetContext.tableMarkdown || '(Planilha vazia)'}

${sheetContext.otherSheetsSummary ? `OUTRAS ABAS DO ARQUIVO:\n${sheetContext.otherSheetsSummary}` : ''}`;

      const contents: Content[] = [];
      for (const h of history.slice(-8)) {
        contents.push({
          role: h.role === 'user' ? 'user' : 'model',
          parts: [{ text: h.text }],
        });
      }
      contents.push({
        role: 'user',
        parts: [{ text: `${contextBlock}\n\nSolicitação do usuário:\n${message}` }],
      });

      const collected: CollectedActions = { setCells: [] };
      let finalReply = '';
      const executedDescriptions: string[] = [];

      // Single fast turn (only does a 2nd turn if Gemini emitted function calls with zero text)
      for (let round = 0; round < 2; round++) {
        const response = await ai.models.generateContent({
          model: 'gemini-4-hydrogen',
          contents,
          config: {
            systemInstruction,
            tools: ALL_TOOLS,
            thinkingConfig: { thinkingLevel: ThinkingLevel.LOW },
          },
        });

        const calls = response.functionCalls;
        const candidateContent = response.candidates?.[0]?.content;
        const textOut = (response.text || '').trim();
        if (textOut) {
          finalReply = textOut;
        }

        if (!calls || calls.length === 0) {
          break;
        }

        if (candidateContent) {
          contents.push(candidateContent);
        }

        const fnResponseParts = [];
        for (const call of calls) {
          const args = (call.args || {}) as Record<string, unknown>;
          let execResult = 'OK';

          if (call.name === 'set_cells' && Array.isArray(args.cells)) {
            const list = args.cells as CollectedActions['setCells'];
            collected.setCells.push(...list);
            execResult = `${list.length} célula(s) atualizada(s) na planilha.`;
          } else if (call.name === 'create_chart') {
            collected.createChart = {
              title: String(args.title || 'Gráfico'),
              chartType: String(args.chartType || 'column'),
              labelRange: String(args.labelRange || ''),
              dataRange: String(args.dataRange || ''),
            };
            execResult = `Gráfico "${collected.createChart.title}" criado (${collected.createChart.labelRange} vs ${collected.createChart.dataRange}).`;
          } else if (call.name === 'add_conditional_rule') {
            collected.addConditionalRule = {
              range: String(args.range || ''),
              ruleType: String(args.ruleType || 'greaterThan'),
              value: String(args.value || ''),
              preset: String(args.preset || 'sky'),
            };
            execResult = `Formatação condicional aplicada em ${collected.addConditionalRule.range}.`;
          } else if (call.name === 'sort_column') {
            collected.sortColumn = {
              column: String(args.column || 'A'),
              direction: args.direction === 'desc' ? 'desc' : 'asc',
            };
            execResult = `Coluna ${collected.sortColumn.column} classificada (${collected.sortColumn.direction}).`;
          } else if (call.name === 'create_sheet') {
            collected.createSheet = {
              name: String(args.name || 'Resumo IA'),
              cells: Array.isArray(args.cells) ? (args.cells as CollectedActions['setCells']) : [],
              chart: args.chart as NonNullable<CollectedActions['createSheet']>['chart'],
            };
            execResult = `Nova aba "${collected.createSheet.name}" criada com ${collected.createSheet.cells.length} células.`;
          } else if (call.name === 'select_range') {
            collected.selectRange = String(args.range || '');
            execResult = `Intervalo ${collected.selectRange} selecionado.`;
          }

          executedDescriptions.push(execResult);
          fnResponseParts.push({
            functionResponse: {
              id: call.id,
              name: call.name,
              response: { result: execResult },
            },
          });
        }

        // If Gemini already gave a natural text explanation alongside the tool calls, return immediately!
        if (finalReply) {
          break;
        }

        contents.push({
          role: 'user',
          parts: fnResponseParts,
        });
      }

      if (!finalReply) {
        finalReply =
          executedDescriptions.length > 0
            ? `Pronto! Executei na sua planilha:\n${executedDescriptions.map((d) => `• ${d}`).join('\n')}`
            : 'Pronto! As alterações solicitadas foram aplicadas na sua planilha.';
      }

      res.json({
        reply: finalReply,
        setCells: collected.setCells.length > 0 ? collected.setCells : undefined,
        createChart: collected.createChart,
        addConditionalRule: collected.addConditionalRule,
        sortColumn: collected.sortColumn,
        createSheet: collected.createSheet,
        selectRange: collected.selectRange,
      });
    } catch (err: unknown) {
      const msg = err instanceof Error ? err.message : 'Erro ao consultar o Agente Gemini.';
      console.error('AI Agent Error:', err);
      res.status(500).json({ error: msg });
    }
  });

  app.get('/api/lotofacil/latest', async (_req, res) => {
    try {
      const latest = await fetchLatestLotofacil();
      res.json({ contest: latest });
    } catch (err: unknown) {
      const msg =
        err instanceof Error
          ? err.message
          : 'Não foi possível consultar o último concurso da Lotofácil na nuvem.';
      console.error('Lotofacil Latest Error:', err);
      res.status(502).json({ error: msg });
    }
  });

  app.get('/api/lotofacil', async (req, res) => {
    try {
      const rawCount = parseInt(String(req.query.count ?? '20'), 10);
      if (!Number.isFinite(rawCount) || rawCount < 1 || rawCount > 5000) {
        res.status(400).json({ error: 'Informe uma quantidade válida de concursos (entre 1 e 5000).' });
        return;
      }
      const count = rawCount;
      const latest = await fetchLatestLotofacil();

      let contests: NormalizedLotofacilContest[] = [latest];

      if (count > 1 && count <= 15) {
        const targetNums: number[] = [];
        for (let i = 1; i < count; i++) {
          const num = latest.concurso - i;
          if (num >= 1) targetNums.push(num);
        }
        const results = await Promise.all(
          targetNums.map(async (num) => {
            try {
              const raw = await fetchJsonWithTimeout<Record<string, unknown>>(
                `${LOTOFACIL_API_BASE}/${num}`,
                12000
              );
              return normalizeLotofacilRaw(raw);
            } catch {
              try {
                const rawCaixa = await fetchJsonWithTimeout<Record<string, unknown>>(
                  `${CAIXA_LOTOFACIL_API}/${num}`,
                  12000
                );
                return normalizeLotofacilRaw(rawCaixa);
              } catch {
                return null;
              }
            }
          })
        );
        for (const item of results) {
          if (item) contests.push(item);
        }
      } else if (count > 15) {
        const allRaw = await fetchJsonWithTimeout<Array<Record<string, unknown>>>(
          LOTOFACIL_API_BASE,
          25000
        );
        const byConcurso = new Map<number, NormalizedLotofacilContest>();
        byConcurso.set(latest.concurso, latest);
        if (Array.isArray(allRaw)) {
          for (const item of allRaw) {
            const norm = normalizeLotofacilRaw(item);
            if (norm && !byConcurso.has(norm.concurso)) {
              byConcurso.set(norm.concurso, norm);
            }
          }
        }
        contests = Array.from(byConcurso.values());
      }

      // Deduplicate and sort descending from the latest contest backwards
      const uniqueMap = new Map<number, NormalizedLotofacilContest>();
      for (const c of contests) {
        uniqueMap.set(c.concurso, c);
      }
      const sorted = Array.from(uniqueMap.values())
        .sort((a, b) => b.concurso - a.concurso)
        .slice(0, count);

      res.json({
        latestConcurso: sorted[0]?.concurso ?? latest.concurso,
        latestData: sorted[0]?.data ?? latest.data,
        totalImported: sorted.length,
        contests: sorted,
      });
    } catch (err: unknown) {
      const msg =
        err instanceof Error
          ? err.message
          : 'Erro ao importar resultados reais da Lotofácil da nuvem.';
      console.error('Lotofacil Import Error:', err);
      res.status(502).json({ error: msg });
    }
  });

  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`AzulPlan server listening on http://0.0.0.0:${PORT}`);
  });
}

createServer();
