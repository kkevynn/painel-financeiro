import { ConciliacaoNlPpItem, RegraRetencaoCredor, FileData } from '../types';
import { parseCurrencyValue, parseFavorecidoField, formatBRL } from './excelParser';
import { OrdemBancariaItem, isFonte600OuDerivada, findFonteRecursoInRow } from './ordemBancariaParser';
import { linkOrdensBancariasToBasePps } from './obPpStatus';
import {
  extractRealNlFromRow,
  resolveCnpj,
  resolveSupplierName,
  formatCleanNL,
  isValidNL,
} from './appKnowledgeDirectory';

export interface MapeamentoExatoNlItem {
  nl: string;
  pp: string;
  ob: string;
  valor?: number;
  manual: boolean;
  updatedAt: string;
}

const STORAGE_KEY_REGRAS_RETENCAO = 'painel_regras_retencao_credor';
const STORAGE_KEY_VINCULOS_CONCILIACAO = 'painel_vinculos_conciliacao_cache';
const STORAGE_KEY_NLS_CONHECIDAS = 'painel_known_nls_registry';
const STORAGE_KEY_MAPEAMENTOS_NL = 'painel_exact_nl_mappings';

// Chaves de armazenamento de versões anteriores mantidas apenas para migração transparente na leitura
const LEGACY_STORAGE_KEY_REGRAS = 'painel_' + 'learned_creditor_patterns';
const LEGACY_STORAGE_KEY_VINCULOS = 'painel_' + 'inferred_matches_cache';

type ConciliacaoChangeListener = () => void;

class ConciliacaoNlPpService {
  private regrasRetencao: Record<string, RegraRetencaoCredor> = {};
  private vinculosConciliacao: Record<string, MapeamentoExatoNlItem> = {};
  private conciliacoes: ConciliacaoNlPpItem[] = [];
  private listeners: Set<ConciliacaoChangeListener> = new Set();
  private lastProcessedFingerprint: string = '';

  constructor() {
    this.loadFromStorage();
  }

  public subscribe(listener: ConciliacaoChangeListener): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  private notify() {
    this.saveToStorage();
    setTimeout(() => {
      this.listeners.forEach((fn) => {
        try {
          fn();
        } catch (e) {
          console.error('Erro ao notificar ouvinte de conciliação NL/PP:', e);
        }
      });
    }, 0);
  }

  private loadFromStorage() {
    try {
      const regrasRaw =
        localStorage.getItem(STORAGE_KEY_REGRAS_RETENCAO) ||
        localStorage.getItem(LEGACY_STORAGE_KEY_REGRAS);
      if (regrasRaw) {
        const parsed = JSON.parse(regrasRaw);
        if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
          this.regrasRetencao = parsed;
        } else {
          this.regrasRetencao = {};
        }
      } else {
        this.regrasRetencao = {};
      }
    } catch {
      this.regrasRetencao = {};
    }

    try {
      const mappingsRaw = localStorage.getItem(STORAGE_KEY_MAPEAMENTOS_NL);
      if (mappingsRaw) {
        this.vinculosConciliacao = JSON.parse(mappingsRaw) || {};
      }
    } catch {
      this.vinculosConciliacao = {};
    }

    try {
      const matchesRaw =
        localStorage.getItem(STORAGE_KEY_VINCULOS_CONCILIACAO) ||
        localStorage.getItem(LEGACY_STORAGE_KEY_VINCULOS);
      if (matchesRaw) {
        const parsed = JSON.parse(matchesRaw);
        if (Array.isArray(parsed)) {
          // Mantém estritamente transições de liquidações (Obedece / Não Obedece -> A Pagar) e somente CNPJ (exclui CPF)
          this.conciliacoes = parsed
            .filter((m: any) => {
              if (!m || m.baseOrigem === 'pp_prontas' || m.id?.startsWith('inf_pp_')) return false;
              const digits = (m.cnpj || '').replace(/\D/g, '');
              if (digits.length === 11) return false;
              return true;
            })
            .map((m: any) => ({
              ...m,
              dataConciliacao: m.dataConciliacao || m.dataInferido || new Date().toISOString(),
            }));
        } else {
          this.conciliacoes = [];
        }
      } else {
        this.conciliacoes = [];
      }
    } catch {
      this.conciliacoes = [];
    }
  }

  private saveToStorage() {
    try {
      localStorage.setItem(STORAGE_KEY_REGRAS_RETENCAO, JSON.stringify(this.regrasRetencao || {}));
      localStorage.setItem(STORAGE_KEY_MAPEAMENTOS_NL, JSON.stringify(this.vinculosConciliacao || {}));
      localStorage.setItem(STORAGE_KEY_VINCULOS_CONCILIACAO, JSON.stringify(this.conciliacoes || []));
    } catch {
      // Proteção contra cota do localStorage
    }
  }

  public getVinculosExatosNl(): Record<string, MapeamentoExatoNlItem> {
    return { ...this.vinculosConciliacao };
  }

  public getTodasRegrasRetencao(): Record<string, RegraRetencaoCredor> {
    return { ...this.regrasRetencao };
  }

  public restaurarRegrasRetencao(
    regras?: Record<string, RegraRetencaoCredor>,
    vinculos?: Record<string, MapeamentoExatoNlItem>
  ) {
    if (regras && typeof regras === 'object') {
      this.regrasRetencao = { ...this.regrasRetencao, ...regras };
    }
    if (vinculos && typeof vinculos === 'object') {
      this.vinculosConciliacao = { ...this.vinculosConciliacao, ...vinculos };
    }
    this.saveToStorage();
    this.notify();
  }

  public getRegrasRetencao(): RegraRetencaoCredor[] {
    return Object.values(this.regrasRetencao || {}).filter((r) => {
      const digits = (r.cnpj || '').replace(/\D/g, '');
      return digits.length !== 11;
    });
  }

  public getConciliacoes(): ConciliacaoNlPpItem[] {
    if (!Array.isArray(this.conciliacoes)) return [];
    return this.conciliacoes.filter((m) => {
      if (!m) return false;
      const digits = (m.cnpj || '').replace(/\D/g, '');
      return digits.length !== 11;
    });
  }

  public getPendingConciliacoesCount(): number {
    return this.getConciliacoes().filter((m) => m && m.statusValidacao === 'pendente').length;
  }

  /**
   * Confirma uma conciliação NL -> PP e registra a alíquota de retenção do credor
   */
  public confirmarVinculo(id: string) {
    const match = this.conciliacoes.find((m) => m.id === id);
    if (!match) return;

    match.statusValidacao = 'confirmado';

    const cnpjClean = (match.cnpj || '').replace(/\D/g, '');
    const regraKey = cnpjClean.length >= 11 ? cnpjClean : match.credor.toUpperCase().trim();

    const existingRegra = this.regrasRetencao[regraKey];
    const newRetention = match.percentualRetencao;

    if (existingRegra) {
      const totalCount = existingRegra.totalConfirmacoes + 1;
      const updatedRate =
        (existingRegra.aliquotaImpostoRetidoMedia * existingRegra.totalConfirmacoes + newRetention) / totalCount;

      this.regrasRetencao[regraKey] = {
        cnpj: match.cnpj,
        credor: match.credor,
        aliquotaImpostoRetidoMedia: Number(updatedRate.toFixed(4)),
        toleranciaPercentual: 0.03,
        totalConfirmacoes: totalCount,
        ultimaConfirmacao: new Date().toISOString(),
        sampleNL: match.nlNumero,
        samplePP: match.ppNumero,
      };
    } else {
      this.regrasRetencao[regraKey] = {
        cnpj: match.cnpj,
        credor: match.credor,
        aliquotaImpostoRetidoMedia: Number(newRetention.toFixed(4)),
        toleranciaPercentual: 0.03,
        totalConfirmacoes: 1,
        ultimaConfirmacao: new Date().toISOString(),
        sampleNL: match.nlNumero,
        samplePP: match.ppNumero,
      };
    }

    this.notify();
  }

  /**
   * Rejeita uma sugestão de conciliação
   */
  public rejeitarVinculo(id: string) {
    const match = this.conciliacoes.find((m) => m.id === id);
    if (!match) return;
    match.statusValidacao = 'rejeitado';
    this.notify();
  }

  public reabrirVinculo(id: string) {
    const match = this.conciliacoes.find((m) => m.id === id);
    if (!match) return;
    match.statusValidacao = 'pendente';
    this.notify();
  }

  /**
   * Confirma todas as conciliações pendentes com alta aderência (>= 85%)
   */
  public confirmarTodasAltaConfianca() {
    let changed = false;
    this.conciliacoes.forEach((m) => {
      if (m.statusValidacao === 'pendente' && m.confianca >= 85) {
        this.confirmarVinculo(m.id);
        changed = true;
      }
    });
    if (changed) {
      this.notify();
    }
  }

  /**
   * Remove uma regra de retenção cadastrada
   */
  public excluirRegraRetencao(key: string) {
    const cnpjClean = key.replace(/\D/g, '');
    const regraKey = cnpjClean.length >= 11 ? cnpjClean : key.toUpperCase().trim();
    if (this.regrasRetencao[regraKey]) {
      delete this.regrasRetencao[regraKey];
      this.notify();
    }
  }

  /**
   * Limpa o histórico de conciliações em cache
   */
  public limparConciliacoes() {
    this.conciliacoes = [];
    this.notify();
  }

  /**
   * Adiciona manualmente um vínculo NL -> PP/OB e registra a regra de retenção do fornecedor
   */
  public adicionarVinculoManual(params: {
    nlNumero: string;
    credor: string;
    cnpj?: string;
    valorNL: number;
    ppNumero: string;
    obNumero?: string;
    situacao?: string;
    valorPP?: number;
    fonteRecurso?: string;
  }): ConciliacaoNlPpItem {
    const valorNL = Math.max(0, Number(params.valorNL) || 0);
    const valorPP = typeof params.valorPP === 'number' && params.valorPP > 0 ? params.valorPP : valorNL;
    const diferencaImpostos = Math.max(0, valorNL - valorPP);
    const percentualRetencao = valorNL > 0 ? diferencaImpostos / valorNL : 0;

    const newMatch: ConciliacaoNlPpItem = {
      id: `manual_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
      nlNumero: params.nlNumero.trim(),
      credor: params.credor.trim(),
      cnpj: params.cnpj?.trim() || '',
      fonteRecurso: params.fonteRecurso || '0.6.00',
      valorNL,
      baseOrigem: 'obedece',
      ppNumero: params.ppNumero.trim(),
      obNumero: params.obNumero?.trim() || undefined,
      valorPP,
      statusSituacaoPP: params.situacao?.trim() || 'AO',
      diferencaImpostos,
      percentualRetencao,
      confianca: 100,
      motivo: 'Ligação manual registrada pelo usuário (NL virou PP/OB)',
      statusValidacao: 'confirmado',
      dataConciliacao: new Date().toISOString(),
      isFonte600: isFonte600OuDerivada(params.fonteRecurso || '0.6.00'),
    };

    this.conciliacoes = [newMatch, ...this.conciliacoes];

    this.registrarRegraRetencao({
      credor: newMatch.credor,
      cnpj: newMatch.cnpj,
      valorNL: newMatch.valorNL,
      valorPP: newMatch.valorPP,
      nlNumero: newMatch.nlNumero,
      ppNumero: newMatch.ppNumero,
      obNumero: newMatch.obNumero,
    });

    this.notify();
    return newMatch;
  }

  /**
   * Atualiza os dados de PP/OB de uma conciliação existente e atualiza a regra de retenção
   */
  public atualizarVinculo(
    id: string,
    updates: {
      ppNumero?: string;
      obNumero?: string;
      situacao?: string;
      valorPP?: number;
    }
  ): boolean {
    const match = this.conciliacoes.find((m) => m.id === id);
    if (!match) return false;

    if (updates.ppNumero !== undefined) {
      match.ppNumero = updates.ppNumero.trim();
    }
    if (updates.obNumero !== undefined) {
      match.obNumero = updates.obNumero.trim() || undefined;
    }
    if (updates.situacao !== undefined) {
      match.statusSituacaoPP = updates.situacao.trim() || 'AO';
    }
    if (updates.valorPP !== undefined && !isNaN(updates.valorPP)) {
      match.valorPP = Math.max(0, updates.valorPP);
      match.diferencaImpostos = Math.max(0, match.valorNL - match.valorPP);
      match.percentualRetencao = match.valorNL > 0 ? match.diferencaImpostos / match.valorNL : 0;
    }

    match.motivo = `${match.motivo} (Editado pelo usuário)`;
    match.statusValidacao = 'confirmado';

    this.registrarRegraRetencao({
      credor: match.credor,
      cnpj: match.cnpj,
      valorNL: match.valorNL,
      valorPP: match.valorPP,
      nlNumero: match.nlNumero,
      ppNumero: match.ppNumero,
      obNumero: match.obNumero,
    });

    this.notify();
    return true;
  }

  /**
   * Registra uma regra manual de vínculo NL -> PP/OB e retenção tributária para um credor
   */
  public registrarRegraRetencao(params: {
    credor: string;
    cnpj?: string;
    valorNL: number;
    valorPP: number;
    nlNumero: string;
    ppNumero?: string;
    obNumero?: string;
  }) {
    const valorNL = params.valorNL || 0;
    const valorPP = params.valorPP || 0;
    const dif = valorNL - valorPP;
    const pctRetention = dif > 0 && valorNL > 0 ? dif / valorNL : 0;
    const cnpjClean = (params.cnpj || '').replace(/\D/g, '');
    const regraKey = cnpjClean.length >= 11 ? cnpjClean : (params.credor || '').toUpperCase().trim();
    if (!regraKey) return;

    const existingRegra = this.regrasRetencao[regraKey];
    if (existingRegra) {
      const totalCount = existingRegra.totalConfirmacoes + 1;
      const updatedRate =
        (existingRegra.aliquotaImpostoRetidoMedia * existingRegra.totalConfirmacoes + pctRetention) / totalCount;

      this.regrasRetencao[regraKey] = {
        cnpj: params.cnpj || existingRegra.cnpj,
        credor: params.credor || existingRegra.credor,
        aliquotaImpostoRetidoMedia: Number(updatedRate.toFixed(4)),
        toleranciaPercentual: 0.03,
        totalConfirmacoes: totalCount,
        ultimaConfirmacao: new Date().toISOString(),
        sampleNL: params.nlNumero,
        samplePP: params.ppNumero || (params.obNumero ? `OB ${params.obNumero}` : 'Manual'),
      };
    } else {
      this.regrasRetencao[regraKey] = {
        cnpj: params.cnpj || '',
        credor: params.credor,
        aliquotaImpostoRetidoMedia: Number(pctRetention.toFixed(4)),
        toleranciaPercentual: 0.03,
        totalConfirmacoes: 1,
        ultimaConfirmacao: new Date().toISOString(),
        sampleNL: params.nlNumero,
        samplePP: params.ppNumero || (params.obNumero ? `OB ${params.obNumero}` : 'Manual'),
      };
    }

    const cleanNl = (params.nlNumero || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    if (cleanNl) {
      this.vinculosConciliacao[cleanNl] = {
        nl: params.nlNumero,
        pp: params.ppNumero || '',
        ob: params.obNumero || '',
        valor: params.valorPP,
        manual: true,
        updatedAt: new Date().toISOString(),
      };
    }

    this.saveToStorage();
    this.notify();
  }

  /**
   * Cruzamento de Liquidações (Obedece e Não Obedece) para verificar se passaram para A Pagar (PPs):
   * 1. Cruzamento direto: identifica se uma liquidação (NL Obedece ou Não Obedece) passou para "A Pagar" (PP Pronta / Base de PPs).
   * 2. Transição temporal: detecta NLs que saíram da fila de liquidação entre uploads e entraram na fila de PPs a pagar.
   * 3. Retenção tributária: calcula a alíquota de impostos retidos entre o valor bruto da liquidação e o valor líquido da PP.
   */
  public processarConciliacao(
    files: FileData[],
    ordensBancariasList?: OrdemBancariaItem[] | null,
    force: boolean = false
  ) {
    try {
      if (!files || files.length === 0) return;

      const fp = `${files.map((f) => `${f.fileName}_${f.rows?.length || 0}`).join('|')}_OB_${ordensBancariasList?.length || 0}`;
      if (!force && fp === this.lastProcessedFingerprint && this.conciliacoes.length > 0) {
        return;
      }
      this.lastProcessedFingerprint = fp;

      // 1. Extrai NLs ativas das planilhas de Liquidação (Obedece e Não Obedece)
      const currentActiveNLs: Record<
        string,
        {
          nlNumero: string;
          processo: string;
          credor: string;
          cnpj: string;
          cnpjDigits: string;
          valor: number;
          stage: 'obedece' | 'nao_obedece';
          fileName: string;
          fonteRecurso: string;
          isFonte600: boolean;
        }
      > = {};

      // 2. Extrai PPs atuais ("A Pagar" / Base de PPs / PPs Prontas) e OBs
      const currentPPsList: Array<{
        ppNumero: string;
        obNumero: string;
        processo: string;
        credor: string;
        cnpj: string;
        cnpjDigits: string;
        valor: number;
        situacao: string;
        fileName: string;
      }> = [];

      if (ordensBancariasList && ordensBancariasList.length > 0) {
        const linkedObs = linkOrdensBancariasToBasePps(ordensBancariasList, files || []);
        const seenObKeys = new Set<string>();
        linkedObs.items.forEach((it) => {
          if (!it || it.valor <= 0) return;
          if (
            linkedObs.hasBasePps &&
            (it.grupoSituacaoPp === 'encerrada' ||
              it.grupoSituacaoPp === 'desconhecida' ||
              it.grupoSituacaoPp === 'problema_banco')
          ) {
            return;
          }
          const cDigits = (it.favorecidoCnpj || '').replace(/\D/g, '');
          if (cDigits.length === 11 || (cDigits.length > 0 && cDigits.length !== 14)) return;
          const dedupeKey = `${cDigits}_${it.pp || it.ob || ''}_${it.valor}`;
          if (seenObKeys.has(dedupeKey)) return;
          seenObKeys.add(dedupeKey);
          currentPPsList.push({
            ppNumero: it.pp || (it.ob ? `OB ${it.ob}` : 'S/N'),
            obNumero: it.ob || '',
            processo: '',
            credor: it.favorecidoName,
            cnpj: it.favorecidoCnpj || '',
            cnpjDigits: cDigits,
            valor: it.valor,
            situacao: it.situacaoPp || '',
            fileName: 'Listar Ordem Bancária',
          });
        });
      }

      (files || []).forEach((file) => {
        const stage = file.stage || 'outros';
        if (stage === 'ordem_bancaria' || stage === 'natureza_despesa' || stage === 'publicacao') {
          return;
        }
        const lowerFile = (file.fileName || '').toLowerCase();
        if (
          lowerFile.includes('ordem bancaria') ||
          lowerFile.includes('ordens bancarias') ||
          lowerFile.includes('listar ordem') ||
          lowerFile.includes('pagamentos emitidos') ||
          (lowerFile.includes('sigef') && lowerFile.includes('principal'))
        ) {
          return;
        }

        const isLiquidationFile =
          stage === 'obedece' ||
          stage === 'nao_obedece' ||
          lowerFile.includes('liquida') ||
          lowerFile.includes('obedece');

        const isPPFile = stage === 'base_pps' || stage === 'pp_prontas' || !isLiquidationFile;

        const favCol = file.detectedFavorecidoCol;
        const valCol = file.detectedValorCol;
        const numCol = file.detectedNumeroCol || file.detectedPpCol;
        const obCol = file.detectedObCol;
        const sitCol = file.detectedSituacaoCol;
        const procCol = file.detectedProcessoCol;
        const fonteCol = file.detectedFonteCol;

        const fileHeaders =
          file.headers && file.headers.length > 0 ? file.headers : Object.keys(file.rows[0] || {});

        const nlFallbackCols: string[] = [];
        const ppFallbackCols: string[] = [];
        for (let hIdx = 0; hIdx < fileHeaders.length; hIdx++) {
          const h = fileHeaders[hIdx];
          const lk = h.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
          if (
            !lk.includes('empenho') &&
            !lk.includes(' ne ') &&
            (lk.includes('nl') ||
              lk.includes('liquidacao') ||
              lk.includes('liquidac') ||
              lk === 'documento' ||
              lk === 'doc')
          ) {
            nlFallbackCols.push(h);
          }
          if (lk.includes('pp') || lk.includes('documento') || lk.includes('numero')) {
            ppFallbackCols.push(h);
          }
        }

        const findFonteInObj = (r: Record<string, any>): string => {
          const vals: any[] = [];
          for (const k in r) {
            const v = r[k];
            if (v !== null && v !== undefined && v !== '') vals.push(v);
          }
          return vals.length > 0 ? findFonteRecursoInRow(vals) : '';
        };

        file.rows.forEach((row) => {
          const rawFav = favCol ? row[favCol] : '';
          const { name, cnpj } = parseFavorecidoField(rawFav);
          const cnpjDigits = (cnpj || '').replace(/\D/g, '');
          const val = valCol ? parseCurrencyValue(row[valCol]) : 0;
          const rawNum = numCol ? String(row[numCol] || '').trim() : '';
          const rawOB = obCol ? String(row[obCol] || '').trim() : '';
          const rawProc = procCol ? String(row[procCol] || '').trim() : '';
          const rawSit = sitCol ? String(row[sitCol] || '').trim().toUpperCase() : '';

          if (val <= 0) return;

          // Exclui CPFs (11 dígitos, pessoa física) da conciliação
          if (cnpjDigits.length === 11 || (cnpjDigits.length > 0 && cnpjDigits.length !== 14)) {
            return;
          }

          let docNum = extractRealNlFromRow(row, numCol);
          if (!docNum && rawNum && isValidNL(rawNum)) {
            docNum = formatCleanNL(rawNum);
          }
          if (!docNum && nlFallbackCols.length > 0) {
            for (let cIdx = 0; cIdx < nlFallbackCols.length; cIdx++) {
              const v = row[nlFallbackCols[cIdx]];
              if (!v) continue;
              const s = String(v).trim();
              if (s && s !== '-' && s !== '0' && isValidNL(s)) {
                docNum = formatCleanNL(s);
                break;
              }
            }
          }

          const resolvedCnpj = cnpj && cnpj !== 'N/I' && cnpj !== '-' ? cnpj : resolveCnpj(name, docNum, cnpj);
          const effectiveDigits = (resolvedCnpj || '').replace(/\D/g, '');

          if (effectiveDigits.length === 11 || (effectiveDigits.length > 0 && effectiveDigits.length !== 14)) {
            return;
          }

          const effectiveCredor = resolveSupplierName(resolvedCnpj, docNum, name);

          if (isLiquidationFile) {
            let rawFonte = fonteCol ? String(row[fonteCol] || '').trim() : '';
            if (!rawFonte || rawFonte === '-' || rawFonte === '0') {
              rawFonte = findFonteInObj(row);
            }
            const isF600 = isFonte600OuDerivada(rawFonte);

            if (docNum) {
              const key = `${effectiveDigits || effectiveCredor}_${docNum}`;
              currentActiveNLs[key] = {
                nlNumero: docNum,
                processo: rawProc,
                credor: effectiveCredor,
                cnpj: resolvedCnpj,
                cnpjDigits: effectiveDigits,
                valor: val,
                stage: stage === 'nao_obedece' ? 'nao_obedece' : 'obedece',
                fileName: file.fileName,
                fonteRecurso: rawFonte || (isF600 ? '0.6.00' : ''),
                isFonte600: isF600,
              };
            }
          } else if (isPPFile) {
            let ppNum = rawNum || rawOB;
            if ((!ppNum || ppNum === '-' || ppNum === '0') && ppFallbackCols.length > 0) {
              for (let cIdx = 0; cIdx < ppFallbackCols.length; cIdx++) {
                const v = row[ppFallbackCols[cIdx]];
                if (!v) continue;
                const s = String(v).trim();
                if (s && s !== '-' && s !== '0') {
                  ppNum = s;
                  break;
                }
              }
            }
            if (ppNum && ppNum !== '-' && ppNum !== '0') {
              currentPPsList.push({
                ppNumero: ppNum,
                obNumero: rawOB,
                processo: rawProc,
                credor: name,
                cnpj,
                cnpjDigits,
                valor: val,
                situacao: rawSit || 'AO (A Pagar)',
                fileName: file.fileName,
              });
            }
          }
        });
      });

      // 3. Carrega NLs conhecidas anteriormente para transições temporais
      let previouslyKnownNLs: Record<
        string,
        {
          nlNumero: string;
          processo: string;
          credor: string;
          cnpj: string;
          cnpjDigits: string;
          valor: number;
          stage: 'obedece' | 'nao_obedece';
          registeredAt: string;
        }
      > = {};

      try {
        const raw = localStorage.getItem(STORAGE_KEY_NLS_CONHECIDAS);
        if (raw) {
          previouslyKnownNLs = JSON.parse(raw);
        }
      } catch {
        previouslyKnownNLs = {};
      }

      const ppsByCnpj = new Map<string, typeof currentPPsList>();
      const ppsByCredor = new Map<string, typeof currentPPsList>();
      currentPPsList.forEach((pp) => {
        if (pp.cnpjDigits) {
          let arr = ppsByCnpj.get(pp.cnpjDigits);
          if (!arr) {
            arr = [];
            ppsByCnpj.set(pp.cnpjDigits, arr);
          }
          arr.push(pp);
        }
        if (pp.credor && pp.credor.length >= 4) {
          const norm = pp.credor.toUpperCase().trim();
          let arr = ppsByCredor.get(norm);
          if (!arr) {
            arr = [];
            ppsByCredor.set(norm, arr);
          }
          arr.push(pp);
        }
      });

      const existingMatchIds = new Set(this.conciliacoes.map((m) => m.id));

      const evaluateAndAddMatch = (
        nl: {
          nlNumero: string;
          processo: string;
          credor: string;
          cnpj: string;
          cnpjDigits: string;
          valor: number;
          stage: 'obedece' | 'nao_obedece';
          fonteRecurso?: string;
          isFonte600?: boolean;
        },
        isTemporalTransition: boolean = false
      ) => {
        const cleanNl = (nl.nlNumero || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
        const mappedExact = this.vinculosConciliacao[cleanNl];
        if (mappedExact) {
          const matchId = `conc_nl_${nl.nlNumero}_manual`;
          if (!existingMatchIds.has(matchId) && !existingMatchIds.has(`inf_nl_${nl.nlNumero}_manual`)) {
            existingMatchIds.add(matchId);
            const valPP = mappedExact.valor !== undefined && mappedExact.valor > 0 ? mappedExact.valor : nl.valor;
            const dif = Math.max(0, nl.valor - valPP);
            const pct = nl.valor > 0 ? dif / nl.valor : 0;
            this.conciliacoes.unshift({
              id: matchId,
              nlNumero: nl.nlNumero,
              processo: nl.processo,
              credor: nl.credor,
              cnpj: nl.cnpj,
              valorNL: nl.valor,
              ppNumero: mappedExact.pp || 'PP Confirmada',
              obNumero: mappedExact.ob || undefined,
              valorPP: valPP,
              diferencaImpostos: dif,
              percentualRetencao: pct,
              statusSituacaoPP: 'AO (Confirmado Manualmente)',
              confianca: 100,
              motivo: `Vínculo manual registrado: Esta NL foi vinculada à PP ${mappedExact.pp || '-'} ${mappedExact.ob ? `/ OB ${mappedExact.ob}` : ''}.`,
              baseOrigem: nl.stage,
              automaticamenteConfirmado: true,
              statusValidacao: 'confirmado',
              dataConciliacao: mappedExact.updatedAt || new Date().toISOString(),
            });
            return;
          }
        }

        const matchingPPs =
          (nl.cnpjDigits ? ppsByCnpj.get(nl.cnpjDigits) : null) ||
          (nl.credor ? ppsByCredor.get(nl.credor.toUpperCase().trim()) : null) ||
          [];

        matchingPPs.forEach((pp) => {
          const valorNL = nl.valor;
          const valorPP = pp.valor;
          const dif = valorNL - valorPP;
          const pctRetention = dif >= 0 && valorNL > 0 ? dif / valorNL : 0;

          const isExact = Math.abs(valorNL - valorPP) < 0.05;
          const isRetention = valorPP < valorNL && pctRetention > 0 && pctRetention <= 0.45;
          const matchesProcesso = !!(
            nl.processo &&
            pp.processo &&
            nl.processo.replace(/\D/g, '') === pp.processo.replace(/\D/g, '') &&
            nl.processo.length >= 4
          );

          if (isExact || isRetention || matchesProcesso) {
            const matchId = `conc_nl_${nl.nlNumero}_pp_${pp.ppNumero}_ob_${pp.obNumero || 'none'}`;
            const legacyId = `inf_nl_${nl.nlNumero}_pp_${pp.ppNumero}_ob_${pp.obNumero || 'none'}`;
            if (!existingMatchIds.has(matchId) && !existingMatchIds.has(legacyId)) {
              existingMatchIds.add(matchId);
              const regraKey = nl.cnpjDigits || nl.credor.toUpperCase().trim();
              const regraSalva = this.regrasRetencao[regraKey];

              let confianca = isExact ? 99 : 88;
              let motivo = isExact
                ? `Despesa equivalente de valor idêntico (${formatBRL(valorPP)}) do fornecedor ${nl.credor}. Ligação da Liquidação NL ${nl.nlNumero} (${nl.stage === 'obedece' ? 'Obedece' : 'Não Obedece'}${nl.isFonte600 ? ' - Fonte 600' : ''}) à PP ${pp.ppNumero}${pp.obNumero ? ` / OB ${pp.obNumero}` : ''}.`
                : `Despesa equivalente do fornecedor ${nl.credor} com dedução tributária de ${(pctRetention * 100).toFixed(1).replace('.', ',')}% (NL ${formatBRL(valorNL)} → PP ${formatBRL(valorPP)}${pp.obNumero ? ` / OB ${pp.obNumero}` : ''}).`;

              if (regraSalva) {
                const difFromSaved = Math.abs(pctRetention - regraSalva.aliquotaImpostoRetidoMedia);
                if (difFromSaved <= regraSalva.toleranciaPercentual) {
                  confianca = 98;
                  motivo = `Ligação compatível com histórico deste fornecedor (${regraSalva.credor}): retenção registrada de ${(regraSalva.aliquotaImpostoRetidoMedia * 100).toFixed(1).replace('.', ',')}% (referência anterior NL ${regraSalva.sampleNL || 'anterior'} → PP ${regraSalva.samplePP || 'anterior'}). Confirma esta ligação?`;
                } else {
                  confianca = 92;
                  motivo = `Ligação com retenção de ${(pctRetention * 100).toFixed(1).replace('.', ',')}% próxima da alíquota cadastrada deste fornecedor (${(regraSalva.aliquotaImpostoRetidoMedia * 100).toFixed(1).replace('.', ',')}%). Requer validação.`;
                }
              } else if (isTemporalTransition) {
                motivo = `Transição temporal: NL ${nl.nlNumero} da Liquidação (${nl.stage === 'obedece' ? 'Obedece' : 'Não Obedece'}${nl.isFonte600 ? ' - Fonte 600' : ''}) vinculada à PP ${pp.ppNumero}${pp.obNumero ? ` / OB ${pp.obNumero}` : ''} de ${nl.credor}.`;
              }

              const newItem: ConciliacaoNlPpItem = {
                id: matchId,
                nlNumero: nl.nlNumero,
                processo: nl.processo || pp.processo,
                credor: nl.credor,
                cnpj: nl.cnpj,
                valorNL,
                ppNumero: pp.ppNumero,
                obNumero: pp.obNumero,
                valorPP,
                diferencaImpostos: dif > 0 ? dif : 0,
                percentualRetencao: pctRetention,
                statusSituacaoPP: pp.situacao || 'AO (A Pagar)',
                dataConciliacao: new Date().toISOString(),
                statusValidacao: 'pendente',
                confianca,
                motivo,
                baseOrigem: nl.stage,
                automaticamenteConfirmado: false,
                isFonte600: nl.isFonte600,
                fonteRecurso: nl.fonteRecurso,
              };

              this.conciliacoes.unshift(newItem);
            }
          }
        });
      };

      // 4. Cruzamento de NLs ativas com PPs a pagar
      Object.values(currentActiveNLs).forEach((nl) => {
        evaluateAndAddMatch(nl, false);
      });

      // 5. Transições temporais: NLs anteriores que saíram da fila de liquidação
      Object.keys(previouslyKnownNLs).forEach((prevKey) => {
        const oldNL = previouslyKnownNLs[prevKey];
        const isStillActive = !!currentActiveNLs[prevKey];
        if (!isStillActive) {
          evaluateAndAddMatch(oldNL, true);
        }
      });

      // 6. Atualiza registro de NLs conhecidas para próxima comparação
      const updatedKnownNLs: Record<string, any> = {};
      const activeKeys = Object.keys(currentActiveNLs).slice(0, 300);
      activeKeys.forEach((k) => {
        const it = currentActiveNLs[k];
        updatedKnownNLs[k] = {
          nlNumero: it.nlNumero,
          valor: it.valor,
          stage: it.stage,
          cnpjDigits: it.cnpjDigits,
          credor: it.credor,
          isFonte600: it.isFonte600,
          registeredAt: new Date().toISOString(),
        };
      });

      try {
        localStorage.setItem(STORAGE_KEY_NLS_CONHECIDAS, JSON.stringify(updatedKnownNLs));
      } catch {
        // Seguro contra cota
      }

      if (this.conciliacoes.length > 250) {
        this.conciliacoes = this.conciliacoes.slice(0, 250);
      }

      this.notify();
    } catch (err) {
      console.warn('Erro ao processar conciliação NL/PP:', err);
    }
  }
}

export const conciliacaoNlPpService = new ConciliacaoNlPpService();

export function getPendingConciliacoes(): ConciliacaoNlPpItem[] {
  return conciliacaoNlPpService.getConciliacoes().filter((m) => m.statusValidacao === 'pendente');
}

export function getPendingConciliacoesCount(): number {
  return conciliacaoNlPpService.getPendingConciliacoesCount();
}
