// src/processor.js - encapsula a lógica de varredura da planilha e contagem de faltas/atrasos
  (function(global){
    // Shared helper: interpreta uma string de data e retorna várias variantes
    // úteis para correspondência (dd/MM/YYYY, yyyy-mm-dd, dd/MM, dd, mm/YYYY).
    // Extraído para o escopo do IIFE para ser usado por ambos processSheetFrequency
    // e processEmpresaFrequency.
    const parseDateVariants = (raw) => {
      if (!raw) return {};
      let s = String(raw).trim();
      // Tolerância: muitas vezes o campo DATA pode conter timestamp ou texto adicional
      // Ex.: '2025-08-01 00:00:00', '01/08/2025 12:00', '2025-08-01T12:00:00', '01/08/2025 (confirmado)'
      // Tentamos extrair primeiro uma substring que pareça uma data ISO (YYYY-MM-DD) ou dd/mm/yyyy
      const isoInStr = s.match(/(\d{4}-\d{2}-\d{2})/);
      if (isoInStr) {
        s = isoInStr[1];
      } else {
        const dmInStr = s.match(/(\d{1,2}\/\d{1,2}\/\d{2,4})/);
        if (dmInStr) s = dmInStr[1];
      }
      // substitui separadores comuns por '/'
      s = s.replace(/[-\.]/g, '/').replace(/\s+/g, ' ').trim();
      const variants = {};
      const monthNames = { janeiro: '01', fevereiro: '02', marco: '03', março: '03', abril: '04', maio: '05', junho: '06', julho: '07', agosto: '08', setembro: '09', outubro: '10', novembro: '11', dezembro: '12' };

      // 1) dd/mm/yyyy or d/m/yyyy
      let m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
      if (m) {
        let dd = String(parseInt(m[1], 10)).padStart(2, '0');
        let mm = String(parseInt(m[2], 10)).padStart(2, '0');
        let yy = String(m[3]);
        if (yy.length === 2) yy = '20' + yy; // assume século 2000 para 2 dígitos
        variants.full = `${dd}/${mm}/${yy}`; // dd/MM/YYYY
        variants.iso = `${yy}-${mm}-${dd}`; // YYYY-MM-DD
        variants.day = dd; // dd
        variants.dayMonth = `${dd}/${mm}`; // dd/MM
        variants.monthYear = `${mm}/${yy}`; // MM/YYYY
        return variants;
      }

      // 2) yyyy/mm/dd or yyyy-mm-dd
      m = s.match(/^(\d{4})\/(\d{1,2})\/(\d{1,2})$/) || s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
      if (m) {
        const yy = String(m[1]);
        const mm = String(parseInt(m[2],10)).padStart(2,'0');
        const dd = String(parseInt(m[3],10)).padStart(2,'0');
        variants.full = `${dd}/${mm}/${yy}`;
        variants.iso = `${yy}-${mm}-${dd}`;
        variants.day = dd;
        variants.dayMonth = `${dd}/${mm}`;
        variants.monthYear = `${mm}/${yy}`;
        return variants;
      }

      // 3) month name + year (ex: 'Agosto 2025' or 'Agosto de 2025')
      const lower = s.toLowerCase();
      const monthMatch = Object.keys(monthNames).find(name => lower.indexOf(name) !== -1);
      if (monthMatch) {
        const yMatch = lower.match(/(20\d{2}|19\d{2})/);
        if (yMatch) {
          const mm = monthNames[monthMatch];
          const yy = yMatch[1];
          variants.monthYear = `${mm}/${yy}`;
          return variants;
        }
      }

      // 4) mm/yyyy
      m = s.match(/^(\d{1,2})\/(\d{4})$/);
      if (m) {
        const mm = String(parseInt(m[1],10)).padStart(2,'0');
        const yy = m[2];
        variants.monthYear = `${mm}/${yy}`;
        return variants;
      }

      // 5) day only (1-31)
      m = s.match(/^(\d{1,2})$/);
      if (m) {
        variants.day = String(parseInt(m[1],10)).padStart(2,'0');
        return variants;
      }

      // fallback: armazena a forma bruta
      variants.raw = s;
      return variants;
    };
    // processSheetFrequency
    // - sheet: objeto SheetJS (uma aba) já lida via XLSX.read
    // - ativosFiltrados: array de objetos vindos do CSV (após filtros)
    // - turmaFiltro / empresaFiltro: filtros usados (informativos)
    // - options: objeto opcional para sobrescrever colunas/linhas padrão
    // Retorna: { alunosMap, frequencias, monthYearText, validDateCols, dateColToDay }
    // Comentário didático:
    // A função cruza o CSV com a planilha por RA (registro acadêmico).
    // Passos principais:
    // 1) Monta um mapa de alunos a partir do CSV (alunosMap)
    // 2) Varre as linhas da planilha procurando RAs que existam no CSV
    // 3) Identifica as colunas de data válidas (cabeçalho) e cria um mapa
    //    coluna -> dia (para exibir os dias de falta)
    // 4) Para cada célula de frequência decide: falta justificada, falta
    //    não justificada ou atrasos (com pesos: 3->1h,2->2h,1->3h)
    async function processSheetFrequency({ sheet, ativosFiltrados, turmaFiltro, empresaFiltro, options }) {
      // Garantir que options exista para evitar checagens nulas adiante
      options = options || {};

      // decode_range devolve um objeto com s (start) e e (end) com índices de linhas/colunas
      const range = XLSX.utils.decode_range(sheet['!ref']);

      // Constrói mapa de alunos do CSV: chave é o RA numérico
      const alunosMap = {};
      (ativosFiltrados || []).forEach(a => {
        let raNum = null;
        // Se o registro acadêmico estiver presente no objeto do CSV
        if (a.REGISTRO_ACADEMICO) {
          // Preferimos usar AppUtils.normalizeRa se disponível (normaliza zeros e caracteres),
          // caso contrário aplicamos remoção de não-dígitos e parseInt simples.
          raNum = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(a.REGISTRO_ACADEMICO) : (function(raw){ const s=String(raw).replace(/\D/g,'').replace(/^0+/,'').trim(); return s?parseInt(s,10):null; })(a.REGISTRO_ACADEMICO);
        }
        if (raNum) {
          // Armazenamos somente campos relevantes para o relatório
          alunosMap[raNum] = {
            ALUNO: a.ALUNO,
            CODTURMA: a.CODTURMA,
            DTINICIAL: a.DTINICIAL,
            DTFINAL: a.DTFINAL,
            EMPRESA: a.NOMEEMPRESA_NOVO,
            PRATICA: a.TIPO_PRATICA,
            CURSO: a.MATRIZ
          };
        }
      });

      // Conjunto de RAs presentes no CSV para busca eficiente (O(1) por busca)
      const rasFromCsv = new Set(Object.keys(alunosMap).map(r => parseInt(r,10)));

      // localizar linhas de alunos na planilha
      // Valores padrão (podem ser sobrescritos via options)
      const firstStudentRow = (options && options.firstStudentRow !== undefined) ? options.firstStudentRow : 14; // índice (0-based)
      const raCol = (options && options.raCol !== undefined) ? options.raCol : 1; // coluna onde se espera o RA (B)
      const nameCol = (options && options.nameCol !== undefined) ? options.nameCol : 2; // coluna do nome do aluno (C)

      // linhaAlunos map: chave = número da linha na planilha, valor = RA
      const linhaAlunos = {};
      // frequencias: mapa RA -> objeto com contadores
      const frequencias = {};

      // Varre as linhas da planilha a partir da linha estimada onde os alunos começam
      for (let R = firstStudentRow; R <= range.e.r; ++R) {
        // Monta o endereço da célula que contém o RA (usando encode_cell do SheetJS)
        const raCellAddress = XLSX.utils.encode_cell({ c: raCol, r: R });
        const raCell = sheet[raCellAddress];
        // Se a célula existe e tem valor, tentamos extrair o RA numérico
        if (raCell && raCell.v) {
          const raNum = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(raCell.v) : (function(raw){ const s=String(raw).replace(/\D/g,'').replace(/^0+/,'').trim(); return s?parseInt(s,10):null; })(raCell.v);
          // Se o RA extraído existe e está presente no CSV, registramos a linha como aluno conhecido
          if (raNum && rasFromCsv.has(raNum)) {
            const nameCellAddress = XLSX.utils.encode_cell({ c: nameCol, r: R });
            const nameCell = sheet[nameCellAddress];
            const studentName = (nameCell && nameCell.v) ? String(nameCell.v).trim() : '';
            linhaAlunos[R] = raNum;
            frequencias[raNum] = {
              nome: studentName,
              faltasJust: 0,
              faltasNaoJust: 0,
              atrasos: 0,
              faltasJustDays: [],
              faltasNaoJustDays: [],
              atrasosDays: []
            };
          }
        }
      }

      // identificar colunas de data válidas (usa helper se disponível)
      // Padrão: começamos a procurar em C=4 (coluna E) e cabeçalho na linha 13
      const firstDateCol = (options && options.firstDateCol !== undefined) ? options.firstDateCol : 4;
      const dateHeaderRow = (options && options.dateHeaderRow !== undefined) ? options.dateHeaderRow : 13;
      let validDateCols = [];
      if (typeof AppXLSX !== 'undefined' && AppXLSX.findValidDateCols) {
        // Se o helper AppXLSX estiver disponível, delegamos a ele
        validDateCols = AppXLSX.findValidDateCols(sheet, { firstDateCol, dateHeaderRow });
      } else {
        // Fallback simples: consideramos todas as células não vazias na linha de cabeçalho
        // exceto colunas com textos específicos que identificamos como não-datas
        for (let C = firstDateCol; C <= range.e.c; ++C) {
          const headerCellAddress = XLSX.utils.encode_cell({ c: C, r: dateHeaderRow });
          const headerCell = sheet[headerCellAddress];
          if (headerCell && headerCell.v) {
            const headerText = String(headerCell.v).trim().toUpperCase();
            if (headerText !== 'AULAS VS PRESENÇA' && headerText !== 'FALTAS NO MÊS') {
              validDateCols.push(C);
            }
          }
        }
      }

      // mapear coluna->dia (ex: coluna 4 -> '12') usando helper quando disponível
      const dateColToDay = {};
      if (typeof AppXLSX !== 'undefined' && AppXLSX.buildDateColToDay) {
        Object.assign(dateColToDay, AppXLSX.buildDateColToDay(sheet, validDateCols, { dateHeaderRow }));
      } else {
        // Função local para extrair o dia do texto do cabeçalho
        const extractDayFromHeader = (cell) => {
          if (typeof AppUtils !== 'undefined' && AppUtils.extractDayFromHeader) return AppUtils.extractDayFromHeader(cell);
          if (!cell) return '';
          const text = (cell.w !== undefined) ? String(cell.w) : String(cell.v);
          const m = text.match(/(\d{1,2})/);
          return m ? String(parseInt(m[1], 10)) : '';
        };
        for (const C of validDateCols) {
          const headerCellAddress = XLSX.utils.encode_cell({ c: C, r: dateHeaderRow });
          const headerCell = sheet[headerCellAddress];
          dateColToDay[C] = extractDayFromHeader(headerCell);
        }
      }

      // extrair mes/ano (usa helper se houver)
      let monthYearText = '';
      if (typeof AppXLSX !== 'undefined' && AppXLSX.extractMonthYear) {
        monthYearText = AppXLSX.extractMonthYear(sheet, { firstDateCol, dateHeaderRow });
      } else {
        // fallback simplificado: tenta ler células mescladas em uma linha específica
        try {
          const mergedRow = 4; // linha 5 (0-based index)
          const mergedCols = [36,37,38,39];
          let mergedText = '';
          for (const mc of mergedCols) {
            const mAddr = XLSX.utils.encode_cell({ c: mc, r: mergedRow });
            const mCell = sheet[mAddr];
            if (mCell && (mCell.w !== undefined || mCell.v !== undefined)) {
              mergedText += (mCell.w !== undefined) ? String(mCell.w) : String(mCell.v);
              mergedText += ' ';
            }
          }
          mergedText = mergedText.trim();
          if (mergedText) {
            const mMatch1 = mergedText.match(/(\d{1,2}\/\d{4})/);
            if (mMatch1) {
              const mm = String(mMatch1[1].split('/')[0]).padStart(2,'0');
              const yy = mMatch1[1].split('/')[1];
              monthYearText = `${mm}/${yy}`;
            }
          }
        } catch (e) {
          monthYearText = '';
        }
      }

      // Construir um índice rápido para justificativas vindo do Empresa.CSV
      // formato esperado: objetos com campos que contenham RA (ou REGISTRO_ACADEMICO), DATA (dd/mm/yyyy) e um campo JUSTIFICADA (texto ou flag)
      const empresaIndex = {};

      try {
        // tenta ler o global empresaDataGlobal (populado em src/ui.js se o usuário tiver fornecido o CSV)
        if (typeof window !== 'undefined' && window.empresaDataGlobal && Array.isArray(window.empresaDataGlobal)) {
          window.empresaDataGlobal.forEach(rec => {
            try {
              const raRaw = rec.RA || rec.REGISTRO_ACADEMICO || rec.registro_academico || rec.ra;
              const dateRaw = rec.DATA || rec.Data || rec.data || rec.DATAFREQ || rec.DATA_FREQUENCIA || rec.DATA_F;
              const justific = rec.JUSTIFICADA || rec.Justificada || rec.justificada || rec.JUSTIF || rec.JUST;
              if (!raRaw || !dateRaw) return;
              const raKey = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(raRaw) : (String(raRaw).replace(/\D/g,'').replace(/^0+/,'').trim());
              if (!empresaIndex[raKey]) empresaIndex[raKey] = {};
              const variants = parseDateVariants(dateRaw);
              // considera justificativa quando o campo indicar (heurística de texto)
              const isJustFlag = justific && (String(justific).toLowerCase().indexOf('true') !== -1 || String(justific).toLowerCase().indexOf('just') !== -1 || String(justific).toLowerCase().indexOf('falta justific') !== -1);
              if (isJustFlag) {
                // armazena chaves possíveis para o índice, permitindo correspondência flexível
                if (variants.full) empresaIndex[raKey][variants.full] = true;
                if (variants.iso) empresaIndex[raKey][variants.iso] = true;
                if (variants.dayMonth) empresaIndex[raKey][variants.dayMonth] = true;
                if (variants.day) empresaIndex[raKey][variants.day] = true;
                if (variants.monthYear) empresaIndex[raKey][variants.monthYear] = true;
                if (variants.raw) empresaIndex[raKey][variants.raw] = true;
              }
            } catch (ie) { /* ignora registros malformados */ }
          });
        }
      } catch (e) {
        // não crítico; se falhar, prosseguimos sem index
      }

      // percorrer cada aluno (linhas) e contar nas colunas de data
      for (const R_str in linhaAlunos) {
        const R = parseInt(R_str, 10);
        const raDoAluno = linhaAlunos[R];
        for (const C of validDateCols) {
          const freqCellAddress = XLSX.utils.encode_cell({ c: C, r: R });
          const freqCell = sheet[freqCellAddress];
          // apenas processa quando a célula existe e tem valor
          if (freqCell && freqCell.v) {
            const lowerVal = String(freqCell.v).toLowerCase();
            let isJustified = false;
            const dayForThisCol = dateColToDay[C] || '';
            // Primeiro: verificar se o index Empresa.CSV indica justificativa para este RA+DATA
            try {
              if (Object.keys(empresaIndex).length && dayForThisCol) {
                const raKeyLocal = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(raDoAluno) : String(raDoAluno);
                const candidates = [];
                // full date dd/MM/YYYY when possible
                if (dayForThisCol && monthYearText && /\d{2}\/\d{4}/.test(monthYearText)) {
                  const parts = monthYearText.split('/');
                  candidates.push(`${String(dayForThisCol).padStart(2,'0')}/${parts[0]}/${parts[1]}`);
                  candidates.push(`${parts[1]}-${parts[0]}-${String(dayForThisCol).padStart(2,'0')}`); // ISO
                  candidates.push(`${String(dayForThisCol).padStart(2,'0')}/${parts[0]}`); // dd/MM
                  candidates.push(String(dayForThisCol).padStart(2,'0'));
                } else {
                  // caso não tenha monthYearText, tentamos formas curtas
                  candidates.push(String(dayForThisCol).padStart(2,'0'));
                  candidates.push(String(dayForThisCol));
                }
                // também tentamos monthYear only (ex: "08/2025") como último recurso
                if (monthYearText) candidates.push(monthYearText);

                if (empresaIndex[raKeyLocal]) {
                  for (const cand of candidates) {
                    if (empresaIndex[raKeyLocal][cand]) {
                      isJustified = true;
                      break;
                    }
                  }
                }
              }
            } catch (ie) {
              // ignore
            }
            // Segundo: se não encontrou no CSV, mantém a heurística anterior (cor de célula)
            if (!isJustified) {
              // heurística para detectar célula justificada: presença de estilo/ cor de fundo
              if (freqCell.s && freqCell.s.bgColor) {
                const bg = freqCell.s.bgColor;
                // se houver alguma das propriedades de cor (rgb/theme/indexed), consideramos justificado
                if (bg.rgb || bg.theme !== undefined || bg.indexed !== undefined) {
                  isJustified = true;
                }
              }
            }
            // Lógica de contagem:
            // - 'f' = falta (justificada se isJustified)
            // - '3','2','1' = códigos de atraso com pesos distintos
            if (lowerVal === 'f') {
              if (isJustified) {
                frequencias[raDoAluno].faltasJust += 1;
                if (dayForThisCol) frequencias[raDoAluno].faltasJustDays.push(dayForThisCol);
              } else {
                frequencias[raDoAluno].faltasNaoJust += 1;
                if (dayForThisCol) frequencias[raDoAluno].faltasNaoJustDays.push(dayForThisCol);
              }
            } else if (lowerVal === '3') {
              if (!isJustified) {
                // código '3' soma 1 hora (convenção do projeto)
                frequencias[raDoAluno].atrasos += 1;
                if (dayForThisCol) frequencias[raDoAluno].atrasosDays.push(dayForThisCol);
              }
            } else if (lowerVal === '2') {
              if (!isJustified) {
                // código '2' soma 2 horas
                frequencias[raDoAluno].atrasos += 2;
                if (dayForThisCol) frequencias[raDoAluno].atrasosDays.push(dayForThisCol);
              }
            } else if (lowerVal === '1') {
              if (!isJustified) {
                // código '1' soma 3 horas
                frequencias[raDoAluno].atrasos += 3;
                if (dayForThisCol) frequencias[raDoAluno].atrasosDays.push(dayForThisCol);
              }
            }
          }
        }
      }

      // Retorna os dados agregados para o chamador
      return {
        alunosMap,
        frequencias,
        monthYearText,
        validDateCols,
        dateColToDay
      };
    }

    // Expõe a função como parte do namespace global AppProcessor
    global.AppProcessor = global.AppProcessor || {};
    global.AppProcessor.processSheetFrequency = processSheetFrequency;

    // processEmpresaFrequency
    // - ativosFiltrados: array de objetos vindos do CSV de Ativos (após filtros)
    // - empresaRecords: array de objetos lidos do Empresa.CSV (cada linha é um registro)
    // - turmaFiltro / empresaFiltro: filtros usados (informativos)
    // - options: parâmetros opcionais
    // Retorna: { alunosMap, frequencias, monthYearText: '', validDateCols: [], dateColToDay: {} }
    // Comentário: essa rotina assume que `empresaRecords` já contém todas as linhas
    // do CSV com campos em caixa alta como RA, DATA, JUSTIFICADA, FREQUENCIA, etc.
    async function processEmpresaFrequency({ ativosFiltrados, turmaFiltro, empresaFiltro, empresaRecords, options }) {
      options = options || {};

      // Monta alunosMap a partir de ativosFiltrados (mesma lógica do sheet)
      const alunosMap = {};
      (ativosFiltrados || []).forEach(a => {
        let raNum = null;
        if (a.REGISTRO_ACADEMICO) {
          raNum = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(a.REGISTRO_ACADEMICO) : (function(raw){ const s=String(raw).replace(/\D/g,'').replace(/^0+/,'').trim(); return s?parseInt(s,10):null; })(a.REGISTRO_ACADEMICO);
        }
        if (raNum) {
          alunosMap[raNum] = {
            ALUNO: a.ALUNO,
            CODTURMA: a.CODTURMA,
            DTINICIAL: a.DTINICIAL,
            DTFINAL: a.DTFINAL,
            EMPRESA: a.NOMEEMPRESA_NOVO,
            PRATICA: a.TIPO_PRATICA,
            CURSO: a.MATRIZ
          };
        }
      });

      // inicializa frequencias para cada RA presente em alunosMap
      const frequencias = {};
      Object.keys(alunosMap).forEach(k => {
        const ra = parseInt(k,10);
        frequencias[ra] = { nome: alunosMap[ra].ALUNO || '', faltasJust:0, faltasNaoJust:0, atrasos:0, faltasJustDays:[], faltasNaoJustDays:[], atrasosDays:[] };
      });

      // Normalizador de data (reusa parseDateVariants se disponível no escopo)
      const localParseVariants = (typeof parseDateVariants === 'function') ? parseDateVariants : (raw => { return { raw: String(raw||'').trim() }; });

      // Filtrar por período se options.period for fornecido.
      // Suporta dois modos:
      // - mês/ano: { start: 'MM/YYYY', end: 'MM/YYYY' } (compatibilidade anterior)
      // - intervalo de datas: { startDate: 'DD/MM/YYYY' | 'YYYY-MM-DD', endDate: 'DD/MM/YYYY' | 'YYYY-MM-DD' }
      // A filtragem será inclusiva e aplicada sobre `empresaRecords` antes da iteração.
      let recordsToProcess = empresaRecords || [];
      try {
        const period = options && options.period ? options.period : null;
        if (period) {
          // helper: converte várias formas de data para número YYYYMMDD (como inteiro) quando possível
          const parseToYYYYMMDD = (txt) => {
            if (!txt && txt !== 0) return null;
            // se já é Date
            if (Object.prototype.toString.call(txt) === '[object Date]') {
              const d = txt;
              const yyyy = d.getFullYear();
              const mm = String(d.getMonth() + 1).padStart(2, '0');
              const dd = String(d.getDate()).padStart(2, '0');
              return parseInt(`${yyyy}${mm}${dd}`, 10);
            }
            const v = parseDateVariants(txt);
            if (v && v.iso) {
              // iso = YYYY-MM-DD
              return parseInt(v.iso.replace(/-/g, ''), 10);
            }
            if (v && v.full) {
              const parts = v.full.split('/'); // dd/MM/YYYY
              if (parts.length === 3) return parseInt(`${parts[2]}${parts[1]}${parts[0]}`, 10);
            }
            return null;
          };

          // helper: converte MM/YYYY para número YYYYMM (para comparação mensal)
          const parseToYYYYMM = (txt) => {
            if (!txt) return null;
            const s = String(txt).trim();
            const m = s.match(/^(\d{1,2})\/(\d{4})$/);
            if (m) return parseInt(`${m[2]}${String(parseInt(m[1],10)).padStart(2,'0')}`, 10);
            return null;
          };

          const startDateKey = period.startDate ? parseToYYYYMMDD(period.startDate) : null;
          const endDateKey = period.endDate ? parseToYYYYMMDD(period.endDate) : null;
          const startMY = period.start ? parseToYYYYMM(period.start) : null;
          const endMY = period.end ? parseToYYYYMM(period.end) : null;

          // função para extrair chave de data do record: tenta YYYYMMDD, senão MMYYYY
          const recordDateKey = (rec) => {
            const raw = rec.DATA || rec.Data || rec.data || rec.DATAFREQ || rec.DATA_FREQUENCIA || rec.DATA_F;
            if (!raw) return { dayKey: null, myKey: null };
            const v = parseDateVariants(raw);
            let dayKey = null;
            if (v && v.iso) dayKey = parseInt(v.iso.replace(/-/g,''),10);
            else if (v && v.full) {
              const p = v.full.split('/'); if (p.length===3) dayKey = parseInt(`${p[2]}${p[1]}${p[0]}`,10);
            }
            let myKey = null;
            if (v && v.monthYear) {
              const parts = v.monthYear.split('/'); if (parts.length===2) myKey = parseInt(`${parts[1]}${parts[0]}`,10);
            } else if (v && v.full) {
              const p = v.full.split('/'); if (p.length===3) myKey = parseInt(`${p[2]}${p[1]}`,10);
            }
            return { dayKey, myKey };
          };

          recordsToProcess = (empresaRecords || []).filter(r => {
            const keys = recordDateKey(r);
            // Se usuário forneceu intervalo por dia, usamos isso em preferência
            if (startDateKey || endDateKey) {
              if (!keys.dayKey) return false;
              const val = keys.dayKey;
              if (startDateKey && val < startDateKey) return false;
              if (endDateKey && val > endDateKey) return false;
              return true;
            }
            // Senão, usar mês/ano quando disponível
            if (startMY || endMY) {
              const my = keys.myKey; if (!my) return false;
              if (startMY && my < startMY) return false;
              if (endMY && my > endMY) return false;
              return true;
            }
            // sem filtro aplicável, mantém
            return true;
          });
        }
      } catch (e) { /* se falhar, processa todos os registros */ }

      // Para percorrer linha-a-linha, assumimos que recordsToProcess é um array ordenado
      // pelo CSV original. A regra mencionada: quando uma falta é JUSTIFICADA, existe
      // uma linha abaixo com a mesma DATA e com a quantidade de FREQUENCIA.
      // Então vamos iterar por índices e processar pares quando aplicável.

      for (let i = 0; i < (recordsToProcess || []).length; i++) {
        const rec = recordsToProcess[i];
        if (!rec) continue;
        // Identificar RA e DATA (tolerante a vários nomes de colunas)
        const raRaw = rec.RA || rec.REGISTRO_ACADEMICO || rec.registro_academico || rec.ra;
        const dataRaw = rec.DATA || rec.Data || rec.data || rec.DATAFREQ || rec.DATA_FREQUENCIA || rec.DATA_F;
        const justific = rec.JUSTIFICADA || rec.Justificada || rec.justificada || rec.JUSTIF || rec.JUST || '';
        const faltaFlag = (String(rec.FALTAS || rec.FALTA || rec.F || '').toLowerCase() === 'f') || (String(rec.DESCRICAO || '').toLowerCase().indexOf('falt') !== -1 && String(rec.FREQUENCIA || '') === '0');
        const atrasoCode = (rec.COD_ATRASO || rec.ATRASO || rec.Codigo || rec.COD || '').toString().trim();

        if (!raRaw || !dataRaw) continue;
        const raKey = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(raRaw) : String(raRaw).replace(/\D/g,'').replace(/^0+/,'').trim();
        const raNum = raKey ? parseInt(raKey,10) : null;
        if (!raNum || !frequencias[raNum]) continue; // não é aluno filtrado

        // Normaliza data e extrai variantes
        const variants = localParseVariants(dataRaw);
        const day = variants.full || variants.day || variants.dayMonth || variants.raw;

        // Lógica principal:
        // - Se campo JUSTIFICADA indica justificativa, contamos como falta justificada.
        // - Se houver uma linha subsequente (i+1) com mesma DATA e campo FREQUENCIA,
        //   podemos usar esse valor para validar/ajustar cálculos (ex: presença parcial)

        const isJust = justific && String(justific).toLowerCase().indexOf('true') !== -1 || (String(justific).toLowerCase().indexOf('just') !== -1) || (String(justific).toLowerCase().indexOf('falta justific') !== -1);

        if (isJust || faltaFlag) {
          // Se justificada explicitamente
          if (isJust) {
            frequencias[raNum].faltasJust += 1;
            if (day) frequencias[raNum].faltasJustDays.push(day);
          } else {
            frequencias[raNum].faltasNaoJust += 1;
            if (day) frequencias[raNum].faltasNaoJustDays.push(day);
          }

            // Verifica linha abaixo (usando recordsToProcess filtrado) para FREQUENCIA quando há justificativa
            // Note: usamos recordsToProcess para respeitar o filtro de período aplicado pelo usuário
            const next = recordsToProcess[i+1];
            if (next) {
              try {
                const nextRaRaw = next.RA || next.REGISTRO_ACADEMICO || next.registro_academico || next.ra;
                const nextData = next.DATA || next.Data || next.data || next.DATAFREQ || next.DATA_FREQUENCIA || next.DATA_F;
                // verificamos se é realmente a mesma pessoa e mesma data antes de usar FREQUENCIA
                const nextRaKey = (typeof AppUtils !== 'undefined' && AppUtils.normalizeRa) ? AppUtils.normalizeRa(nextRaRaw) : String(nextRaRaw||'').replace(/\D/g,'').replace(/^0+/,'').trim();
                const nextVariants = localParseVariants(nextData);
                const sameRa = nextRaKey && nextRaKey === raKey;
                const sameDate = (function(v1, v2){
                  if (!v1 || !v2) return false;
                  // compara full, dayMonth, day, monthYear
                  if (v1.full && v2.full && v1.full === v2.full) return true;
                  if (v1.dayMonth && v2.dayMonth && v1.dayMonth === v2.dayMonth) return true;
                  if (v1.day && v2.day && v1.day === v2.day && v1.monthYear && v2.monthYear && v1.monthYear === v2.monthYear) return true;
                  if (v1.raw && v2.raw && String(v1.raw) === String(v2.raw)) return true;
                  return false;
                })(variants, nextVariants);

                if (sameRa && sameDate) {
                  const freqValRaw = next.FREQUENCIA || next.Freq || next.frequencia || next.frequencia_total || next.FREQ || '';
                  const freqStr = String(freqValRaw).replace(',', '.').trim();
                  const freqNum = parseFloat(freqStr);
                  const classHours = (options && options.classHoursPerDay) ? parseFloat(options.classHoursPerDay) : 4;
                  if (!isNaN(freqNum) && classHours > 0) {
                    // Interpretamos FREQUENCIA como horas efetivamente frequentadas no dia.
                    // Calculamos uma falta fracionária: falta = 1 - (horas_presencas / classHours)
                    // Ex: se frequentou metade das horas -> falta += 0.5
                    const frac = 1 - Math.min(freqNum / classHours, 1);
                    // substitui o incremento inteiro anterior por esse fracionário
                    if (isJust) {
                      // removemos o incremento inteiro que fizemos antes e aplicamos o fracionário
                      // primeiro, subtrai 1 (feito acima) e soma frac
                      frequencias[raNum].faltasJust = Math.max(0, (frequencias[raNum].faltasJust - 1) + frac);
                      if (day) frequencias[raNum].faltasJustDays.push(`${day} (freq:${freqNum})`);
                    } else {
                      // se não era justificada mas há registro de FREQUENCIA, tratamos similarmente como falta parcial
                      frequencias[raNum].faltasNaoJust = Math.max(0, (frequencias[raNum].faltasNaoJust - 1) + frac);
                      if (day) frequencias[raNum].faltasNaoJustDays.push(`${day} (freq:${freqNum})`);
                    }
                  } else {
                    // se não conseguimos parsear FREQUENCIA, apenas registramos a ocorrência para inspeção
                    if (isJust && day) frequencias[raNum].faltasJustDays.push(`${day} (freq:?)`);
                  }
                }
              } catch (e) { /* ignora problemas ao interpretar linha seguinte */ }
            }
        }

        // Tratamento de atrasos: se houver código de atraso, aplicamos convensão 3->1h,2->2h,1->3h
        if (atrasoCode) {
          if (atrasoCode === '3') { frequencias[raNum].atrasos += 1; if (day) frequencias[raNum].atrasosDays.push(day); }
          else if (atrasoCode === '2') { frequencias[raNum].atrasos += 2; if (day) frequencias[raNum].atrasosDays.push(day); }
          else if (atrasoCode === '1') { frequencias[raNum].atrasos += 3; if (day) frequencias[raNum].atrasosDays.push(day); }
        }
      }

      // Retorna estrutura compatível com o que o UI espera
      return {
        alunosMap,
        frequencias,
        monthYearText: '',
        validDateCols: [],
        dateColToDay: {}
      };
    }

    global.AppProcessor.processEmpresaFrequency = processEmpresaFrequency;

  })(window);
