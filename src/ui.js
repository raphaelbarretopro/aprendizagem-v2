// src/ui.js - responsabilidade pela UI e orquestração (substitui app.js)
  (function(global){
    // Variável de debug que ativa logs adicionais quando true
    const APP_DEBUG = false;

    // Fallbacks para leitura de arquivos quando AppIO não estiver presente.
    // Estas funções usam diretamente FileReader sem heurísticas de encoding.
    function readFileAsTextFallback(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = e => resolve(e.target.result);
        reader.onerror = reject;
        reader.readAsText(file, 'utf-8');
      });
    }
    function readFileAsArrayBufferFallback(file) {
      return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = e => resolve(e.target.result);
        reader.onerror = reject;
        reader.readAsArrayBuffer(file);
      });
    }

    // Armazena temporariamente os dados lidos do CSV de Ativos para uso
    // por funções auxiliares (ex: preencher selects de turma/empresa)
    let ativosDataGlobal = [];
  // Armazena registros lidos do arquivo Empresa.CSV quando presente.
  // Formato esperado (exemplo nos attachments): colunas que incluem RA, DATA, JUSTIFICADA, MES, EMPRESA
  let empresaDataGlobal = [];
  // Expõe (referência) global para permitir que outros módulos (ex: AppProcessor)
  // leiam os registros quando necessário. Mantemos a variável local e também
  // atualizamos `window.empresaDataGlobal` para compatibilidade.
  if (typeof window !== 'undefined') window.empresaDataGlobal = empresaDataGlobal;

    // Função que atualiza o select de empresas com base na turma selecionada
    function atualizarEmpresasPorTurma(turmaSelecionada) {
      let empresas = [];
      if (turmaSelecionada) {
        // Filtra apenas os ativos daquela turma e extrai nomes de empresa únicos
        empresas = [...new Set(ativosDataGlobal.filter(a => a.CODTURMA && a.CODTURMA.trim() === turmaSelecionada)
          .map(a => a.NOMEEMPRESA_NOVO ? a.NOMEEMPRESA_NOVO.trim() : '').filter(Boolean))].sort();
      } else {
        // Sem turma selecionada, lista todas as empresas existentes no CSV
        empresas = [...new Set(ativosDataGlobal.map(a => a.NOMEEMPRESA_NOVO ? a.NOMEEMPRESA_NOVO.trim() : '').filter(Boolean))].sort();
      }
      const empresaSelect = document.getElementById('empresaSelect');
      if (empresaSelect) empresaSelect.innerHTML = '<option value="">Todas</option>' + empresas.map(e => `<option value="${e}">${e}</option>`).join('');
    }

    // Funções auxiliares para popular selects de período (mês/ano)
    // Note: período agora é selecionado por inputs de data individuais no index.html
    // (IDs: periodoInicio e periodoFim). A coleta e validação desses campos ocorre
    // diretamente no handler de submit abaixo.

    // Hook up event listeners quando o DOM estiver pronto
    document.addEventListener('DOMContentLoaded', () => {
      // Referências aos elementos do HTML necessários
      const ativosInput = document.getElementById('ativosCsv');
      const turmaSelect = document.getElementById('turmaSelect');
      const empresaSelect = document.getElementById('empresaSelect');
      const freqForm = document.getElementById('freqForm');
      const outputDiv = document.getElementById('output');

      // Quando o usuário seleciona o CSV de "Ativos" carregamos e
      // populamos as listas de turma/empresa para filtros.
      if (ativosInput) {
        ativosInput.addEventListener('change', async function (e) {
          // Pega o primeiro arquivo selecionado (se houver múltiplos)
          const file = e.target.files[0];
          if (!file) return;
          try {
            // Leitura com heurística de encoding quando AppIO estiver disponível
            const ativosText = (typeof AppIO !== 'undefined' && AppIO.readFileAsText) ? await AppIO.readFileAsText(file) : await readFileAsTextFallback(file);
            // Parser: converte CSV em array de objetos (header-aware)
            ativosDataGlobal = (typeof AppCSV !== 'undefined' && AppCSV.parseAtivos) ? AppCSV.parseAtivos(ativosText) : Papa.parse(ativosText, { header: true, skipEmptyLines: true, delimiter: ';' }).data;

            // Extraímos as turmas que começam com 'APR' (convenção usada no projeto)
            const turmas = [...new Set(ativosDataGlobal
              .map(a => a.CODTURMA ? a.CODTURMA.trim() : '')
              .filter(Boolean)
              .filter(t => t.toUpperCase().startsWith('APR'))
            )].sort();

            // Popula select de turmas com opção 'Todas' + cada turma encontrada
            if (turmaSelect) turmaSelect.innerHTML = '<option value="">Todas</option>' + turmas.map(t => `<option value="${t}">${t}</option>`).join('');
            // Atualiza lista de empresas com base na seleção (inicialmente vazio -> todas)
            atualizarEmpresasPorTurma('');
            if (outputDiv) outputDiv.innerHTML = `<p>Foram encontradas um total de ${turmas.length} turmas no Programa de Aprendizagem Industrial.</p>`;
            // Note: os selects de mês/ano foram substituídos por inputs de data no index.html
          } catch (error) {
            // Em caso de erro na leitura/parsing, mostramos mensagem e logamos no console
            console.error('Erro ao ler o arquivo CSV:', error);
            if (outputDiv) outputDiv.innerHTML = `<p style="color:red"><b>Erro ao processar o arquivo CSV:</b> ${error.message}</p>`;
          }
        });
      }

      // Novo: leitura opcional do arquivo Empresa.CSV
      const empresaInput = document.getElementById('empresaCsv');
      if (empresaInput) {
        empresaInput.addEventListener('change', async function (e) {
          const file = e.target.files[0];
          if (!file) return;
          try {
            const text = (typeof AppIO !== 'undefined' && AppIO.readFileAsText) ? await AppIO.readFileAsText(file) : await readFileAsTextFallback(file);
            // Reuso de AppCSV.parseAtivos para parsear o CSV (header-aware)
            empresaDataGlobal = (typeof AppCSV !== 'undefined' && AppCSV.parseAtivos) ? AppCSV.parseAtivos(text) : Papa.parse(text, { header: true, skipEmptyLines: true, delimiter: ';' }).data;
            if (typeof window !== 'undefined') window.empresaDataGlobal = empresaDataGlobal;
            if (APP_DEBUG) console.log('[DEBUG] empresaDataGlobal sample:', empresaDataGlobal.slice(0,3));
            if (outputDiv) outputDiv.innerHTML = '<p>Arquivo de Empresa carregado com sucesso (será usado para detectar faltas justificadas).</p>';
            // após carregar os registros da empresa, atualizamos os selects de ano
            // Função defensiva: pode não existir em builds antigos, então chamamos somente se disponível
            try {
              if (typeof popularAnosFromEmpresaData === 'function') {
                popularAnosFromEmpresaData();
              } else {
                // Implementação leve e segura: tenta popular selects/estado caso existam elementos específicos
                // Extrai anos únicos da coluna DATA (tolerante a vários formatos)
                const anos = new Set();
                (empresaDataGlobal || []).forEach(rec => {
                  try {
                    const raw = rec.DATA || rec.Data || rec.data || rec.DATAFREQ || rec.DATA_FREQUENCIA || rec.DATA_F;
                    if (!raw) return;
                    const s = String(raw).trim();
                    // tenta extrair ano com regex
                    const m = s.match(/(20\d{2}|19\d{2})/);
                    if (m) anos.add(m[1]);
                  } catch (e) { /* ignore malformed record */ }
                });
                // Caso exista um select de anos (por convenção id 'anoSelect' ou 'periodoAno'), atualizamos
                const anoSelect = document.getElementById('anoSelect') || document.getElementById('periodoAno');
                if (anoSelect && anos.size) {
                  // limpa e adiciona opções
                  anoSelect.innerHTML = '<option value="">Todos</option>' + Array.from(anos).sort().map(a => `<option value="${a}">${a}</option>`).join('');
                }
              }
            } catch (e) {
              if (APP_DEBUG) console.warn('Erro ao popular anos a partir de Empresa.CSV', e);
            }
          } catch (err) {
            console.error('Erro ao ler Empresa.CSV', err);
            if (outputDiv) outputDiv.innerHTML = `<p style="color:red"><b>Erro ao ler Empresa.CSV:</b> ${err.message}</p>`;
          }
        });
      }

      // Quando o usuário troca a turma selecionada, atualizamos as empresas
      if (turmaSelect) {
        turmaSelect.addEventListener('change', function (e) {
          const turmaSelecionada = e.target.value.trim();
          atualizarEmpresasPorTurma(turmaSelecionada);
        });
      }

      // Comportamento do componente de seleção de intervalo (popover)
      const periodoRangeBtn = document.getElementById('periodoRangeBtn');
      const periodoPopover = document.getElementById('periodoPopover');
      const popoverInicio = document.getElementById('popoverInicio');
      const popoverFim = document.getElementById('popoverFim');
      const periodoInicioHidden = document.getElementById('periodoInicio');
      const periodoFimHidden = document.getElementById('periodoFim');
      const popoverApply = document.getElementById('periodoPopoverApply');
      const popoverCancel = document.getElementById('periodoPopoverCancel');

      const formatDisplayRange = (isoStart, isoEnd) => {
        if (!isoStart && !isoEnd) return '';
        // Parse ISO date (YYYY-MM-DD) into a local Date to avoid UTC parsing that
        // can shift the day backward in negative time zones (e.g., Brazil UTC-3).
        const parseIsoToLocal = (iso) => {
          if (!iso) return null;
          // Match plain YYYY-MM-DD
          const m = String(iso).trim().match(/^(\d{4})-(\d{2})-(\d{2})$/);
          if (m) {
            const y = parseInt(m[1], 10);
            const mo = parseInt(m[2], 10) - 1;
            const da = parseInt(m[3], 10);
            return new Date(y, mo, da);
          }
          // Fallback to Date parsing for other formats
          const d = new Date(iso);
          return isNaN(d.getTime()) ? null : d;
        };
        const fmt = (iso) => {
            if (!iso) return '';
            const d = parseIsoToLocal(iso);
            if (!d) return iso;
            const dd = String(d.getDate()).padStart(2,'0');
            const mm = String(d.getMonth()+1).padStart(2,'0');
            const yy = d.getFullYear();
            return `${dd}/${mm}/${yy}`;
          };
        if (isoStart && isoEnd) return `${fmt(isoStart)} - ${fmt(isoEnd)}`;
        if (isoStart) return `${fmt(isoStart)} - `;
        return ` - ${fmt(isoEnd)}`;
      };

      const openPopover = () => { if (periodoPopover) periodoPopover.style.display = 'block'; };
      const closePopover = () => { if (periodoPopover) periodoPopover.style.display = 'none'; };

  if (periodoRangeBtn) periodoRangeBtn.addEventListener('click', (ev) => { ev.preventDefault(); openPopover(); });

      // Apply: copia valores do popover para os hidden inputs e atualiza texto
      if (popoverApply) popoverApply.addEventListener('click', () => {
        const s = popoverInicio.value || '';
        const e = popoverFim.value || '';
        if (periodoInicioHidden) periodoInicioHidden.value = s;
        if (periodoFimHidden) periodoFimHidden.value = e;
        // exibe o intervalo no botão (texto curto) para feedback ao usuário
        try { if (periodoRangeBtn) periodoRangeBtn.textContent = `📅 ${formatDisplayRange(s, e)}`; } catch (ex) {}
        closePopover();
      });

      // Cancel: fecha sem alterar os hidden inputs
      if (popoverCancel) popoverCancel.addEventListener('click', () => { closePopover(); });

      // Close popover ao clicar fora
      document.addEventListener('click', (ev) => {
        if (!periodoPopover) return;
        const target = ev.target;
        if (periodoPopover.contains(target) || periodoRangeBtn === target) return;
        closePopover();
      });

      // Handler principal do formulário: quando o usuário clica em Gerar/Enviar
      if (freqForm) {
        freqForm.addEventListener('submit', async function (e) {
          // Prevenir submissão padrão de formulário
          e.preventDefault();

          // Ler arquivos selecionados nos inputs (novamente para garantir acesso)
          const ativosFile = document.getElementById('ativosCsv').files[0];
          // Nesta nova lógica não usamos mais arquivo de planilha de frequência;
          // o arquivo `Empresa.CSV` é a fonte primária. As informações devem ter sido
          // carregadas anteriormente via input #empresaCsv e estão em empresaDataGlobal.
          const turmaFiltro = (turmaSelect && turmaSelect.value) ? turmaSelect.value.trim() : '';
          const empresaFiltro = (empresaSelect && empresaSelect.value) ? empresaSelect.value.trim() : '';

          // Validação rápida: ativo CSV é obrigatório; Empresa.CSV também
          if (!ativosFile) {
            alert('Selecione o arquivo Ativos (CSV).');
            return;
          }
          if (!window.empresaDataGlobal || !Array.isArray(window.empresaDataGlobal) || window.empresaDataGlobal.length === 0) {
            alert('Selecione o arquivo Empresa (CSV) com registros de frequência/justificativas.');
            return;
          }
          if (outputDiv) outputDiv.innerHTML = 'Processando arquivos...';

          // Fluxo principal quando o formulário é enviado pelo usuário.
          // Passos:
          // 1) Ler e parsear CSV dos Ativos
          // 2) Ler planilha de frequência (XLS/XLSX)
          // 3) Chamar AppProcessor para cruzar e contar
          // 4) Construir 'saida' e delegar para AppExporter
          try {
            // Leitura do CSV (com heurística de encoding via AppIO quando disponível)
            const ativosText = (typeof AppIO !== 'undefined' && AppIO.readFileAsText) ? await AppIO.readFileAsText(ativosFile) : await readFileAsTextFallback(ativosFile);
            let ativosFiltrados = (typeof AppCSV !== 'undefined' && AppCSV.parseAtivos) ? AppCSV.parseAtivos(ativosText) : Papa.parse(ativosText, { header: true, skipEmptyLines: true, delimiter: ';' }).data;

            // Aplicação dos filtros selecionados pelo usuário
            if (turmaFiltro) ativosFiltrados = ativosFiltrados.filter(a => a.CODTURMA && a.CODTURMA.trim() === turmaFiltro);
            if (empresaFiltro) ativosFiltrados = ativosFiltrados.filter(a => a.NOMEEMPRESA_NOVO && a.NOMEEMPRESA_NOVO.trim() === empresaFiltro);

            // Se não sobrar nenhum aluno após filtros, informamos e abortamos
            if (ativosFiltrados.length === 0) {
              if (outputDiv) outputDiv.innerHTML = '<p style="color:red; font-weight: bold;">Nenhum aluno encontrado após a aplicação dos filtros.</p>';
              return;
            }

            // Agora usamos a nova rotina de processamento que consome Empresa.CSV
            let processamentoResult = null;
            if (typeof AppProcessor !== 'undefined' && AppProcessor.processEmpresaFrequency) {
              try {
                // coletar período selecionado como intervalo por data (DD/MM/YYYY)
                const startDateInput = document.getElementById('periodoInicio') ? document.getElementById('periodoInicio').value : '';
                const endDateInput = document.getElementById('periodoFim') ? document.getElementById('periodoFim').value : '';
                // HTML date inputs retornam valor no formato 'YYYY-MM-DD'. Mantemos esse formato
                // e o processador aceitará ISO ou dd/mm/yyyy. Também preservamos compatibilidade
                // com o formato antigo caso queira passar start/end em MM/YYYY.
                const period = { startDate: startDateInput || null, endDate: endDateInput || null };
                processamentoResult = await AppProcessor.processEmpresaFrequency({ ativosFiltrados, turmaFiltro, empresaFiltro, empresaRecords: window.empresaDataGlobal, options: { period } });
              } catch (err) {
                console.warn('AppProcessor.processEmpresaFrequency failed', err);
                processamentoResult = null;
              }
            } else {
              throw new Error('Processador para Empresa.CSV (processEmpresaFrequency) não disponível.');
            }

            // Variáveis que receberão o resultado do processamento
            let alunosMap = {};
            let frequencias = {};
            let monthYearText = '';
            let validDateCols = [];
            let dateColToDay = {};

            // Se o processamento ocorreu, extraímos os mapas necessários
            if (processamentoResult) {
              alunosMap = processamentoResult.alunosMap || {};
              frequencias = processamentoResult.frequencias || {};
              monthYearText = processamentoResult.monthYearText || '';
              validDateCols = processamentoResult.validDateCols || [];
              dateColToDay = processamentoResult.dateColToDay || {};
            } else {
              // Deve ser raro — o AppProcessor existe para evitar lógica duplicada.
              throw new Error('Processamento inline não implementado no UI; habilite AppProcessor');
            }

            // companyText resolution: prefer filtro de empresa, senão pega a primeira encontrada
            let companyText = (empresaFiltro && empresaFiltro.length) ? empresaFiltro : '';
            if (!companyText && Array.isArray(ativosFiltrados) && ativosFiltrados.length) {
              const first = ativosFiltrados.find(x => x.NOMEEMPRESA_NOVO && String(x.NOMEEMPRESA_NOVO).trim());
              if (first && first.NOMEEMPRESA_NOVO) companyText = String(first.NOMEEMPRESA_NOVO).trim();
            }

            // build output rows: transformamos os mapas em um array `saida` de objetos
            const saida = [];
            for (const raStr in alunosMap) {
              const ra = parseInt(raStr, 10);
              const alunoInfo = alunosMap[ra];
              const freqInfo = frequencias[ra] || { faltasJust: 0, faltasNaoJust: 0, atrasos: 0 };
              // total de horas de ausência = horas de atraso + faltas * 4 (convenção)
              const totalAusenciaHoras = (freqInfo.atrasos || 0) + ((freqInfo.faltasNaoJust || 0) + (freqInfo.faltasJust || 0)) * 4;

              // sanitize textual fields to avoid broken characters and layout issues
              const sanitize = (v) => (typeof AppUtils !== 'undefined' && AppUtils.sanitizeText) ? AppUtils.sanitizeText(v) : (v ? String(v).trim() : '');
              const alunoSan = sanitize(alunoInfo.ALUNO);
              const praticaSan = sanitize(alunoInfo.PRATICA);
              const cursoSan = sanitize(alunoInfo.CURSO);
              const turmaSan = sanitize(alunoInfo.CODTURMA);

              const rowObj = {
                mes: (alunoInfo.DTINICIAL || '').split('/')[1] || '',
                inicio: alunoInfo.DTINICIAL,
                termino: alunoInfo.DTFINAL,
                turma: turmaSan,
                aluno: alunoSan,
                pratica: praticaSan,
                curso: cursoSan,
                faltasJustCount: freqInfo.faltasJust,
                faltasJustDays: (freqInfo.faltasJustDays && freqInfo.faltasJustDays.length) ? freqInfo.faltasJustDays.join(', ') : '',
                faltasNaoJustCount: freqInfo.faltasNaoJust,
                faltasNaoJustDays: (freqInfo.faltasNaoJustDays && freqInfo.faltasNaoJustDays.length) ? freqInfo.faltasNaoJustDays.join(', ') : '',
                horasAtraso: freqInfo.atrasos,
                atrasosDays: (freqInfo.atrasosDays && freqInfo.atrasosDays.length) ? freqInfo.atrasosDays.join(', ') : '',
                totalAusenciaHoras: totalAusenciaHoras
              };
              saida.push(rowObj);
            }

            // Se for relatório por empresa (turma selecionada, empresa não), ordenamos por empresa
            const perEmpresaReport = (turmaFiltro && turmaFiltro.length > 0) && (!empresaFiltro || empresaFiltro.length === 0);
            if (perEmpresaReport) {
              saida.sort((a, b) => { const A = (a.empresa || '').toUpperCase(); const B = (b.empresa || '').toUpperCase(); if (A < B) return -1; if (A > B) return 1; return 0; });
            }

            if (saida.length === 0) {
              if (outputDiv) outputDiv.innerHTML = '<p style="color:red"><b>Nenhum dado cruzado encontrado após a filtragem.</b></p>';
              return;
            }

            // Delegamos a exportação para AppExporter, que monta o XLSX e aciona o download
            const exporterOptions = { saida, perEmpresaReport, monthYearText, turmaFiltro, empresaFiltro, companyText, debug: APP_DEBUG };
            if (typeof AppExporter !== 'undefined' && AppExporter.buildAndDownloadWorkbook) {
              try {
                const finalName = await AppExporter.buildAndDownloadWorkbook(exporterOptions);
                if (APP_DEBUG) console.log('[DEBUG] Final filename (exporter):', finalName);
                if (outputDiv) outputDiv.innerHTML = '<p style="color:green"><b>Relatório gerado com sucesso!</b></p>';
              } catch (ex) {
                console.warn('Exporter failed:', ex);
                if (outputDiv) outputDiv.innerHTML = '<p style="color:red"><b>Erro ao exportar o relatório. Verifique o console.</b></p>';
              }
            } else {
              // Mensagem de diagnóstico avançado quando o exportador não estiver carregado
              console.error('AppExporter não disponível; verifique se src/exporter.js foi carregado.');
              try {
                console.log('window.AppExporter ===', window.AppExporter);
                // Tenta encontrar a tag <script> responsável por carregar o exportador
                const scripts = Array.from(document.getElementsByTagName('script'));
                const exporterScript = scripts.find(s => s.src && (s.src.endsWith('/src/exporter.js') || s.src.indexOf('src/exporter.js') !== -1));
                if (exporterScript) {
                  console.log('Encontrado tag <script> para exporter:', exporterScript.src, exporterScript);
                } else {
                  console.log('Nenhuma tag <script> encontrada com src exportador (procure por src/exporter.js)');
                }
                // Tenta buscar entradas de recurso na API de performance para confirmar o fetch
                try {
                  const perf = performance.getEntriesByType('resource') || [];
                  const exportEntry = perf.find(p => p.name && p.name.indexOf('src/exporter.js') !== -1);
                  console.log('Performance resource entry for exporter (if any):', exportEntry || 'nenhum');
                } catch (pe) {
                  console.log('Performance lookup falhou:', pe);
                }
              } catch (diagErr) {
                console.log('Erro ao executar diagnósticos do exporter:', diagErr);
              }
              if (outputDiv) outputDiv.innerHTML = '<p style="color:red"><b>Exportador não carregado.</b> Verifique o Console (F12) e a aba Network para `src/exporter.js`, depois recarregue a página.</p>';
            }

          } catch (error) {
            // Captura qualquer erro do fluxo principal e informa o usuário
            console.error('Ocorreu um erro durante o processamento:', error);
            if (outputDiv) outputDiv.innerHTML = `<p style="color:red"><b>Ocorreu um erro:</b> ${error.message}. Verifique o console do navegador para mais detalhes.</p>`;
          }
        });
      }
    });

    // expose for debugging if needed
    global.AppUI = global.AppUI || {};
    global.AppUI.VERSION = '1.0.0-modular';

  })(window);
