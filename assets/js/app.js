/**
 * PAINEL BI — BALANÇO ASCOM 2026
 * Lógica principal da aplicação, filtros, gerenciamento de gráficos e parser XLSX
 */

(function () {
  'use strict';

  // Cores do Manual de Identidade Visual
  const CORES = {
    vermelho: '#CC2229',
    verde: '#9FC54D',
    grafite: '#58595B',
    rosaClaro: '#FDE7DC',
    verdeClaro: '#F1F7E8',
    cinzaClaro: '#E6E7E9',
    azul: '#1D3557',
    verdeInstitucional: '#148441',
    terracota: '#E07A5F',
    amarelo: '#FFBD2A',
    branco: '#FBFBFB',
    grafiteEscuro: '#2F3031'
  };

  // Estado da Aplicação
  const estado = {
    abaAtiva: 'visao-geral',
    mesFiltro: 'todos', // 'todos' ou 0..7
    areaFiltro: 'todas',
    buscaDetalhes: '',
    paginaAtual: 1,
    linhasPorPagina: 15,
    dados: window.DADOS_PAINEL || null
  };

  // Instâncias dos Gráficos (para destruir e recriar com segurança)
  const graficos = {};

  // Formatação de números padrão brasileiro
  function formataNumero(num) {
    if (num === null || num === undefined || isNaN(num)) return '0';
    return Number(num).toLocaleString('pt-BR');
  }

  // Inicialização
  document.addEventListener('DOMContentLoaded', () => {
    configurarNavegacao();
    configurarFiltros();
    configurarUploadXLSX();
    configurarTabelaDetalhes();
    configurarExpansaoGraficos();
    renderizarTudo();
  });

  // Alternância de Abas (Tabs)
  function configurarNavegacao() {
    const tabs = document.querySelectorAll('.tab-pill');
    tabs.forEach(tab => {
      tab.addEventListener('click', (e) => {
        tabs.forEach(t => t.classList.remove('ativo'));
        tab.classList.add('ativo');

        const alvo = tab.getAttribute('data-tab');
        estado.abaAtiva = alvo;

        document.querySelectorAll('.view-painel').forEach(view => {
          view.classList.remove('ativo');
        });

        const viewAlvo = document.getElementById(`view-${alvo}`);
        if (viewAlvo) {
          viewAlvo.classList.add('ativo');
        }

        renderizarAbaAtiva();
      });
    });
  }

  // Filtros Globais
  function configurarFiltros() {
    const selectMes = document.getElementById('filtro-mes');
    const selectArea = document.getElementById('filtro-area');
    const btnLimpar = document.getElementById('btn-limpar-filtros');

    if (selectMes) {
      selectMes.addEventListener('change', (e) => {
        estado.mesFiltro = e.target.value === 'todos' ? 'todos' : parseInt(e.target.value, 10);
        renderizarTudo();
      });
    }

    if (selectArea) {
      selectArea.addEventListener('change', (e) => {
        estado.areaFiltro = e.target.value;
        renderizarTudo();
      });
    }

    if (btnLimpar) {
      btnLimpar.addEventListener('click', () => {
        if (selectMes) selectMes.value = 'todos';
        if (selectArea) selectArea.value = 'todas';
        estado.mesFiltro = 'todos';
        estado.areaFiltro = 'todas';
        renderizarTudo();
      });
    }
  }

  // Renderização Global
  function sincronizarPeriodosUI() {
    const d = estado.dados;
    if (!d || !d.meses || !d.meses.length) return;

    const primeiroNome = d.mesesNomes[0] || d.meses[0];
    const ultimoNome = d.mesesNomes[d.mesesNomes.length - 1] || d.meses[d.meses.length - 1];
    const primeiroSigla = d.meses[0];
    const ultimoSigla = d.meses[d.meses.length - 1];

    const elBadge = document.getElementById('badge-periodo-topo');
    if (elBadge) elBadge.textContent = `Período: ${primeiroNome} a ${ultimoNome} • 2026`;

    const elTitGeral = document.getElementById('titulo-visao-geral');
    if (elTitGeral) elTitGeral.textContent = `Visão Geral — ${primeiroNome} a ${ultimoNome} 2026`;

    const elSubDist = document.getElementById('subtitulo-distribuicao-areas');
    if (elSubDist) elSubDist.textContent = `Proporção de entrega de cada núcleo no período ${primeiroSigla}–${ultimoSigla}`;

    const elSubDesign = document.getElementById('subtitulo-prod-design');
    if (elSubDesign) elSubDesign.textContent = `Comparativo acumulado no período de ${primeiroNome} a ${ultimoNome}`;

    const elTitIg = document.getElementById('titulo-instagram');
    if (elTitIg) elTitIg.textContent = `Instagram Institucional — ${primeiroSigla} a ${ultimoSigla} 2026`;

    const elTitIgEv = document.getElementById('titulo-ig-evolucao');
    if (elTitIgEv) elTitIgEv.textContent = `Evolução Mensal por Formato (${primeiroSigla} a ${ultimoSigla})`;

    const selectMes = document.getElementById('filtro-mes');
    if (selectMes) {
      const valorAtual = selectMes.value;
      selectMes.innerHTML = `<option value="todos">Todos (${primeiroSigla} a ${ultimoSigla})</option>`;
      d.meses.forEach((sigla, idx) => {
        const nomeMes = d.mesesNomes[idx] || sigla;
        const opt = document.createElement('option');
        opt.value = String(idx);
        opt.textContent = `${nomeMes} (${sigla.toUpperCase()})`;
        selectMes.appendChild(opt);
      });
      if (valorAtual === 'todos' || (Number(valorAtual) >= 0 && Number(valorAtual) < d.meses.length)) {
        selectMes.value = valorAtual;
      } else {
        selectMes.value = 'todos';
        estado.mesFiltro = 'todos';
      }
    }
  }

  function renderizarTudo() {
    if (!estado.dados) return;
    sincronizarPeriodosUI();
    renderizarKPIsVisaoGeral();
    renderizarKPIsProducao();
    renderizarKPIsInstagram();
    renderizarKPIsSiteNewsletter();
    renderizarAbaAtiva();
    renderizarTabelaDetalhada();
  }

  function renderizarAbaAtiva() {
    if (!estado.dados) return;

    // Aguarda próximo ciclo de render para tamanhos de canvas corretos
    setTimeout(() => {
      switch (estado.abaAtiva) {
        case 'visao-geral':
          renderizarGraficosVisaoGeral();
          break;
        case 'producao':
          renderizarGraficosProducao();
          break;
        case 'instagram':
          renderizarGraficosInstagram();
          break;
        case 'site-newsletter':
          renderizarGraficosSiteNewsletter();
          break;
        case 'dados-detalhados':
          renderizarTabelaDetalhada();
          break;
        case 'metodologia':
          // Metodologia documental
          break;
      }
    }, 50);
  }

  // Helper para somar arrays ou pegar mês filtrado
  function obterValorSerie(arrayValores) {
    if (!arrayValores || !Array.isArray(arrayValores)) return 0;
    if (estado.mesFiltro === 'todos') {
      return arrayValores.reduce((acc, v) => acc + (Number(v) || 0), 0);
    }
    return Number(arrayValores[estado.mesFiltro]) || 0;
  }

  // Destruir gráfico existente
  function destruirGrafico(nome) {
    if (graficos[nome]) {
      graficos[nome].destroy();
      delete graficos[nome];
    }
  }

  // =========================================================================
  // 1. VISÃO GERAL (PAINEL PRINCIPAL)
  // =========================================================================
  function renderizarKPIsVisaoGeral() {
    const d = estado.dados;
    const rm = d.resumoMensal;

    const totalProd = obterValorSerie(rm.totalSemAcessos);
    const totalTexto = obterValorSerie(rm.producaoTexto);
    const totalDesign = obterValorSerie(rm.producaoDesign);
    const totalAudio = obterValorSerie(rm.producaoAudiovisual);
    const totalInsta = obterValorSerie(rm.instagram);
    const totalSiteMat = obterValorSerie(rm.siteMaterias);
    const totalNewsEd = obterValorSerie(rm.newsletterEdicoes);
    const totalNewsNotas = obterValorSerie(rm.newsletterNotas);
    const totalAcessos = obterValorSerie(rm.siteAcessos);

    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = formataNumero(val);
    };

    const setRawText = (id, txt) => {
      const el = document.getElementById(id);
      if (el) el.textContent = txt;
    };

    const formataPct = (parte, todo) => {
      if (!todo) return '0,0%';
      return ((parte / todo) * 100).toFixed(1).replace('.', ',') + '%';
    };

    setText('kpi-geral-total-prod', totalProd);
    setText('kpi-geral-texto', totalTexto);
    setText('kpi-geral-design', totalDesign);
    setText('kpi-geral-audio', totalAudio);
    setText('kpi-geral-instagram', totalInsta);
    setText('kpi-geral-site-mat', totalSiteMat);
    setText('kpi-geral-news-ed', totalNewsEd);
    setText('kpi-geral-news-notas', totalNewsNotas);
    setText('kpi-geral-acessos', totalAcessos);

    setRawText('kpi-geral-texto-pct', `${formataPct(totalTexto, totalProd)} do volume`);
    setRawText('kpi-geral-design-pct', `${formataPct(totalDesign, totalProd)} do volume`);
    setRawText('kpi-geral-audio-pct', `${formataPct(totalAudio, totalProd)} do volume`);

    const numMeses = (d.meses && d.meses.length) ? d.meses.length : 1;
    if (estado.mesFiltro === 'todos') {
      setRawText('kpi-geral-instagram-media', `Média: ${formataNumero(Math.round(totalInsta / numMeses))} / mês`);
      setRawText('kpi-geral-site-mat-media', `Média: ${formataNumero(Math.round(totalSiteMat / numMeses))} / mês`);
    } else {
      const nomeMes = d.mesesNomes[estado.mesFiltro] || '';
      setRawText('kpi-geral-instagram-media', `Mês de ${nomeMes}`);
      setRawText('kpi-geral-site-mat-media', `Mês de ${nomeMes}`);
    }

    const elSubAcessos = document.getElementById('kpi-geral-acessos-sub');
    if (elSubAcessos) {
      if (estado.mesFiltro === 'todos') {
        const media = Math.round(totalAcessos / numMeses);
        elSubAcessos.textContent = `Média mensal: ${formataNumero(media)} acessos`;
      } else {
        elSubAcessos.textContent = `Mês de ${d.mesesNomes[estado.mesFiltro]}`;
      }
    }
  }

  function renderizarGraficosVisaoGeral() {
    const d = estado.dados;
    const rm = d.resumoMensal;
    const meses = d.meses;

    // 1. Evolução Mensal por Área
    destruirGrafico('evolucaoAreas');
    const ctx1 = document.getElementById('chart-evolucao-areas');
    if (ctx1) {
      graficos['evolucaoAreas'] = new Chart(ctx1, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Texto',
              data: rm.producaoTexto,
              backgroundColor: CORES.vermelho,
              borderRadius: 6
            },
            {
              label: 'Design',
              data: rm.producaoDesign,
              backgroundColor: CORES.verde,
              borderRadius: 6
            },
            {
              label: 'Audiovisual',
              data: rm.producaoAudiovisual,
              backgroundColor: CORES.terracota,
              borderRadius: 6
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'top', labels: { boxWidth: 12, font: { weight: 600 } } },
            tooltip: {
              callbacks: {
                footer: (items) => {
                  const sum = items.reduce((a, b) => a + b.parsed.y, 0);
                  return `Total Produção: ${formataNumero(sum)}`;
                }
              }
            }
          },
          scales: {
            x: { stacked: true, grid: { display: false } },
            y: { stacked: true, grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // 2. Distribuição da Produção (Donut)
    destruirGrafico('distribuicaoAreas');
    const ctx2 = document.getElementById('chart-distribuicao-areas');
    if (ctx2) {
      const somaTexto = rm.producaoTexto.reduce((a, b) => a + b, 0);
      const somaDesign = rm.producaoDesign.reduce((a, b) => a + b, 0);
      const somaAudio = rm.producaoAudiovisual.reduce((a, b) => a + b, 0);

      graficos['distribuicaoAreas'] = new Chart(ctx2, {
        type: 'doughnut',
        data: {
          labels: ['Texto', 'Design', 'Audiovisual'],
          datasets: [
            {
              data: [somaTexto, somaDesign, somaAudio],
              backgroundColor: [CORES.vermelho, CORES.verde, CORES.terracota],
              borderWidth: 2,
              borderColor: '#FFFFFF'
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'bottom', labels: { boxWidth: 14, font: { weight: 600 } } },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const val = ctx.raw || 0;
                  const total = somaTexto + somaDesign + somaAudio;
                  const pct = ((val / total) * 100).toFixed(1);
                  return ` ${ctx.label}: ${formataNumero(val)} peças (${pct}%)`;
                }
              }
            }
          },
          cutout: '68%'
        }
      });
    }

    // 3. Produção Mensal Total (Barras)
    destruirGrafico('producaoMensalTotal');
    const ctx3 = document.getElementById('chart-producao-mensal-total');
    if (ctx3) {
      graficos['producaoMensalTotal'] = new Chart(ctx3, {
        type: 'line',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Total de Peças Produzidas (Sem Acessos)',
              data: rm.totalSemAcessos,
              borderColor: CORES.grafiteEscuro,
              backgroundColor: 'rgba(88, 89, 91, 0.12)',
              fill: true,
              tension: 0.35,
              borderWidth: 3,
              pointBackgroundColor: CORES.vermelho,
              pointRadius: 5,
              pointHoverRadius: 7
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false }
          },
          scales: {
            x: { grid: { display: false } },
            y: { grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // 4. Matérias Publicadas vs Acessos ao Site (Eixos Separados)
    destruirGrafico('materiasVsAcessos');
    const ctx4 = document.getElementById('chart-materias-vs-acessos');
    if (ctx4) {
      graficos['materiasVsAcessos'] = new Chart(ctx4, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            {
              type: 'bar',
              label: 'Matérias Publicadas (un)',
              data: rm.siteMaterias,
              backgroundColor: CORES.verdeInstitucional,
              yAxisID: 'yMaterias',
              borderRadius: 6,
              order: 2
            },
            {
              type: 'line',
              label: 'Acessos ao Site (visitas)',
              data: rm.siteAcessos,
              borderColor: CORES.azul,
              backgroundColor: CORES.azul,
              tension: 0.3,
              borderWidth: 3,
              yAxisID: 'yAcessos',
              pointRadius: 4,
              order: 1
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'top', labels: { boxWidth: 12, font: { weight: 600 } } }
          },
          scales: {
            x: { grid: { display: false } },
            yMaterias: {
              type: 'linear',
              position: 'left',
              title: { display: true, text: 'Matérias' },
              grid: { color: CORES.cinzaClaro }
            },
            yAcessos: {
              type: 'linear',
              position: 'right',
              title: { display: true, text: 'Acessos' },
              grid: { display: false }
            }
          }
        }
      });
    }
  }

  // =========================================================================
  // 2. PAINEL DE PRODUÇÃO (TEXTO, AUDIOVISUAL, DESIGN)
  // =========================================================================
  function renderizarKPIsProducao() {
    const d = estado.dados;
    const pt = d.producaoTexto;
    const pa = d.producaoAudiovisual;
    const pd = d.producaoDesign;

    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = formataNumero(val);
    };

    // Totais dos núcleos
    const elTotTexto = document.getElementById('prod-total-texto');
    if (elTotTexto) elTotTexto.textContent = `Total: ${formataNumero(obterValorSerie(d.resumoMensal.producaoTexto))} produções`;

    const elTotAudio = document.getElementById('prod-total-audiovisual');
    if (elTotAudio) elTotAudio.textContent = `Total: ${formataNumero(obterValorSerie(d.resumoMensal.producaoAudiovisual))} produções`;

    const elTotDesign = document.getElementById('prod-total-design');
    if (elTotDesign) elTotDesign.textContent = `Total: ${formataNumero(obterValorSerie(d.resumoMensal.producaoDesign))} produções`;

    // Texto
    setText('prod-txt-materias', obterValorSerie(pt.materias));
    setText('prod-txt-notas', obterValorSerie(pt.notasNewsletter));
    setText('prod-txt-edicoes', obterValorSerie(pt.edicoes));
    setText('prod-txt-legendas', obterValorSerie(pt.legendas));
    setText('prod-txt-roteiros', obterValorSerie(pt.roteiros));

    // Audiovisual
    setText('prod-aud-reels', obterValorSerie(pa.reels));
    setText('prod-aud-stories', obterValorSerie(pa.stories));
    setText('prod-aud-boletins', obterValorSerie(pa.boletins));
    setText('prod-aud-videos', obterValorSerie(pa.videosInstitucionais));

    // Design
    setText('prod-des-cards', obterValorSerie(pd.cards));
    setText('prod-des-carrosseis', obterValorSerie(pd.carrosseis));
    setText('prod-des-cartilhas', obterValorSerie(pd.cartilhas));
    setText('prod-des-crachas', obterValorSerie(pd.crachas));
    setText('prod-des-assinaturas', obterValorSerie(pd.assinaturas));
    setText('prod-des-digitais', obterValorSerie(pd.digitais));
    setText('prod-des-fisicos', obterValorSerie(pd.fisicos));
    setText('prod-des-impressos', obterValorSerie(pd.impressos));
    setText('prod-des-alteracoes', obterValorSerie(pd.alteracoes));
  }

  function renderizarGraficosProducao() {
    const d = estado.dados;
    const meses = d.meses;

    // Gráfico de Texto
    destruirGrafico('prodTexto');
    const ctxT = document.getElementById('chart-prod-texto');
    if (ctxT) {
      graficos['prodTexto'] = new Chart(ctxT, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            { label: 'Notas Newsletter', data: d.producaoTexto.notasNewsletter, backgroundColor: CORES.vermelho, borderRadius: 4 },
            { label: 'Roteiros', data: d.producaoTexto.roteiros, backgroundColor: CORES.terracota, borderRadius: 4 },
            { label: 'Legendas', data: d.producaoTexto.legendas, backgroundColor: CORES.amarelo, borderRadius: 4 },
            { label: 'Matérias', data: d.producaoTexto.materias, backgroundColor: CORES.verdeInstitucional, borderRadius: 4 },
            { label: 'Edições', data: d.producaoTexto.edicoes, backgroundColor: CORES.azul, borderRadius: 4 }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'top', labels: { boxWidth: 10, font: { weight: 600 } } } },
          scales: {
            x: { stacked: true, grid: { display: false } },
            y: { stacked: true, grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // Gráfico Audiovisual
    destruirGrafico('prodAudio');
    const ctxA = document.getElementById('chart-prod-audiovisual');
    if (ctxA) {
      graficos['prodAudio'] = new Chart(ctxA, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            { label: 'Reels', data: d.producaoAudiovisual.reels, backgroundColor: CORES.vermelho, borderRadius: 6 },
            { label: 'Stories', data: d.producaoAudiovisual.stories, backgroundColor: CORES.amarelo, borderRadius: 6 },
            { label: 'Boletins FARCOM', data: d.producaoAudiovisual.boletins, backgroundColor: CORES.verde, borderRadius: 6 },
            { label: 'Vídeos Institucionais', data: d.producaoAudiovisual.videosInstitucionais, backgroundColor: CORES.azul, borderRadius: 6 }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'top', labels: { boxWidth: 10, font: { weight: 600 } } } },
          scales: {
            x: { grid: { display: false } },
            y: { grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // Gráfico de Design (Barras Horizontais com totais)
    destruirGrafico('prodDesign');
    const ctxD = document.getElementById('chart-prod-design');
    if (ctxD) {
      const soma = (arr) => arr.reduce((a, b) => a + b, 0);
      const labelsD = ['Digitais', 'Carrosséis', 'Físicos', 'Impressos', 'Assinaturas', 'Crachás', 'Cards', 'Alterações', 'Cartilhas'];
      const dataD = [
        soma(d.producaoDesign.digitais),
        soma(d.producaoDesign.carrosseis),
        soma(d.producaoDesign.fisicos),
        soma(d.producaoDesign.impressos),
        soma(d.producaoDesign.assinaturas),
        soma(d.producaoDesign.crachas),
        soma(d.producaoDesign.cards),
        soma(d.producaoDesign.alteracoes),
        soma(d.producaoDesign.cartilhas)
      ];

      graficos['prodDesign'] = new Chart(ctxD, {
        type: 'bar',
        data: {
          labels: labelsD,
          datasets: [
            {
              label: 'Total de Peças Produzidas',
              data: dataD,
              backgroundColor: [
                CORES.verdeInstitucional,
                CORES.verde,
                CORES.azul,
                CORES.terracota,
                CORES.amarelo,
                CORES.vermelho,
                '#6A8EAE',
                CORES.grafite,
                '#D95D39'
              ],
              borderRadius: 6
            }
          ]
        },
        options: {
          indexAxis: 'y',
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false } },
          scales: {
            x: { grid: { color: CORES.cinzaClaro } },
            y: { grid: { display: false } }
          }
        }
      });
    }
  }

  // =========================================================================
  // 3. PAINEL DO INSTAGRAM
  // =========================================================================
  function renderizarKPIsInstagram() {
    const d = estado.dados;
    const ig = d.instagram;

    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = formataNumero(val);
    };

    const totIg = obterValorSerie(ig.totalMensal);
    const totCar = obterValorSerie(ig.carrosseis);
    const totCrd = obterValorSerie(ig.cards);
    const totRel = obterValorSerie(ig.reels);
    const totSto = obterValorSerie(ig.stories);

    setText('kpi-ig-total', totIg);
    setText('kpi-ig-carrosseis', totCar);
    setText('kpi-ig-cards', totCrd);
    setText('kpi-ig-reels', totRel);
    setText('kpi-ig-stories', totSto);

    const setPct = (id, val) => {
      const el = document.getElementById(id);
      if (el) {
        const pct = totIg > 0 ? ((val / totIg) * 100).toFixed(1).replace('.', ',') : '0,0';
        el.textContent = `${pct}% do total`;
      }
    };
    setPct('kpi-ig-carrosseis-pct', totCar);
    setPct('kpi-ig-cards-pct', totCrd);
    setPct('kpi-ig-reels-pct', totRel);
    setPct('kpi-ig-stories-pct', totSto);
  }

  function renderizarGraficosInstagram() {
    const d = estado.dados;
    const ig = d.instagram;
    const meses = d.meses;

    // 1. Evolução Mensal do Instagram por Formato
    destruirGrafico('igEvolucao');
    const ctx1 = document.getElementById('chart-ig-evolucao');
    if (ctx1) {
      graficos['igEvolucao'] = new Chart(ctx1, {
        type: 'line',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Carrosséis',
              data: ig.carrosseis,
              borderColor: CORES.vermelho,
              backgroundColor: CORES.vermelho,
              tension: 0.3,
              borderWidth: 2.5,
              pointRadius: 4
            },
            {
              label: 'Reels',
              data: ig.reels,
              borderColor: CORES.verde,
              backgroundColor: CORES.verde,
              tension: 0.3,
              borderWidth: 2.5,
              pointRadius: 4
            },
            {
              label: 'Cards',
              data: ig.cards,
              borderColor: CORES.azul,
              backgroundColor: CORES.azul,
              tension: 0.3,
              borderWidth: 2.5,
              pointRadius: 4
            },
            {
              label: 'Stories',
              data: ig.stories,
              borderColor: CORES.amarelo,
              backgroundColor: CORES.amarelo,
              tension: 0.3,
              borderWidth: 2.5,
              pointRadius: 4
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'top', labels: { boxWidth: 12, font: { weight: 600 } } } },
          scales: {
            x: { grid: { display: false } },
            y: { grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // 2. Proporção de Formatos do Instagram
    destruirGrafico('igFormatos');
    const ctx2 = document.getElementById('chart-ig-formatos');
    if (ctx2) {
      const soma = (arr) => arr.reduce((a, b) => a + b, 0);
      const somaCarrossel = soma(ig.carrosseis);
      const somaReels = soma(ig.reels);
      const somaCards = soma(ig.cards);
      const somaStories = soma(ig.stories);
      const total = somaCarrossel + somaReels + somaCards + somaStories;

      graficos['igFormatos'] = new Chart(ctx2, {
        type: 'doughnut',
        data: {
          labels: ['Carrosséis', 'Reels', 'Cards', 'Stories'],
          datasets: [
            {
              data: [somaCarrossel, somaReels, somaCards, somaStories],
              backgroundColor: [CORES.vermelho, CORES.verde, CORES.azul, CORES.amarelo],
              borderWidth: 2,
              borderColor: '#FFFFFF'
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { position: 'bottom', labels: { boxWidth: 12, font: { weight: 600 } } },
            tooltip: {
              callbacks: {
                label: (ctx) => {
                  const val = ctx.raw || 0;
                  const pct = ((val / total) * 100).toFixed(1);
                  return ` ${ctx.label}: ${formataNumero(val)} (${pct}%)`;
                }
              }
            }
          },
          cutout: '65%'
        }
      });
    }

    // Tabela Compacta do Instagram
    const tbody = document.getElementById('tbody-instagram-tabela');
    if (tbody) {
      tbody.innerHTML = '';
      meses.forEach((mes, idx) => {
        const car = ig.carrosseis[idx] || 0;
        const crd = ig.cards[idx] || 0;
        const rel = ig.reels[idx] || 0;
        const sto = ig.stories[idx] || 0;
        const tot = ig.totalMensal[idx] || (car + crd + rel + sto);

        const tr = document.createElement('tr');
        tr.innerHTML = `
          <td><strong>${mes}</strong></td>
          <td>${formataNumero(car)}</td>
          <td>${formataNumero(crd)}</td>
          <td>${formataNumero(rel)}</td>
          <td>${formataNumero(sto)}</td>
          <td><span class="tag-tabela tag-area-instagram">${formataNumero(tot)}</span></td>
        `;
        tbody.appendChild(tr);
      });
    }
  }

  // =========================================================================
  // 4. PAINEL SITE & NEWSLETTER
  // =========================================================================
  function renderizarKPIsSiteNewsletter() {
    const d = estado.dados;
    const rm = d.resumoMensal;

    const setText = (id, val) => {
      const el = document.getElementById(id);
      if (el) el.textContent = formataNumero(val);
    };

    const mat = obterValorSerie(rm.siteMaterias);
    const ace = obterValorSerie(rm.siteAcessos);
    const edi = obterValorSerie(rm.newsletterEdicoes);
    const not = obterValorSerie(rm.newsletterNotas);
    const bol = obterValorSerie(rm.farcomBoletins);

    setText('kpi-sn-site-materias', mat);
    setText('kpi-sn-site-acessos', ace);
    setText('kpi-sn-news-edicoes', edi);
    setText('kpi-sn-news-notas', not);
    setText('kpi-sn-farcom-boletins', bol);

    // Média de notas por edição
    const elMedia = document.getElementById('kpi-sn-news-media');
    if (elMedia) {
      if (edi > 0) {
        elMedia.textContent = `Média: ${(not / edi).toFixed(1)} notas por edição`;
      } else {
        elMedia.textContent = 'Sem edições no período selecionado';
      }
    }
  }

  function renderizarGraficosSiteNewsletter() {
    const d = estado.dados;
    const rm = d.resumoMensal;
    const meses = d.meses;

    // 1. Gráfico de Acessos ao Site (Exclusivo e Destacado)
    destruirGrafico('siteAcessos');
    const ctxA = document.getElementById('chart-site-acessos');
    if (ctxA) {
      graficos['siteAcessos'] = new Chart(ctxA, {
        type: 'line',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Acessos Mensais ao Site',
              data: rm.siteAcessos,
              borderColor: CORES.azul,
              backgroundColor: 'rgba(29, 53, 87, 0.12)',
              fill: true,
              tension: 0.35,
              borderWidth: 3,
              pointBackgroundColor: CORES.azul,
              pointBorderColor: '#FFFFFF',
              pointBorderWidth: 2,
              pointRadius: 5,
              pointHoverRadius: 8
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: {
            legend: { display: false },
            tooltip: {
              callbacks: {
                label: (ctx) => ` Acessos: ${formataNumero(ctx.raw)} visitas`
              }
            }
          },
          scales: {
            x: { grid: { display: false } },
            y: {
              grid: { color: CORES.cinzaClaro },
              ticks: { callback: (v) => formataNumero(v) }
            }
          }
        }
      });
    }

    // 2. Gráfico de Matérias Publicadas no Site
    destruirGrafico('siteMaterias');
    const ctxM = document.getElementById('chart-site-materias');
    if (ctxM) {
      graficos['siteMaterias'] = new Chart(ctxM, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Matérias Publicadas',
              data: rm.siteMaterias,
              backgroundColor: CORES.verdeInstitucional,
              borderRadius: 6
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { display: false } },
          scales: {
            x: { grid: { display: false } },
            y: { grid: { color: CORES.cinzaClaro } }
          }
        }
      });
    }

    // 3. Gráfico de Newsletter (Edições e Notas)
    destruirGrafico('newsletterGrafico');
    const ctxN = document.getElementById('chart-newsletter-evolucao');
    if (ctxN) {
      graficos['newsletterGrafico'] = new Chart(ctxN, {
        type: 'bar',
        data: {
          labels: meses,
          datasets: [
            {
              label: 'Notas Produzidas',
              data: rm.newsletterNotas,
              backgroundColor: CORES.vermelho,
              borderRadius: 6,
              yAxisID: 'yNotas'
            },
            {
              type: 'line',
              label: 'Edições Disparadas',
              data: rm.newsletterEdicoes,
              borderColor: CORES.grafiteEscuro,
              backgroundColor: CORES.grafiteEscuro,
              tension: 0.2,
              borderWidth: 3,
              pointRadius: 5,
              yAxisID: 'yEdicoes'
            }
          ]
        },
        options: {
          responsive: true,
          maintainAspectRatio: false,
          plugins: { legend: { position: 'top', labels: { boxWidth: 12, font: { weight: 600 } } } },
          scales: {
            x: { grid: { display: false } },
            yNotas: {
              type: 'linear',
              position: 'left',
              title: { display: true, text: 'Notas Produzidas' },
              grid: { color: CORES.cinzaClaro }
            },
            yEdicoes: {
              type: 'linear',
              position: 'right',
              title: { display: true, text: 'Edições Disparadas' },
              grid: { display: false }
            }
          }
        }
      });
    }
  }

  // =========================================================================
  // 5. PAINEL DE DADOS DETALHADOS (CONFERÊNCIA)
  // =========================================================================
  function configurarTabelaDetalhes() {
    const inputBusca = document.getElementById('input-busca-detalhes');
    const btnAnterior = document.getElementById('btn-pag-anterior');
    const btnProximo = document.getElementById('btn-pag-proximo');
    const btnExportar = document.getElementById('btn-exportar-csv');

    if (inputBusca) {
      inputBusca.addEventListener('input', (e) => {
        estado.buscaDetalhes = e.target.value.toLowerCase().trim();
        estado.paginaAtual = 1;
        renderizarTabelaDetalhada();
      });
    }

    if (btnAnterior) {
      btnAnterior.addEventListener('click', () => {
        if (estado.paginaAtual > 1) {
          estado.paginaAtual--;
          renderizarTabelaDetalhada();
        }
      });
    }

    if (btnProximo) {
      btnProximo.addEventListener('click', () => {
        estado.paginaAtual++;
        renderizarTabelaDetalhada();
      });
    }

    if (btnExportar) {
      btnExportar.addEventListener('click', () => {
        exportarDadosCSV();
      });
    }
  }

  function obterDemandasFiltradas() {
    if (!estado.dados || !estado.dados.demandas) return [];
    let itens = estado.dados.demandas;

    // Filtro por Mês
    if (estado.mesFiltro !== 'todos') {
      const mesSigla = estado.dados.meses[estado.mesFiltro];
      itens = itens.filter(item => item.mes.toLowerCase() === mesSigla.toLowerCase());
    }

    // Filtro por Área
    if (estado.areaFiltro !== 'todas') {
      const af = estado.areaFiltro.toLowerCase();
      itens = itens.filter(item => {
        const areaL = (item.area || '').toLowerCase();
        const catL = (item.categoria || '').toLowerCase();
        if (areaL.includes(af)) return true;
        if (af === 'texto') {
          return areaL.includes('newsletter') || catL.includes('matérias') || catL.includes('edições') || catL.includes('notas');
        }
        if (af === 'audiovisual') {
          return areaL.includes('farcom') || catL.includes('reels') || catL.includes('story') || catL.includes('boletins');
        }
        return false;
      });
    }

    // Filtro por Busca Textual
    if (estado.buscaDetalhes) {
      const q = estado.buscaDetalhes;
      itens = itens.filter(item =>
        item.descricao.toLowerCase().includes(q) ||
        item.categoria.toLowerCase().includes(q) ||
        item.area.toLowerCase().includes(q)
      );
    }

    return itens;
  }

  function renderizarTabelaDetalhada() {
    const tbody = document.getElementById('tbody-dados-detalhados');
    const elInfo = document.getElementById('tabela-info-paginacao');
    const btnAnterior = document.getElementById('btn-pag-anterior');
    const btnProximo = document.getElementById('btn-pag-proximo');
    if (!tbody) return;

    const itensFiltrados = obterDemandasFiltradas();
    const totalItens = itensFiltrados.length;
    const totalPaginas = Math.ceil(totalItens / estado.linhasPorPagina) || 1;

    if (estado.paginaAtual > totalPaginas) estado.paginaAtual = totalPaginas;

    const inicio = (estado.paginaAtual - 1) * estado.linhasPorPagina;
    const fim = Math.min(inicio + estado.linhasPorPagina, totalItens);
    const paginaItens = itensFiltrados.slice(inicio, fim);

    tbody.innerHTML = '';

    if (paginaItens.length === 0) {
      tbody.innerHTML = `<tr><td colspan="5" style="text-align: center; padding: 30px; color: var(--cor-texto-mutado);">Nenhum registro encontrado com os filtros selecionados.</td></tr>`;
    } else {
      paginaItens.forEach(item => {
        const tr = document.createElement('tr');
        let classeArea = 'tag-area-design';
        const aLower = item.area.toLowerCase();
        if (aLower.includes('instagram')) classeArea = 'tag-area-instagram';
        else if (aLower.includes('site')) classeArea = 'tag-area-site';
        else if (aLower.includes('newsletter')) classeArea = 'tag-area-newsletter';
        else if (aLower.includes('farcom')) classeArea = 'tag-area-farcom';

        tr.innerHTML = `
          <td><span class="tag-tabela tag-mes">${item.mesNome || item.mes}</span></td>
          <td><span class="tag-tabela ${classeArea}">${item.area}</span></td>
          <td><strong>${item.categoria}</strong></td>
          <td>${item.descricao}</td>
          <td style="text-align: right; font-weight: 700;">${formataNumero(item.quantidade)}</td>
        `;
        tbody.appendChild(tr);
      });
    }

    if (elInfo) {
      elInfo.textContent = `Mostrando ${totalItens === 0 ? 0 : inicio + 1} a ${fim} de ${totalItens} registros (Página ${estado.paginaAtual} de ${totalPaginas})`;
    }

    if (btnAnterior) btnAnterior.disabled = estado.paginaAtual <= 1;
    if (btnProximo) btnProximo.disabled = estado.paginaAtual >= totalPaginas;
  }

  function exportarDadosCSV() {
    const itens = obterDemandasFiltradas();
    if (itens.length === 0) {
      mostrarToast('Nenhum dado para exportar.', 'erro');
      return;
    }

    let csvContent = 'data:text/csv;charset=utf-8,\uFEFF';
    csvContent += 'Mês;Área;Categoria;Demanda / Descrição;Quantidade\r\n';

    itens.forEach(row => {
      const linha = [
        `"${row.mesNome || row.mes}"`,
        `"${row.area}"`,
        `"${row.categoria}"`,
        `"${(row.descricao || '').replace(/"/g, '""')}"`,
        `"${row.quantidade}"`
      ];
      csvContent += linha.join(';') + '\r\n';
    });

    const encodedUri = encodeURI(csvContent);
    const link = document.createElement('a');
    link.setAttribute('href', encodedUri);
    link.setAttribute('download', `Balanco_ASCOM_Demandas_${new Date().toISOString().slice(0, 10)}.csv`);
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
    mostrarToast('Arquivo CSV exportado com sucesso!', 'sucesso');
  }

  // =========================================================================
  // 6. UPLOAD DINÂMICO E PROCESSAMENTO DE XLSX
  // =========================================================================
  function configurarUploadXLSX() {
    const btnAbrirModal = document.getElementById('btn-abrir-modal-upload');
    const modal = document.getElementById('modal-upload-xlsx');
    const btnFechar = document.getElementById('btn-fechar-modal-upload');
    const dropzone = document.getElementById('dropzone-area');
    const fileInput = document.getElementById('input-arquivo-xlsx');

    if (btnAbrirModal && modal) {
      btnAbrirModal.addEventListener('click', () => modal.classList.add('ativo'));
    }

    if (btnFechar && modal) {
      btnFechar.addEventListener('click', () => modal.classList.remove('ativo'));
    }

    if (modal) {
      modal.addEventListener('click', (e) => {
        if (e.target === modal) modal.classList.remove('ativo');
      });
    }

    if (dropzone && fileInput) {
      dropzone.addEventListener('click', () => fileInput.click());

      dropzone.addEventListener('dragover', (e) => {
        e.preventDefault();
        dropzone.classList.add('dragover');
      });

      dropzone.addEventListener('dragleave', () => {
        dropzone.classList.remove('dragover');
      });

      dropzone.addEventListener('drop', (e) => {
        e.preventDefault();
        dropzone.classList.remove('dragover');
        if (e.dataTransfer.files.length > 0) {
          processarArquivoXLSX(e.dataTransfer.files[0]);
        }
      });

      fileInput.addEventListener('change', (e) => {
        if (e.target.files.length > 0) {
          processarArquivoXLSX(e.target.files[0]);
        }
      });
    }

    // Suporte a arrastar em qualquer parte da janela
    window.addEventListener('dragover', (e) => e.preventDefault());
    window.addEventListener('drop', (e) => {
      e.preventDefault();
      if (e.dataTransfer.files.length > 0 && e.dataTransfer.files[0].name.endsWith('.xlsx')) {
        processarArquivoXLSX(e.dataTransfer.files[0]);
      }
    });
  }

  function processarArquivoXLSX(file) {
    if (!window.XLSX) {
      mostrarToast('Biblioteca XLSX não carregada.', 'erro');
      return;
    }

    const reader = new FileReader();
    reader.onload = function (e) {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const modeloExtraido = converterWorkbookParaModelo(workbook, file.name);

        if (modeloExtraido) {
          estado.dados = modeloExtraido;
          window.DADOS_PAINEL = modeloExtraido;
          renderizarTudo();

          const modal = document.getElementById('modal-upload-xlsx');
          if (modal) modal.classList.remove('ativo');

          const elOrigem = document.getElementById('label-origem-dados');
          if (elOrigem) elOrigem.textContent = `Origem: ${file.name} (Atualizado agora)`;

          mostrarToast(`Planilha "${file.name}" carregada e processada com sucesso!`, 'sucesso');
        }
      } catch (err) {
        console.error(err);
        mostrarToast('Erro ao processar planilha: ' + err.message, 'erro');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  // Parser em Javascript de Workbook para o Modelo de Dados Oficial do Painel
  function converterWorkbookParaModelo(wb, nomeArquivo) {
    const sheetMap = {};
    wb.SheetNames.forEach(name => {
      sheetMap[name.trim()] = wb.Sheets[name];
    });

    const mapaMeses = {
      JAN: { short: 'Jan', nome: 'Janeiro' },
      FEV: { short: 'Fev', nome: 'Fevereiro' },
      MAR: { short: 'Mar', nome: 'Março' },
      ABR: { short: 'Abr', nome: 'Abril' },
      MAI: { short: 'Mai', nome: 'Maio' },
      JUN: { short: 'Jun', nome: 'Junho' },
      JUL: { short: 'Jul', nome: 'Julho' },
      AGO: { short: 'Ago', nome: 'Agosto' },
      SET: { short: 'Set', nome: 'Setembro' },
      OUT: { short: 'Out', nome: 'Outubro' },
      NOV: { short: 'Nov', nome: 'Novembro' },
      DEZ: { short: 'Dez', nome: 'Dezembro' }
    };

    // Localizar Balanço Geral
    let sheetBalanco = null;
    for (let k in sheetMap) {
      if (k.toLowerCase().includes('balanço') || k.toLowerCase().includes('balanco')) {
        sheetBalanco = sheetMap[k];
        break;
      }
    }

    // Localizar Produção Geral
    let sheetProd = null;
    for (let k in sheetMap) {
      if (k.toLowerCase().includes('produção') || k.toLowerCase().includes('producao')) {
        sheetProd = sheetMap[k];
        break;
      }
    }

    // Detectar dinamicamente as colunas de meses na linha 4 de Balanço Geral
    const todasCols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M'];
    const colsAtivas = [];
    const meses = [];
    const mesesNomes = [];

    if (sheetBalanco) {
      for (let i = 0; i < todasCols.length; i++) {
        const col = todasCols[i];
        const cell = sheetBalanco[col + '4'];
        const hdr = cell ? String(cell.v || '').trim().toUpperCase() : '';
        if (mapaMeses[hdr]) {
          colsAtivas.push(col);
          meses.push(mapaMeses[hdr].short);
          mesesNomes.push(mapaMeses[hdr].nome);
        } else {
          break;
        }
      }
    }

    if (colsAtivas.length === 0) {
      throw new Error('Não foi possível detectar colunas de meses na aba Balanço Geral.');
    }

    function extrairValoresLinha(sheet, rowIdx) {
      const vals = [];
      colsAtivas.forEach(col => {
        const cell = sheet[col + rowIdx];
        vals.push(cell ? (Number(cell.v) || 0) : 0);
      });
      return vals;
    }

    const resumoMensal = {};
    if (sheetBalanco) {
      resumoMensal.instagram = extrairValoresLinha(sheetBalanco, 5);
      resumoMensal.design = extrairValoresLinha(sheetBalanco, 6);
      resumoMensal.siteMaterias = extrairValoresLinha(sheetBalanco, 7);
      resumoMensal.siteAcessos = extrairValoresLinha(sheetBalanco, 8);
      resumoMensal.newsletterEdicoes = extrairValoresLinha(sheetBalanco, 9);
      resumoMensal.newsletterNotas = extrairValoresLinha(sheetBalanco, 10);
      resumoMensal.farcomBoletins = extrairValoresLinha(sheetBalanco, 11);
      resumoMensal.producaoTexto = extrairValoresLinha(sheetBalanco, 13);
      resumoMensal.producaoAudiovisual = extrairValoresLinha(sheetBalanco, 14);
      resumoMensal.producaoDesign = extrairValoresLinha(sheetBalanco, 15);
      resumoMensal.totalSemAcessos = extrairValoresLinha(sheetBalanco, 17);
      resumoMensal.totalComAcessos = extrairValoresLinha(sheetBalanco, 18);
    }

    const producaoTexto = {};
    const producaoAudiovisual = {};
    const producaoDesign = {};

    if (sheetProd) {
      producaoTexto.materias = extrairValoresLinha(sheetProd, 4);
      producaoTexto.notasNewsletter = extrairValoresLinha(sheetProd, 5);
      producaoTexto.edicoes = extrairValoresLinha(sheetProd, 6);
      producaoTexto.legendas = extrairValoresLinha(sheetProd, 7);
      producaoTexto.roteiros = extrairValoresLinha(sheetProd, 8);

      producaoAudiovisual.reels = extrairValoresLinha(sheetProd, 9);
      producaoAudiovisual.stories = extrairValoresLinha(sheetProd, 10);
      producaoAudiovisual.boletins = extrairValoresLinha(sheetProd, 11);
      producaoAudiovisual.videosInstitucionais = extrairValoresLinha(sheetProd, 12);

      producaoDesign.cards = extrairValoresLinha(sheetProd, 13);
      producaoDesign.carrosseis = extrairValoresLinha(sheetProd, 14);
      producaoDesign.cartilhas = extrairValoresLinha(sheetProd, 15);
      producaoDesign.crachas = extrairValoresLinha(sheetProd, 16);
      producaoDesign.assinaturas = extrairValoresLinha(sheetProd, 17);
      producaoDesign.digitais = extrairValoresLinha(sheetProd, 18);
      producaoDesign.fisicos = extrairValoresLinha(sheetProd, 19);
      producaoDesign.impressos = extrairValoresLinha(sheetProd, 20);
      producaoDesign.alteracoes = extrairValoresLinha(sheetProd, 21);
    }

    const instagram = {
      totalMensal: resumoMensal.instagram || [],
      carrosseis: producaoDesign.carrosseis || [],
      cards: producaoDesign.cards || [],
      reels: producaoAudiovisual.reels || [],
      stories: producaoAudiovisual.stories || []
    };

    // Demandas detalhadas
    const demandas = [];

    meses.forEach((mShort, idxMes) => {
      let sMonth = null;
      for (let k in sheetMap) {
        if (k.trim().toLowerCase() === mShort.toLowerCase()) {
          sMonth = sheetMap[k];
          break;
        }
      }

      if (sMonth) {
        const rows = XLSX.utils.sheet_to_json(sMonth, { header: 1, defval: '' });
        let curArea = 'Geral';
        let curCategoria = 'Demanda';

        for (let r = 3; r < rows.length; r++) {
          const row = rows[r];
          const c1 = String(row[0] || '').trim();
          const c2 = String(row[1] || '').trim();
          const c3 = row[2];

          if (c1.includes('Total:') && (c1.includes('INSTAGRAM') || c1.includes('DESIGN') || c1.includes('SITE') || c1.includes('NEWSLETTER') || c1.includes('FARCOM'))) {
            curArea = c1.split(/•|Total:/)[0].trim();
            continue;
          }

          if (c1 && c1 !== '•' && (c2.includes('Total:') || !c2)) {
            curCategoria = c1;
            continue;
          }

          if (c2 && !c2.startsWith('Total:')) {
            demandas.push({
              mes: mShort,
              mesNome: mesesNomes[idxMes] || mShort,
              area: curArea,
              categoria: curCategoria,
              descricao: c2,
              quantidade: Number(c3) || 1
            });
          }
        }
      }
    });

    const primeiroMes = mesesNomes[0] || meses[0];
    const ultimoMes = mesesNomes[mesesNomes.length - 1] || meses[meses.length - 1];

    return {
      meta: {
        titulo: 'Balanço de Produção ASCOM 2026',
        periodo: `${primeiroMes} a ${ultimoMes} de 2026`,
        geradoEm: new Date().toISOString(),
        arquivoOrigem: nomeArquivo
      },
      meses,
      mesesNomes,
      resumoMensal,
      producaoTexto,
      producaoAudiovisual,
      producaoDesign,
      instagram,
      demandas
    };
  }

  // Toast de Notificação
  function mostrarToast(mensagem, tipo = 'sucesso') {
    let toast = document.getElementById('app-toast');
    if (!toast) {
      toast = document.createElement('div');
      toast.id = 'app-toast';
      toast.className = 'toast-notificacao';
      document.body.appendChild(toast);
    }

    toast.textContent = mensagem;
    toast.className = `toast-notificacao toast-${tipo} ativo`;

    setTimeout(() => {
      toast.classList.remove('ativo');
    }, 3800);
  }

  // =========================================================================
  // 7. EXPANSÃO INDIVIDUAL DE GRÁFICOS
  // =========================================================================
  let graficoExpandidoInstancia = null;

  function configurarExpansaoGraficos() {
    const modal = document.getElementById('modal-expandir-grafico');
    const btnFechar = document.getElementById('btn-fechar-modal-grafico');
    const modalCanvas = document.getElementById('canvas-grafico-expandido');
    const elTitulo = document.getElementById('modal-grafico-titulo');
    const elSubtitulo = document.getElementById('modal-grafico-subtitulo');

    if (!modal || !modalCanvas) return;

    function fecharModalExpandido() {
      modal.classList.remove('ativo');
      if (graficoExpandidoInstancia) {
        graficoExpandidoInstancia.destroy();
        graficoExpandidoInstancia = null;
      }
    }

    if (btnFechar) {
      btnFechar.addEventListener('click', fecharModalExpandido);
    }

    modal.addEventListener('click', (e) => {
      if (e.target === modal) fecharModalExpandido();
    });

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape' && modal.classList.contains('ativo')) {
        fecharModalExpandido();
      }
    });

    // Delegação de eventos para botões de expansão
    document.addEventListener('click', (e) => {
      const btn = e.target.closest('.btn-expandir-grafico');
      if (!btn) return;

      const chartId = btn.getAttribute('data-chart-id');
      const canvasOrigem = document.getElementById(chartId);
      if (!canvasOrigem || !window.Chart) return;

      const chartInst = Chart.getChart(canvasOrigem);
      if (!chartInst) return;

      const card = btn.closest('.card-grafico');
      const titulo = card ? (card.querySelector('.card-grafico-titulos h3')?.textContent || 'Gráfico') : 'Gráfico';
      const subtitulo = card ? (card.querySelector('.card-grafico-titulos p')?.textContent || '') : '';

      if (elTitulo) elTitulo.textContent = titulo;
      if (elSubtitulo) elSubtitulo.textContent = subtitulo;

      if (graficoExpandidoInstancia) {
        graficoExpandidoInstancia.destroy();
        graficoExpandidoInstancia = null;
      }

      modal.classList.add('ativo');

      // Clona configuração do gráfico original com ajustes de layout para tela ampla
      const configOriginal = chartInst.config;
      const configClone = {
        type: configOriginal.type,
        data: JSON.parse(JSON.stringify(configOriginal.data)),
        options: JSON.parse(JSON.stringify(configOriginal.options || {}))
      };

      configClone.options.responsive = true;
      configClone.options.maintainAspectRatio = false;

      // Se tiver legendas, aprimora a legibilidade na tela cheia
      if (configClone.options.plugins && configClone.options.plugins.legend) {
        configClone.options.plugins.legend.labels = configClone.options.plugins.legend.labels || {};
        configClone.options.plugins.legend.labels.font = { size: 13, weight: 600 };
      }

      // Renderiza no canvas do modal com pequeno delay para cálculo de dimensões
      setTimeout(() => {
        graficoExpandidoInstancia = new Chart(modalCanvas, configClone);
      }, 60);
    });
  }

})();
