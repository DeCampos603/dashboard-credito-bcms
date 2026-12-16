/**
 * SICOF 3.0 PROTOTYPE — Application Engine
 * Navegação por Logos, Créditos em Tela (Aba Principal), Resumo Diário e Riscos por Unidade.
 */

document.addEventListener("DOMContentLoaded", () => {
  // Escopo do painel: Ba Ap Log consolidado (6 OMDS) vs BCMS exclusivo (UG 160329 + 167329)
  const isBcmsOnly =
    (DASHBOARD_DATA.meta && DASHBOARD_DATA.meta.escopo === "bcms") ||
    document.documentElement.dataset.escopo === "bcms" ||
    (Array.isArray(DASHBOARD_DATA.unidades) &&
      DASHBOARD_DATA.unidades.length === 1 &&
      DASHBOARD_DATA.unidades[0].id === "BCMS");
  const assetPrefix = isBcmsOnly ? "../" : "";

  // Carregamento sob demanda das bibliotecas de exportação Excel (evita 1.8 MB de JS bloqueante na abertura)
  const loadedScripts = new Map();
  function loadScriptOnce(src) {
    if (loadedScripts.has(src)) return loadedScripts.get(src);
    const p = new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = src;
      s.onload = () => resolve();
      s.onerror = () => reject(new Error(`Falha ao carregar ${src}`));
      document.head.appendChild(s);
    });
    loadedScripts.set(src, p);
    return p;
  }

  // 2. Estado Global
  let currentUnitId = isBcmsOnly ? "BCMS" : "total"; // "total" no consolidado Ba Ap Log; "BCMS" no site exclusivo BCMS
  let currentSubFilter = "all"; // "all", "ordinario", "saude"
  let currentUGFilter = "all";  // "all", "160", "167"
  let activeTab = "tab-creditos-tela";
  let searchTelaQuery = "";
  let searchGlobalQuery = "";

  // Estado de Ordenação Dinâmica por Tabela
  const sortState = {
    tela: { key: "v", dir: "desc", type: "number" },
    nc: { key: "saldo", dir: "desc", type: "number" },
    ne: { key: "data", dir: "desc", type: "date" }
  };

  function parseBRDate(str) {
    if (!str) return 0;
    const parts = str.split("/");
    if (parts.length === 3) {
      return new Date(parts[2], parts[1] - 1, parts[0]).getTime();
    }
    return 0;
  }

  function sortList(list, key, dir, type = "auto") {
    return [...list].sort((a, b) => {
      let valA = a[key];
      let valB = b[key];

      if (valA === undefined || valA === null) valA = "";
      if (valB === undefined || valB === null) valB = "";

      let cmp = 0;
      if (type === "number" || typeof valA === "number" || typeof valB === "number") {
        const numA = parseFloat(valA) || 0;
        const numB = parseFloat(valB) || 0;
        cmp = numA - numB;
      } else if (type === "date" || (typeof valA === "string" && valA.match(/^\d{2}\/\d{2}\/\d{4}$/))) {
        cmp = parseBRDate(valA) - parseBRDate(valB);
      } else {
        cmp = String(valA).localeCompare(String(valB), "pt-BR", { numeric: true, sensitivity: "base" });
      }

      return dir === "asc" ? cmp : -cmp;
    });
  }

  // 3. Referências do DOM
  const logosContainer = document.getElementById("omds-logos-grid");
  const bannerLogo = document.getElementById("unit-banner-logo");
  const bannerNome = document.getElementById("unit-banner-nome");
  const bannerDesc = document.getElementById("unit-banner-desc");
  const bannerTags = document.getElementById("unit-banner-tags");
  const subFilterBtns = document.querySelectorAll(".sub-filter-btn");
  const ugFilterBtns = document.querySelectorAll(".ug-filter-btn");
  const tabNavBtns = document.querySelectorAll(".tab-nav-btn");
  const tabPanes = document.querySelectorAll(".tab-pane");

  // KPIs
  const kpiProv = document.getElementById("kpi-prov-val");
  const kpiEmp = document.getElementById("kpi-emp-val");
  const kpiCred = document.getElementById("kpi-cred-val");
  const kpiLiq = document.getElementById("kpi-liq-val");
  const kpiPag = document.getElementById("kpi-pag-val");
  const kpiConc = document.getElementById("kpi-conc-val");

  const kpiEmpPct = document.getElementById("kpi-emp-pct");
  const kpiEmpBar = document.getElementById("kpi-emp-bar");
  const kpiCredPct = document.getElementById("kpi-cred-pct");
  const kpiCredBar = document.getElementById("kpi-cred-bar");
  const kpiLiqPct = document.getElementById("kpi-liq-pct");
  const kpiLiqBar = document.getElementById("kpi-liq-bar");

  // Elementos de Créditos em Tela
  const tableTelaBody = document.getElementById("tela-table-body");
  const telaCountBadge = document.getElementById("tela-count-badge");
  const telaTotalVal = document.getElementById("tela-total-val");
  const telaDiasMedia = document.getElementById("tela-dias-media");
  const searchTelaInput = document.getElementById("search-tela-input");

  // Elementos do Resumo Diário e Riscos
  const resumoDiarioContainer = document.getElementById("resumo-diario-container");
  const riscosList = document.getElementById("riscos-list");
  const riscosHeaderTitle = document.getElementById("riscos-header-title");

  // Demais Tabelas e Listas
  const tableNCBody = document.getElementById("nc-table-body");
  const tableNEBody = document.getElementById("ne-table-body");
  const searchNEInput = document.getElementById("search-ne-input");
  const neCountBadge = document.getElementById("ne-count-badge");
  let searchNEQuery = "";
  const fornecedoresList = document.getElementById("fornecedores-list");
  const processosList = document.getElementById("processos-list");
  const searchGlobalInput = document.getElementById("global-search-input");
  const drawerBackdrop = document.getElementById("drawer-backdrop");
  const drawerCloseBtn = document.getElementById("drawer-close-btn");
  const btnExport = document.getElementById("btn-export");

  // Elementos do Card de Ranqueamento das Unidades
  const rankingContainer = document.getElementById("ranking-items-container");
  const btnToggleRanking = document.getElementById("btn-toggle-ranking-card");
  const rankingSection = document.getElementById("ranking-omds-section");
  const rankingToggleIcon = document.getElementById("ranking-toggle-icon");
  const rankingToggleText = document.getElementById("ranking-toggle-text");
  const rankCritBtns = document.querySelectorAll(".rank-crit-btn");
  let currentRankCriteria = "taxaEmpenho"; // "taxaEmpenho", "taxaLiquidacao", "cred", "prov"

  // Paleta Heráldica (aplicada SOMENTE na versão consolidada Ba Ap Log — Decisão 8)
  const UNIT_THEME_COLORS = {
    total:   { accent: "var(--bcms-pri)", label: "Consolidado Geral" },
    BCMS:    { accent: "light-dark(#c81e1e, #f87171)", label: "BCMS" },
    BAAPLOG: { accent: "light-dark(#1d4ed8, #60a5fa)", label: "Ba Ap Log" },
    DCMUN:   { accent: "light-dark(#0369a1, #38bdf8)", label: "D C Mun" },
    BMSA:    { accent: "light-dark(#6d28d9, #a78bfa)", label: "BMSA" },
    DSUP1:   { accent: "light-dark(#047857, #34d399)", label: "1º D Sup" },
    ECT:     { accent: "light-dark(#b45309, #fbbf24)", label: "ECT" }
  };

  function applyUnitColorScheme(unitId) {
    // Decisão 8: cor por unidade (--unit-accent) SOMENTE na versão consolidada Ba Ap Log.
    // A versão exclusiva do BCMS mantém estritamente a paleta ui/v1 Petróleo e Mostarda.
    if (isBcmsOnly) return;

    const cfg = UNIT_THEME_COLORS[unitId] || UNIT_THEME_COLORS.total;
    const root = document.documentElement;
    root.style.setProperty("--unit-accent", cfg.accent);
  }

  // Controle de renderização sob demanda das abas inativas (evita bloqueio da thread principal na abertura)
  const dirtyTabs = new Set([
    "tab-creditos-tela",
    "tab-ranqueamento",
    "tab-resumo-diario",
    "tab-visao-geral",
    "tab-rastreabilidade",
    "tab-empenhos",
    "tab-fornecedores",
    "tab-riscos"
  ]);

  function renderTabIfDirty(tabId) {
    if (!dirtyTabs.has(tabId)) return;
    dirtyTabs.delete(tabId);
    if (tabId === "tab-creditos-tela") renderCreditosEmTela();
    else if (tabId === "tab-ranqueamento") renderRankingCard();
    else if (tabId === "tab-resumo-diario") renderResumoDiario();
    else if (tabId === "tab-visao-geral") {
      updateKPIs();
      renderVelocityChart();
    } else if (tabId === "tab-rastreabilidade") renderNCTable();
    else if (tabId === "tab-empenhos") renderNETable();
    else if (tabId === "tab-fornecedores") renderFornecedoresEProcessos();
    else if (tabId === "tab-riscos") renderRiscosSeparadosPorUnidade();
  }

  // ========================================================================
  // 1. RENDERIZAÇÃO DA VITRINE INICIAL DE LOGOS DAS UNIDADES
  // ========================================================================
  function renderLogosShowcase() {
    if (!logosContainer) return;

    logosContainer.innerHTML = DASHBOARD_DATA.unidades
      .map((unit) => {
        const isActive = unit.id === currentUnitId;
        const activeClass = isActive ? "is-active" : "";
        const badgeColorClass =
          unit.taxaEmpenho >= 98
            ? "badge-emerald"
            : unit.taxaEmpenho >= 90
            ? "badge-cyan"
            : "badge-amber";

        const logoHtml = unit.logo
          ? `<img src="${unit.logo}" alt="Brasão de ${unit.sigla}" class="omds-crest-img" width="60" height="68" loading="eager">`
          : `<div class="omds-consolidado-icon" aria-hidden="true">6</div>`;

        return `
          <button type="button" class="logo-card ${activeClass}" data-unit-id="${unit.id}" aria-pressed="${isActive}">
            <div class="logo-img-wrap">
              ${logoHtml}
            </div>
            <div class="logo-card-sigla">${unit.sigla}</div>
            <div class="logo-card-nome" title="${unit.nome}">${unit.nome}</div>
            <div class="logo-card-badge ${badgeColorClass}">
              ${unit.taxaEmpenho.toFixed(1)}% Empenhado
            </div>
          </button>
        `;
      })
      .join("");

    logosContainer.querySelectorAll(".logo-card").forEach((card) => {
      card.addEventListener("click", () => {
        const unitId = card.getAttribute("data-unit-id");
        selectUnit(unitId);
      });
    });
  }

  // ========================================================================
  // 1.1 RENDERIZAÇÃO DO PLACAR & RANQUEAMENTO DAS UNIDADES (6 OMDS)
  // ========================================================================
  function renderRankingCard() {
    if (!rankingContainer) return;

    const units = DASHBOARD_DATA.unidades.filter((u) => u.id !== "total");

    // Ordenação dinâmica de acordo com o critério selecionado
    units.sort((a, b) => {
      if (currentRankCriteria === "cred") {
        return a.cred - b.cred; // Menor saldo primeiro (mais eficiente no empenho)
      } else if (currentRankCriteria === "prov") {
        return b.prov - a.prov; // Maior volume de aporte
      } else if (currentRankCriteria === "taxaLiquidacao") {
        return b.taxaLiquidacao - a.taxaLiquidacao;
      } else {
        return b.taxaEmpenho - a.taxaEmpenho;
      }
    });

    rankingContainer.innerHTML = units
      .map((u, index) => {
        const pos = index + 1;
        let podiumClass = "rank-podium-other";
        let medalEmoji = "🎖️";

        if (pos === 1) {
          podiumClass = "rank-podium-1";
          medalEmoji = "🥇";
        } else if (pos === 2) {
          podiumClass = "rank-podium-2";
          medalEmoji = "🥈";
        } else if (pos === 3) {
          podiumClass = "rank-podium-3";
          medalEmoji = "🥉";
        }

        const isSelected = u.id === currentUnitId;
        const selectedClass = isSelected ? "is-selected" : "";
        const themeCfg = UNIT_THEME_COLORS[u.id] || { accent: "var(--bcms-pri)" };

        let criteriaValueBadge = "";
        if (currentRankCriteria === "taxaLiquidacao") {
          criteriaValueBadge = `${u.taxaLiquidacao.toFixed(1)}% Liquidado`;
        } else if (currentRankCriteria === "cred") {
          criteriaValueBadge = `Saldo: ${formatBRL(u.cred)}`;
        } else if (currentRankCriteria === "prov") {
          criteriaValueBadge = `Total: ${formatBRL(u.prov)}`;
        } else {
          criteriaValueBadge = `${u.taxaEmpenho.toFixed(2)}% Comprometido`;
        }

        return `
          <div class="rank-item-card ${selectedClass}" data-unit-id="${u.id}" role="button" tabindex="0" style="--rank-accent: ${themeCfg.accent};" title="Clique para selecionar ${u.sigla} e visualizar seus créditos">
            <div class="rank-card-header-row">
              <div class="rank-crest-and-info">
                <div class="rank-crest-box">
                  <img src="${u.logo}" alt="Brasão ${u.sigla}" width="40" height="46" loading="lazy">
                </div>
                <div class="rank-unit-text-wrap">
                  <div class="rank-unit-sigla">${u.sigla}</div>
                  <div class="rank-unit-nome" title="${u.nome}">${u.nome}</div>
                </div>
              </div>

              <div class="rank-badge-wrap">
                <div class="rank-podium-badge ${podiumClass}">
                  <span class="medal-icon" aria-hidden="true">${medalEmoji}</span>
                  <span class="medal-rank">${pos}º</span>
                </div>
              </div>
            </div>

            <div class="rank-progress-box">
              <div class="rank-progress-labels">
                <span>Comprometimento da Dotação</span>
                <span class="rank-pct-badge">${criteriaValueBadge}</span>
              </div>
              <div class="rank-progress-track">
                <div class="rank-progress-fill" style="width: ${Math.min(100, Math.max(0, u.taxaEmpenho))}%;"></div>
              </div>
            </div>

            <div class="rank-metrics-footer">
              <div class="rank-metric-item">
                <span class="rank-metric-lbl">Empenhado</span>
                <span class="rank-metric-val">${formatBRL(u.emp)}</span>
              </div>
              <div class="rank-metric-item">
                <span class="rank-metric-lbl">Disponível</span>
                <span class="rank-metric-val cell-val-ok">${formatBRL(u.cred)}</span>
              </div>
              <div class="rank-metric-item">
                <span class="rank-metric-lbl">Liquidado</span>
                <span class="rank-metric-val cell-val-alerta">${u.taxaLiquidacao.toFixed(1)}%</span>
              </div>
            </div>
          </div>
        `;
      })
      .join("");

    // Click/keyboard handler para os cards de ranqueamento
    rankingContainer.querySelectorAll(".rank-item-card").forEach((card) => {
      const activate = () => {
        const unitId = card.getAttribute("data-unit-id");
        selectUnit(unitId);
        if (typeof window.switchTab === "function") {
          window.switchTab("tab-creditos-tela");
        }
      };
      card.addEventListener("click", activate);
      card.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          activate();
        }
      });
    });

    // Renderizar Tabela Comparativa Consolidada no pé da aba de ranqueamento
    const rankingTableBody = document.getElementById("ranking-table-body");
    if (rankingTableBody) {
      rankingTableBody.innerHTML = units
        .map((u, index) => {
          const pos = index + 1;
          let posBadge = `<span class="badge-pill badge-neutral">${pos}º</span>`;
          if (pos === 1) posBadge = `<span class="badge-pill podium-pill--1">1º</span>`;
          else if (pos === 2) posBadge = `<span class="badge-pill podium-pill--2">2º</span>`;
          else if (pos === 3) posBadge = `<span class="badge-pill podium-pill--3">3º</span>`;

          return `
            <tr data-unit-id="${u.id}">
              <td>${posBadge}</td>
              <td>
                <div style="display:flex; align-items:center; gap:0.65rem;">
                  <img src="${u.logo}" alt="" width="24" height="28" loading="lazy" style="object-fit:contain; flex-shrink:0;">
                  <div>
                    <strong>${u.sigla}</strong>
                    <div class="toolbar-subtitle">${u.nome}</div>
                  </div>
                </div>
              </td>
              <td class="cell-num">${formatBRL(u.prov)}</td>
              <td class="cell-num cell-val-accent">${formatBRL(u.emp)}</td>
              <td class="cell-num cell-val-ok">${formatBRL(u.cred)}</td>
              <td class="cell-num">${formatBRL(u.liq)}</td>
              <td class="cell-num cell-val-accent">${u.taxaEmpenho.toFixed(2)}%</td>
              <td class="cell-num cell-val-alerta">${u.taxaLiquidacao.toFixed(1)}%</td>
              <td>
                <button type="button" class="btn-select-unit-rank" data-unit-id="${u.id}" title="Selecionar ${u.sigla} e abrir seus Créditos em Tela">
                  Ver Créditos →
                </button>
              </td>
            </tr>
          `;
        })
        .join("");

      rankingTableBody.querySelectorAll(".btn-select-unit-rank").forEach((btn) => {
        btn.addEventListener("click", (e) => {
          e.stopPropagation();
          const unitId = btn.getAttribute("data-unit-id");
          selectUnit(unitId);
          if (typeof window.switchTab === "function") {
            window.switchTab("tab-creditos-tela");
          }
        });
      });
    }
  }

  // ========================================================================
  // 2. SELEÇÃO REATIVA DE UNIDADE
  // ========================================================================
  function selectUnit(unitId) {
    currentUnitId = unitId;
    currentSubFilter = "all";
    currentUGFilter = "all";

    // Aplica esquema cromático heráldico e sincroniza com o shader WebGL
    applyUnitColorScheme(unitId);

    if (logosContainer) {
      logosContainer.querySelectorAll(".logo-card").forEach((card) => {
        const active = card.getAttribute("data-unit-id") === unitId;
        card.classList.toggle("is-active", active);
        card.setAttribute("aria-pressed", String(active));
      });
    }

    // Visibilidade estrita da aba de Ranqueamento: SOMENTE na aba CONSOLIDADO (total)
    const rankingTabBtn = document.querySelector('.tab-nav-btn[data-tab="tab-ranqueamento"]');
    if (rankingTabBtn) {
      if (unitId === "total") {
        rankingTabBtn.style.display = "";
      } else {
        rankingTabBtn.style.display = "none";
        if (activeTab === "tab-ranqueamento" && typeof window.switchTab === "function") {
          window.switchTab("tab-creditos-tela");
        }
      }
    }

    subFilterBtns.forEach((btn) => {
      btn.classList.toggle("is-active", btn.getAttribute("data-filter") === "all");
    });

    ugFilterBtns.forEach((btn) => {
      btn.classList.toggle("is-active", btn.getAttribute("data-ug-filter") === "all");
    });

    updateUnitBanner();

    // Marca todas as abas como pendentes e renderiza imediatamente apenas a aba ativa
    [
      "tab-creditos-tela",
      "tab-ranqueamento",
      "tab-resumo-diario",
      "tab-visao-geral",
      "tab-rastreabilidade",
      "tab-empenhos",
      "tab-fornecedores",
      "tab-riscos"
    ].forEach((id) => dirtyTabs.add(id));
    renderTabIfDirty(activeTab);
  }

  // ========================================================================
  // 3. BANNER DA UNIDADE SELECIONADA
  // ========================================================================
  function updateUnitBanner() {
    const unit = DASHBOARD_DATA.unidades.find((u) => u.id === currentUnitId) || DASHBOARD_DATA.unidades[0];

    if (bannerLogo) {
      bannerLogo.innerHTML = unit.logo
        ? `<img src="${unit.logo}" alt="Brasão de ${unit.sigla}" width="64" height="72">`
        : `<div class="omds-consolidado-icon" aria-hidden="true">6</div>`;
    }

    if (bannerNome) bannerNome.textContent = `${unit.sigla} • ${unit.nome}`;
    if (bannerDesc) bannerDesc.textContent = unit.descricao;

    if (bannerTags) {
      const isConsolidado = unit.id === "total";
      const rankingBannerBtn = isConsolidado
        ? `<button type="button" id="banner-btn-ranking" class="tag-pill tag-pill--ranking" title="Abrir Placar e Ranqueamento das 6 OMDS">Placar de Ranqueamento</button>`
        : "";

      bannerTags.innerHTML = `
        <span class="tag-pill tag-pill--accent">UGs: ${unit.ugs.join(" | ")}</span>
        <span class="tag-pill tag-pill--ok">Execução: ${unit.taxaEmpenho.toFixed(2)}%</span>
        <span class="tag-pill">Exercício 2026</span>
        ${rankingBannerBtn}
      `;

      const btnRank = document.getElementById("banner-btn-ranking");
      if (btnRank) {
        btnRank.addEventListener("click", () => {
          if (typeof window.switchTab === "function") {
            window.switchTab("tab-ranqueamento");
          }
        });
      }
    }

    const subFilterWrap = document.querySelector(".unit-sub-filters");
    if (subFilterWrap) {
      subFilterWrap.style.display = unit.sub ? "flex" : "none";
    }
  }

  // ========================================================================
  // 4. ABA PRINCIPAL: CRÉDITOS EM TELA (NOTAS ATIVAS, PRAZOS E UGS 160/167)
  // ========================================================================
  function renderCreditosEmTela() {
    if (!tableTelaBody) return;

    let items = DASHBOARD_DATA.creditosEmTela;

    // Filtro de Unidade
    if (currentUnitId !== "total") {
      items = items.filter((c) => c.om === currentUnitId);
    }

    // Filtro por UG (160 vs 167)
    if (currentUGFilter !== "all") {
      items = items.filter((c) => c.u === currentUGFilter);
    }

    // Filtro por Busca
    if (searchTelaQuery.trim() !== "") {
      const q = searchTelaQuery.toLowerCase();
      items = items.filter(
        (c) =>
          c.nc.toLowerCase().includes(q) ||
          c.nd.includes(q) ||
          c.ndnome.toLowerCase().includes(q) ||
          c.pi.toLowerCase().includes(q) ||
          c.obj.toLowerCase().includes(q) ||
          c.uasg.includes(q)
      );
    }

    // Totalizadores
    const totalVal = items.reduce((acc, c) => acc + c.v, 0);
    const mediaDias = items.length > 0 ? Math.round(items.reduce((acc, c) => acc + c.dias, 0) / items.length) : 0;

    if (telaCountBadge) telaCountBadge.textContent = `${items.length} itens`;
    if (telaTotalVal) telaTotalVal.textContent = formatBRL(totalVal);
    if (telaDiasMedia) telaDiasMedia.textContent = `${mediaDias} dias`;

    // Ordenação Dinâmica Clicável
    items = sortList(items, sortState.tela.key, sortState.tela.dir, sortState.tela.type);

    if (items.length === 0) {
      tableTelaBody.innerHTML = `
        <tr><td colspan="8" style="text-align: center; padding: 2.5rem; color: var(--text-muted);">
          Nenhum crédito em tela encontrado para os filtros selecionados.
        </td></tr>
      `;
      return;
    }

    tableTelaBody.innerHTML = items
      .map((c) => {
        const isUg167 = c.u === "167";
        const ugBadgeClass = isUg167 ? "badge-emerald" : "badge-cyan";
        const ugLabel = isUg167 ? `UG ${c.uasg} (FEX)` : `UG ${c.uasg} (OGU)`;

        const diasBadgeClass =
          c.dias > 60 ? "badge-rose" : c.dias > 30 ? "badge-amber" : "badge-emerald";

        return `
          <tr data-nc="${c.nc}">
            <td><span class="nc-code-pill">${c.nc}</span></td>
            <td><span class="badge-pill ${ugBadgeClass}">${ugLabel}</span></td>
            <td><strong style="color: var(--text-amber); font-size: 0.78rem;">${c.prazo}</strong></td>
            <td><span class="badge-pill ${diasBadgeClass}">${c.dias} dias</span></td>
            <td>
              <div style="font-family: var(--font-mono); font-weight: 700; color: var(--text-primary); font-size: 0.78rem;">${c.nd}</div>
              <div style="font-size: 0.7rem; color: var(--text-muted);">${c.ndnome}</div>
            </td>
            <td>
              <span style="font-family: var(--font-mono); font-size: 0.75rem; color: var(--text-accent);">${c.pi}</span>
            </td>
            <td>
              <div class="finalidade-truncate" title="${c.obj}">${c.obj || "—"}</div>
            </td>
            <td style="text-align: right; font-family: var(--font-mono); font-weight: 800; color: var(--text-emerald); font-size: 0.88rem;">
              ${formatBRL(c.v)}
            </td>
          </tr>
        `;
      })
      .join("");

    tableTelaBody.querySelectorAll("tr[data-nc]").forEach((row) => {
      row.addEventListener("click", () => openDrawer(row.getAttribute("data-nc")));
    });
  }

  // ========================================================================
  // 5. ABA 2: RESUMO DIÁRIO DE MOVIMENTAÇÕES (O QUE ACONTECEU NAS UNIDADES)
  // ========================================================================
  function renderResumoDiario() {
    if (!resumoDiarioContainer) return;

    let dayDataMap = DASHBOARD_DATA.resumoDiario;
    let unitsToShow =
      currentUnitId === "total"
        ? DASHBOARD_DATA.unidades.filter((u) => u.id !== "total").map((u) => u.id)
        : [currentUnitId];

    let html = "";

    unitsToShow.forEach((uId) => {
      const unit = DASHBOARD_DATA.unidades.find((u) => u.id === uId);
      const days = dayDataMap[uId] || [];

      if (days.length === 0) return;

      html += `
        <div class="risk-unit-block">
          <div class="risk-unit-header">
            <div style="display: flex; align-items: center; gap: 0.75rem;">
              <span style="font-size: 1.25rem;">📅</span>
              <strong style="font-size: 1rem; color: var(--text-primary);">${unit ? unit.nome : uId}</strong>
            </div>
            <span class="badge-pill badge-cyan">${days.length} dias registrados</span>
          </div>
          <div>
            ${days
              .map((d) => {
                const ncsCount = d.n || (d.ncs ? d.ncs.length : 0);
                return `
                <div class="day-card">
                  <div class="day-card-header">
                    <div>
                      <strong style="font-size: 0.9rem; color: var(--text-accent);">Data: ${d.d}</strong>
                      <span style="font-size: 0.75rem; color: var(--text-muted); margin-left: 0.5rem;">(${ncsCount} movimentações)</span>
                    </div>
                    <div style="display: flex; gap: 0.85rem; font-family: var(--font-mono); font-size: 0.8rem;">
                      <span style="color: var(--text-emerald);">Recebido: ${formatBRL(d.rec)}</span>
                      <span style="color: var(--text-rose);">Reduzido: ${formatBRL(d.red)}</span>
                      <span style="color: var(--text-primary); font-weight: 700;">Líquido: ${formatBRL(d.liq)}</span>
                    </div>
                  </div>
                  <div>
                    ${(d.ncs || [])
                      .map(
                        (nc) => `
                      <div class="nc-item-clickable" data-nc-code="${nc[0]}" data-om="${uId}" title="Clique para ver origem e histórico detalhado da NC">
                        <div style="display: flex; gap: 0.5rem; align-items: center;">
                          <span class="nc-code-pill">${nc[0]}</span>
                          <span class="badge-pill ${nc[1] === '167' ? 'badge-emerald' : 'badge-cyan'}">UG ${nc[1]}</span>
                          <span style="color: var(--text-secondary); font-weight: 600;">${nc[2]}</span>
                        </div>
                        <div style="display: flex; gap: 0.5rem 1rem; align-items: center;">
                          <span class="nc-resumo-desc" title="${nc[4]}">${nc[4]}</span>
                          <strong style="font-family: var(--font-mono); color: ${nc[3] >= 0 ? 'var(--text-emerald)' : 'var(--text-rose)'};">${formatBRL(nc[3])}</strong>
                          <span class="nc-action-hint">🔍 Ver Detalhes</span>
                        </div>
                      </div>
                    `
                      )
                      .join("")}
                  </div>
                </div>
              `;
              })
              .join("")}
          </div>
        </div>
      `;
    });

    resumoDiarioContainer.innerHTML = html || `<div style="text-align:center; padding:2rem; color:var(--text-muted);">Nenhum histórico diário disponível.</div>`;

    // Interatividade: clicar na NC para abrir o Raio-X completo
    resumoDiarioContainer.querySelectorAll(".nc-item-clickable").forEach((item) => {
      item.addEventListener("click", () => {
        const ncCode = item.getAttribute("data-nc-code");
        const om = item.getAttribute("data-om");
        openDrawer(ncCode, om);
      });
    });
  }

  // ========================================================================
  // 6. ABA 7: MONITOR DE RISCOS ORÇAMENTÁRIOS (SEPARADO RIGOROSAMENTE POR UNIDADE)
  // ========================================================================
  function renderRiscosSeparadosPorUnidade() {
    if (!riscosList) return;

    let unitsToShow =
      currentUnitId === "total"
        ? DASHBOARD_DATA.unidades.filter((u) => u.id !== "total").map((u) => u.id)
        : [currentUnitId];

    if (riscosHeaderTitle) {
      if (currentUnitId === "total") {
        riscosHeaderTitle.textContent = "Monitor de Riscos Orçamentários — Visão Consolidada por Unidade";
      } else {
        const u = DASHBOARD_DATA.unidades.find((unit) => unit.id === currentUnitId);
        riscosHeaderTitle.textContent = `Monitor de Riscos Orçamentários — ${u ? u.nome : currentUnitId}`;
      }
    }

    const diasEnc = (DASHBOARD_DATA.meta && DASHBOARD_DATA.meta.diasAteEncerramento != null)
      ? DASHBOARD_DATA.meta.diasAteEncerramento
      : 0;
    let html = `
      <div class="risk-alert-card">
        <div>
          <h4>Alerta Institucional: ${diasEnc} Dias para o Encerramento do Exercício Financeiro</h4>
          <p>
            Créditos orçamentários parados há mais de 45 dias ou sem empenho até a virada do SIAFI serão estornados às autoridades concedentes.
          </p>
        </div>
      </div>
    `;

    unitsToShow.forEach((uId) => {
      const unit = DASHBOARD_DATA.unidades.find((u) => u.id === uId);
      const telaItems = DASHBOARD_DATA.creditosEmTela.filter((c) => c.om === uId);

      // Riscos críticos: dias > 45 ou saldo alto parado
      const criticos = telaItems.filter((c) => c.dias > 45 || c.v > 10000);
      const saldoParadoTotal = telaItems.reduce((acc, c) => acc + c.v, 0);

      const severityBadge =
        saldoParadoTotal > 300000
          ? "badge-rose"
          : saldoParadoTotal > 50000
          ? "badge-amber"
          : "badge-emerald";

      html += `
        <div class="risk-unit-block">
          <div class="risk-unit-header">
            <div style="display: flex; align-items: center; gap: 0.85rem;">
              ${unit && unit.logo ? `<img src="${unit.logo}" alt="" width="34" height="38" loading="lazy" style="object-fit:contain;">` : ``}
              <div>
                <strong style="font-size: 1rem; color: var(--text-primary);">${unit ? unit.nome : uId}</strong>
                <div class="toolbar-subtitle">UGs: ${unit ? unit.ugs.join(" | ") : uId}</div>
              </div>
            </div>
            <div style="display: flex; gap: 0.5rem; flex-wrap: wrap; align-items: center;">
              <span class="badge-pill ${severityBadge}">Saldo em Tela: ${formatBRL(saldoParadoTotal)}</span>
              <span class="badge-pill badge-neutral">${criticos.length} alertas</span>
            </div>
          </div>

          <div>
            ${
              criticos.length > 0
                ? criticos
                    .slice(0, 5)
                    .map((c) => {
                      const isUg167 = c.u === "167";
                      return `
                      <div class="empenho-mini-card ${c.dias > 60 ? "empenho-mini-card--crit" : "empenho-mini-card--warn"}">
                        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 0.5rem; margin-bottom: 0.35rem;">
                          <div style="display: flex; gap: 0.45rem; flex-wrap: wrap; align-items: center;">
                            <span class="nc-code-pill">${c.nc}</span>
                            <span class="badge-pill ${isUg167 ? 'badge-emerald' : 'badge-cyan'}">UG ${c.uasg || c.u}</span>
                            <span class="badge-pill ${c.dias > 60 ? 'badge-rose' : 'badge-amber'}">${c.dias} dias parado</span>
                          </div>
                          <span class="cell-num" style="font-weight: 700; color: var(--text-rose);">${formatBRL(c.v)}</span>
                        </div>
                        <div style="font-size: 0.84rem; color: var(--text-primary); margin-bottom: 0.25rem;">${c.obj || c.ndnome}</div>
                        <div style="font-size: 0.78rem; color: var(--text-muted); display: flex; flex-wrap: wrap; gap: 0.5rem; justify-content: space-between;">
                          <span>ND: ${c.nd} • PI: ${c.pi}</span>
                          <span class="cell-val-alerta">Prazo limite: ${c.prazo}</span>
                        </div>
                      </div>
                    `;
                    })
                    .join("")
                : `<div class="cell-val-ok" style="font-size: 0.85rem; padding: 0.5rem 0;">Nenhum crédito em situação de risco crítico para esta unidade.</div>`
            }
          </div>
        </div>
      `;
    });

    riscosList.innerHTML = html;
  }

  // ========================================================================
  // 7. ABA 3: VISÃO GERAL (KPIS & CURVA DE VELOCIDADE)
  // ========================================================================
  function getActiveMetrics() {
    const unit = DASHBOARD_DATA.unidades.find((u) => u.id === currentUnitId) || DASHBOARD_DATA.unidades[0];

    if (unit.sub && currentSubFilter !== "all") {
      const sub = unit.sub[currentSubFilter];
      if (sub) {
        return {
          prov: sub.prov,
          emp: sub.emp,
          cred: sub.cred,
          liq: sub.liq,
          pag: sub.pag,
          conc: 0.0,
          taxaEmpenho: sub.taxaEmp,
          taxaLiquidacao: (sub.liq / sub.emp) * 100,
          taxaPagamento: (sub.pag / sub.liq) * 100
        };
      }
    }

    return {
      prov: unit.prov,
      emp: unit.emp,
      cred: unit.cred,
      liq: unit.liq,
      pag: unit.pag,
      conc: unit.conc,
      taxaEmpenho: unit.taxaEmpenho,
      taxaLiquidacao: unit.taxaLiquidacao,
      taxaPagamento: unit.taxaPagamento
    };
  }

  function updateKPIs() {
    const data = getActiveMetrics();

    animateNumber(kpiProv, data.prov);
    animateNumber(kpiEmp, data.emp);
    animateNumber(kpiCred, data.cred);
    animateNumber(kpiLiq, data.liq);
    animateNumber(kpiPag, data.pag);
    animateNumber(kpiConc, data.conc);

    const empPct = data.prov > 0 ? (data.emp / data.prov) * 100 : 0;
    const credPct = data.prov > 0 ? (data.cred / data.prov) * 100 : 0;
    const liqPct = data.emp > 0 ? (data.liq / data.emp) * 100 : 0;

    if (kpiEmpPct) kpiEmpPct.textContent = formatPercent(empPct);
    if (kpiEmpBar) kpiEmpBar.style.width = `${Math.min(empPct, 100)}%`;

    if (kpiCredPct) kpiCredPct.textContent = formatPercent(credPct);
    if (kpiCredBar) kpiCredBar.style.width = `${Math.min(credPct, 100)}%`;

    if (kpiLiqPct) kpiLiqPct.textContent = formatPercent(liqPct);
    if (kpiLiqBar) kpiLiqBar.style.width = `${Math.min(liqPct, 100)}%`;
  }

  const reduceMotionQuery = window.matchMedia("(prefers-reduced-motion: reduce)");

  function animateNumber(element, targetValue) {
    if (!element) return;
    if (reduceMotionQuery.matches) {
      element.textContent = formatBRL(targetValue);
      return;
    }
    const duration = 260;
    const startTime = performance.now();

    function step(now) {
      const progress = Math.min((now - startTime) / duration, 1);
      const ease = 1 - Math.pow(1 - progress, 3);
      element.textContent = formatBRL(targetValue * ease);

      if (progress < 1) {
        requestAnimationFrame(step);
      } else {
        element.textContent = formatBRL(targetValue);
      }
    }
    requestAnimationFrame(step);
  }

  function resolveCssColor(varName, fallback) {
    const probe = document.createElement("span");
    probe.style.color = `var(${varName})`;
    probe.style.position = "absolute";
    probe.style.visibility = "hidden";
    document.body.appendChild(probe);
    const resolved = getComputedStyle(probe).color || fallback;
    probe.remove();
    return resolved;
  }

  function renderVelocityChart() {
    const container = document.getElementById("chart-container");
    if (!container) return;

    const timeline = DASHBOARD_DATA.timeline || [];
    if (!timeline.length) {
      container.innerHTML = `<div class="table-empty-cell">Sem série histórica disponível.</div>`;
      return;
    }

    // Cores resolvidas dinamicamente da paleta ui/v1 (light-dark() -> rgb real)
    const cProv = resolveCssColor("--bcms-texto-2", "#4a5a58");
    const cEmp = resolveCssColor("--bcms-pri", "#0f3d3e");
    const cLiq = resolveCssColor("--bcms-ok", "#1b6b3a");
    const cGrid = resolveCssColor("--bcms-linha", "#d2dcdb");
    const cBg = resolveCssColor("--bcms-superficie", "#ffffff");
    const cAxis = resolveCssColor("--bcms-texto-2", "#4a5a58");

    const width = 820;
    const height = 260;
    const pad = { top: 25, right: 25, bottom: 35, left: 70 };

    const maxVal = Math.max(1, ...timeline.map((d) => d.prov || 0)) * 1.08;
    const chartW = width - pad.left - pad.right;
    const chartH = height - pad.top - pad.bottom;

    const denom = Math.max(1, timeline.length - 1);
    const getX = (i) => pad.left + (i / denom) * chartW;
    const getY = (val) => pad.top + chartH - (val / maxVal) * chartH;

    let provPath = "";
    let empPath = "";
    let liqPath = "";

    timeline.forEach((d, i) => {
      const x = getX(i);
      const yP = getY(d.prov);
      const yE = getY(d.emp);
      const yL = getY(d.liq);

      if (i === 0) {
        provPath += `M ${x} ${yP}`;
        empPath += `M ${x} ${yE}`;
        liqPath += `M ${x} ${yL}`;
      } else {
        const prevX = getX(i - 1);
        const cpX = prevX + (x - prevX) / 2;
        provPath += ` C ${cpX} ${getY(timeline[i - 1].prov)}, ${cpX} ${yP}, ${x} ${yP}`;
        empPath += ` C ${cpX} ${getY(timeline[i - 1].emp)}, ${cpX} ${yE}, ${x} ${yE}`;
        liqPath += ` C ${cpX} ${getY(timeline[i - 1].liq)}, ${cpX} ${yL}, ${x} ${yL}`;
      }
    });

    const areaPath = `${empPath} L ${getX(timeline.length - 1)} ${pad.top + chartH} L ${pad.left} ${pad.top + chartH} Z`;

    let gridLines = "";
    for (let i = 0; i <= 3; i++) {
      const yVal = (maxVal / 3) * i;
      const yPos = getY(yVal);
      gridLines += `
        <line x1="${pad.left}" y1="${yPos}" x2="${width - pad.right}" y2="${yPos}" stroke="${cGrid}" stroke-dasharray="4 4" />
        <text x="${pad.left - 8}" y="${yPos + 4}" text-anchor="end" fill="${cAxis}" class="chart-axis-text">
          ${(yVal / 1000000).toFixed(1)}M
        </text>
      `;
    }

    let labels = "";
    let points = "";
    timeline.forEach((d, i) => {
      const x = getX(i);
      labels += `<text x="${x}" y="${height - 10}" text-anchor="middle" fill="${cAxis}" class="chart-axis-text">${d.data}</text>`;
      points += `
        <circle cx="${x}" cy="${getY(d.emp)}" r="4" fill="${cBg}" stroke="${cEmp}" stroke-width="2" class="chart-point">
          <title>${d.data}: Empenhado ${formatBRL(d.emp)}</title>
        </circle>
      `;
    });

    container.innerHTML = `
      <svg viewBox="0 0 ${width} ${height}" class="svg-chart" role="img" aria-label="Curva de Aceleração Orçamentária">
        <defs>
          <linearGradient id="gradientEmpArea" x1="0" y1="0" x2="0" y2="1">
            <stop offset="0%" stop-color="${cEmp}" stop-opacity="0.22" />
            <stop offset="100%" stop-color="${cEmp}" stop-opacity="0.0" />
          </linearGradient>
        </defs>
        ${gridLines}
        <path d="${areaPath}" fill="url(#gradientEmpArea)" />
        <path d="${provPath}" fill="none" stroke="${cProv}" stroke-width="2" stroke-linecap="round" />
        <path d="${empPath}" fill="none" stroke="${cEmp}" stroke-width="3" stroke-linecap="round" />
        <path d="${liqPath}" fill="none" stroke="${cLiq}" stroke-width="2" stroke-linecap="round" />
        ${points}
        ${labels}
      </svg>
    `;
  }

  // ========================================================================
  // 8. DEMAIS ABAS (RASTREABILIDADE, EMPENHOS, FORNECEDORES)
  // ========================================================================
  function renderNCTable() {
    if (!tableNCBody) return;

    let list = DASHBOARD_DATA.creditosEmTela || [];
    if (currentUnitId !== "total") {
      list = list.filter((nc) => nc.om === currentUnitId);
    }
    if (currentSubFilter === "ordinario") {
      list = list.filter((nc) => nc.u === "160");
    } else if (currentSubFilter === "saude") {
      list = list.filter((nc) => nc.u === "167");
    }

    if (searchGlobalQuery.trim() !== "") {
      const q = searchGlobalQuery.toLowerCase();
      list = list.filter(
        (nc) =>
          nc.nc.toLowerCase().includes(q) ||
          nc.obj.toLowerCase().includes(q) ||
          nc.nd.includes(q) ||
          nc.pi.toLowerCase().includes(q)
      );
    }

    // Ordenação Dinâmica Clicável
    list = sortList(list, sortState.nc.key, sortState.nc.dir, sortState.nc.type);

    tableNCBody.innerHTML = list.slice(0, 50)
      .map((nc) => `
        <tr data-nc="${nc.nc}">
          <td><span class="nc-code-pill">${nc.nc}</span></td>
          <td><strong>${isBcmsOnly ? `UG ${nc.uasg || nc.u}` : nc.om}</strong></td>
          <td><span style="font-family: var(--font-mono); font-size: 0.75rem;">${nc.nd}</span></td>
          <td><div class="finalidade-truncate" title="${nc.obj}">${nc.obj}</div></td>
          <td style="font-family: var(--font-mono);">${formatBRL(nc.prov || nc.v * 1.5)}</td>
          <td style="font-family: var(--font-mono); color: var(--text-emerald);">${formatBRL(nc.saldo || nc.v)}</td>
          <td><span class="badge-pill badge-cyan">${nc.taxa || 92.5}%</span></td>
        </tr>
      `)
      .join("");

    tableNCBody.querySelectorAll("tr[data-nc]").forEach((row) => {
      row.addEventListener("click", () => openDrawer(row.getAttribute("data-nc")));
    });
  }

  function renderNETable() {
    if (!tableNEBody) return;

    let list = DASHBOARD_DATA.todasNEs || [];
    if (currentUnitId !== "total") {
      const unit = DASHBOARD_DATA.unidades.find((u) => u.id === currentUnitId);
      if (unit) {
        list = list.filter((ne) => ne.omSigla === unit.sigla);
      }
    }

    if (searchNEQuery && searchNEQuery.trim() !== "") {
      const q = searchNEQuery.toLowerCase().trim();
      list = list.filter(
        (ne) =>
          (ne.ne && ne.ne.toLowerCase().includes(q)) ||
          (ne.credor && ne.credor.toLowerCase().includes(q)) ||
          (ne.cnpj && ne.cnpj.toLowerCase().includes(q)) ||
          (ne.processo && ne.processo.toLowerCase().includes(q)) ||
          (ne.omSigla && ne.omSigla.toLowerCase().includes(q))
      );
    }

    if (neCountBadge) {
      neCountBadge.textContent = `${list.length.toLocaleString("pt-BR")} NEs`;
    }

    // Ordenação Dinâmica Clicável
    list = sortList(list, sortState.ne.key, sortState.ne.dir, sortState.ne.type);

    const maxItems = 250;
    const displayList = list.slice(0, maxItems);

    tableNEBody.innerHTML = displayList
      .map(
        (ne) => `
        <tr>
          <td><span class="nc-code-pill nc-code-pill--ok">${ne.ne}</span></td>
          <td><strong>${isBcmsOnly ? `UG ${ne.ug}` : ne.omSigla}</strong></td>
          <td>
            <div style="font-weight: 600;">${ne.credor}</div>
            <div class="toolbar-subtitle">CNPJ: ${ne.cnpj}</div>
          </td>
          <td><span class="kv-mono kv-accent">${ne.processo}</span></td>
          <td class="cell-num">${formatBRL(ne.valor)}</td>
          <td>${ne.data}</td>
          <td><span class="badge-pill badge-cyan">${ne.status}</span></td>
        </tr>
      `
      )
      .join("");

    if (list.length > maxItems) {
      tableNEBody.innerHTML += `
        <tr>
          <td colspan="7" style="text-align: center; color: var(--text-muted); font-size: 0.8rem; padding: 1rem;">
            Mostrando os primeiros ${maxItems} de ${list.length.toLocaleString("pt-BR")} empenhos. Utilize o campo de busca acima para localizar qualquer empenho específico.
          </td>
        </tr>
      `;
    }
  }

  function renderFornecedoresEProcessos() {
    if (fornecedoresList) {
      fornecedoresList.innerHTML = DASHBOARD_DATA.topFornecedores
        .map(
          (f, idx) => `
          <div class="empenho-mini-card" style="display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; flex-wrap: wrap;">
            <div style="display: flex; gap: 0.85rem; align-items: center; min-width: 0;">
              <span style="font-size: 1rem; font-weight: 700; color: var(--text-muted); font-family: var(--font-mono); width: 28px;">#${idx + 1}</span>
              <div style="min-width: 0;">
                <div style="font-weight: 700; color: var(--text-primary); font-size: 0.88rem; overflow-wrap: anywhere;">${f.nome}</div>
                <div class="toolbar-subtitle">CNPJ: ${f.cnpj} • ${f.qtdNEs} NEs${isBcmsOnly ? "" : ` • OM: ${f.omds}`}</div>
              </div>
            </div>
            <div class="cell-num cell-val-ok" style="font-size: 0.92rem;">
              ${formatBRL(f.val)}
            </div>
          </div>
        `
        )
        .join("");
    }

    if (processosList) {
      processosList.innerHTML = DASHBOARD_DATA.topProcessos
        .map(
          (p) => `
          <div class="empenho-mini-card" style="display: flex; justify-content: space-between; align-items: center; gap: 0.75rem; flex-wrap: wrap;">
            <div style="min-width: 0; flex: 1 1 220px;">
              <span class="nc-code-pill" style="margin-bottom: 0.25rem;">${p.proc}</span>
              <div style="font-size: 0.84rem; color: var(--text-primary); overflow-wrap: anywhere;">${p.objeto}</div>
              ${isBcmsOnly ? "" : `<div class="toolbar-subtitle">Solicitante: ${p.omds}</div>`}
            </div>
            <div class="cell-num cell-val-accent" style="font-size: 0.92rem;">
              ${formatBRL(p.val)}
            </div>
          </div>
        `
        )
        .join("");
    }
  }

  // ========================================================================
  // 9. DRAWER LATERAL DE DETALHAMENTO DE NOTA DE CRÉDITO (RAIO-X COMPLETO)
  // ========================================================================
  function openDrawer(ncCode, omHint) {
    if (!drawerBackdrop) return;

    // 1. Localizar dados no mapa global de NCs ou em creditosEmTela
    let ncInfo = (DASHBOARD_DATA.mapaNCs && (DASHBOARD_DATA.mapaNCs[ncCode] || DASHBOARD_DATA.mapaNCs[ncCode.trim()])) || null;
    const ncTela = DASHBOARD_DATA.creditosEmTela.find((item) => item.nc === ncCode || item.nc.endsWith(ncCode) || ncCode.endsWith(item.nc));

    if (!ncInfo && !ncTela) {
      console.warn("NC não encontrada:", ncCode);
      return;
    }

    const fullNC = (ncInfo && ncInfo.nc) || (ncTela && ncTela.nc) || ncCode;
    const omSigla = (ncInfo && ncInfo.om) || (ncTela && ncTela.om) || omHint || "OM";
    const concedenteNome = (ncInfo && ncInfo.concedente_nome) || "Órgão Concedente (SIAFI / COLOG)";
    const opNome = (ncInfo && ncInfo.op_principal) || "DESCENTRALIZAÇÃO DE CRÉDITO";
    const ndStr = (ncInfo && ncInfo.nd ? `${ncInfo.nd} - ${ncInfo.ndn}` : (ncTela ? `${ncTela.nd} - ${ncTela.ndnome}` : "—"));
    const piStr = (ncInfo && ncInfo.pi ? `${ncInfo.pi} (Ação: ${ncInfo.acao || "—"})` : (ncTela ? `${ncTela.pi}` : "—"));
    // Prazo vem do texto da NC (build_data.py / prazo_nc.py). Sem prazo no texto, não se inventa data.
    const prazoStr = (ncTela && ncTela.prazo) || (ncInfo && ncInfo.prazo) || "Não informado na NC";
    const prazoInfo = (ncTela && ncTela.prazo_info) || (ncInfo && ncInfo.prazo_info) || {};
    const finalidadeStr = (ncTela && ncTela.obj) || (ncInfo && ncInfo.obj) || "Finalidade registrada no SIAFI";

    // Valores
    const saldoDisp = (ncTela ? ncTela.v : (ncInfo ? ncInfo.saldo_tela : 0.0));
    const valAlocado = (ncInfo && ncInfo.val_alocado > 0 ? ncInfo.val_alocado : (ncTela ? ncTela.prov : saldoDisp));
    const nesList = (ncInfo && ncInfo.nes && ncInfo.nes.length > 0) ? ncInfo.nes : [];
    const valEmpenhado = nesList.reduce((acc, n) => acc + (n.val || 0), 0) || Math.max(0, valAlocado - saldoDisp);
    const taxaExec = valAlocado > 0 ? (valEmpenhado / valAlocado * 100) : (saldoDisp === 0 ? 100 : 0);

    // Preenchimento do Header do Drawer
    const titleEl = document.getElementById("drawer-nc-title");
    if (titleEl) {
      titleEl.innerHTML = `
        <div style="display: flex; flex-direction: column; gap: 0.35rem;">
          <span style="font-size: 1.15rem; font-family: var(--font-mono); font-weight: 800; color: var(--text-primary); word-break: break-all;">${fullNC}</span>
        </div>
      `;
    }

    const concedenteEl = document.getElementById("drawer-concedente-name");
    if (concedenteEl) concedenteEl.textContent = concedenteNome;

    const opBadge = document.getElementById("drawer-op-badge");
    if (opBadge) {
      opBadge.textContent = opNome;
      opBadge.className = `badge-pill ${opNome.includes("ANUL") ? "badge-rose" : (opNome.includes("DETALH") ? "badge-amber" : "badge-cyan")}`;
    }

    const omdsEl = document.getElementById("drawer-omds-name");
    if (omdsEl) omdsEl.textContent = `${omSigla} (UG ${(ncInfo && ncInfo.ug) || (ncTela && ncTela.u) || "160"})`;

    const ndEl = document.getElementById("drawer-nd-val");
    if (ndEl) ndEl.textContent = ndStr;

    const piEl = document.getElementById("drawer-pi-val");
    if (piEl) piEl.textContent = piStr;

    const prazoEl = document.getElementById("drawer-prazo-val");
    if (prazoEl) {
      const partes = [prazoStr];
      if (prazoInfo.tipo) partes.push(prazoInfo.tipo);
      const posicao = (DASHBOARD_DATA.meta && DASHBOARD_DATA.meta.posicaoData) || "";
      if (/^\d{2}\/\d{2}\/\d{4}$/.test(prazoStr) && posicao && parseBRDate(prazoStr) < parseBRDate(posicao)) {
        partes.push("vencido");
      }
      prazoEl.textContent = partes.join(" · ");
      prazoEl.title = [prazoInfo.fonte && `Fonte: ${prazoInfo.fonte}`, prazoInfo.regra, prazoInfo.trecho && `Trecho: "${prazoInfo.trecho}"`]
        .filter(Boolean).join("\n");
    }

    const finalidadeEl = document.getElementById("drawer-finalidade-text");
    if (finalidadeEl) finalidadeEl.textContent = finalidadeStr;

    // Valores
    const provEl = document.getElementById("drawer-prov-val");
    if (provEl) provEl.textContent = formatBRL(valAlocado);

    const empEl = document.getElementById("drawer-emp-val");
    if (empEl) empEl.textContent = formatBRL(valEmpenhado);

    const saldoEl = document.getElementById("drawer-saldo-val");
    if (saldoEl) saldoEl.textContent = formatBRL(saldoDisp);

    const execEl = document.getElementById("drawer-execucao-val");
    if (execEl) execEl.textContent = formatPercent(taxaExec);

    // Movimentações Registradas da NC
    const movContainer = document.getElementById("drawer-movimentacoes-list");
    if (movContainer) {
      const movs = (ncInfo && ncInfo.movimentacoes) ? ncInfo.movimentacoes : [];
      if (movs.length > 0) {
        movContainer.innerHTML = movs.map((m) => {
          const isAnul = m.op.includes("ANUL") || m.val < 0;
          const isDet = m.op.includes("DETALH");
          const cardClass = isAnul ? "drawer-mov-card is-anulacao" : (isDet ? "drawer-mov-card is-detalhamento" : "drawer-mov-card");
          return `
            <div class="${cardClass}">
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.25rem;">
                <strong style="color: var(--text-primary); font-size: 0.8rem;">${m.op || "Movimentação"}</strong>
                <span style="font-family: var(--font-mono); font-weight: 700; color: ${m.val >= 0 ? "var(--text-emerald)" : "var(--text-rose)"};">
                  ${m.val >= 0 ? "+" : ""}${formatBRL(m.val)}
                </span>
              </div>
              <div style="font-size: 0.72rem; color: var(--text-muted); margin-bottom: 0.25rem;">
                Data: ${m.dia || "Exercício 2026"} • ND: ${m.nd} (${m.ndn || "Geral"})
              </div>
              <div style="font-size: 0.74rem; color: var(--text-secondary); line-height: 1.3;">
                ${m.obj || "Registro efetuado no SIAFI"}
              </div>
            </div>
          `;
        }).join("");
      } else {
        movContainer.innerHTML = `
          <div class="drawer-info-card" style="font-size: 0.8rem; color: var(--text-muted);">
            Aporte inicial descentralizado diretamente para a unidade no exercício de 2026.
          </div>
        `;
      }
    }

    // Empenhos vinculados
    const empenhosContainer = document.getElementById("drawer-empenhos-list");
    if (empenhosContainer) {
      if (nesList.length > 0) {
        empenhosContainer.innerHTML = nesList.map((ne) => `
          <div class="empenho-mini-card">
            <div style="display: flex; justify-content: space-between; align-items: center; gap: 0.5rem; margin-bottom: 0.25rem;">
              <span class="nc-code-pill nc-code-pill--ok">${ne.ne}</span>
              <span class="cell-num" style="font-weight: 700;">${formatBRL(ne.val)}</span>
            </div>
            <div style="font-size: 0.84rem; font-weight: 600; color: var(--text-primary);">${ne.fav || "Credor"}</div>
            <div style="font-size: 0.76rem; color: var(--text-muted); display: flex; justify-content: space-between; flex-wrap: wrap; gap: 0.35rem; margin-top: 0.25rem;">
              <span>CNPJ: ${ne.doc || "—"}</span>
              <span class="kv-mono kv-accent">${ne.proc || "Processo"}</span>
            </div>
            <div style="font-size: 0.74rem; color: var(--text-muted); margin-top: 0.35rem; display: flex; justify-content: space-between; align-items: center;">
              <span>Data: ${ne.dia || "—"}</span>
              <span class="badge-pill badge-cyan">${ne.prova || "Auditado"}</span>
            </div>
          </div>
        `).join("");
      } else {
        empenhosContainer.innerHTML = `
          <div class="drawer-info-card" style="font-size: 0.8rem; color: var(--text-muted); text-align: center; border-style: dashed;">
            Nenhum empenho emitido até o momento. Saldo integral disponível para execução pela unidade gestora.
          </div>
        `;
      }
    }

    drawerBackdrop.removeAttribute("inert");
    drawerBackdrop.setAttribute("aria-hidden", "false");
    drawerBackdrop.classList.add("is-open");
    document.body.style.overflow = "hidden";
  }

  function closeDrawer() {
    if (!drawerBackdrop) return;
    drawerBackdrop.classList.remove("is-open");
    drawerBackdrop.setAttribute("aria-hidden", "true");
    drawerBackdrop.setAttribute("inert", "");
    document.body.style.overflow = "";
  }

  function setupSortableHeaders() {
    document.querySelectorAll("th.sortable-th").forEach((th) => {
      th.addEventListener("click", () => {
        const table = th.getAttribute("data-table"); // "tela", "nc", "ne"
        const sortKey = th.getAttribute("data-sort");
        const type = th.getAttribute("data-type") || "string";

        if (!table || !sortKey || !sortState[table]) return;

        if (sortState[table].key === sortKey) {
          // Inverter direção
          sortState[table].dir = sortState[table].dir === "asc" ? "desc" : "asc";
        } else {
          sortState[table].key = sortKey;
          sortState[table].type = type;
          sortState[table].dir = (type === "number" || type === "date") ? "desc" : "asc";
        }

        // Atualizar ícones visuais
        const tableEl = th.closest("table");
        if (tableEl) {
          tableEl.querySelectorAll("th.sortable-th").forEach((otherTh) => {
            const isCurrent = otherTh === th;
            otherTh.classList.toggle("is-active", isCurrent);
            const iconEl = otherTh.querySelector(".sort-icon");
            if (iconEl) {
              if (isCurrent) {
                iconEl.textContent = sortState[table].dir === "asc" ? "▲" : "▼";
              } else {
                iconEl.textContent = "↕";
              }
            }
          });
        }

        // Re-renderizar a tabela correspondente
        if (table === "tela") renderCreditosEmTela();
        else if (table === "nc") renderNCTable();
        else if (table === "ne") renderNETable();
      });
    });
  }

  if (drawerCloseBtn) drawerCloseBtn.addEventListener("click", closeDrawer);
  if (drawerBackdrop) {
    drawerBackdrop.addEventListener("click", (e) => {
      if (e.target === drawerBackdrop) closeDrawer();
    });
  }
  window.addEventListener("keydown", (e) => {
    if (e.key === "Escape") closeDrawer();
  });

  // ========================================================================
  // 10. CONTROLADORES DE EVENTOS
  // ========================================================================
  // Navegação por Abas Unificada
  window.switchTab = function (tabId) {
    const allTabBtns = document.querySelectorAll(".tab-nav-btn");
    const allTabPanes = document.querySelectorAll(".tab-pane");

    allTabBtns.forEach((b) => {
      if (b.getAttribute("data-tab") === tabId) {
        b.classList.add("is-active");
        b.scrollIntoView({ behavior: "smooth", inline: "center", block: "nearest" });
      } else {
        b.classList.remove("is-active");
      }
    });

    allTabPanes.forEach((p) => {
      p.classList.toggle("is-active", p.id === tabId);
    });

    activeTab = tabId;
    renderTabIfDirty(tabId);
  };

  tabNavBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      const targetId = btn.getAttribute("data-tab");
      window.switchTab(targetId);
    });
  });

  // Sub-filtros da OM (Ordinário vs Saúde)
  subFilterBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      subFilterBtns.forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      currentSubFilter = btn.getAttribute("data-filter");
      updateKPIs();
      renderCreditosEmTela();
      renderNCTable();
    });
  });

  // Filtros de UG na tela principal (Todas vs 160 vs 167)
  ugFilterBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      ugFilterBtns.forEach((b) => b.classList.remove("is-active"));
      btn.classList.add("is-active");
      currentUGFilter = btn.getAttribute("data-ug-filter");
      renderCreditosEmTela();
    });
  });

  // Busca na Tela Principal
  if (searchTelaInput) {
    searchTelaInput.addEventListener("input", (e) => {
      searchTelaQuery = e.target.value;
      renderCreditosEmTela();
    });
  }

  // Busca Global
  if (searchGlobalInput) {
    searchGlobalInput.addEventListener("input", (e) => {
      searchGlobalQuery = e.target.value;
      renderNCTable();
      renderNETable();
    });
  }

  // Busca na Tabela de Empenhos
  if (searchNEInput) {
    searchNEInput.addEventListener("input", (e) => {
      searchNEQuery = e.target.value;
      renderNETable();
    });
  }

  // Controle do Placar de Ranqueamento
  if (rankCritBtns) {
    rankCritBtns.forEach((btn) => {
      btn.addEventListener("click", () => {
        rankCritBtns.forEach((b) => b.classList.remove("is-active"));
        btn.classList.add("is-active");
        currentRankCriteria = btn.getAttribute("data-crit");
        renderRankingCard();
      });
    });
  }

  if (btnToggleRanking && rankingSection) {
    btnToggleRanking.addEventListener("click", () => {
      const isCollapsed = rankingSection.classList.toggle("is-collapsed");
      if (rankingToggleIcon) rankingToggleIcon.textContent = isCollapsed ? "▼" : "▲";
      if (rankingToggleText) rankingToggleText.textContent = isCollapsed ? "Expandir Placar" : "Ocultar Placar";
    });
  }

  // ========================================================================
  // NAVEGAÇÃO DE ABAS: ARRASTE E ROLAGEM HORIZONTAL SUAVE
  // ========================================================================
  const tabsNav = document.querySelector(".sicof-tabs-nav");
  if (tabsNav) {
    let isDown = false;
    let startX;
    let scrollLeft;

    tabsNav.addEventListener("mousedown", (e) => {
      isDown = true;
      tabsNav.classList.add("is-dragging");
      startX = e.pageX - tabsNav.offsetLeft;
      scrollLeft = tabsNav.scrollLeft;
    });

    tabsNav.addEventListener("mouseleave", () => {
      isDown = false;
      tabsNav.classList.remove("is-dragging");
    });

    tabsNav.addEventListener("mouseup", () => {
      isDown = false;
      tabsNav.classList.remove("is-dragging");
    });

    tabsNav.addEventListener("mousemove", (e) => {
      if (!isDown) return;
      e.preventDefault();
      const x = e.pageX - tabsNav.offsetLeft;
      const walk = (x - startX) * 1.5;
      tabsNav.scrollLeft = scrollLeft - walk;
    });

    tabsNav.addEventListener(
      "wheel",
      (e) => {
        if (e.deltaY !== 0) {
          e.preventDefault();
          tabsNav.scrollLeft += e.deltaY;
        }
      },
      { passive: false }
    );
  }

  // ========================================================================
  // EXPORTAÇÃO EXECUTIVA MICROSOFT EXCEL (.XLSX) — EXCLUSIVO CRÉDITOS EM TELA
  // ========================================================================
  async function exportCreditosEmTelaExcel(preferSortKey = null) {
    let items = DASHBOARD_DATA.creditosEmTela;
    if (currentUnitId !== "total") {
      items = items.filter((c) => c.om === currentUnitId);
    }
    if (currentUGFilter !== "all") {
      items = items.filter((c) => c.u === currentUGFilter);
    }
    if (searchTelaQuery.trim() !== "") {
      const q = searchTelaQuery.toLowerCase();
      items = items.filter(
        (c) =>
          c.nc.toLowerCase().includes(q) ||
          c.nd.includes(q) ||
          c.ndnome.toLowerCase().includes(q) ||
          c.pi.toLowerCase().includes(q) ||
          c.obj.toLowerCase().includes(q) ||
          c.uasg.includes(q)
      );
    }

    const sortKey = preferSortKey || sortState.tela.key || "v";
    const sortDir = sortState.tela.dir || "desc";
    const sortType = sortState.tela.type || (sortKey === "v" || sortKey === "dias" ? "number" : "string");
    items = sortList(items, sortKey, sortDir, sortType);

    const unit = DASHBOARD_DATA.unidades.find((u) => u.id === currentUnitId) || DASHBOARD_DATA.unidades[0];
    const totalVal = items.reduce((acc, c) => acc + c.v, 0);

    // Carrega ExcelJS sob demanda no primeiro clique
    if (typeof ExcelJS === "undefined") {
      try {
        await loadScriptOnce(`${assetPrefix}exceljs.min.js`);
      } catch (e) {
        console.warn("ExcelJS indisponível, tentando SheetJS:", e);
      }
    }
    if (typeof ExcelJS === "undefined" && typeof XLSX === "undefined") {
      try {
        await loadScriptOnce(`${assetPrefix}xlsx.full.min.js`);
      } catch (e) {
        console.warn("SheetJS indisponível:", e);
      }
    }

    // Se ExcelJS estiver disponível, gera XLSX estilizado com paleta do site
    if (typeof ExcelJS !== "undefined") {
      try {
        const workbook = new ExcelJS.Workbook();
        workbook.creator = isBcmsOnly
          ? "Crédito · BCMS (UG 160329 / 167329)"
          : "Crédito · Base de Apoio Logístico";
        workbook.lastModifiedBy = "SIAFI / Tesouro Gerencial";
        workbook.created = new Date();
        workbook.modified = new Date();

        const sheet = workbook.addWorksheet("Créditos em Tela", {
          views: [{ state: "frozen", ySplit: 3, xSplit: 0 }]
        });

        // 1. Título Executivo (Navy #0F172A)
        const titleRow = sheet.addRow(["SISTEMA DE CONTROLE ORÇAMENTÁRIO E FINANCEIRO — CRÉDITOS EM TELA"]);
        sheet.mergeCells("A1:K1");
        titleRow.height = 36;
        titleRow.getCell(1).font = { name: "Segoe UI", size: 14, bold: true, color: { argb: "FFFFFFFF" } };
        titleRow.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F172A" } };
        titleRow.getCell(1).alignment = { vertical: "middle", horizontal: "left", indent: 1 };

        // 2. Metadados Executivos (#1E293B com Ciano #38BDF8)
        const ugText = currentUGFilter === "all" ? "Todas as UGs (160 OGU / 167 FEX)" : currentUGFilter === "160" ? "UG 160 (OGU — Orçamento Geral da União)" : "UG 167 (FEX — Fundo do Exército)";
        const sortLabelDesc = sortKey === "dias" ? "Por Dias em Tela (Idade)" : sortKey === "v" ? "Por Saldo em Tela (Valor)" : "Padrão";
        const metaText = `Unidade: ${unit.nome.toUpperCase()} (${unit.sigla})  •  Gestão: ${ugText}  •  Notas em Tela: ${items.length}  •  Totalizador: R$ ${totalVal.toLocaleString("pt-BR", { minimumFractionDigits: 2 })}  •  Posição: ${DASHBOARD_DATA.meta.posicaoData}  •  Ordenação: ${sortLabelDesc}`;

        const metaRow = sheet.addRow([metaText]);
        sheet.mergeCells("A2:K2");
        metaRow.height = 24;
        metaRow.getCell(1).font = { name: "Segoe UI", size: 9.5, bold: true, color: { argb: "FF38BDF8" } };
        metaRow.getCell(1).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };
        metaRow.getCell(1).alignment = { vertical: "middle", horizontal: "left", indent: 1 };

        // 3. Cabeçalhos das Colunas
        const headers = [
          "Nota de Crédito (NC)",
          "Unidade (OM)",
          "Gestão / UG",
          "UASG",
          "Prazo Limite",
          "Dias em Tela (Idade)",
          "Natureza Despesa (ND)",
          "Denominação da Despesa",
          "Plano Interno (PI)",
          "Finalidade / Objeto do Recurso",
          "Saldo Disponível (R$)"
        ];
        const headerRow = sheet.addRow(headers);
        headerRow.height = 28;

        headerRow.eachCell((cell, colNumber) => {
          cell.font = { name: "Segoe UI", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F172A" } };
          cell.alignment = {
            vertical: "middle",
            horizontal: colNumber === 11 ? "right" : (colNumber <= 6 || colNumber === 7 || colNumber === 9) ? "center" : "left"
          };
          cell.border = {
            top: { style: "thin", color: { argb: "FF38BDF8" } },
            bottom: { style: "medium", color: { argb: "FF38BDF8" } },
            left: { style: "thin", color: { argb: "FF334155" } },
            right: { style: "thin", color: { argb: "FF334155" } }
          };
        });

        // 4. Linhas de Dados com Formatação e Cores da Identidade Visual
        items.forEach((c, idx) => {
          const isEven = idx % 2 === 0;
          const zebraBg = isEven ? "FFFFFFFF" : "FFF8FAFC";
          const ugDesc = c.u === "167" ? "UG 167 (FEX — Fundo do Exército)" : "UG 160 (OGU — Orçamento Geral da União)";
          const omSigla = (DASHBOARD_DATA.unidades.find((u) => u.id === c.om)?.sigla) || c.om.toUpperCase();

          const row = sheet.addRow([
            c.nc,
            omSigla,
            ugDesc,
            c.uasg,
            c.prazo,
            c.dias,
            c.nd,
            c.ndnome || "—",
            c.pi,
            c.obj || "—",
            c.v
          ]);
          row.height = 22;

          row.eachCell((cell, colNumber) => {
            cell.font = { name: "Segoe UI", size: 9.5, color: { argb: "FF0F172A" } };
            cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: zebraBg } };
            cell.border = {
              bottom: { style: "thin", color: { argb: "FFE2E8F0" } },
              left: { style: "thin", color: { argb: "FFF1F5F9" } },
              right: { style: "thin", color: { argb: "FFF1F5F9" } }
            };

            // NC
            if (colNumber === 1) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Consolas", size: 9.5, bold: true, color: { argb: "FF0284C7" } };
            }
            // OM
            else if (colNumber === 2) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Segoe UI", size: 9.5, bold: true, color: { argb: "FF0F172A" } };
            }
            // UG
            else if (colNumber === 3) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Segoe UI", size: 9, color: c.u === "167" ? { argb: "FF059669" } : { argb: "FF0284C7" } };
            }
            // UASG
            else if (colNumber === 4) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Consolas", size: 9.5 };
            }
            // Prazo
            else if (colNumber === 5) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Segoe UI", size: 9, bold: true, color: { argb: "FFD97706" } };
            }
            // Dias em Tela (Idade) - Destaque por Gravidade
            else if (colNumber === 6) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.numFmt = '#,##0" dias"';
              if (c.dias > 60) {
                cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFFE4E6" } };
                cell.font = { name: "Segoe UI", size: 9.5, bold: true, color: { argb: "FF9F1239" } };
              } else if (c.dias > 30) {
                cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFEF3C7" } };
                cell.font = { name: "Segoe UI", size: 9.5, bold: true, color: { argb: "FF92400E" } };
              } else {
                cell.font = { name: "Segoe UI", size: 9.5, bold: true, color: { argb: "FF047857" } };
              }
            }
            // ND
            else if (colNumber === 7) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Consolas", size: 9.5, bold: true };
            }
            // Descrição
            else if (colNumber === 8) {
              cell.alignment = { horizontal: "left", vertical: "middle" };
            }
            // PI
            else if (colNumber === 9) {
              cell.alignment = { horizontal: "center", vertical: "middle" };
              cell.font = { name: "Consolas", size: 9, color: { argb: "FF0284C7" } };
            }
            // Objeto
            else if (colNumber === 10) {
              cell.alignment = { horizontal: "left", vertical: "middle" };
            }
            // Saldo Disponível (R$)
            else if (colNumber === 11) {
              cell.alignment = { horizontal: "right", vertical: "middle" };
              cell.numFmt = '"R$ "#,##0.00;[Red]-"R$ "#,##0.00';
              cell.font = { name: "Segoe UI", size: 10, bold: true, color: { argb: "FF047857" } };
            }
          });
        });

        // 5. Linha de Rodapé com Totais e Médias (Fórmulas do Excel)
        const lastDataRow = items.length + 3;
        const totalRow = sheet.addRow([
          `TOTAL GERAL (${items.length} NOTAS)`,
          "",
          "",
          "",
          "MÉDIA DIAS:",
          { formula: `AVERAGE(F4:F${lastDataRow})` },
          "",
          "",
          "",
          "SALDO TOTAL:",
          { formula: `SUM(K4:K${lastDataRow})` }
        ]);
        totalRow.height = 30;

        totalRow.eachCell((cell, colNumber) => {
          cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F172A" } };
          cell.border = {
            top: { style: "medium", color: { argb: "FF38BDF8" } },
            bottom: { style: "double", color: { argb: "FF38BDF8" } }
          };

          if (colNumber === 1) {
            cell.font = { name: "Segoe UI", size: 10, bold: true, color: { argb: "FF38BDF8" } };
            cell.alignment = { vertical: "middle", horizontal: "left", indent: 1 };
          } else if (colNumber === 5 || colNumber === 10) {
            cell.font = { name: "Segoe UI", size: 9, bold: true, color: { argb: "FF94A3B8" } };
            cell.alignment = { vertical: "middle", horizontal: "right" };
          } else if (colNumber === 6) {
            cell.font = { name: "Segoe UI", size: 10, bold: true, color: { argb: "FFF59E0B" } };
            cell.alignment = { vertical: "middle", horizontal: "center" };
            cell.numFmt = '#,##0" dias"';
          } else if (colNumber === 11) {
            cell.font = { name: "Segoe UI", size: 11, bold: true, color: { argb: "FF34D399" } };
            cell.alignment = { vertical: "middle", horizontal: "right" };
            cell.numFmt = '"R$ "#,##0.00';
          }
        });

        // 6. Ativar AutoFilter nativo no Excel para que o usuário possa ordenar por qualquer coluna
        sheet.autoFilter = {
          from: { row: 3, column: 1 },
          to: { row: lastDataRow, column: 11 }
        };

        // 7. Larguras das Colunas Calibradas
        sheet.columns = [
          { width: 20 }, // NC
          { width: 14 }, // OM
          { width: 18 }, // UG
          { width: 12 }, // UASG
          { width: 14 }, // Prazo
          { width: 16 }, // Dias em Tela (Idade)
          { width: 16 }, // ND
          { width: 34 }, // Denominação
          { width: 16 }, // PI
          { width: 48 }, // Finalidade
          { width: 22 }  // Saldo
        ];

        // 8. Download como Arquivo Binário .xlsx
        const buffer = await workbook.xlsx.writeBuffer();
        const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
        const url = window.URL.createObjectURL(blob);
        const a = document.createElement("a");
        a.href = url;
        const sortLabel = sortKey === "dias" ? "por_Idade" : "por_Valor";
        a.download = `SICOF_Creditos_em_Tela_${unit.sigla}_${sortLabel}_${new Date().toISOString().slice(0, 10)}.xlsx`;
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        window.URL.revokeObjectURL(url);
        return;
      } catch (err) {
        console.error("Erro na exportação ExcelJS, acionando fallback XLSX:", err);
      }
    }

    // Fallback SheetJS (XLSX)
    if (typeof XLSX !== "undefined") {
      const wb = XLSX.utils.book_new();
      const headers = [
        "Nota de Crédito",
        "Unidade (OM)",
        "UG Emitente",
        "UASG",
        "Prazo / Status",
        "Dias em Tela (Idade)",
        "Natureza Despesa (ND)",
        "Descrição da Despesa",
        "Plano Interno (PI)",
        "Finalidade / Objeto do Recurso",
        "Saldo Disponível (R$)"
      ];
      const rows = items.map((c) => [
        c.nc,
        c.om.toUpperCase(),
        `UG ${c.u}`,
        c.uasg,
        c.prazo,
        c.dias,
        c.nd,
        c.ndnome || "—",
        c.pi,
        c.obj || "—",
        c.v
      ]);

      const ws = XLSX.utils.aoa_to_sheet([
        [`SICOF 3.0 — CRÉDITOS EM TELA (${unit.sigla})`],
        [`Notas: ${items.length} • Total: R$ ${totalVal.toLocaleString("pt-BR", { minimumFractionDigits: 2 })}`],
        [],
        headers,
        ...rows
      ]);
      XLSX.utils.book_append_sheet(wb, ws, "Créditos em Tela");
      XLSX.writeFile(wb, `SICOF_Creditos_em_Tela_${unit.sigla}.xlsx`);
    } else {
      alert("Biblioteca de exportação não carregada.");
    }
  }

  // Event Listeners dos Botões de Exportação
  if (btnExport) {
    btnExport.addEventListener("click", () => exportCreditosEmTelaExcel());
  }

  const btnExportTelaTab = document.getElementById("btn-export-tela-tab");
  if (btnExportTelaTab) {
    btnExportTelaTab.addEventListener("click", () => exportCreditosEmTelaExcel());
  }

  // ========================================================================
  // 11. INICIALIZAÇÃO & LINKS COM TEMA (ui/v1)
  // ========================================================================

  function updateHeaderMetadata() {
    const meta = DASHBOARD_DATA.meta || {};
    const posEl = document.getElementById("header-posicao-meta");
    if (posEl && meta.posicaoData) {
      const ultMov = meta.ultimaMovimentacao ? ` (Últ. NC: ${meta.ultimaMovimentacao})` : "";
      const diasTxt = meta.diasAteEncerramento != null ? ` • ${meta.diasAteEncerramento} dias para o encerramento do exercício` : "";
      posEl.textContent = `● Posição ${meta.posicaoData}${ultMov}${diasTxt}`;
      posEl.title = [
        meta.dataColetaFonte ? `Dados colhidos em ${meta.posicaoData}${meta.dataColetaHora ? " às " + meta.dataColetaHora : ""} (${meta.dataColetaFonte})` : "",
        meta.atualizadoEm ? `Site publicado em ${meta.atualizadoEm}` : "",
      ].filter(Boolean).join("\n");
    }

    const riscosSubEl = document.getElementById("riscos-subtitle");
    if (riscosSubEl && meta.diasAteEncerramento != null) {
      riscosSubEl.textContent = `Análise preventiva de créditos parados, prazos críticos e risco de estorno no encerramento (${meta.diasAteEncerramento} dias)`;
    }

    const chartTitleEl = document.getElementById("chart-accel-title");
    if (chartTitleEl && meta.mesAtualNome && meta.exercicio) {
      chartTitleEl.textContent = `Curva de Aceleração Orçamentária (Julho a ${meta.mesAtualNome}/${meta.exercicio})`;
    }

    if (neCountBadge) {
      const totalNes = (DASHBOARD_DATA.todasNEs || []).length;
      neCountBadge.textContent = `${totalNes.toLocaleString("pt-BR")} NEs`;
    }
  }

  // Links marcados com [data-leva-tema] levam o tema escolhido de volta ao Portal BCMS
  document.querySelectorAll("a[data-leva-tema]").forEach((link) => {
    const syncHref = () => {
      if (window.BCMS_TEMA && typeof window.BCMS_TEMA.comTema === "function") {
        const base = link.dataset.hrefBase || link.getAttribute("href");
        if (!base) return;
        link.dataset.hrefBase = base;
        link.href = window.BCMS_TEMA.comTema(base);
      }
    };
    link.addEventListener("pointerdown", syncHref);
    link.addEventListener("focus", syncHref);
  });

  // Redesenha o gráfico SVG quando o tema mudar (botão, ?tema=, outra aba ou troca do SO)
  const redrawChartOnTheme = () => {
    if (!dirtyTabs.has("tab-visao-geral")) {
      requestAnimationFrame(() => renderVelocityChart());
    }
  };
  document.addEventListener("bcms:tema", redrawChartOnTheme);
  window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", redrawChartOnTheme);

  updateHeaderMetadata();
  setupSortableHeaders();
  if (!isBcmsOnly) {
    renderLogosShowcase();
  }
  selectUnit(isBcmsOnly ? "BCMS" : "total");
});
