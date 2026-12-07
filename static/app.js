(() => {
  const companyInput = document.getElementById("companyInput");
  const autocompleteList = document.getElementById("autocompleteList");
  const analyzeBtn = document.getElementById("analyzeBtn");
  const forecastControl = document.getElementById("forecastControl");
  const basisControl = document.getElementById("basisControl");
  const errorBanner = document.getElementById("errorBanner");
  const loadingState = document.getElementById("loadingState");
  const loadingTitle = document.getElementById("loadingTitle");
  const welcomeState = document.getElementById("welcomeState");
  const dashboard = document.getElementById("dashboard");

  const downloadExcelBtn = document.getElementById("downloadExcelBtn");
  const downloadPdfBtn = document.getElementById("downloadPdfBtn");
  const scrollJourney = document.getElementById("scrollJourney");
  const stickyVerdictBar = document.getElementById("stickyVerdictBar");
  const dockExcelBtn = document.getElementById("dockExcelBtn");
  const dockPdfBtn = document.getElementById("dockPdfBtn");

  let state = {
    ticker: "",
    forecastYears: 5,
    basis: "Consolidated",
    currentData: null,
    acItems: [],
    acIndex: -1,
  };

  let debounceTimer = null;

  // -------------------------------------------------------------------------
  // 1. 3D Perspective Financial Grid Background + Scroll & Mouse Parallax
  // -------------------------------------------------------------------------
  function init3DScene() {
    const canvas = document.getElementById("bgCanvas");
    if (!canvas) return;
    const ctx = canvas.getContext("2d");
    let W = 0, H = 0;
    let mouseX = 0, mouseY = 0;
    let scrollRatio = 0;
    let t = 0;

    function resize() {
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      W = window.innerWidth;
      H = window.innerHeight;
      canvas.width = W * dpr;
      canvas.height = H * dpr;
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    }
    resize();
    window.addEventListener("resize", resize);

    window.addEventListener("mousemove", (e) => {
      mouseX = (e.clientX / Math.max(1, W) - 0.5) * 2;
      mouseY = (e.clientY / Math.max(1, H) - 0.5) * 2;
    });

    const scrollProgress = document.getElementById("scrollProgress");
    const orb1 = document.getElementById("orb1");
    const orb2 = document.getElementById("orb2");
    const orb3 = document.getElementById("orb3");
    const journeyRailFill = document.getElementById("journeyRailFill");
    const scrollJourney = document.getElementById("scrollJourney");

    let scrollVel = 0;
    let lastScrollY = window.scrollY;

    window.addEventListener("scroll", () => {
      const sy = window.scrollY;
      scrollVel = Math.min(18, Math.max(-18, (sy - lastScrollY) * 0.35));
      lastScrollY = sy;

      const docH = Math.max(1, document.documentElement.scrollHeight - window.innerHeight);
      scrollRatio = Math.min(1, Math.max(0, sy / docH));
      if (scrollProgress) scrollProgress.style.width = `${(scrollRatio * 100).toFixed(1)}%`;
      if (orb1) orb1.style.transform = `translate3d(0, ${-sy * 0.14}px, 0)`;
      if (orb2) orb2.style.transform = `translate3d(0, ${sy * 0.1}px, 0)`;
      if (orb3) orb3.style.transform = `translate3d(${mouseX * 18}px, ${-sy * 0.08}px, 0)`;

      // Fill the vertical journey rail based on scroll position
      if (journeyRailFill && scrollJourney && scrollJourney.offsetParent !== null) {
        const rect = scrollJourney.getBoundingClientRect();
        const vh = window.innerHeight;
        const pct = Math.min(100, Math.max(0, ((vh * 0.72 - rect.top) / Math.max(1, rect.height)) * 100));
        journeyRailFill.style.height = `${pct.toFixed(1)}%`;
      }
    }, { passive: true });

    // Floating 3D Financial Formula Glyphs
    const GLYPHS = ["=NPV()", "FCFF", "WACC", "0.00", "ROE", "CAPM", "DCF", "EV/EBITDA", "=IFERROR()"];
    const particles = GLYPHS.map((label, idx) => ({
      label,
      wx: ((idx % 3) - 1) * 5.2 + (idx % 2 === 0 ? 1.4 : -1.4),
      wy: 1.4 + (idx % 4) * 0.85,
      wz: 2.5 + idx * 1.4,
      phase: idx * 0.9,
    }));

    const COLS = 26;
    const ROWS = 18;

    function project(gx, gz, gy) {
      const fov = 420;
      const camX = mouseX * 1.4;
      const camY = 2.6 + scrollRatio * 1.6 - mouseY * 0.45;
      const camZ = 4.2 - scrollRatio * 1.2;

      const rx = gx - camX;
      const ry = gy - camY;
      const rz = gz + camZ;
      if (rz <= 0.3) return null;

      const scale = fov / rz;
      return {
        x: W * 0.5 + rx * scale,
        y: H * 0.58 - ry * scale,
        depth: rz,
      };
    }

    function renderFrame() {
      t += 0.015 + Math.abs(scrollVel) * 0.0015;
      scrollVel *= 0.9;
      ctx.clearRect(0, 0, W, H);

      // Subtle deep fintech radial backdrop
      const grad = ctx.createLinearGradient(0, 0, 0, H);
      grad.addColorStop(0, "#040711");
      grad.addColorStop(0.55, "#070d1d");
      grad.addColorStop(1, "#040814");
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, W, H);

      const pts = [];
      for (let z = 0; z < ROWS; z++) {
        const row = [];
        for (let x = 0; x < COLS; x++) {
          const wx = (x - COLS / 2) * 1.15;
          const wz = z * 1.1;
          const wave =
            Math.sin(wx * 0.45 + t) * 0.42 +
            Math.cos(wz * 0.55 - t * 0.8 + scrollRatio * 4.0) * 0.35;
          row.push(project(wx, wz, wave - 0.8));
        }
        pts.push(row);
      }

      // Draw 3D wireframe lattice lines
      for (let z = 0; z < ROWS; z++) {
        for (let x = 0; x < COLS; x++) {
          const p = pts[z][x];
          if (!p) continue;
          const alpha = Math.max(0.02, Math.min(0.26, 1.35 / p.depth));

          if (x + 1 < COLS && pts[z][x + 1]) {
            const pRight = pts[z][x + 1];
            ctx.strokeStyle = `rgba(56, 189, 248, ${alpha.toFixed(3)})`;
            ctx.lineWidth = 0.8;
            ctx.beginPath();
            ctx.moveTo(p.x, p.y);
            ctx.lineTo(pRight.x, pRight.y);
            ctx.stroke();
          }

          if (z + 1 < ROWS && pts[z + 1][x]) {
            const pBack = pts[z + 1][x];
            ctx.strokeStyle = `rgba(16, 185, 129, ${(alpha * 0.85).toFixed(3)})`;
            ctx.lineWidth = 0.75;
            ctx.beginPath();
            ctx.moveTo(p.x, p.y);
            ctx.lineTo(pBack.x, pBack.y);
            ctx.stroke();
          }

          // Glowing vertex nodes near foreground
          if (z < 9 && (x + z) % 2 === 0) {
            ctx.fillStyle = `rgba(110, 231, 183, ${(alpha * 1.6).toFixed(3)})`;
            ctx.beginPath();
            ctx.arc(p.x, p.y, 1.4, 0, Math.PI * 2);
            ctx.fill();
          }
        }
      }

      // Draw floating 3D financial formula glyphs reactive to scroll
      ctx.font = "600 11px Inter, Segoe UI, sans-serif";
      ctx.textAlign = "center";
      particles.forEach((pt) => {
        const zDrift = ((pt.wz - scrollRatio * 6.5 - t * 0.35) % 14 + 14) % 14;
        const yFloat = pt.wy + Math.sin(t * 1.1 + pt.phase) * 0.35;
        const proj = project(pt.wx, zDrift, yFloat);
        if (!proj || proj.depth > 15) return;
        const pAlpha = Math.max(0.04, Math.min(0.28, (1.8 / proj.depth) * (1 - scrollRatio * 0.35)));
        ctx.fillStyle = `rgba(186, 230, 253, ${pAlpha.toFixed(3)})`;
        ctx.fillText(pt.label, proj.x, proj.y);
      });

      requestAnimationFrame(renderFrame);
    }

    requestAnimationFrame(renderFrame);
  }

  // -------------------------------------------------------------------------
  // 2. Scroll-Triggered 3D Reveals & Interactive Mouse 3D Card Tilt
  // -------------------------------------------------------------------------
  let revealObserver = null;

  function initScrollReveals() {
    if (revealObserver) revealObserver.disconnect();
    const els = document.querySelectorAll(".reveal-3d");
    if (!("IntersectionObserver" in window)) {
      els.forEach((el) => el.classList.add("in-view"));
      return;
    }
    revealObserver = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (entry.isIntersecting) {
            entry.target.classList.add("in-view");
          }
        });
      },
      { threshold: 0.08, rootMargin: "0px 0px -24px 0px" }
    );
    els.forEach((el) => revealObserver.observe(el));
  }

  function triggerDashboardReveals() {
    const items = dashboard.querySelectorAll(".reveal-3d");
    items.forEach((el) => el.classList.remove("in-view"));
    initScrollReveals();
    // Stagger top visible cards immediately
    items.forEach((el, idx) => {
      setTimeout(() => {
        const rect = el.getBoundingClientRect();
        if (rect.top < window.innerHeight * 0.96) {
          el.classList.add("in-view");
        }
      }, idx * 75);
    });
  }

  function initCardTilt() {
    document.querySelectorAll(".tilt-card").forEach((card) => {
      if (card.dataset.tiltBound) return;
      card.dataset.tiltBound = "1";

      card.addEventListener("mousemove", (e) => {
        const rect = card.getBoundingClientRect();
        const x = (e.clientX - rect.left) / Math.max(1, rect.width);
        const y = (e.clientY - rect.top) / Math.max(1, rect.height);
        const rx = (0.5 - y) * 5.0;
        const ry = (x - 0.5) * 6.0;
        card.style.setProperty("--mx", `${(x * 100).toFixed(1)}%`);
        card.style.setProperty("--my", `${(y * 100).toFixed(1)}%`);
        if (card.classList.contains("in-view")) {
          card.style.transform = `perspective(1100px) rotateX(${rx.toFixed(2)}deg) rotateY(${ry.toFixed(2)}deg) translateZ(6px)`;
        }
      });

      card.addEventListener("mouseleave", () => {
        if (card.classList.contains("in-view")) {
          card.style.transform = "perspective(1100px) rotateX(0deg) rotateY(0deg) translateZ(0px)";
        } else {
          card.style.transform = "";
        }
      });
    });
  }

  init3DScene();
  initScrollReveals();
  initCardTilt();

  // -------------------------------------------------------------------------
  // 3. Formatting & UI Controls
  // -------------------------------------------------------------------------
  function fmtMoney(val, sym, dec = 2) {
    const n = Number(val) || 0;
    const absStr = Math.abs(n).toLocaleString("en-IN", {
      minimumFractionDigits: dec,
      maximumFractionDigits: dec,
    });
    return n < 0 ? `-${sym}${absStr}` : `${sym}${absStr}`;
  }

  function fmtCompact(val) {
    const n = Number(val) || 0;
    const abs = Math.abs(n);
    if (abs >= 1e5) return (n / 1e5).toFixed(1) + "L";
    if (abs >= 1e3) return (n / 1e3).toFixed(1) + "K";
    return n.toFixed(0);
  }

  function showError(msg) {
    errorBanner.textContent = msg;
    errorBanner.style.display = "block";
  }

  function clearError() {
    errorBanner.style.display = "none";
    errorBanner.textContent = "";
  }

  function setupSegControl(container, onChange) {
    const btns = container.querySelectorAll(".seg-btn");
    btns.forEach((btn) => {
      btn.addEventListener("click", () => {
        btns.forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        onChange(btn.dataset.val);
      });
    });
  }

  setupSegControl(forecastControl, (val) => {
    state.forecastYears = parseInt(val, 10) || 5;
    if (state.ticker) runValuation(state.ticker);
  });

  setupSegControl(basisControl, (val) => {
    state.basis = val || "Consolidated";
    if (state.ticker) runValuation(state.ticker);
  });

  document.querySelectorAll(".chip").forEach((chip) => {
    chip.addEventListener("click", () => {
      const t = chip.dataset.ticker;
      companyInput.value = t;
      closeAutocomplete();
      runValuation(t);
    });
  });

  async function fetchSuggestions(query) {
    try {
      const resp = await fetch(`/api/search?q=${encodeURIComponent(query)}`);
      if (!resp.ok) return;
      const items = await resp.json();
      state.acItems = items || [];
      state.acIndex = -1;
      renderAutocomplete();
    } catch {
      // silent fail on autocomplete
    }
  }

  function renderAutocomplete() {
    if (!state.acItems.length) {
      closeAutocomplete();
      return;
    }
    autocompleteList.innerHTML = state.acItems
      .map(
        (item, idx) => `
      <div class="ac-item ${idx === state.acIndex ? "active" : ""}" data-idx="${idx}">
        <div>
          <div class="ac-name">${escapeHtml(item.name)}</div>
          <div class="ac-meta">${escapeHtml(item.exchange || "")} ${item.sector ? "• " + escapeHtml(item.sector) : ""}</div>
        </div>
        <span class="ac-ticker">${escapeHtml(item.symbol)}</span>
      </div>`
      )
      .join("");
    autocompleteList.classList.add("open");

    autocompleteList.querySelectorAll(".ac-item").forEach((el) => {
      el.addEventListener("mousedown", (e) => {
        e.preventDefault();
        const item = state.acItems[parseInt(el.dataset.idx, 10)];
        if (item) selectSuggestion(item);
      });
    });
  }

  function closeAutocomplete() {
    autocompleteList.classList.remove("open");
    autocompleteList.innerHTML = "";
    state.acIndex = -1;
  }

  function selectSuggestion(item) {
    companyInput.value = `${item.name} (${item.symbol})`;
    closeAutocomplete();
    runValuation(item.symbol);
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  companyInput.addEventListener("input", () => {
    const q = companyInput.value.trim();
    clearTimeout(debounceTimer);
    if (!q) {
      fetchSuggestions("");
      return;
    }
    debounceTimer = setTimeout(() => fetchSuggestions(q), 220);
  });

  companyInput.addEventListener("focus", () => {
    if (!companyInput.value.trim()) fetchSuggestions("");
  });

  companyInput.addEventListener("blur", () => {
    setTimeout(closeAutocomplete, 160);
  });

  companyInput.addEventListener("keydown", (e) => {
    if (autocompleteList.classList.contains("open")) {
      if (e.key === "ArrowDown") {
        e.preventDefault();
        state.acIndex = Math.min(state.acIndex + 1, state.acItems.length - 1);
        renderAutocomplete();
        return;
      }
      if (e.key === "ArrowUp") {
        e.preventDefault();
        state.acIndex = Math.max(state.acIndex - 1, 0);
        renderAutocomplete();
        return;
      }
      if (e.key === "Enter" && state.acIndex >= 0) {
        e.preventDefault();
        selectSuggestion(state.acItems[state.acIndex]);
        return;
      }
    }
    if (e.key === "Enter") {
      e.preventDefault();
      triggerSearchSubmit();
    }
  });

  analyzeBtn.addEventListener("click", triggerSearchSubmit);

  function triggerSearchSubmit() {
    closeAutocomplete();
    let raw = companyInput.value.trim();
    if (!raw) {
      showError("Please enter a company name or ticker symbol (e.g., TCS.NS, NVDA, AAPL).");
      return;
    }
    const m = raw.match(/\(([A-Za-z0-9.&-]+)\)\s*$/);
    if (m) {
      raw = m[1];
    } else if (state.acItems.length > 0 && raw.includes(" ")) {
      raw = state.acItems[0].symbol;
    }
    runValuation(raw.toUpperCase());
  }

  async function runValuation(ticker) {
    clearError();
    state.ticker = ticker;
    welcomeState.style.display = "none";
    if (scrollJourney) scrollJourney.style.display = "none";
    if (stickyVerdictBar) stickyVerdictBar.classList.remove("visible");
    dashboard.style.display = "none";
    loadingTitle.textContent = `Building Institutional Valuation Model for ${ticker}...`;
    loadingState.style.display = "block";

    try {
      const url = `/api/analyze?ticker=${encodeURIComponent(ticker)}&forecast_years=${state.forecastYears}&basis=${encodeURIComponent(state.basis)}`;
      const resp = await fetch(url);
      const data = await resp.json();
      if (!resp.ok) {
        throw new Error(data.detail || "Unable to fetch financial data for this ticker.");
      }
      state.currentData = data;
      renderDashboard(data);
    } catch (err) {
      loadingState.style.display = "none";
      showError(err.message || "An unexpected error occurred while building the model.");
    }
  }

  function animateCounter(el, targetVal, formatter, duration = 720) {
    if (!el) return;
    const end = Number(targetVal) || 0;
    const startTime = performance.now();
    function step(now) {
      const elapsed = now - startTime;
      const p = Math.min(1, elapsed / duration);
      const eased = p === 1 ? 1 : 1 - Math.pow(2, -10 * p);
      el.textContent = formatter(end * eased);
      if (p < 1) requestAnimationFrame(step);
      else el.textContent = formatter(end);
    }
    requestAnimationFrame(step);
  }

  let verdictDockObserver = null;
  function initStickyDockObserver() {
    if (!stickyVerdictBar) return;
    if (verdictDockObserver) verdictDockObserver.disconnect();
    const banner = dashboard.querySelector(".verdict-banner");
    if (!banner || !("IntersectionObserver" in window)) return;
    verdictDockObserver = new IntersectionObserver(
      (entries) => {
        entries.forEach((entry) => {
          if (dashboard.style.display === "block" && !entry.isIntersecting && entry.boundingClientRect.top < 80) {
            stickyVerdictBar.classList.add("visible");
            stickyVerdictBar.setAttribute("aria-hidden", "false");
          } else {
            stickyVerdictBar.classList.remove("visible");
            stickyVerdictBar.setAttribute("aria-hidden", "true");
          }
        });
      },
      { threshold: 0.05 }
    );
    verdictDockObserver.observe(banner);
  }

  const EXCEL_TABS_INFO = [
    { num: "01", name: "1_Executive_Summary", role: "all", badge: "All Roles", desc: "Start here! Base/Bull/Bear dropdown (C7), Verdict, Football Field & A-Z Glossary." },
    { num: "02", name: "2_Editable_Assumptions", role: "analyst", badge: "Analysts", desc: "Edit any Blue input cell (Growth, Margins, CapEx) to test custom scenarios." },
    { num: "03", name: "3_Past_5Yr_Financials", role: "student", badge: "Students", desc: "Cleaned 5-year P&L, Balance Sheet & Cash Flow with plain-English definitions." },
    { num: "04", name: "4_Ratios_&_DuPont", role: "student", badge: "Students", desc: "20+ ratios with Healthy Benchmarks + 3-Step & 5-Step DuPont ROE breakdown." },
    { num: "05", name: "5_Schedules_WC_CapEx_Debt", role: "analyst", badge: "Analysts", desc: "Working Capital Days, PP&E Depreciation & Debt/Interest schedules." },
    { num: "06", name: "6_Future_3_Statements", role: "researcher", badge: "Researchers", desc: "Integrated 5Y/10Y P&L, BS & CF with automated Balance Sheet Check = 0.00." },
    { num: "07", name: "7_WACC_&_CAPM", role: "student", badge: "Students", desc: "Step-by-step Risk-Free Rate, Beta, CAPM Cost of Equity & WACC hurdle rate." },
    { num: "08", name: "8_DCF_Fair_Value", role: "student", badge: "Students", desc: "FCFF & FCFE projections, Gordon vs Exit Terminal Value & Share Price bridge." },
    { num: "09", name: "9_Peer_Comps", role: "researcher", badge: "Researchers", desc: "Sector rivals compared on P/E, EV/EBITDA, EV/Sales & P/B multiples." },
    { num: "10", name: "10_What_If_Sensitivity", role: "analyst", badge: "Analysts", desc: "Three live 5x5 Green-to-Red heatmaps testing WACC, Growth & Margins." },
    { num: "11", name: "11_Health_&_Cash_Audit", role: "researcher", badge: "Researchers", desc: "8-Point SAFE/WATCH/RISK cash & credit audit + Reverse DCF implied growth." },
  ];

  function renderExcelTabsMap(filterRole = "all") {
    const grid = document.getElementById("excelTabsGrid");
    if (!grid) return;
    const filtered = filterRole === "all"
      ? EXCEL_TABS_INFO
      : EXCEL_TABS_INFO.filter((t) => t.role === filterRole || t.role === "all");
    grid.innerHTML = filtered
      .map(
        (t) => `
      <div class="xtab-card">
        <div class="xtab-top">
          <span class="xtab-num">TAB ${t.num}</span>
          <span class="xtab-role">${escapeHtml(t.badge)}</span>
        </div>
        <div class="xtab-name">${escapeHtml(t.name)}</div>
        <div class="xtab-desc">${escapeHtml(t.desc)}</div>
      </div>`
      )
      .join("");
  }

  const roleFilter = document.getElementById("roleFilter");
  if (roleFilter) {
    roleFilter.querySelectorAll(".role-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        roleFilter.querySelectorAll(".role-btn").forEach((b) => b.classList.remove("active"));
        btn.classList.add("active");
        renderExcelTabsMap(btn.dataset.role || "all");
      });
    });
  }

  function renderDashboard(d) {
    loadingState.style.display = "none";
    dashboard.style.display = "block";

    const meta = d.meta;
    const s = d.summary;
    const sym = meta.currency_symbol;

    document.getElementById("compName").textContent = `${meta.company_name} (${meta.ticker})`;
    document.getElementById("compMeta").textContent =
      `${meta.exchange} • ${meta.sector} • ${meta.basis_actual} • ${d.forecast_years}-Year Model • Values in ${meta.unit_label}`;

    animateCounter(document.getElementById("cmpVal"), s.cmp, (v) => fmtMoney(v, sym));
    animateCounter(document.getElementById("targetVal"), s.blended_fair_value, (v) => fmtMoney(v, sym));

    const badge = document.getElementById("verdictBadge");
    badge.textContent = s.verdict;
    const verdictCls =
      s.verdict === "UNDERVALUED" ? "undervalued" :
      s.verdict === "OVERVALUED" ? "overvalued" : "fair";
    badge.className = "verdict-badge " + verdictCls;

    // Populate Floating Sticky Verdict Dock
    const dockTicker = document.getElementById("dockTicker");
    const dockPrice = document.getElementById("dockPrice");
    const dockBadge = document.getElementById("dockBadge");
    if (dockTicker) dockTicker.textContent = `${meta.ticker} • Target ${fmtMoney(s.blended_fair_value, sym)}`;
    if (dockPrice) dockPrice.textContent = `CMP ${fmtMoney(s.cmp, sym)}`;
    if (dockBadge) {
      dockBadge.textContent = s.verdict;
      dockBadge.className = "dock-badge " + verdictCls;
    }

    const sign = s.upside_pct >= 0 ? "+" : "";
    document.getElementById("upsideText").textContent = `${sign}${s.upside_pct.toFixed(1)}% Implied ${s.upside_pct >= 0 ? "Upside" : "Downside"}`;

    animateCounter(document.getElementById("cardDcf"), s.dcf_fair_price, (v) => fmtMoney(v, sym));
    document.getElementById("cardDcfSub").textContent = `Bear ${fmtMoney(s.dcf_bear_price, sym, 0)} – Bull ${fmtMoney(s.dcf_bull_price, sym, 0)}`;

    animateCounter(document.getElementById("cardPeer"), s.peer_fair_price, (v) => fmtMoney(v, sym));
    document.getElementById("cardPeerSub").textContent = `Based on ${d.peer_comps.peers.length} sector competitors`;

    animateCounter(document.getElementById("cardWacc"), s.wacc_pct, (v) => `${v.toFixed(2)}%`);
    document.getElementById("cardWaccSub").textContent = `CAPM Ke: ${(d.wacc.ke * 100).toFixed(1)}% • Beta: ${d.wacc.beta.toFixed(2)}`;

    animateCounter(document.getElementById("cardHealth"), s.health_score, (v) => `${Math.round(v)} / 8`, 550);
    document.getElementById("cardHealthSub").textContent =
      s.health_score >= 6 ? "Strong Balance Sheet & Cash Quality" :
      s.health_score >= 4 ? "Moderate Financial Health (Watch Risks)" : "Weak Cash / Leverage Profile";

    document.getElementById("trendUnit").textContent = `In ${meta.unit_label}`;
    document.getElementById("ffUnit").textContent = `Share Price (${sym}) vs CMP ${fmtMoney(s.cmp, sym)}`;
    document.getElementById("dupontYear").textContent = `Period: ${d.historical.years[d.historical.years.length - 1]}`;

    renderTrendChart(d.historical, meta.unit_label);
    renderFootballChart(s.football_field, s.cmp, s.blended_fair_value, sym);
    renderDupont(d.ratios, d.historical.years);
    renderExcelTabsMap("all");

    initCardTilt();
    initStickyDockObserver();
    triggerDashboardReveals();
  }

  // Visual Chart 1: 5-Year Revenue, EBITDA & Net Profit (Dark Fintech SVG)
  function renderTrendChart(hist, unitLabel) {
    const container = document.getElementById("chartTrend");
    const years = hist.years;
    const rev = hist.revenue;
    const ebitda = hist.ebitda;
    const ni = hist.net_income;

    const W = 560, H = 264;
    const pad = { top: 32, right: 16, bottom: 38, left: 56 };
    const plotW = W - pad.left - pad.right;
    const plotH = H - pad.top - pad.bottom;

    const allVals = [...rev, ...ebitda, ...ni, 0];
    const maxV = Math.max(...allVals, 1) * 1.14;
    const minV = Math.min(...allVals, 0);
    const span = maxV - minV || 1;
    const yOf = (v) => pad.top + ((maxV - v) / span) * plotH;
    const zeroY = yOf(0);

    let gridSvg = "";
    for (let i = 0; i <= 4; i++) {
      const val = minV + (span * i) / 4;
      const y = yOf(val);
      gridSvg += `<line x1="${pad.left}" y1="${y}" x2="${W - pad.right}" y2="${y}" stroke="rgba(148,163,184,0.16)" stroke-dasharray="3,3" />`;
      gridSvg += `<text x="${pad.left - 8}" y="${y + 4}" text-anchor="end" font-size="10.5" fill="#94a3b8">${fmtCompact(val)}</text>`;
    }

    const groupW = plotW / years.length;
    const barW = Math.min(21, groupW * 0.24);
    let barsSvg = "";

    years.forEach((yr, i) => {
      const cx = pad.left + groupW * (i + 0.5);
      const series = [
        { val: rev[i], color: "#38bdf8", name: "Revenue" },
        { val: ebitda[i], color: "#3b82f6", name: "EBITDA" },
        { val: ni[i], color: "#34d399", name: "Net Profit" },
      ];
      series.forEach((s, j) => {
        const bx = cx + (j - 1) * (barW + 3) - barW / 2;
        const vy = yOf(s.val);
        const bh = Math.abs(vy - zeroY);
        const by = s.val >= 0 ? vy : zeroY;
        const delayMs = (i * 3 + j) * 45;
        barsSvg += `<rect class="svg-bar-anim" style="transition-delay:${delayMs}ms" x="${bx.toFixed(1)}" y="${by.toFixed(1)}" width="${barW}" height="${Math.max(2, bh).toFixed(1)}" rx="3.5" fill="${s.color}" fill-opacity="0.92">
          <title>${yr} ${s.name}: ${s.val.toLocaleString()} ${unitLabel}</title>
        </rect>`;
      });
      barsSvg += `<text x="${cx}" y="${H - 12}" text-anchor="middle" font-size="11.5" font-weight="600" fill="#cbd5e1">${yr}</text>`;
    });

    const legend = `
      <g transform="translate(${pad.left}, 8)">
        <rect x="0" y="0" width="10" height="10" rx="2.5" fill="#38bdf8"/><text x="15" y="9" font-size="11" fill="#cbd5e1">Revenue</text>
        <rect x="80" y="0" width="10" height="10" rx="2.5" fill="#3b82f6"/><text x="95" y="9" font-size="11" fill="#cbd5e1">EBITDA</text>
        <rect x="154" y="0" width="10" height="10" rx="2.5" fill="#34d399"/><text x="169" y="9" font-size="11" fill="#cbd5e1">Net Profit</text>
      </g>`;

    container.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" height="auto">${legend}${gridSvg}<line x1="${pad.left}" y1="${zeroY}" x2="${W - pad.right}" y2="${zeroY}" stroke="rgba(148,163,184,0.45)"/>${barsSvg}</svg>`;
  }

  // Visual Chart 2: Valuation Football Field (Dark Fintech SVG)
  function renderFootballChart(ff, cmp, target, sym) {
    const container = document.getElementById("chartFootball");
    const W = 560, H = 264;
    const pad = { top: 32, right: 32, bottom: 34, left: 158 };
    const plotW = W - pad.left - pad.right;
    const plotH = H - pad.top - pad.bottom;

    const maxVal = Math.max(...ff.map((r) => r.high), cmp, target, 10) * 1.16;
    const xOf = (v) => pad.left + (Math.max(0, v) / maxVal) * plotW;

    let gridSvg = "";
    for (let i = 0; i <= 4; i++) {
      const val = (maxVal * i) / 4;
      const x = xOf(val);
      gridSvg += `<line x1="${x}" y1="${pad.top}" x2="${x}" y2="${H - pad.bottom}" stroke="rgba(148,163,184,0.16)" stroke-dasharray="3,3" />`;
      gridSvg += `<text x="${x}" y="${H - 12}" text-anchor="middle" font-size="10.5" fill="#94a3b8">${sym}${fmtCompact(val)}</text>`;
    }

    const rowH = plotH / ff.length;
    let rowsSvg = "";
    ff.forEach((item, idx) => {
      const cy = pad.top + rowH * (idx + 0.5);
      const x1 = xOf(item.low);
      const x2 = xOf(item.high);
      const xm = xOf(item.mid);
      const barW = Math.max(5, x2 - x1);
      rowsSvg += `<text x="${pad.left - 10}" y="${cy + 4}" text-anchor="end" font-size="11.5" font-weight="600" fill="#cbd5e1">${escapeHtml(item.label)}</text>`;
      if (item.high > 0) {
        const delayMs = idx * 80;
        rowsSvg += `<rect class="svg-ff-anim" style="transition-delay:${delayMs}ms" x="${x1.toFixed(1)}" y="${(cy - 10).toFixed(1)}" width="${barW.toFixed(1)}" height="20" rx="5" fill="url(#ffGrad)" stroke="rgba(56,189,248,0.65)" stroke-width="0.9">
          <title>${item.label}: ${fmtMoney(item.low, sym, 0)} – ${fmtMoney(item.high, sym, 0)} (Mid: ${fmtMoney(item.mid, sym, 0)})</title>
        </rect>`;
        rowsSvg += `<circle cx="${xm.toFixed(1)}" cy="${cy.toFixed(1)}" r="3.8" fill="#ffffff" stroke="#0f172a" stroke-width="1.5" />`;
        rowsSvg += `<text x="${(x2 + 6).toFixed(1)}" y="${cy + 3.5}" font-size="10" fill="#94a3b8">${sym}${fmtCompact(item.high)}</text>`;
      } else {
        rowsSvg += `<text x="${pad.left + 6}" y="${cy + 4}" font-size="10.5" fill="#64748b">N/A (Insufficient positive earnings)</text>`;
      }
    });

    const cmpX = xOf(cmp);
    const tgtX = xOf(target);
    const defs = `<defs><linearGradient id="ffGrad" x1="0" y1="0" x2="1" y2="0"><stop offset="0%" stop-color="#2563eb"/><stop offset="100%" stop-color="#38bdf8"/></linearGradient></defs>`;
    const markers = `
      <line x1="${cmpX}" y1="${pad.top - 4}" x2="${cmpX}" y2="${H - pad.bottom}" stroke="#fb7185" stroke-width="2" stroke-dasharray="4,3"/>
      <line x1="${tgtX}" y1="${pad.top - 4}" x2="${tgtX}" y2="${H - pad.bottom}" stroke="#34d399" stroke-width="2.2"/>
      <g transform="translate(${pad.left}, 8)">
        <line x1="0" y1="5" x2="16" y2="5" stroke="#fb7185" stroke-width="2" stroke-dasharray="4,2"/><text x="22" y="9" font-size="11" font-weight="600" fill="#fda4af">CMP: ${fmtMoney(cmp, sym, 0)}</text>
        <line x1="145" y1="5" x2="161" y2="5" stroke="#34d399" stroke-width="2.5"/><text x="167" y="9" font-size="11" font-weight="600" fill="#6ee7b7">Target: ${fmtMoney(target, sym, 0)}</text>
      </g>`;

    container.innerHTML = `<svg viewBox="0 0 ${W} ${H}" width="100%" height="auto">${defs}${gridSvg}${rowsSvg}${markers}</svg>`;
  }

  // Visual Chart 3: DuPont ROE Breakdown
  function renderDupont(ratios, years) {
    const idx = years.length - 1;
    const nm = (ratios.dupont_net_margin[idx] * 100).toFixed(1);
    const at = ratios.dupont_asset_turnover[idx].toFixed(2);
    const em = ratios.dupont_equity_multiplier[idx].toFixed(2);
    const roe3 = (ratios.dupont_roe_3step[idx] * 100).toFixed(1);

    const tb = (ratios.dupont_tax_burden[idx] * 100).toFixed(1);
    const ib = (ratios.dupont_interest_burden[idx] * 100).toFixed(1);
    const ebm = (ratios.dupont_ebit_margin[idx] * 100).toFixed(1);

    document.getElementById("dupontContainer").innerHTML = `
      <div class="dupont-eq">
        <div class="dp-box">
          <div class="dp-lbl">Net Profit Margin</div>
          <div class="dp-val tnum">${nm}%</div>
        </div>
        <div class="dp-op">×</div>
        <div class="dp-box">
          <div class="dp-lbl">Asset Turnover</div>
          <div class="dp-val tnum">${at}x</div>
        </div>
        <div class="dp-op">×</div>
        <div class="dp-box">
          <div class="dp-lbl">Equity Multiplier</div>
          <div class="dp-val tnum">${em}x</div>
        </div>
        <div class="dp-op">=</div>
        <div class="dp-box result">
          <div class="dp-lbl">Return on Equity (ROE)</div>
          <div class="dp-val tnum">${roe3}%</div>
        </div>
      </div>
      <div class="dupont-verdict-box">${escapeHtml(ratios.dupont_verdict)}</div>
      <div class="dp-5step-row">
        <div class="dp-mini"><div class="dp-mini-lbl">Tax Burden (NI/EBT)</div><div class="dp-mini-val tnum">${tb}%</div></div>
        <div class="dp-mini"><div class="dp-mini-lbl">Interest Burden (EBT/EBIT)</div><div class="dp-mini-val tnum">${ib}%</div></div>
        <div class="dp-mini"><div class="dp-mini-lbl">EBIT Margin</div><div class="dp-mini-val tnum">${ebm}%</div></div>
        <div class="dp-mini"><div class="dp-mini-lbl">Asset Turnover</div><div class="dp-mini-val tnum">${at}x</div></div>
        <div class="dp-mini"><div class="dp-mini-lbl">Equity Multiplier</div><div class="dp-mini-val tnum">${em}x</div></div>
      </div>
    `;
  }

  // One-Click Downloads
  async function downloadFile(kind) {
    if (!state.ticker) return;
    const btn = kind === "excel" ? downloadExcelBtn : downloadPdfBtn;
    const origText = btn.innerHTML;
    btn.disabled = true;
    btn.innerHTML = kind === "excel" ? "<span>Generating 11-Tab Excel...</span>" : "<span>Generating 4-Page PDF...</span>";
    clearError();

    try {
      const endpoint = kind === "excel" ? "/api/download/excel" : "/api/download/pdf";
      const url = `${endpoint}?ticker=${encodeURIComponent(state.ticker)}&forecast_years=${state.forecastYears}&basis=${encodeURIComponent(state.basis)}`;
      const resp = await fetch(url);
      if (!resp.ok) {
        const errData = await resp.json().catch(() => ({}));
        throw new Error(errData.detail || `Failed to generate ${kind.toUpperCase()} report.`);
      }
      const blob = await resp.blob();
      const ext = kind === "excel" ? "xlsx" : "pdf";
      const cleanTick = state.ticker.replace(/[^A-Za-z0-9_-]/g, "_");
      const filename = `${cleanTick}_KillExcel_Valuation_${state.forecastYears}Y.${ext}`;

      const a = document.createElement("a");
      const objUrl = URL.createObjectURL(blob);
      a.href = objUrl;
      a.download = filename;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(objUrl);
    } catch (err) {
      showError(err.message || "Download failed.");
    } finally {
      btn.disabled = false;
      btn.innerHTML = origText;
    }
  }

  downloadExcelBtn.addEventListener("click", () => downloadFile("excel"));
  downloadPdfBtn.addEventListener("click", () => downloadFile("pdf"));
  if (dockExcelBtn) dockExcelBtn.addEventListener("click", () => downloadFile("excel"));
  if (dockPdfBtn) dockPdfBtn.addEventListener("click", () => downloadFile("pdf"));
})();
