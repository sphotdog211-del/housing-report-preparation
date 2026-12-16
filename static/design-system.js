/* ==========================================================================
   Intranet Design System v1.0 — Shared Runtime (Theme, Toast, App Switcher,
   Command Palette ⌘K, and Pixel Tree Progress Animator)
   ========================================================================== */

(() => {
  const THEME_KEY = "intranet_ds_theme";
  const SUN_SVG =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="12" cy="12" r="4"/><path d="M12 2v2m0 16v2M4.93 4.93l1.41 1.41m11.32 11.32 1.41 1.41M2 12h2m16 0h2M4.93 19.07l1.41-1.41m11.32-11.32 1.41-1.41"/></svg>';
  const MOON_SVG =
    '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 3a6 6 0 0 0 9 9 9 9 0 1 1-9-9Z"/></svg>';

  function getSavedTheme() {
    try {
      const saved = localStorage.getItem(THEME_KEY);
      if (saved === "dark" || saved === "light") return saved;
    } catch (_err) {
      // Ignore storage access errors
    }
    return "light";
  }

  function applyTheme(theme) {
    const mode = theme === "dark" ? "dark" : "light";
    document.documentElement.dataset.theme = mode;
    try {
      localStorage.setItem(THEME_KEY, mode);
    } catch (_err) {
      // Ignore storage access errors
    }
    document.querySelectorAll("[data-ds-theme-toggle]").forEach((btn) => {
      btn.innerHTML = mode === "dark" ? SUN_SVG : MOON_SVG;
      btn.title = mode === "dark" ? "切換至淺色模式" : "切換至深色模式";
      btn.setAttribute("aria-label", btn.title);
    });
    return mode;
  }

  function toggleTheme() {
    const current = document.documentElement.dataset.theme === "dark" ? "dark" : "light";
    const next = applyTheme(current === "dark" ? "light" : "dark");
    toast(next === "dark" ? "已切換為深色模式" : "已切換為淺色模式");
    return next;
  }

  // ── Toast Notifications ──────────────────────────────────────────────────

  function ensureToastContainer() {
    let container = document.getElementById("ds-toast-container");
    if (!container) {
      container = document.createElement("div");
      container.id = "ds-toast-container";
      container.className = "ds-toast-container";
      container.setAttribute("aria-live", "polite");
      document.body.appendChild(container);
    }
    return container;
  }

  function toast(message, type = "success") {
    if (!message) return;
    const container = ensureToastContainer();
    const el = document.createElement("div");
    el.className = `ds-toast${type === "error" ? " is-error" : type === "warn" ? " is-warn" : ""}`;
    const dot = document.createElement("span");
    dot.className = "ds-toast-dot";
    const txt = document.createElement("span");
    txt.textContent = String(message);
    el.append(dot, txt);
    container.appendChild(el);

    setTimeout(() => {
      el.classList.add("is-leaving");
      setTimeout(() => el.remove(), 220);
    }, 2600);
  }

  // ── Pixel Tree Progress Bar Animator ─────────────────────────────────────

  function createPixelProgress(barEl, pctEl) {
    if (!barEl) {
      return { start() {}, stop() {}, setProgress() {} };
    }
    if (!barEl.children.length) {
      for (let i = 0; i < 12; i++) {
        const cell = document.createElement("div");
        cell.className = "ds-pixel-cell";
        barEl.appendChild(cell);
      }
    }
    const cells = Array.from(barEl.children);
    let timer = null;
    let filled = 0;

    function render(count) {
      const clamped = Math.max(0, Math.min(cells.length, count));
      cells.forEach((cell, idx) => {
        cell.classList.toggle("is-on", idx < clamped);
        cell.classList.toggle("is-head", idx === clamped && clamped < cells.length);
      });
      if (pctEl) {
        const pct = Math.min(99, Math.round(((clamped + 0.5) / cells.length) * 100));
        pctEl.textContent = clamped >= cells.length ? "100%" : `${pct}%`;
      }
    }

    return {
      start(initial = 1) {
        if (timer) clearInterval(timer);
        filled = initial;
        render(filled);
        timer = setInterval(() => {
          filled = filled >= cells.length - 1 ? 2 : filled + 1;
          render(filled);
        }, 420);
      },
      setProgress(count) {
        filled = count;
        render(filled);
      },
      stop(complete = false) {
        if (timer) {
          clearInterval(timer);
          timer = null;
        }
        if (complete) render(cells.length);
      },
    };
  }

  // ── Unified Topbar: App Switcher + ⌘K Command Palette ────────────────────

  function initTopbar(options = {}) {
    const currentAppId = options.currentAppId || "portal";
    const extraCommands = Array.isArray(options.commands) ? options.commands : [];
    const portalHref = options.portalHref || "/";

    // Wire theme toggles
    applyTheme(getSavedTheme());
    document.querySelectorAll("[data-ds-theme-toggle]").forEach((btn) => {
      if (btn.dataset.dsBound) return;
      btn.dataset.dsBound = "1";
      btn.addEventListener("click", toggleTheme);
    });

    const switcherBtn = document.getElementById("ds-switcher-btn");
    const switcherMenu = document.getElementById("ds-switcher-menu");
    const cmdTrigger = document.getElementById("ds-cmd-trigger");

    let navItems = [
      { id: "portal", name: "CK Workspace", href: portalHref, meta: "首頁", online: true },
    ];

    function renderSwitcher() {
      if (!switcherMenu) return;
      switcherMenu.innerHTML = "";
      const heading = document.createElement("div");
      heading.className = "ds-switcher-heading";
      heading.textContent = "快速切換內部系統";
      switcherMenu.appendChild(heading);

      for (const item of navItems) {
        const a = document.createElement("a");
        a.className = `ds-switcher-item${item.id === currentAppId ? " is-current" : ""}`;
        a.href = item.href;

        const left = document.createElement("span");
        left.className = "ds-switcher-item-left";
        const dot = document.createElement("span");
        dot.className = "ds-switcher-dot";
        if (item.online === false) dot.style.background = "var(--ds-muted)";
        const name = document.createElement("span");
        name.textContent = item.name;
        left.append(dot, name);

        const meta = document.createElement("span");
        meta.className = "ds-switcher-meta";
        meta.textContent = item.meta || "";

        a.append(left, meta);
        switcherMenu.appendChild(a);
      }
    }

    if (switcherBtn && switcherMenu) {
      switcherBtn.addEventListener("click", (e) => {
        e.stopPropagation();
        const willOpen = switcherMenu.hidden;
        switcherMenu.hidden = !willOpen;
        switcherBtn.setAttribute("aria-expanded", String(willOpen));
      });
      document.addEventListener("click", (e) => {
        if (!switcherMenu.hidden && !switcherMenu.contains(e.target) && e.target !== switcherBtn) {
          switcherMenu.hidden = true;
          switcherBtn.setAttribute("aria-expanded", "false");
        }
      });
    }

    // Command Palette Modal
    let cmdBackdrop = document.getElementById("ds-cmd-backdrop");
    if (!cmdBackdrop) {
      cmdBackdrop = document.createElement("div");
      cmdBackdrop.id = "ds-cmd-backdrop";
      cmdBackdrop.className = "ds-cmd-backdrop";
      cmdBackdrop.hidden = true;
      cmdBackdrop.innerHTML = `
        <div class="ds-cmd-dialog" role="dialog" aria-modal="true" aria-label="快速跳轉面板">
          <div class="ds-cmd-input-row">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true">
              <circle cx="11" cy="11" r="7"></circle>
              <line x1="21" y1="21" x2="16.65" y2="16.65"></line>
            </svg>
            <input id="ds-cmd-input" class="ds-cmd-input" type="search" placeholder="輸入工具名稱、路徑或動作…" autocomplete="off" />
            <span class="ds-kbd">ESC</span>
          </div>
          <div id="ds-cmd-list" class="ds-cmd-list"></div>
        </div>
      `;
      document.body.appendChild(cmdBackdrop);
    }
    const cmdInput = document.getElementById("ds-cmd-input");
    const cmdList = document.getElementById("ds-cmd-list");

    function buildCommandList(query = "") {
      const q = query.trim().toLowerCase();
      cmdList.innerHTML = "";

      const appMatches = navItems.filter(
        (item) => !q || `${item.name} ${item.id} ${item.meta || ""}`.toLowerCase().includes(q)
      );
      const tourCmds =
        currentAppId && currentAppId !== "portal" && options.enableTutorial !== false
          ? [
              {
                name: "啟動本頁實操導覽（聚光燈）",
                meta: "教學",
                action: () => launchTutorialTour(),
              },
              {
                name: "開啟本工具安全練習沙盒",
                meta: "實操",
                action: () => {
                  window.location.href = `/practice?module=${encodeURIComponent(currentAppId)}`;
                },
              },
            ]
          : [
              {
                name: "前往 CK Workspace 實操練習室",
                meta: "教學",
                action: () => {
                  window.location.href = "/practice";
                },
              },
            ];

      const issueCmds =
        options.enableIssueReport !== false
          ? [
              {
                name: "問題回報（實操資料錯誤／排版異常／附截圖）",
                meta: "回報",
                action: () => openIssueModal({ tab: "submit" }),
              },
              {
                name: "查看我的問題回報紀錄",
                meta: "回報",
                action: () => openIssueModal({ tab: "mine" }),
              },
            ]
          : [];

      const actionItems = [
        {
          name: document.documentElement.dataset.theme === "dark" ? "切換至淺色模式" : "切換至深色模式",
          meta: "主題",
          action: () => toggleTheme(),
        },
        ...issueCmds,
        ...tourCmds,
        ...extraCommands,
      ].filter((item) => !q || `${item.name} ${item.meta || ""}`.toLowerCase().includes(q));

      if (!appMatches.length && !actionItems.length) {
        cmdList.innerHTML = '<div class="ds-cmd-empty">找不到符合的系統或快捷動作</div>';
        return;
      }

      if (appMatches.length) {
        const sec = document.createElement("div");
        sec.className = "ds-cmd-section";
        sec.textContent = "系統切換";
        cmdList.appendChild(sec);
        for (const item of appMatches) {
          const a = document.createElement("a");
          a.className = "ds-cmd-item";
          a.href = item.href;
          a.innerHTML = `<span></span><span class="ds-cmd-item-sub"></span>`;
          a.firstChild.textContent = item.name;
          a.lastChild.textContent = item.meta || item.href;
          cmdList.appendChild(a);
        }
      }

      if (actionItems.length) {
        const sec = document.createElement("div");
        sec.className = "ds-cmd-section";
        sec.textContent = "快捷動作";
        cmdList.appendChild(sec);
        for (const item of actionItems) {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "ds-cmd-item";
          btn.innerHTML = `<span></span><span class="ds-cmd-item-sub"></span>`;
          btn.firstChild.textContent = item.name;
          btn.lastChild.textContent = item.meta || "";
          btn.addEventListener("click", () => {
            closeCmd();
            if (typeof item.action === "function") item.action();
          });
          cmdList.appendChild(btn);
        }
      }
    }

    function openCmd() {
      if (switcherMenu) switcherMenu.hidden = true;
      if (switcherBtn) switcherBtn.setAttribute("aria-expanded", "false");
      cmdBackdrop.hidden = false;
      cmdInput.value = "";
      buildCommandList("");
      setTimeout(() => cmdInput.focus(), 20);
    }

    function closeCmd() {
      cmdBackdrop.hidden = true;
    }

    if (cmdTrigger) cmdTrigger.addEventListener("click", openCmd);
    cmdBackdrop.addEventListener("click", (e) => {
      if (e.target === cmdBackdrop) closeCmd();
    });
    cmdInput.addEventListener("input", () => buildCommandList(cmdInput.value));
    cmdInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        const first = cmdList.querySelector(".ds-cmd-item");
        if (first) first.click();
      }
    });

    document.addEventListener("keydown", (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === "k") {
        e.preventDefault();
        if (cmdBackdrop.hidden) openCmd();
        else closeCmd();
      } else if (e.key === "Escape" && !cmdBackdrop.hidden) {
        closeCmd();
      }
    });

    function setApps(apps) {
      if (!Array.isArray(apps)) return;
      navItems = [
        { id: "portal", name: "CK Workspace", href: portalHref, meta: "首頁", online: true },
        ...apps.map((a) => ({
          id: a.id,
          name: a.name || a.id,
          href: a.href || `/apps/${encodeURIComponent(a.id)}/`,
          meta: a.category || a.id,
          online: a.online !== false,
        })),
      ];
      renderSwitcher();
    }

    // Attempt to populate live apps from portal API when running on portal origin
    async function fetchPortalApps() {
      try {
        const resp = await fetch("/api/apps?probe=0", { cache: "no-store" });
        if (!resp.ok) return;
        const data = await resp.json();
        if (data && Array.isArray(data.apps)) {
          setApps(data.apps);
        }
      } catch (_err) {
        // Standalone mode (not proxied through portal): keep default switcher items
      }
    }

    // Global Notification Bell (polls /api/me/notifications when proxied through CK Workspace)
    function initNotificationBell() {
      if (options.enableNotifications === false) return;
      const topbarRight =
        document.querySelector(".ds-topbar-right") ||
        (document.querySelector("[data-ds-theme-toggle]") && document.querySelector("[data-ds-theme-toggle]").parentElement);
      if (!topbarRight || document.getElementById("ds-notif-wrap")) return;

      const wrap = document.createElement("div");
      wrap.id = "ds-notif-wrap";
      wrap.className = "ds-notif-wrap";
      wrap.hidden = true;
      wrap.innerHTML = `
        <button id="ds-notif-btn" type="button" class="ds-notif-btn" aria-label="工作通知" aria-expanded="false" title="工作進度通知">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true">
            <path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"></path>
            <path d="M13.73 21a2 2 0 0 1-3.46 0"></path>
          </svg>
          <span id="ds-notif-badge" class="ds-notif-badge" hidden>0</span>
        </button>
        <div id="ds-notif-menu" class="ds-notif-menu" hidden>
          <div class="ds-notif-head">
            <span>工作進度通知</span>
            <button id="ds-notif-readall" type="button" class="ds-notif-readall">全部標為已讀</button>
          </div>
          <div id="ds-notif-list" class="ds-notif-list"></div>
        </div>
      `;
      const themeBtn = topbarRight.querySelector("[data-ds-theme-toggle]");
      if (themeBtn) topbarRight.insertBefore(wrap, themeBtn);
      else topbarRight.prepend(wrap);

      const btn = wrap.querySelector("#ds-notif-btn");
      const badge = wrap.querySelector("#ds-notif-badge");
      const menu = wrap.querySelector("#ds-notif-menu");
      const listEl = wrap.querySelector("#ds-notif-list");
      const readAllBtn = wrap.querySelector("#ds-notif-readall");
      let currentItems = [];

      function renderNotifs(unreadCount, items) {
        currentItems = Array.isArray(items) ? items : [];
        const cnt = Number(unreadCount || 0);
        badge.hidden = cnt <= 0;
        badge.textContent = cnt > 99 ? "99+" : String(cnt);
        readAllBtn.hidden = cnt <= 0;
        listEl.innerHTML = "";
        if (!currentItems.length) {
          listEl.innerHTML = '<div class="ds-notif-empty">目前沒有新的工作通知</div>';
          return;
        }
        for (const it of currentItems) {
          const row = document.createElement("div");
          row.className = `ds-notif-item${it.is_read ? "" : " is-unread"}`;
          const title = document.createElement("div");
          title.className = "ds-notif-title";
          title.textContent = it.title || "工作通知";
          const body = document.createElement("div");
          body.className = "ds-notif-body";
          body.textContent = it.body || "";
          const foot = document.createElement("div");
          foot.className = "ds-notif-foot";
          const ts = document.createElement("span");
          ts.textContent = it.created_at || "";
          foot.appendChild(ts);

          if (it.copy_text) {
            const copyBtn = document.createElement("button");
            copyBtn.type = "button";
            copyBtn.className = "ds-notif-copy";
            copyBtn.textContent = "複製 WhatsApp 訊息";
            copyBtn.addEventListener("click", async (ev) => {
              ev.stopPropagation();
              try {
                await navigator.clipboard.writeText(it.copy_text);
                toast("已複製 WhatsApp 催補訊息");
              } catch (_e) {
                toast(it.copy_text);
              }
            });
            foot.appendChild(copyBtn);
          }

          row.append(title, body, foot);
          row.addEventListener("click", async () => {
            try {
              await fetch("/api/me/notifications/read", {
                method: "POST",
                headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
                body: JSON.stringify({ ids: [it.id] }),
              });
            } catch (_e) {}
            menu.hidden = true;
            btn.setAttribute("aria-expanded", "false");
            if (typeof it.link_url === "string" && it.link_url.startsWith("/")) {
              window.location.href = it.link_url;
            } else if (it.work_order_id) {
              window.location.href = `/apps/work-tracer/?order=${encodeURIComponent(it.work_order_id)}`;
            } else {
              fetchNotifs();
            }
          });
          listEl.appendChild(row);
        }
      }

      async function fetchNotifs() {
        try {
          const resp = await fetch("/api/me/notifications?limit=25", { cache: "no-store" });
          if (!resp.ok) return;
          const data = await resp.json();
          if (!data || data.available === false) {
            wrap.hidden = true;
            return;
          }
          wrap.hidden = false;
          renderNotifs(data.unread_count, data.items);
        } catch (_err) {
          // Standalone / offline mode: keep bell hidden quietly
        }
      }

      btn.addEventListener("click", (e) => {
        e.stopPropagation();
        const willOpen = menu.hidden;
        menu.hidden = !willOpen;
        btn.setAttribute("aria-expanded", String(willOpen));
        if (willOpen) fetchNotifs();
      });
      document.addEventListener("click", (e) => {
        if (!menu.hidden && !wrap.contains(e.target)) {
          menu.hidden = true;
          btn.setAttribute("aria-expanded", "false");
        }
      });
      readAllBtn.addEventListener("click", async (e) => {
        e.stopPropagation();
        try {
          await fetch("/api/me/notifications/read", {
            method: "POST",
            headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
            body: JSON.stringify({ all: true }),
          });
          fetchNotifs();
        } catch (_err) {}
      });

      if (window.IntranetDS) {
        window.IntranetDS._refreshNotifications = fetchNotifs;
      } else {
        setTimeout(() => {
          if (window.IntranetDS) window.IntranetDS._refreshNotifications = fetchNotifs;
        }, 0);
      }

      fetchNotifs();
      setInterval(() => {
        if (!document.hidden) fetchNotifs();
      }, 60000);
    }

    let tourScriptPromise = null;
    function loadTourEngine() {
      if (window.CKTutorialTour) return Promise.resolve(window.CKTutorialTour);
      if (tourScriptPromise) return tourScriptPromise;
      tourScriptPromise = new Promise((resolve, reject) => {
        if (!document.querySelector('link[data-ck-tour-css="1"]')) {
          const css = document.createElement("link");
          css.rel = "stylesheet";
          css.href = "/tutorial-tour.css";
          css.dataset.ckTourCss = "1";
          document.head.appendChild(css);
        }
        const sc = document.createElement("script");
        sc.src = "/tutorial-tour.js";
        sc.onload = () => {
          if (window.CKTutorialTour) resolve(window.CKTutorialTour);
          else reject(new Error("Tutorial tour engine unavailable"));
        };
        sc.onerror = () => reject(new Error("Failed to load /tutorial-tour.js"));
        document.head.appendChild(sc);
      });
      return tourScriptPromise;
    }

    async function launchTutorialTour() {
      try {
        const engine = await loadTourEngine();
        engine.start(currentAppId);
      } catch (_err) {
        toast("目前為獨立開啟模式，請透過 CK Workspace 統籌頁使用實操導覽。", "warn");
      }
    }

    function initTutorialTrigger() {
      if (!currentAppId || currentAppId === "portal" || options.enableTutorial === false) return;
      const topbarRight =
        document.querySelector(".ds-topbar-right") ||
        (document.querySelector("[data-ds-theme-toggle]") && document.querySelector("[data-ds-theme-toggle]").parentElement);
      if (topbarRight && !document.getElementById("ds-tour-trigger")) {
        const btn = document.createElement("button");
        btn.id = "ds-tour-trigger";
        btn.type = "button";
        btn.className = "ds-tour-btn";
        btn.title = "啟動本頁實機聚光燈導覽（安全不寫入公司資料）";
        btn.innerHTML = '<span aria-hidden="true">🎓</span><span class="ds-tour-btn-text">實操導覽</span>';
        btn.addEventListener("click", () => launchTutorialTour());
        const anchor =
          topbarRight.querySelector("#ds-issue-trigger") ||
          topbarRight.querySelector("#ds-notif-wrap") ||
          topbarRight.querySelector("[data-ds-theme-toggle]");
        if (anchor) topbarRight.insertBefore(btn, anchor);
        else topbarRight.prepend(btn);
      }

      try {
        const params = new URLSearchParams(window.location.search);
        if (params.get("tour") === "1") {
          setTimeout(() => launchTutorialTour(), 450);
        }
      } catch (_err) {
        // Ignore URL parsing errors
      }
    }

    let issueScriptPromise = null;
    function loadIssueWidget() {
      if (window.CKIssueReport) return Promise.resolve(window.CKIssueReport);
      if (issueScriptPromise) return issueScriptPromise;
      issueScriptPromise = new Promise((resolve, reject) => {
        if (!document.querySelector('link[data-ck-issue-css="1"]')) {
          const css = document.createElement("link");
          css.rel = "stylesheet";
          css.href = "/issue-report.css";
          css.dataset.ckIssueCss = "1";
          document.head.appendChild(css);
        }
        const sc = document.createElement("script");
        sc.src = "/issue-report.js";
        sc.onload = () => {
          if (window.CKIssueReport) resolve(window.CKIssueReport);
          else reject(new Error("Issue report widget unavailable"));
        };
        sc.onerror = () => reject(new Error("Failed to load /issue-report.js"));
        document.head.appendChild(sc);
      });
      return issueScriptPromise;
    }

    async function openIssueModal(modalOpts = {}) {
      try {
        const widget = await loadIssueWidget();
        widget.open({ appId: currentAppId, ...modalOpts });
      } catch (_err) {
        toast("目前為獨立開啟模式，請透過 CK Workspace 統籌頁使用問題回報功能。", "warn");
      }
    }

    function initIssueTrigger() {
      if (options.enableIssueReport === false) return;
      const topbarRight =
        document.querySelector(".ds-topbar-right") ||
        (document.querySelector("[data-ds-theme-toggle]") && document.querySelector("[data-ds-theme-toggle]").parentElement);
      if (topbarRight && !document.getElementById("ds-issue-trigger")) {
        const btn = document.createElement("button");
        btn.id = "ds-issue-trigger";
        btn.type = "button";
        btn.className = "ds-issue-btn";
        btn.title = "發現資料錯誤、排版異常或故障？點此回報並通知管理員（支援 Ctrl+V 貼圖）";
        btn.innerHTML = '<span aria-hidden="true">🐞</span><span class="ds-issue-btn-text">問題回報</span>';
        btn.addEventListener("click", () => openIssueModal({ tab: "submit" }));
        const anchor =
          topbarRight.querySelector("#ds-notif-wrap") ||
          topbarRight.querySelector("#account-btn") ||
          topbarRight.querySelector("[data-ds-theme-toggle]");
        if (anchor) topbarRight.insertBefore(btn, anchor);
        else topbarRight.prepend(btn);
      }

      try {
        const params = new URLSearchParams(window.location.search);
        if (params.get("my_issues") === "1") {
          const highlightCode = params.get("issue") || "";
          setTimeout(() => openIssueModal({ tab: "mine", highlightCode }), 300);
        }
      } catch (_err) {
        // Ignore URL parsing errors
      }
    }

    renderSwitcher();
    if (options.autoFetchApps !== false) {
      fetchPortalApps();
    }
    initNotificationBell();
    initIssueTrigger();
    initTutorialTrigger();

    return { setApps, openCmd, closeCmd, launchTutorialTour, openIssueModal };
  }

  // Apply saved theme immediately on script load
  applyTheme(getSavedTheme());

  window.IntranetDS = {
    version: "1.3.0",
    applyTheme,
    toggleTheme,
    toast,
    createPixelProgress,
    initTopbar,
  };
})();
