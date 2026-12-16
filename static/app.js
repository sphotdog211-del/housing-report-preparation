(() => {
  let currentInspect = null;
  let currentRole = "user";

  const $ = (id) => document.getElementById(id);

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function apiErrorMsg(res, data, fallback) {
    const errCode = (data && data.error_code) || (res.headers.get("X-Portal-Error-Code") || "").trim();
    let msg = (data && data.error) || fallback || "操作失敗";
    if (errCode && !msg.includes(errCode)) msg += `（錯誤編號：${errCode}）`;
    return msg;
  }

  function updateCompletedRefCount(count) {
    if ($("completedRefCount") && typeof count === "number") {
      $("completedRefCount").textContent = String(count);
    }
  }

  async function loadStatus() {
    const res = await fetch("./api/status", { headers: { "X-Requested-With": "fetch" } });
    const data = await res.json();
    currentRole = data.role || "user";

    // Populate settings inputs if present
    const cfg = data.settings || {};
    if ($("cfgAttendance")) {
      $("cfgAttendance").value = cfg.attendance_path || "";
      $("cfgReferral").value = cfg.referral_path || "";
      if ($("cfgReferralCaseRoots")) {
        $("cfgReferralCaseRoots").value = cfg.referral_case_roots || "";
      }
      $("cfgTram").value = cfg.tram_root || "";
      $("cfgPhoto").value = cfg.photo_root || "";
      $("cfgOutput").value = cfg.output_dir || "";
      if ($("cfgOutputMode")) {
        $("cfgOutputMode").value = cfg.output_mode || "flat";
      }
    }

    // Render source pills
    const src = data.sources || {};
    updateCompletedRefCount(src.completed_referrals_count || 0);
    const pills = [];
    pills.push(
      src.attendance?.found
        ? `<span class="pill ok">每日工作表：${esc(src.attendance.name)} (${esc(src.attendance.mtime)})</span>`
        : `<span class="pill err">每日工作表：未設定或找不到</span>`
    );
    const refs = src.referrals || [];
    pills.push(
      refs.length > 0
        ? `<span class="pill ok">Referral 表（${refs.length} 份）：${esc(refs.map((r) => r.name).join("、"))}</span>`
        : `<span class="pill warn">Referral 表：未設定</span>`
    );
    const refCaseTotal = src.referral_case_roots_total || 0;
    const refCaseOk = src.referral_case_roots_ok || 0;
    pills.push(
      refCaseTotal === 0
        ? `<span class="pill">Referral Word 資料夾：未設定（僅比對 Excel）</span>`
        : refCaseOk > 0
          ? `<span class="pill ok">Referral Word 資料夾：已連接 ${refCaseOk}/${refCaseTotal} 個</span>`
          : `<span class="pill warn">Referral Word 資料夾：找不到設定路徑</span>`
    );
    const tramTotal = src.tram_roots_total || 0;
    const tramOk = src.tram_roots_ok || 0;
    pills.push(
      tramOk > 0
        ? `<span class="pill ok">TRAM 資料夾：已連接 ${tramOk}/${tramTotal} 個</span>`
        : `<span class="pill warn">TRAM 資料夾：未設定或找不到</span>`
    );
    pills.push(
      src.photo_root_ok
        ? `<span class="pill ok">相片資料夾：已連接</span>`
        : `<span class="pill">相片資料夾：未設定（略過核對）</span>`
    );
    const modeTag = cfg.output_mode === "hierarchy" ? "（月份/分區/邨名）" : "";
    pills.push(
      src.output_dir_ok
        ? `<span class="pill ok">輸出資料夾：已連接${modeTag}</span>`
        : `<span class="pill">輸出資料夾：僅瀏覽器下載</span>`
    );
    const hasOcrField = Object.prototype.hasOwnProperty.call(src, "ocr") && src.ocr && typeof src.ocr === "object";
    if (!hasOcrField) {
      pills.push(`<span class="pill err">OCR 引擎：後端尚未重啟（請於統籌頁重啟此工具）</span>`);
    } else if (src.ocr.available) {
      pills.push(`<span class="pill ok" title="${esc(src.ocr.path || "")}">OCR 引擎：${esc(src.ocr.reason || "已就緒")}</span>`);
    } else {
      pills.push(`<span class="pill err">OCR 引擎：${esc(src.ocr.reason || "未就緒")}</span>`);
    }
    $("sourcePills").innerHTML = pills.join("");

    // Populate recent dates datalist suggestions for the single date picker
    const dl = $("recentDatesList");
    const dates = data.recent_dates || [];
    if (dl) {
      dl.innerHTML = dates.map((d) => `<option value="${esc(d)}"></option>`).join("");
    }
    if (!$("workDate").value && dates.length > 0) {
      $("workDate").value = dates[0];
    }

    // Auto-open settings panel if attendance path not configured and user is admin
    if (!src.attendance?.found && $("settingsPanel") && data.role === "admin") {
      $("settingsPanel").classList.remove("hidden");
    }
  }

  function renderEstates(data) {
    currentInspect = data;
    const container = $("estatesContainer");
    const estates = data.estates || [];
    if (!estates.length) {
      container.innerHTML = `<div class="card">該日期（${esc(data.date)}）在每日工作表中沒有紀錄。</div>`;
      $("btnGenerate").disabled = true;
      return;
    }

    $("btnGenerate").disabled = false;
    container.innerHTML = estates.map((est, eIdx) => {
      const ex = est.existing_file || { status: "new" };
      const ph = est.photo_check || {};
      let exBadge = `<span class="badge badge-new">新檔案</span>`;
      let saveModeSelect = "";
      if (ex.status === "locked") {
        exBadge = `<span class="badge badge-edited">有人編輯中（鎖定）</span>`;
      } else if (ex.status === "edited") {
        exBadge = `<span class="badge badge-edited">${esc(ex.reason)} (${ex.size_kb} KB)</span>`;
        saveModeSelect = `
          <select class="save-mode-select" data-eidx="${eIdx}">
            <option value="normal">保護原檔（略過）</option>
            <option value="new_version">不覆蓋，另存 _v2 草稿</option>
          </select>`;
      } else if (ex.status === "draft") {
        exBadge = `<span class="badge badge-draft">已有草稿 (${ex.size_kb} KB・${esc(ex.mtime_str)})</span>`;
        saveModeSelect = `
          <select class="save-mode-select" data-eidx="${eIdx}">
            <option value="normal">保留原草稿（略過）</option>
            <option value="new_version">另存 _v2 新草稿</option>
          </select>`;
      }

      const doneBadge = ph.staff_done_mark
        ? `<span class="badge badge-done">相片資料夾已標記完成（${esc(ph.staff_done_mark)}）</span>`
        : "";
      const histBadge = est.last_generated
        ? `<span class="badge badge-nonroutine">${esc(est.last_generated.username)} 已於 ${esc(est.last_generated.timestamp)} 生成</span>`
        : "";
      const tramSrcLabel = (est.tram_sources && est.tram_sources.length) ? `(${esc(est.tram_sources.join(" + "))}) ` : "";
      const tramBadge = est.tram_found
        ? `<span class="pill ok">TRAM ${tramSrcLabel}: ${est.tram_tree_count} 棵 / PDF ${est.pdf_files.length} 份</span>`
        : `<span class="pill warn">找不到 TRAM/${esc(est.estate_prefix)} 資料夾</span>`;

      let photoWarnHtml = "";
      if (ph.estate_folder_found && (ph.missing_in_photos?.length || ph.extra_in_photos?.length)) {
        const parts = [];
        if (ph.missing_in_photos?.length) {
          parts.push(`Excel 有記但相片資料夾缺少：<strong>${esc(ph.missing_in_photos.join(", "))}</strong>`);
        }
        if (ph.extra_in_photos?.length) {
          parts.push(`相片資料夾有但 Excel 漏記：<strong>${esc(ph.extra_in_photos.join(", "))}</strong>`);
        }
        photoWarnHtml = `<div class="photo-bar">相片資料夾核對提醒（${esc(ph.estate_folder_name)}）：${parts.join(" ｜ ")}</div>`;
      }

      const rowsHtml = (est.trees || []).map((t, tIdx) => {
        const rowCls =
          t.category === "referral" ? "row-referral" :
          t.category === "non_routine" ? "row-nonroutine" : "";
        const catBadge =
          t.category === "routine" ? `<span class="badge badge-routine">Routine</span>` :
          t.category === "referral" ? `<span class="badge badge-referral">Referral</span>` :
          `<span class="badge badge-nonroutine">非 Routine</span>`;
        const ignoredBadge =
          t.category === "routine" && t.ignored_referrals && t.ignored_referrals.length
            ? ` <span class="badge badge-ignored" title="已透過完工紀錄、Word After 相片或無須承辦商施工規則排除 Referral">已略過 Ref</span>`
            : "";
        const tramWarn = t.tree_id && !t.in_tram ? ` <span class="badge badge-edited">TRAM 查無此樹</span>` : "";
        const disabledAttr = !t.tree_id ? "disabled" : "";

        return `
          <tr class="${rowCls}">
            <td><input type="checkbox" class="tree-chk" data-eidx="${eIdx}" data-tidx="${tIdx}" ${t.selected ? "checked" : ""} ${disabledAttr} /></td>
            <td><strong>${esc(t.tree_id || "—")}</strong>${tramWarn}</td>
            <td>${catBadge}${ignoredBadge}</td>
            <td class="species-cell">${esc(t.species)}</td>
            <td>${esc(t.dbh)}</td>
            <td>${esc(t.height)}</td>
            <td>${esc(t.crown_spread)}</td>
            <td>${esc(t.reason)}${t.note ? `（備註：${esc(t.note)}）` : ""}</td>
          </tr>`;
      }).join("");

      const outRes = est.output_resolution || {};
      let targetPathHtml = "";
      if (outRes.mode === "hierarchy" && outRes.relative_path) {
        const displayRel = outRes.relative_path.replace(/\//g, "\\");
        const statusNote =
          outRes.status === "clone_from_prev" && outRes.source_month
            ? `（將參考 ${esc(outRes.source_month)} 編號自動建立）`
            : outRes.status === "new_fallback"
              ? `（將自動建立新資料夾）`
              : "";
        targetPathHtml = ` ｜ 歸檔資料夾：<code>${esc(displayRel)}</code>${statusNote}`;
      }

      return `
        <div class="estate-card" data-eidx="${eIdx}">
          <div class="estate-header">
            <div>
              <div class="estate-title-row">
                <input type="checkbox" class="estate-chk" data-eidx="${eIdx}" ${est.default_checked ? "checked" : ""} />
                <span class="estate-title">${esc(est.estate_english)} ${est.estate_chinese ? `(${esc(est.estate_chinese)})` : ""}</span>
                ${exBadge}
                ${doneBadge}
                ${histBadge}
              </div>
              <div class="estate-sub">
                輸出檔名：<code>${esc(est.output_filename)}</code> ｜
                Routine：<strong>${est.routine_count}</strong> / 總計 ${est.total_count} 棵${targetPathHtml}
              </div>
            </div>
            <div class="date-group">
              ${tramBadge}
              ${saveModeSelect}
            </div>
          </div>
          ${photoWarnHtml}
          <table class="tree-table">
            <thead>
              <tr>
                <th style="width:36px;">選取</th>
                <th style="width:130px;">Tree ID</th>
                <th style="width:125px;">分類</th>
                <th>Tree Species</th>
                <th style="width:75px;">DBH(mm)</th>
                <th style="width:70px;">Height(m)</th>
                <th style="width:70px;">Spread(m)</th>
                <th>判斷原因／備註</th>
              </tr>
            </thead>
            <tbody>${rowsHtml}</tbody>
          </table>
        </div>`;
    }).join("");
  }

  let activeInspectAbort = null;

  async function doInspect() {
    const d = $("workDate").value;
    if (!d) return;
    if (activeInspectAbort) {
      try { activeInspectAbort.abort(); } catch (_) {}
    }
    const controller = new AbortController();
    activeInspectAbort = controller;
    const timeoutId = setTimeout(() => controller.abort("timeout"), 90000);

    $("inspectAlert").classList.add("hidden");
    if ($("inspectVerifyNote")) $("inspectVerifyNote").classList.add("hidden");
    $("estatesContainer").innerHTML = `<div class="card">正在讀取 ${esc(d)} 的工作表、Referral 表、Word 完工相片與 TRAM 資料…</div>`;
    try {
      const res = await fetch(`./api/inspect?date=${encodeURIComponent(d)}`, {
        headers: { "X-Requested-With": "fetch" },
        signal: controller.signal,
      });
      const rawText = await res.text();
      let data = null;
      try {
        data = rawText ? JSON.parse(rawText) : {};
      } catch (_) {
        data = { error: `伺服器回傳非 JSON 回應（HTTP ${res.status}），請確認服務是否正常運作` };
      }
      if (!res.ok) {
        $("inspectAlert").textContent = apiErrorMsg(res, data, `讀取失敗（HTTP ${res.status}）`);
        $("inspectAlert").classList.remove("hidden");
        $("estatesContainer").innerHTML = "";
        return;
      }
      const rv = data.referral_verification || {};
      if (typeof rv.total_cached_count === "number") {
        updateCompletedRefCount(rv.total_cached_count);
      }
      const totalIgnored = (rv.ignored_via_excel || 0) + (rv.ignored_via_cache || 0) + (rv.ignored_via_word || 0);
      const tm = data.timings || {};
      if ($("inspectVerifyNote") && (totalIgnored > 0 || (rv.newly_recorded || 0) > 0 || tm.total_s >= 5)) {
        const parts = [];
        if (rv.ignored_via_excel > 0) parts.push(`Excel 規則略過 ${rv.ignored_via_excel} 筆`);
        if (rv.ignored_via_cache > 0) parts.push(`忽略名單自動略過 ${rv.ignored_via_cache} 筆`);
        if (rv.ignored_via_word > 0) parts.push(`即時掃描 Word 略過 ${rv.ignored_via_word} 筆`);
        if (rv.newly_recorded > 0) parts.push(`本次新寫入忽略名單 ${rv.newly_recorded} 筆`);
        const timingStr = typeof tm.total_s === "number"
          ? `（耗時 ${tm.total_s}s：Ref表 ${tm.referral_excel_s ?? 0}s・TRAM ${tm.tram_s ?? 0}s・Word ${tm.word_verify_s ?? 0}s）`
          : "";
        $("inspectVerifyNote").textContent =
          (parts.length ? `Referral 完工交叉核對結果：${parts.join(" ｜ ")}` : "讀取完成") + timingStr;
        $("inspectVerifyNote").classList.remove("hidden");
      }
      renderEstates(data);
    } catch (err) {
      if (controller.signal.aborted && controller.signal.reason !== "timeout") {
        return; // Superseded by a newer date selection
      }
      const msg =
        controller.signal.reason === "timeout"
          ? "讀取逾時（超過 90 秒）：內網磁碟（\\diskstation）回應過慢或某路徑卡住，請稍後重試或聯絡管理員檢查後台 Console 耗時紀錄。"
          : `讀取失敗：${err && err.message ? err.message : String(err)}`;
      $("inspectAlert").textContent = msg;
      $("inspectAlert").classList.remove("hidden");
      $("estatesContainer").innerHTML = "";
    } finally {
      clearTimeout(timeoutId);
      if (activeInspectAbort === controller) {
        activeInspectAbort = null;
      }
    }
  }

  async function pollJob(jobId) {
    let job;
    try {
      const res = await fetch(`./api/jobs/${encodeURIComponent(jobId)}`, {
        headers: { "X-Requested-With": "fetch" },
      });
      job = await res.json();
      if (!res.ok) {
        $("jobPanel").classList.remove("hidden");
        $("jobContent").innerHTML = `<div class="alert">${esc(apiErrorMsg(res, job, "查詢任務狀態失敗"))}</div>`;
        return;
      }
    } catch (err) {
      setTimeout(() => pollJob(jobId), 1200);
      return;
    }
    const panel = $("jobPanel");
    panel.classList.remove("hidden");

    if (job.status === "queued" || job.status === "running") {
      const prog = job.progress ? `<div class="estate-sub" style="margin-top:6px;color:#0f766e;font-weight:500;">${esc(job.progress)}</div>` : "";
      $("jobContent").innerHTML = `<p>任務執行中（${esc(job.status)}），正在截圖 Location Plan 並生成 Word…${prog}</p>`;
      setTimeout(() => pollJob(jobId), 600);
      return;
    }

    if (job.status === "error") {
      $("jobContent").innerHTML = `<div class="alert">生成失敗：${esc(job.error)}</div>`;
      return;
    }

    const results = job.results || [];
    const okCount = results.filter((r) => r.status === "success").length;
    if (okCount > 0) {
      const zipBtn = $("btnDownloadZip");
      zipBtn.href = `./api/jobs/${encodeURIComponent(jobId)}/download-zip`;
      zipBtn.classList.remove("hidden");
    } else {
      $("btnDownloadZip").classList.add("hidden");
    }

    $("jobContent").innerHTML = results.map((r) => {
      if (r.status === "success") {
        const warns = [];
        if (r.missing_in_tram?.length) warns.push(`TRAM 無紀錄（已略過圖則）：${r.missing_in_tram.join(", ")}`);
        if (r.missing_in_pdf?.length) warns.push(`PDF 找不到樹號：${r.missing_in_pdf.join(", ")}`);
        if (r.note) warns.push(r.note);
        const diagLine =
          (r.missing_in_pdf?.length || r.missing_in_tram?.length) && r.pdf_diagnostics?.length
            ? `<div class="estate-sub" style="color:#64748b;">診斷：${esc(r.pdf_diagnostics.join(" ｜ "))}</div>`
            : "";
        const dlUrl = `./api/jobs/${encodeURIComponent(jobId)}/download/${encodeURIComponent(r.filename)}`;
        const fillPhotoBtn = r.housing_card_key
          ? `<a class="btn btn-primary" href="/apps/completion-report-module/?mode=housing_routine&housing_card=${encodeURIComponent(r.housing_card_key)}" title="一鍵帶入這份 Routine Form 3 草稿到完工報告模組填相">前往填相 ↗</a>`
          : "";
        const wtLink = r.work_tracer_order_id
          ? `<a class="btn btn-outline" href="/apps/work-tracer/?workflow=housing_routine&order_id=${encodeURIComponent(r.work_tracer_order_id)}" title="在 Work Tracer Routine 子頁檢視狀態">Work Tracer ↗</a>`
          : "";
        const wtStatusLine = r.work_tracer_order_id
          ? `<div class="estate-sub" style="color:#047857;">✓ 已自動建立 Work Tracer Routine 檔案（${esc(r.work_tracer_status || "待完成")}${
              Array.isArray(r.work_tracer_notified) && r.work_tracer_notified.length
                ? `・已通知：${esc(r.work_tracer_notified.join("、"))}`
                : ""
            }）</div>`
          : "";
        return `
          <div class="job-item ok">
            <div>
              <strong>${esc(r.estate_english)}</strong> → <code>${esc(r.filename)}</code>
              （${r.tree_count} 棵樹・Location Plan ${r.plan_crops} 張）
              ${r.saved_server_path ? `<div class="estate-sub">已存入內網：${esc(r.saved_server_path)}</div>` : ""}
              ${wtStatusLine}
              ${warns.length ? `<div class="estate-sub" style="color:#92400e;">⚠ ${esc(warns.join(" ｜ "))}</div>` : ""}
              ${diagLine}
            </div>
            <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center;">
              ${fillPhotoBtn}
              ${wtLink}
              <a class="btn btn-outline" href="${dlUrl}">下載 .docx</a>
            </div>
          </div>`;
      }
      const cls = r.status === "blocked" ? "blocked" : "skipped";
      return `
        <div class="job-item ${cls}">
          <div><strong>${esc(r.estate_english)}</strong>：${esc(r.message)}</div>
        </div>`;
    }).join("");

    // Refresh inspection list to reflect newly generated files
    doInspect();
  }

  async function doGenerate() {
    if (!currentInspect) return;
    const selectedEstates = [];
    document.querySelectorAll(".estate-chk:checked").forEach((chk) => {
      const eIdx = Number(chk.dataset.eidx);
      const est = currentInspect.estates[eIdx];
      const treeIds = [];
      document.querySelectorAll(`.tree-chk[data-eidx="${eIdx}"]:checked`).forEach((tChk) => {
        const tIdx = Number(tChk.dataset.tidx);
        const tid = est.trees[tIdx]?.tree_id;
        if (tid) treeIds.push(tid);
      });
      const modeSel = document.querySelector(`.save-mode-select[data-eidx="${eIdx}"]`);
      selectedEstates.push({
        estate_english: est.estate_english,
        estate_chinese: est.estate_chinese || "",
        estate_prefix: est.estate_prefix,
        estate_region: est.estate_region || "",
        tree_ids: treeIds,
        save_mode: modeSel ? modeSel.value : "normal",
      });
    });

    if (!selectedEstates.length) {
      alert("請先勾選至少一個要生成報告的屋邨。");
      return;
    }

    $("btnGenerate").disabled = true;
    const res = await fetch("./api/generate", {
      method: "POST",
      headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
      body: JSON.stringify({
        date: currentInspect.date,
        estates: selectedEstates,
        save_to_server: $("chkSaveToServer").checked,
      }),
    });
    const data = await res.json();
    $("btnGenerate").disabled = false;
    if (!res.ok) {
      const errCode = data.error_code || (res.headers.get("X-Portal-Error-Code") || "").trim();
      let msg = data.error || "送出任務失敗";
      if (errCode && !msg.includes(errCode)) msg += `（錯誤編號：${errCode}）`;
      alert(msg);
      return;
    }
    pollJob(data.job_id);
  }

  // ── Completed Referral List Viewer & Admin Backup/Restore ───────────────────

  function showCompletedRefMsg(text, isErr = false) {
    const el = $("completedRefMsg");
    if (!el) return;
    if (!text) {
      el.classList.add("hidden");
      return;
    }
    el.textContent = text;
    el.classList.toggle("err", Boolean(isErr));
    el.classList.remove("hidden");
  }

  function renderCompletedReferrals(data) {
    const entries = data.entries || [];
    const role = data.role || currentRole;
    const isAdmin = role === "admin";
    updateCompletedRefCount(data.total || 0);

    if ($("completedRefStats")) {
      const q = ($("completedRefSearch")?.value || "").trim();
      $("completedRefStats").textContent = q
        ? `符合條件 ${entries.length} / 總計 ${data.total || 0} 筆`
        : `共 ${data.total || 0} 筆已完工紀錄`;
    }

    const tbody = $("completedRefsTbody");
    if (tbody) {
      if (!entries.length) {
        tbody.innerHTML = `<tr><td colspan="${isAdmin ? 8 : 7}" class="hint">尚無符合條件的紀錄</td></tr>`;
      } else {
        tbody.innerHTML = entries
          .map((e) => {
            const isNoMit = e.source === "word_no_mitigation";
            const compDisp = isNoMit
              ? "無須施工"
              : (e.completion_date || (e.doc_mtime_date ? `檔案:${e.doc_mtime_date}` : "未填"));
            const compTitle = isNoMit && e.mitigation ? ` title="${esc(e.mitigation)}"` : "";
            const actionTd = isAdmin
              ? `<td><button class="btn btn-outline btn-sm btn-del-ref" data-key="${esc(e.key)}">刪除</button></td>`
              : "";
            return `
              <tr>
                <td><strong>${esc(e.item_no || "—")}</strong></td>
                <td>${esc(e.case_no || "—")}</td>
                <td><strong>${esc(e.tree_id)}</strong></td>
                <td>${esc(e.estate || "—")}</td>
                <td${compTitle}>${esc(compDisp)}</td>
                <td title="${esc(e.doc_path || "")}">${esc(e.doc_name || "—")}</td>
                <td>${esc(e.detected_at || "")}</td>
                ${actionTd}
              </tr>`;
          })
          .join("");
      }
    }

    const backupsTbody = $("completedRefBackupsTbody");
    if (isAdmin && backupsTbody) {
      const backups = data.backups || [];
      if (!backups.length) {
        backupsTbody.innerHTML = `<tr><td colspan="6" class="hint">尚無伺服器備份快照</td></tr>`;
      } else {
        backupsTbody.innerHTML = backups
          .map((b) => {
            const kindBadge =
              b.kind === "manual"
                ? `<span class="badge badge-manual">手動</span>`
                : `<span class="badge badge-auto">自動</span>`;
            const dlHref = `./api/completed-referrals/backups/${encodeURIComponent(b.filename)}/download`;
            return `
              <tr>
                <td><code>${esc(b.filename)}</code></td>
                <td>${kindBadge}</td>
                <td>${esc(b.count)} 筆</td>
                <td>${esc(b.created_at)}</td>
                <td>${esc(b.actor || "—")}</td>
                <td>
                  <div class="inline-actions">
                    <button class="btn btn-outline btn-sm btn-restore-bak" data-file="${esc(b.filename)}" data-mode="merge">合併還原</button>
                    <button class="btn btn-outline btn-sm btn-restore-bak" data-file="${esc(b.filename)}" data-mode="replace">覆蓋還原</button>
                    <a class="btn btn-outline btn-sm" href="${dlHref}">下載</a>
                  </div>
                </td>
              </tr>`;
          })
          .join("");
      }
    }
  }

  async function loadCompletedReferrals(clearMsg = false) {
    if (clearMsg) showCompletedRefMsg("");
    const q = ($("completedRefSearch")?.value || "").trim();
    const url = q
      ? `./api/completed-referrals?q=${encodeURIComponent(q)}`
      : "./api/completed-referrals";
    const res = await fetch(url, { headers: { "X-Requested-With": "fetch" } });
    const data = await res.json();
    if (!res.ok) {
      showCompletedRefMsg(apiErrorMsg(res, data, "讀取已完工 Referral 名單失敗"), true);
      return;
    }
    renderCompletedReferrals(data);
  }

  // Event bindings
  if ($("btnToggleSettings")) {
    $("btnToggleSettings").addEventListener("click", () => {
      $("settingsPanel").classList.toggle("hidden");
    });
  }
  if ($("btnToggleCompletedRefs")) {
    $("btnToggleCompletedRefs").addEventListener("click", () => {
      const panel = $("completedRefsPanel");
      const opening = panel.classList.contains("hidden");
      panel.classList.toggle("hidden");
      if (opening) {
        loadCompletedReferrals(true);
      }
    });
  }
  if ($("btnCloseCompletedRefs")) {
    $("btnCloseCompletedRefs").addEventListener("click", () => {
      $("completedRefsPanel").classList.add("hidden");
    });
  }
  if ($("btnRefreshCompletedRefs")) {
    $("btnRefreshCompletedRefs").addEventListener("click", () => loadCompletedReferrals(true));
  }
  if ($("completedRefSearch")) {
    let searchTimer = null;
    $("completedRefSearch").addEventListener("input", () => {
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => loadCompletedReferrals(false), 200);
    });
  }
  if ($("btnCreateRefBackup")) {
    $("btnCreateRefBackup").addEventListener("click", async () => {
      const res = await fetch("./api/completed-referrals/backups", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
        body: JSON.stringify({ reason: "manual" }),
      });
      const data = await res.json();
      if (!res.ok) {
        showCompletedRefMsg(apiErrorMsg(res, data, "建立備份失敗"), true);
        return;
      }
      showCompletedRefMsg(`已建立伺服器備份：${data.backup.filename}（共 ${data.backup.count} 筆）`);
      await loadCompletedReferrals(false);
    });
  }
  if ($("btnToggleRefImport")) {
    $("btnToggleRefImport").addEventListener("click", () => {
      $("refImportBox").classList.toggle("hidden");
    });
  }
  if ($("btnDoRefImport")) {
    $("btnDoRefImport").addEventListener("click", async () => {
      const fileInput = $("refImportFile");
      if (!fileInput || !fileInput.files || !fileInput.files.length) {
        showCompletedRefMsg("請先選擇要還原的 .json 備份檔。", true);
        return;
      }
      const mode = $("refImportMode")?.value || "merge";
      if (mode === "replace" && !confirm("確定要以這份備份「完全覆蓋」現有名單嗎？（系統會先自動備份目前名單）")) {
        return;
      }
      const fd = new FormData();
      fd.append("file", fileInput.files[0]);
      fd.append("mode", mode);
      const res = await fetch("./api/completed-referrals/import", {
        method: "POST",
        headers: { "X-Requested-With": "fetch" },
        body: fd,
      });
      const data = await res.json();
      if (!res.ok) {
        showCompletedRefMsg(apiErrorMsg(res, data, "匯入還原失敗"), true);
        return;
      }
      fileInput.value = "";
      $("refImportBox").classList.add("hidden");
      showCompletedRefMsg(
        `還原完成（模式：${mode === "replace" ? "覆蓋" : "合併"}，讀入 ${data.incoming_count} 筆，現有 ${data.total_count} 筆）` +
          (data.pre_restore_backup ? `；還原前已自動備份：${data.pre_restore_backup}` : "")
      );
      await loadCompletedReferrals(false);
    });
  }
  if ($("btnClearCompletedRefs")) {
    $("btnClearCompletedRefs").addEventListener("click", async () => {
      if (!confirm("確定要清空所有已完工 Referral 名單嗎？（系統會先在伺服器自動建立備份，隨時可還原）")) {
        return;
      }
      const res = await fetch("./api/completed-referrals/clear", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
        body: JSON.stringify({}),
      });
      const data = await res.json();
      if (!res.ok) {
        showCompletedRefMsg(apiErrorMsg(res, data, "清空失敗"), true);
        return;
      }
      showCompletedRefMsg(
        data.removed > 0
          ? `已清空 ${data.removed} 筆紀錄（清空前已自動備份：${data.auto_backup}，可於下方一鍵還原）`
          : "名單目前已經是空的。"
      );
      await loadCompletedReferrals(false);
    });
  }
  if ($("completedRefsTbody")) {
    $("completedRefsTbody").addEventListener("click", async (ev) => {
      const btn = ev.target.closest(".btn-del-ref");
      if (!btn) return;
      const key = btn.dataset.key;
      if (!key || !confirm(`確定要刪除紀錄 ${key} 嗎？（刪除前會自動建立備份；刪除後下次讀取會重新掃描 Word）`)) {
        return;
      }
      const res = await fetch(`./api/completed-referrals/${encodeURIComponent(key)}`, {
        method: "DELETE",
        headers: { "X-Requested-With": "fetch" },
      });
      const data = await res.json();
      if (!res.ok) {
        showCompletedRefMsg(apiErrorMsg(res, data, "刪除失敗"), true);
        return;
      }
      showCompletedRefMsg(`已刪除 ${key}（已自動備份：${data.auto_backup}）`);
      await loadCompletedReferrals(false);
    });
  }
  if ($("completedRefBackupsTbody")) {
    $("completedRefBackupsTbody").addEventListener("click", async (ev) => {
      const btn = ev.target.closest(".btn-restore-bak");
      if (!btn) return;
      const fname = btn.dataset.file;
      const mode = btn.dataset.mode || "merge";
      const label = mode === "replace" ? "完全覆蓋還原" : "合併還原";
      if (!fname || !confirm(`確定要從備份「${fname}」執行${label}嗎？（系統會先自動備份目前名單）`)) {
        return;
      }
      const res = await fetch(`./api/completed-referrals/backups/${encodeURIComponent(fname)}/restore`, {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
        body: JSON.stringify({ mode }),
      });
      const data = await res.json();
      if (!res.ok) {
        showCompletedRefMsg(apiErrorMsg(res, data, "還原失敗"), true);
        return;
      }
      showCompletedRefMsg(
        `已從 ${fname} 完成${label}（現有 ${data.total_count} 筆）` +
          (data.pre_restore_backup ? `；還原前已自動備份：${data.pre_restore_backup}` : "")
      );
      await loadCompletedReferrals(false);
    });
  }
  if ($("btnSaveSettings")) {
    $("btnSaveSettings").addEventListener("click", async () => {
      $("settingsMsg").textContent = "儲存中…";
      const res = await fetch("./api/settings", {
        method: "POST",
        headers: { "Content-Type": "application/json", "X-Requested-With": "fetch" },
        body: JSON.stringify({
          attendance_path: $("cfgAttendance").value,
          referral_path: $("cfgReferral").value,
          referral_case_roots: $("cfgReferralCaseRoots") ? $("cfgReferralCaseRoots").value : "",
          tram_root: $("cfgTram").value,
          photo_root: $("cfgPhoto").value,
          output_dir: $("cfgOutput").value,
          output_mode: $("cfgOutputMode") ? $("cfgOutputMode").value : "flat",
        }),
      });
      const data = await res.json();
      if (res.ok) {
        $("settingsMsg").textContent = "已儲存！";
        await loadStatus();
      } else {
        $("settingsMsg").textContent = apiErrorMsg(res, data, "儲存失敗");
      }
    });
  }
  $("workDate").addEventListener("change", () => {
    if ($("workDate").value) {
      doInspect();
    }
  });
  $("btnInspect").addEventListener("click", doInspect);
  $("btnGenerate").addEventListener("click", doGenerate);

  (async () => {
    const params = new URLSearchParams(window.location.search);
    const deepDate = (params.get("date") || "").trim();
    const deepEstate = (params.get("estate") || "").trim().toLowerCase();
    await loadStatus();
    if (/^\d{4}-\d{2}-\d{2}$/.test(deepDate) && $("workDate")) {
      $("workDate").value = deepDate;
      await doInspect();
      if (deepEstate && $("estatesContainer")) {
        const cards = $("estatesContainer").querySelectorAll(".estate-card, .card");
        for (const card of cards) {
          if ((card.textContent || "").toLowerCase().includes(deepEstate)) {
            card.scrollIntoView({ behavior: "smooth", block: "center" });
            card.style.outline = "2px solid #7c3aed";
            card.style.outlineOffset = "2px";
            break;
          }
        }
      }
    }
  })();
})();
