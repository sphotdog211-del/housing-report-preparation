(() => {
  let currentInspect = null;

  const $ = (id) => document.getElementById(id);

  function esc(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  async function loadStatus() {
    const res = await fetch("./api/status");
    const data = await res.json();

    // Populate settings inputs if present
    const cfg = data.settings || {};
    if ($("cfgAttendance")) {
      $("cfgAttendance").value = cfg.attendance_path || "";
      $("cfgReferral").value = cfg.referral_path || "";
      $("cfgTram").value = cfg.tram_root || "";
      $("cfgPhoto").value = cfg.photo_root || "";
      $("cfgOutput").value = cfg.output_dir || "";
    }

    // Render source pills
    const src = data.sources || {};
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
    pills.push(
      src.output_dir_ok
        ? `<span class="pill ok">輸出資料夾：已連接</span>`
        : `<span class="pill">輸出資料夾：僅瀏覽器下載</span>`
    );
    const hasOcrField = Object.prototype.hasOwnProperty.call(src, "ocr") && src.ocr && typeof src.ocr === "object";
    if (!hasOcrField) {
      pills.push(`<span class="pill err">OCR 引擎：後端尚未重啟（請於統籌頁重啟此工具）</span>`);
    } else if (src.ocr.available) {
      pills.push(`<span class="pill ok" title="${esc(src.ocr.path || "")}">OCR 引擎：已就緒</span>`);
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
        const tramWarn = t.tree_id && !t.in_tram ? ` <span class="badge badge-edited">TRAM 查無此樹</span>` : "";
        const disabledAttr = !t.tree_id ? "disabled" : "";

        return `
          <tr class="${rowCls}">
            <td><input type="checkbox" class="tree-chk" data-eidx="${eIdx}" data-tidx="${tIdx}" ${t.selected ? "checked" : ""} ${disabledAttr} /></td>
            <td><strong>${esc(t.tree_id || "—")}</strong>${tramWarn}</td>
            <td>${catBadge}</td>
            <td class="species-cell">${esc(t.species)}</td>
            <td>${esc(t.dbh)}</td>
            <td>${esc(t.height)}</td>
            <td>${esc(t.crown_spread)}</td>
            <td>${esc(t.reason)}${t.note ? `（備註：${esc(t.note)}）` : ""}</td>
          </tr>`;
      }).join("");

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
                Routine：<strong>${est.routine_count}</strong> / 總計 ${est.total_count} 棵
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
                <th style="width:95px;">分類</th>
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

  async function doInspect() {
    const d = $("workDate").value;
    if (!d) return;
    $("inspectAlert").classList.add("hidden");
    $("estatesContainer").innerHTML = `<div class="card">正在讀取 ${esc(d)} 的工作表、Referral 表與 TRAM 資料…</div>`;
    const res = await fetch(`./api/inspect?date=${encodeURIComponent(d)}`);
    const data = await res.json();
    if (!res.ok) {
      $("inspectAlert").textContent = data.error || "讀取失敗";
      $("inspectAlert").classList.remove("hidden");
      $("estatesContainer").innerHTML = "";
      return;
    }
    renderEstates(data);
  }

  async function pollJob(jobId) {
    const res = await fetch(`./api/jobs/${encodeURIComponent(jobId)}`);
    const job = await res.json();
    const panel = $("jobPanel");
    panel.classList.remove("hidden");

    if (job.status === "queued" || job.status === "running") {
      $("jobContent").innerHTML = `<p>任務執行中（${esc(job.status)}），正在截圖 Location Plan 並生成 Word…</p>`;
      setTimeout(() => pollJob(jobId), 800);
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
        if (r.missing_in_tram?.length) warns.push(`TRAM 缺資料：${r.missing_in_tram.join(", ")}`);
        if (r.missing_in_pdf?.length) warns.push(`PDF 找不到樹號：${r.missing_in_pdf.join(", ")}`);
        if (r.note) warns.push(r.note);
        const diagLine =
          (r.missing_in_pdf?.length || r.missing_in_tram?.length) && r.pdf_diagnostics?.length
            ? `<div class="estate-sub" style="color:#64748b;">診斷：${esc(r.pdf_diagnostics.join(" ｜ "))}</div>`
            : "";
        const dlUrl = `./api/jobs/${encodeURIComponent(jobId)}/download/${encodeURIComponent(r.filename)}`;
        return `
          <div class="job-item ok">
            <div>
              <strong>${esc(r.estate_english)}</strong> → <code>${esc(r.filename)}</code>
              （${r.tree_count} 棵樹・Location Plan ${r.plan_crops} 張）
              ${r.saved_server_path ? `<div class="estate-sub">已存入內網：${esc(r.saved_server_path)}</div>` : ""}
              ${warns.length ? `<div class="estate-sub" style="color:#92400e;">⚠ ${esc(warns.join(" ｜ "))}</div>` : ""}
              ${diagLine}
            </div>
            <a class="btn btn-outline" href="${dlUrl}">下載 .docx</a>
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

  // Event bindings
  if ($("btnToggleSettings")) {
    $("btnToggleSettings").addEventListener("click", () => {
      $("settingsPanel").classList.toggle("hidden");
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
          tram_root: $("cfgTram").value,
          photo_root: $("cfgPhoto").value,
          output_dir: $("cfgOutput").value,
        }),
      });
      const data = await res.json();
      if (res.ok) {
        $("settingsMsg").textContent = "已儲存！";
        await loadStatus();
      } else {
        const errCode = data.error_code || (res.headers.get("X-Portal-Error-Code") || "").trim();
        let msg = data.error || "儲存失敗";
        if (errCode && !msg.includes(errCode)) msg += `（錯誤編號：${errCode}）`;
        $("settingsMsg").textContent = msg;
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

  loadStatus();
})();
