;(() => {
  const STORAGE_KEY = "joseg_demo_blastmail_v1"

  const SAMPLE_DATA = {
    segments: [
      {
        id: "seg-1",
        name: "既存取引先・保守契約クライアント",
        count: 420,
        cadence: "月1〜2回（第1火曜10時）",
        rule: "契約担当者メールのみ／重要なお知らせ含む",
      },
      {
        id: "seg-2",
        name: "過去の資料請求・展示会名刺リスト",
        count: 1280,
        cadence: "隔週水曜 11時",
        rule: "オプトイン確認済／直近1年以内の接点あり",
      },
      {
        id: "seg-3",
        name: "休眠・失注掘り起こしリスト",
        count: 640,
        cadence: "月1回（月末）",
        rule: "最終接触から6ヶ月以上経過・配信停止除外済",
      },
    ],
    campaigns: [
      {
        id: "c-1",
        subject: "【事例公開】社員8名の事務作業を月30時間削減した3つの仕組み",
        segmentId: "seg-2",
        status: "配信済",
        date: "2026-11-27",
        owner: "広報・田中",
        sent: 1265,
        opened: 468,
        clicked: 94,
        memo: "件名に数字を入れたことで開封率37.0%と過去最高。資料ダウンロードが14件発生。",
      },
      {
        id: "c-2",
        subject: "【重要】年末年始のサポート営業日と緊急連絡先のご案内",
        segmentId: "seg-1",
        status: "配信済",
        date: "2026-11-25",
        owner: "総務・佐藤",
        sent: 420,
        opened: 312,
        clicked: 45,
        memo: "既存顧客向けのため開封率74.3%と非常に高い。エラーメール2件をリスト修正済み。",
      },
      {
        id: "c-3",
        subject: "12月開催：中小企業向けAI業務自動化オンライン勉強会のご案内",
        segmentId: "seg-2",
        status: "配信済",
        date: "2026-11-19",
        owner: "営業・山本",
        sent: 1250,
        opened: 405,
        clicked: 82,
        memo: "勉強会申込が21名獲得。クリックの大半は配信後2時間以内に集中。",
      },
      {
        id: "c-4",
        subject: "【年末棚卸し】見直すべき業務サブスクチェックリスト無料配布",
        segmentId: "seg-3",
        status: "予約中",
        date: "2026-12-05",
        owner: "広報・田中",
        sent: 640,
        opened: 0,
        clicked: 0,
        memo: "休眠掘り起こし向け。テキストメール形式でシンプルに送付予定。",
      },
      {
        id: "c-5",
        subject: "2027年1月 新機能アップデート予告とモニター募集",
        segmentId: "seg-1",
        status: "下書き",
        date: "2026-12-15",
        owner: "営業・山本",
        sent: 420,
        opened: 0,
        clicked: 0,
        memo: "本文レビュー待ち。モニター特典の記載を確認後に予約確定。",
      },
    ],
  }

  let state = loadState()

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY)
      if (!raw) return structuredClone(SAMPLE_DATA)
      const parsed = JSON.parse(raw)
      if (Array.isArray(parsed.campaigns) && Array.isArray(parsed.segments)) return parsed
    } catch {
      // fallback
    }
    return structuredClone(SAMPLE_DATA)
  }

  function saveState() {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state))
  }

  function showToast(msg) {
    const el = document.getElementById("toast")
    el.textContent = msg
    el.classList.remove("hidden")
    clearTimeout(showToast._t)
    showToast._t = setTimeout(() => el.classList.add("hidden"), 2400)
  }

  function escapeHtml(str) {
    return String(str ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
  }

  function pct(part, total) {
    if (!total) return "0.0%"
    return `${((part / total) * 100).toFixed(1)}%`
  }

  function switchTab(tabName) {
    document.querySelectorAll(".tab-btn").forEach((b) => {
      const active = b.dataset.tab === tabName
      b.classList.toggle("active", active)
      b.setAttribute("aria-selected", String(active))
    })
    document.querySelectorAll(".tab-panel").forEach((p) => {
      p.classList.toggle("hidden", p.dataset.panel !== tabName)
    })
  }

  function getSegment(id) {
    return state.segments.find((s) => s.id === id)
  }

  function statusBadgeClass(st) {
    if (st === "配信済") return "badge-success"
    if (st === "予約中") return "badge-primary"
    return "badge-warning"
  }

  function renderSelects() {
    const filterSel = document.getElementById("filter-segment")
    const formSel = document.getElementById("f-segment")
    const composeSel = document.getElementById("c-segment")
    const prevF = filterSel.value
    const prevM = formSel.value
    const prevC = composeSel ? composeSel.value : ""

    filterSel.innerHTML =
      `<option value="">すべての顧客リスト</option>` +
      state.segments
        .map((s) => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}</option>`)
        .join("")
    formSel.innerHTML = state.segments
      .map((s) => `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}</option>`)
      .join("")
    if (composeSel) {
      composeSel.innerHTML = state.segments
        .map(
          (s) =>
            `<option value="${escapeHtml(s.id)}">${escapeHtml(s.name)}（${Number(s.count) || 0}件）</option>`,
        )
        .join("")
    }

    if (prevF) filterSel.value = prevF
    if (prevM) formSel.value = prevM
    if (composeSel && prevC) composeSel.value = prevC
  }

  function renderKPIs() {
    const delivered = state.campaigns.filter((c) => c.status === "配信済" && c.sent > 0)
    const totalSent = delivered.reduce((a, b) => a + b.sent, 0)
    const totalOpen = delivered.reduce((a, b) => a + b.opened, 0)
    const totalClick = delivered.reduce((a, b) => a + b.clicked, 0)
    const listTotal = state.segments.reduce((a, b) => a + (Number(b.count) || 0), 0)

    document.getElementById("kpi-total").textContent = `${state.campaigns.length}件`
    document.getElementById("kpi-open-rate").textContent = pct(totalOpen, totalSent)
    document.getElementById("kpi-click-rate").textContent = pct(totalClick, totalSent)
    document.getElementById("kpi-list-total").textContent = `${listTotal.toLocaleString()}件`
    document.getElementById("record-count-text").textContent =
      `配信 ${state.campaigns.length}件 ／ セグメント ${state.segments.length}件`
  }

  function renderCampaigns() {
    const kw = document.getElementById("filter-keyword").value.trim().toLowerCase()
    const seg = document.getElementById("filter-segment").value
    const st = document.getElementById("filter-status").value

    const list = state.campaigns.filter((c) => {
      if (seg && c.segmentId !== seg) return false
      if (st && c.status !== st) return false
      if (kw) {
        const hay = `${c.subject} ${c.owner} ${c.memo}`.toLowerCase()
        if (!hay.includes(kw)) return false
      }
      return true
    })

    const container = document.getElementById("campaign-list")
    if (list.length === 0) {
      container.innerHTML = `<div class="empty-state">条件に一致する配信履歴がありません。</div>`
      return
    }

    container.innerHTML = list
      .map((c) => {
        const segment = getSegment(c.segmentId)
        return `
        <article class="item-card">
          <div class="item-top">
            <div>
              <div class="item-title">${escapeHtml(c.subject)}</div>
              <div class="item-sub">🏷️ ${escapeHtml(segment ? segment.name : "未設定")} ／ 📅 ${escapeHtml(c.date || "-")} ／ 👤 ${escapeHtml(c.owner || "未記入")}</div>
            </div>
            <span class="badge ${statusBadgeClass(c.status)}">${escapeHtml(c.status)}</span>
          </div>
          <div class="metrics-strip">
            <div class="metric-pill">送信数<strong>${Number(c.sent).toLocaleString()}件</strong></div>
            <div class="metric-pill">開封数（率）<strong>${Number(c.opened).toLocaleString()}件（${pct(c.opened, c.sent)}）</strong></div>
            <div class="metric-pill">クリック数（率）<strong>${Number(c.clicked).toLocaleString()}件（${pct(c.clicked, c.sent)}）</strong></div>
          </div>
          ${c.memo ? `<div class="item-memo">${escapeHtml(c.memo)}</div>` : ""}
          <div class="item-actions">
            <button type="button" class="btn btn-sm btn-primary" data-action="toggle-status" data-id="${escapeHtml(c.id)}">🔄 ステータス切替</button>
            <button type="button" class="btn btn-sm" data-action="edit" data-id="${escapeHtml(c.id)}">✏️ 編集</button>
            <button type="button" class="btn btn-sm btn-danger" data-action="delete" data-id="${escapeHtml(c.id)}">🗑️ 削除</button>
          </div>
        </article>`
      })
      .join("")
  }

  function renderSegments() {
    const container = document.getElementById("segment-list")
    if (state.segments.length === 0) {
      container.innerHTML = `<div class="empty-state">顧客リスト分類がまだありません。</div>`
      return
    }
    container.innerHTML = state.segments
      .map((s) => {
        const used = state.campaigns.filter((c) => c.segmentId === s.id).length
        return `
        <article class="item-card">
          <div class="item-top">
            <div>
              <div class="item-title">${escapeHtml(s.name)}</div>
              <div class="item-sub">配信頻度：${escapeHtml(s.cadence || "未設定")}</div>
            </div>
            <div class="badge-row">
              <span class="badge badge-primary">${Number(s.count).toLocaleString()}アドレス</span>
              <span class="badge badge-accent">配信実績 ${used}回</span>
            </div>
          </div>
          ${s.rule ? `<div class="item-memo">抽出条件：${escapeHtml(s.rule)}</div>` : ""}
          <div class="item-actions">
            <button type="button" class="btn btn-sm btn-danger" data-delete-seg="${escapeHtml(s.id)}">🗑️ 削除</button>
          </div>
        </article>`
      })
      .join("")
  }

  function renderAll() {
    renderSelects()
    renderKPIs()
    renderCampaigns()
    renderSegments()
  }

  function resetForm() {
    document.getElementById("campaign-form").reset()
    document.getElementById("f-id").value = ""
    document.getElementById("f-date").value = new Date().toISOString().slice(0, 10)
    document.getElementById("form-title").textContent = "新規配信記録の登録"
    document.getElementById("form-submit-btn").textContent = "💾 配信記録を保存"
  }

  document.querySelectorAll(".tab-btn").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab))
  })

  document.getElementById("header-new-btn").addEventListener("click", () => {
    resetForm()
    switchTab("form")
  })
  ;["filter-keyword", "filter-segment", "filter-status"].forEach((id) => {
    document.getElementById(id).addEventListener("input", renderCampaigns)
    document.getElementById(id).addEventListener("change", renderCampaigns)
  })

  document.getElementById("campaign-list").addEventListener("click", (e) => {
    const btn = e.target.closest("button[data-action]")
    if (!btn) return
    const idx = state.campaigns.findIndex((c) => c.id === btn.dataset.id)
    if (idx === -1) return
    const item = state.campaigns[idx]

    if (btn.dataset.action === "toggle-status") {
      const order = ["下書き", "予約中", "配信済"]
      item.status = order[(order.indexOf(item.status) + 1) % order.length]
      saveState()
      renderAll()
      showToast(`ステータスを「${item.status}」へ変更しました`)
    } else if (btn.dataset.action === "edit") {
      document.getElementById("f-id").value = item.id
      document.getElementById("f-subject").value = item.subject
      document.getElementById("f-segment").value = item.segmentId
      document.getElementById("f-status").value = item.status
      document.getElementById("f-date").value = item.date
      document.getElementById("f-owner").value = item.owner
      document.getElementById("f-sent").value = item.sent
      document.getElementById("f-opened").value = item.opened
      document.getElementById("f-clicked").value = item.clicked
      document.getElementById("f-memo").value = item.memo
      document.getElementById("form-title").textContent = "配信記録の編集"
      document.getElementById("form-submit-btn").textContent = "💾 変更を保存"
      switchTab("form")
    } else if (btn.dataset.action === "delete") {
      if (!confirm(`「${item.subject}」を削除してよろしいですか？`)) return
      state.campaigns.splice(idx, 1)
      saveState()
      renderAll()
      showToast("配信記録を削除しました")
    }
  })

  document.getElementById("campaign-form").addEventListener("submit", (e) => {
    e.preventDefault()
    const id = document.getElementById("f-id").value
    const payload = {
      id: id || `c-${Date.now()}`,
      subject: document.getElementById("f-subject").value.trim(),
      segmentId: document.getElementById("f-segment").value,
      status: document.getElementById("f-status").value,
      date: document.getElementById("f-date").value || new Date().toISOString().slice(0, 10),
      owner: document.getElementById("f-owner").value.trim(),
      sent: Math.max(0, Number(document.getElementById("f-sent").value) || 0),
      opened: Math.max(0, Number(document.getElementById("f-opened").value) || 0),
      clicked: Math.max(0, Number(document.getElementById("f-clicked").value) || 0),
      memo: document.getElementById("f-memo").value.trim(),
    }
    if (id) {
      const idx = state.campaigns.findIndex((c) => c.id === id)
      if (idx !== -1) state.campaigns[idx] = payload
      showToast("配信記録を更新しました")
    } else {
      state.campaigns.unshift(payload)
      showToast("新規配信記録を登録しました")
    }
    saveState()
    resetForm()
    renderAll()
    switchTab("list")
  })

  document.getElementById("form-reset-btn").addEventListener("click", resetForm)

  document.getElementById("segment-form").addEventListener("submit", (e) => {
    e.preventDefault()
    const name = document.getElementById("seg-name").value.trim()
    if (!name) return
    state.segments.push({
      id: `seg-${Date.now()}`,
      name,
      count: Math.max(0, Number(document.getElementById("seg-count").value) || 0),
      cadence: document.getElementById("seg-cadence").value.trim(),
      rule: document.getElementById("seg-rule").value.trim(),
    })
    saveState()
    e.target.reset()
    renderAll()
    showToast("顧客セグメントを追加しました")
  })

  document.getElementById("segment-list").addEventListener("click", (e) => {
    const btn = e.target.closest("button[data-delete-seg]")
    if (!btn) return
    const seg = getSegment(btn.dataset.deleteSeg)
    if (!confirm(`セグメント「${seg ? seg.name : ""}」を削除しますか？`)) return
    state.segments = state.segments.filter((s) => s.id !== btn.dataset.deleteSeg)
    saveState()
    renderAll()
    showToast("セグメントを削除しました")
  })

  document.getElementById("btn-export-csv").addEventListener("click", () => {
    const headers = [
      "件名",
      "対象リスト",
      "ステータス",
      "配信日",
      "担当者",
      "送信数",
      "開封数",
      "開封率",
      "クリック数",
      "クリック率",
      "メモ",
    ]
    const rows = state.campaigns.map((c) => {
      const seg = getSegment(c.segmentId)
      return [
        c.subject,
        seg ? seg.name : "",
        c.status,
        c.date,
        c.owner,
        c.sent,
        c.opened,
        pct(c.opened, c.sent),
        c.clicked,
        pct(c.clicked, c.sent),
        c.memo,
      ]
        .map((v) => `"${String(v ?? "").replace(/"/g, '""')}"`)
        .join(",")
    })
    const csv = "\uFEFF" + [headers.join(","), ...rows].join("\n")
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" })
    const a = document.createElement("a")
    a.href = URL.createObjectURL(blob)
    a.download = `blastmail-history-${new Date().toISOString().slice(0, 10)}.csv`
    a.click()
    URL.revokeObjectURL(a.href)
    showToast("CSVをダウンロードしました")
  })

  document.getElementById("btn-export-json").addEventListener("click", () => {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: "application/json" })
    const a = document.createElement("a")
    a.href = URL.createObjectURL(blob)
    a.download = `blastmail-backup-${new Date().toISOString().slice(0, 10)}.json`
    a.click()
    URL.revokeObjectURL(a.href)
    showToast("JSONバックアップを保存しました")
  })

  document.getElementById("import-json-input").addEventListener("change", (e) => {
    const file = e.target.files?.[0]
    if (!file) return
    const reader = new FileReader()
    reader.onload = () => {
      try {
        const parsed = JSON.parse(String(reader.result))
        if (!Array.isArray(parsed.campaigns) || !Array.isArray(parsed.segments)) throw new Error()
        state = parsed
        saveState()
        renderAll()
        showToast("JSONからデータを復元しました")
      } catch {
        showToast("JSON形式が正しくありません")
      }
      e.target.value = ""
    }
    reader.readAsText(file)
  })

  document.getElementById("btn-reload-sample").addEventListener("click", () => {
    if (!confirm("サンプルデータで上書きしてよろしいですか？")) return
    state = structuredClone(SAMPLE_DATA)
    saveState()
    renderAll()
    showToast("サンプルデータを再投入しました")
  })

  document.getElementById("btn-clear-all").addEventListener("click", () => {
    if (!confirm("配信履歴とセグメントをすべて削除してよろしいですか？")) return
    state = { segments: [], campaigns: [] }
    saveState()
    renderAll()
    showToast("全データを初期化しました")
  })

  const composeScheduleEl = document.getElementById("c-schedule")
  if (composeScheduleEl) {
    const tomorrow = new Date(Date.now() + 24 * 60 * 60 * 1000)
    const pad = (n) => String(n).padStart(2, "0")
    composeScheduleEl.value = `${tomorrow.getFullYear()}-${pad(tomorrow.getMonth() + 1)}-${pad(tomorrow.getDate())}T10:00`
  }

  const composePreviewBtn = document.getElementById("btn-compose-preview")
  if (composePreviewBtn) {
    composePreviewBtn.addEventListener("click", () => {
      const fromName = document.getElementById("c-from-name").value.trim() || "送信者未設定"
      const fromEmail = document.getElementById("c-from-email").value.trim() || "info@example.co.jp"
      const provider = document.getElementById("c-provider").value
      const deliveryType = document.getElementById("c-delivery-type").value
      const seg = getSegment(document.getElementById("c-segment").value)
      const schedule =
        document.getElementById("c-schedule").value.replace("T", " ") || "即時（デモ）"
      const replaceVars = (txt) =>
        txt.replace(/\{\{会社名\}\}/g, "株式会社テスト商事").replace(/\{\{氏名\}\}/g, "山田 太郎")
      const subject = replaceVars(document.getElementById("c-subject").value)
      const body = replaceVars(document.getElementById("c-body").value)

      document.getElementById("compose-preview-meta").textContent =
        `送信元：${fromName} <${fromEmail}> ／ 方式：${provider} ／ 種別：${deliveryType} ／ 対象：${seg ? `${seg.name}（${seg.count}件）` : "未選択"} ／ 予約：${schedule}`
      document.getElementById("compose-preview-subject").textContent = `件名：${subject}`
      document.getElementById("compose-preview-body").textContent = body
      document.getElementById("compose-preview-box").classList.remove("hidden")
      showToast("差し込みプレビューを表示しました（実送信なし）")
    })
  }

  const composeFormEl = document.getElementById("compose-form")
  if (composeFormEl) {
    composeFormEl.addEventListener("submit", (e) => {
      e.preventDefault()
      const subject = document.getElementById("c-subject").value.trim()
      if (!subject) return
      const segmentId = document.getElementById("c-segment").value
      const seg = getSegment(segmentId)
      const scheduleVal = document.getElementById("c-schedule").value
      const dateStr = scheduleVal ? scheduleVal.slice(0, 10) : new Date().toISOString().slice(0, 10)
      const fromName = document.getElementById("c-from-name").value.trim() || "広報担当"
      const provider = document.getElementById("c-provider").value
      const deliveryType = document.getElementById("c-delivery-type").value

      state.campaigns.unshift({
        id: `c-${Date.now()}`,
        subject,
        segmentId,
        status: "予約中",
        date: dateStr,
        owner: fromName,
        sent: seg ? Number(seg.count) || 0 : 0,
        opened: 0,
        clicked: 0,
        memo: `【配信設定デモ】方式：${provider} ／ 種別：${deliveryType}（実送信は配布GAS側から実行）`,
      })
      saveState()
      renderAll()
      switchTab("list")
      showToast("予約中として配信履歴へ登録しました（デモ・実送信なし）")
    })
  }

  resetForm()
  renderAll()
})()
