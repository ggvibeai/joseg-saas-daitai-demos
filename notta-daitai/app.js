;(() => {
  "use strict"

  const STORAGE_KEY = "notta_daitai_demo_v1"
  const FS_DB_NAME = "notta_daitai_fs_db_v1"
  const FS_STORE_NAME = "handles"
  const FS_HANDLE_KEY = "backup_dir"
  const FS_FILENAME = "notta-daitai-data.json"

  const BASE_CATEGORIES = ["定例", "商談", "採用", "1on1", "社内MTG"]
  const STATUS_LIST = ["共有済", "確認待ち", "下書き"]

  let state = {
    minutes: [],
    templates: [],
    participants: [],
  }

  let activeTab = "list"
  let expandedIds = new Set()
  let editingMinuteId = null
  let editingTemplateId = null
  let editingParticipantId = null

  let filters = {
    search: "",
    category: "",
    status: "",
    todo: "",
    sort: "date_desc",
  }

  let fsDirHandle = null
  let fsSavedHandle = null
  let fsConnected = false
  let toastTimer = null

  /* ---------- Utility Helpers ---------- */

  function pad2(n) {
    return String(n).padStart(2, "0")
  }

  function formatDateYMD(dateObj) {
    return `${dateObj.getFullYear()}-${pad2(dateObj.getMonth() + 1)}-${pad2(dateObj.getDate())}`
  }

  function getTodayYMD() {
    return formatDateYMD(new Date())
  }

  function getCurrentYearMonth() {
    const now = new Date()
    return `${now.getFullYear()}-${pad2(now.getMonth() + 1)}`
  }

  function getRelativeDateYMD(monthOffset, dayOfMonth) {
    const now = new Date()
    const target = new Date(now.getFullYear(), now.getMonth() + monthOffset, 1)
    const maxDay = new Date(target.getFullYear(), target.getMonth() + 1, 0).getDate()
    const clampedDay = Math.min(Math.max(1, dayOfMonth), maxDay)
    return formatDateYMD(new Date(target.getFullYear(), target.getMonth(), clampedDay))
  }

  function generateId(prefix) {
    const rand = Math.random().toString(36).slice(2, 7).toUpperCase()
    return `${prefix}-${Date.now().toString(36).toUpperCase()}-${rand}`
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;")
  }

  function showToast(message) {
    const el = document.getElementById("toast")
    if (!el) return
    el.textContent = message
    el.classList.remove("hidden")
    if (toastTimer) clearTimeout(toastTimer)
    toastTimer = setTimeout(() => {
      el.classList.add("hidden")
    }, 3200)
  }

  function splitLines(text) {
    return String(text || "")
      .split(/\r?\n/)
      .map((line) => line.trim())
      .filter((line) => line.length > 0)
  }

  function parseTodosFromTextarea(text) {
    return splitLines(text).map((line) => {
      const doneMatch = line.match(/^\[[xX]\]\s*(.+)$/)
      if (doneMatch) {
        return { text: doneMatch[1].trim(), done: true }
      }
      const openMatch = line.match(/^\[\s*\]\s*(.+)$/)
      if (openMatch) {
        return { text: openMatch[1].trim(), done: false }
      }
      return { text: line, done: false }
    })
  }

  function formatTodosForTextarea(todos) {
    if (!Array.isArray(todos)) return ""
    return todos
      .map((item) => {
        if (typeof item === "string") return item
        return item.done ? `[x] ${item.text}` : item.text
      })
      .join("\n")
  }

  function getCategoryOptions() {
    const set = new Set(BASE_CATEGORIES)
    state.templates.forEach((tpl) => {
      if (tpl.name && tpl.name.trim()) set.add(tpl.name.trim())
    })
    state.minutes.forEach((m) => {
      if (m.category && m.category.trim()) set.add(m.category.trim())
    })
    return Array.from(set)
  }

  function countOpenTodos(minute) {
    if (!Array.isArray(minute.todos)) return 0
    return minute.todos.filter((t) => !t.done).length
  }

  /* ---------- Seed Data ---------- */

  function createSeedData() {
    const today = new Date()
    const d1 = Math.min(today.getDate(), 25)
    const d2 = Math.max(1, d1 - 2)
    const d3 = Math.max(1, d1 - 4)
    const d4 = Math.max(1, d1 - 6)

    const nowIso = new Date().toISOString()

    const templates = [
      {
        id: "TPL-001",
        name: "定例",
        prompt:
          "【定例MTG 要点整理ひな形】\n■ 前回宿題の完了確認\n-\n■ 今週の進捗・数値共有\n-\n■ 課題・相談事項\n-\n■ 次回までの決定事項・担当",
      },
      {
        id: "TPL-002",
        name: "商談",
        prompt:
          "【商談ヒアリング整理ひな形】\n■ 先方の現状課題・背景\n-\n■ 提案内容と先方の反応・懸念点\n-\n■ 予算・導入希望時期\n-\n■ ネクストステップ（見積・再提案日）",
      },
      {
        id: "TPL-003",
        name: "1on1",
        prompt:
          "【1on1 メモひな形】\n■ 最近のコンディション・業務負荷\n-\n■ うまくいっていること／詰まっていること\n-\n■ 中長期目標・スキル面の相談\n-\n■ 来週のフォーカス",
      },
    ]

    const participants = [
      { id: "PRT-001", name: "佐藤 健一", role: "営業部 マネージャー" },
      { id: "PRT-002", name: "鈴木 美咲", role: "プロダクト開発部 リード" },
      { id: "PRT-003", name: "高橋 蓮", role: "エンジニアリング部 シニアエンジニア" },
      { id: "PRT-004", name: "田中 優衣", role: "マーケティング・CS担当" },
    ]

    const minutes = [
      {
        id: "MTG-1001",
        title: "週次プロダクト開発定例（ダッシュボード改善＆リリース計画）",
        date: getRelativeDateYMD(0, d1),
        category: "定例",
        status: "共有済",
        participants: "佐藤 健一, 鈴木 美咲, 高橋 蓮",
        transcript:
          "Whisperで書き起こした音声メモの要点：\n・新ダッシュボードのCSV出力機能はステージング環境で動作確認済み。\n・モバイル表示時のフィルタ領域が縦に長くなる件は、折りたたみではなく2列グリッドで調整する方針。\n・営業チームから要望のあった「担当者ごとの未完了件数表示」は次スプリントで対応する。",
        decisions: [
          "新ダッシュボードの公開日を来週水曜 10:00 に確定する",
          "営業要望の担当者別集計は次スプリント（来月第1週）へ組み込む",
          "リリース前日の火曜夕方にCS向け操作説明会を15分実施する",
        ],
        todos: [
          { text: "高橋：ステージング環境のCSV文字化け最終チェック", done: true },
          { text: "鈴木：リリースノート下書きを作成してSlackへ共有", done: false },
          { text: "佐藤：既存顧客3社への先行案内メール送付", done: false },
        ],
        updatedAt: nowIso,
      },
      {
        id: "MTG-1002",
        title: "株式会社青葉商事 業務効率化ツール導入商談（一次提案）",
        date: getRelativeDateYMD(0, d2),
        category: "商談",
        status: "確認待ち",
        participants: "佐藤 健一, 田中 優衣",
        transcript:
          "先方（青葉商事・総務部2名）とのオンライン商談メモ：\n・現在は会議ごとにWordで議事録を作成し共有フォルダへ手動格納しているため、決定事項の抜け漏れが多い。\n・外部クラウドへの音声・議事録アップロードは社内規定でNGのため、ブラウザ内完結＆ローカル保存の仕組みに強い関心あり。\n・来月の部長決裁に向けて、概算見積とセキュリティ説明資料を求められた。",
        decisions: [
          "ローカル保存運用を前提としたトライアル導入プランを提示する",
          "次回商談は来週金曜 14:00 に先方部長同席で実施する",
        ],
        todos: [
          { text: "佐藤：概算見積書（初期設定＋定着支援）を明日17時までに送付", done: false },
          { text: "田中：セキュリティ仕様書（外部送信なし説明スライド）を更新", done: false },
          { text: "佐藤：次回商談のWeb会議URLを先方担当者へ送付", done: false },
        ],
        updatedAt: nowIso,
      },
      {
        id: "MTG-1003",
        title: "フロントエンドエンジニア中途採用 一次面接振り返り",
        date: getRelativeDateYMD(0, d3),
        category: "採用",
        status: "共有済",
        participants: "鈴木 美咲, 高橋 蓮",
        transcript:
          "候補者A様（実務経験5年）の一次面接評価すり合わせ：\n・TypeScriptとテスト設計の実務経験が豊富で、既存コードの保守改善の進め方が具体的だった。\n・デザインシステム整備の経験もあり、現在のチーム課題と相性が良い。\n・二次面接では技術課題の設計意図とチーム連携の進め方を深掘りしたい。",
        decisions: [
          "候補者A様は一次面接通過とし、二次面接へ案内する",
          "二次面接官は鈴木と代表の2名体制で実施する",
        ],
        todos: [
          { text: "鈴木：採用管理シートへ一次面接評価コメントを記入", done: true },
          { text: "高橋：二次面接で確認したい技術質問リストを3点共有", done: true },
        ],
        updatedAt: nowIso,
      },
      {
        id: "MTG-1004",
        title: "1on1ミーティング（鈴木・高橋）今期目標と開発負荷の調整",
        date: getRelativeDateYMD(0, d4),
        category: "1on1",
        status: "下書き",
        participants: "鈴木 美咲, 高橋 蓮",
        transcript:
          "・ここ2週間は障害調査とレビュー対応が重なり、設計タスクの集中時間が取りづらかった。\n・火曜と木曜の午前中を「会議なし・実装集中ブロック」としてカレンダー確保する案が出た。\n・来期は後輩メンバーのオンボーディング設計にも関わりたい意向あり。",
        decisions: [
          "毎週火・木 10:00〜12:00 を開発集中時間としてチームカレンダーに明記する",
          "定例レビューの持ち回りルールを来週から試行する",
        ],
        todos: [
          { text: "高橋：来週分の集中ブロックをGoogleカレンダーに登録", done: false },
          { text: "鈴木：オンボーディング手順書の構成案を次回1on1までに用意", done: false },
        ],
        updatedAt: nowIso,
      },
      {
        id: "MTG-1005",
        title: "カスタマーサポートFAQ刷新プロジェクト キックオフ",
        date: getRelativeDateYMD(-1, 22),
        category: "社内MTG",
        status: "確認待ち",
        participants: "佐藤 健一, 鈴木 美咲, 田中 優衣",
        transcript:
          "問い合わせ件数のうち約4割が「CSV出力手順」「バックアップ復元」「ブラウザ別動作」に集中している。\n・画面スクショ付きのステップ記事を10本優先整備することで一次対応工数を削減する。\n・Geminiで問い合わせログの要約タグ付けを行い、頻出質問トップ10を抽出済み。",
        decisions: [
          "頻出質問トップ10のFAQ記事を今月末までに全面改訂する",
          "アプリ内フッターからFAQページへ直接遷移できる導線を追加する",
          "公開後2週間で問い合わせ件数の変化を計測する",
        ],
        todos: [
          { text: "田中：問い合わせログから頻出質問トップ10を一覧化", done: true },
          { text: "田中：優先5記事の下書きと操作スクショを作成", done: false },
          { text: "鈴木：技術仕様の正確性レビューを実施", done: false },
        ],
        updatedAt: nowIso,
      },
      {
        id: "MTG-1006",
        title: "先月度マーケ施策振り返り＆記事導線改善MTG",
        date: getRelativeDateYMD(-1, 14),
        category: "定例",
        status: "共有済",
        participants: "佐藤 健一, 田中 優衣",
        transcript:
          "・無料体験版デモ付きの記事経由での問い合わせ率が通常記事比で2.4倍に伸長。\n・スマホからの閲覧比率が62%のため、体験版アプリの375px表示の見やすさが離脱率に直結している。\n・今月はNotta代替・議事録管理テーマの解説記事と体験版デモを同時公開する計画。",
        decisions: [
          "体験版デモ付き記事を月2本ペースで継続制作する",
          "公開前チェックリストに沿ってスマホ幅375pxの表示確認を必須化する",
        ],
        todos: [
          { text: "田中：先月分のPV・CVRレポートを社内Wikiへ格納", done: true },
          { text: "佐藤：商談でよく聞かれる質問3件を記事構成へ反映", done: true },
        ],
        updatedAt: nowIso,
      },
    ]

    return { minutes, templates, participants }
  }

  /* ---------- Normalization & Persistence ---------- */

  function normalizeState(raw) {
    if (!raw || typeof raw !== "object") return null
    if (!Array.isArray(raw.minutes)) return null

    const minutes = raw.minutes.map((m, idx) => ({
      id: typeof m.id === "string" && m.id.trim() ? m.id.trim() : generateId(`MTG${idx}`),
      title: String(m.title || "無題の議事録"),
      date:
        typeof m.date === "string" && /^\d{4}-\d{2}-\d{2}$/.test(m.date) ? m.date : getTodayYMD(),
      category: String(m.category || "定例"),
      status: STATUS_LIST.includes(m.status) ? m.status : "下書き",
      participants: String(m.participants || ""),
      transcript: String(m.transcript || ""),
      decisions: Array.isArray(m.decisions)
        ? m.decisions.map((d) => String(d).trim()).filter(Boolean)
        : [],
      todos: Array.isArray(m.todos)
        ? m.todos
            .map((t) => {
              if (typeof t === "string") return { text: t.trim(), done: false }
              if (t && typeof t === "object") {
                return { text: String(t.text || "").trim(), done: Boolean(t.done) }
              }
              return null
            })
            .filter((t) => t && t.text.length > 0)
        : [],
      updatedAt: typeof m.updatedAt === "string" ? m.updatedAt : new Date().toISOString(),
    }))

    const templates = Array.isArray(raw.templates)
      ? raw.templates
          .map((t, idx) => ({
            id: typeof t.id === "string" && t.id.trim() ? t.id.trim() : generateId(`TPL${idx}`),
            name: String(t.name || "").trim(),
            prompt: String(t.prompt || "").trim(),
          }))
          .filter((t) => t.name.length > 0)
      : []

    const participants = Array.isArray(raw.participants)
      ? raw.participants
          .map((p, idx) => ({
            id: typeof p.id === "string" && p.id.trim() ? p.id.trim() : generateId(`PRT${idx}`),
            name: String(p.name || "").trim(),
            role: String(p.role || "").trim(),
          }))
          .filter((p) => p.name.length > 0)
      : []

    return { minutes, templates, participants }
  }

  function loadInitialState() {
    try {
      const rawStr = localStorage.getItem(STORAGE_KEY)
      if (rawStr) {
        const parsed = normalizeState(JSON.parse(rawStr))
        if (parsed) {
          state = parsed
          return
        }
      }
    } catch (err) {
      console.warn("localStorage load failed:", err)
    }
    state = createSeedData()
    saveToLocalStorage()
  }

  function saveToLocalStorage() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state))
    } catch (err) {
      console.warn("localStorage save failed:", err)
      showToast("ブラウザ保存（localStorage）への書き込みに失敗しました")
    }
  }

  async function persistState(silentFs = true) {
    saveToLocalStorage()
    if (fsConnected && fsDirHandle) {
      await writeStateToFolder(silentFs)
    }
  }

  /* ---------- File System Access API + IndexedDB ---------- */

  function isFsApiSupported() {
    return typeof window.showDirectoryPicker === "function"
  }

  function openFsDb() {
    return new Promise((resolve, reject) => {
      if (!window.indexedDB) {
        reject(new Error("IndexedDB unavailable"))
        return
      }
      const req = indexedDB.open(FS_DB_NAME, 1)
      req.onupgradeneeded = () => {
        const db = req.result
        if (!db.objectStoreNames.contains(FS_STORE_NAME)) {
          db.createObjectStore(FS_STORE_NAME)
        }
      }
      req.onsuccess = () => resolve(req.result)
      req.onerror = () => reject(req.error)
    })
  }

  async function saveHandleToIdb(handle) {
    try {
      const db = await openFsDb()
      const tx = db.transaction(FS_STORE_NAME, "readwrite")
      tx.objectStore(FS_STORE_NAME).put(handle, FS_HANDLE_KEY)
    } catch (err) {
      console.warn("IDB handle save failed:", err)
    }
  }

  async function loadHandleFromIdb() {
    try {
      const db = await openFsDb()
      return await new Promise((resolve) => {
        const tx = db.transaction(FS_STORE_NAME, "readonly")
        const req = tx.objectStore(FS_STORE_NAME).get(FS_HANDLE_KEY)
        req.onsuccess = () => resolve(req.result || null)
        req.onerror = () => resolve(null)
      })
    } catch {
      return null
    }
  }

  async function clearHandleFromIdb() {
    try {
      const db = await openFsDb()
      const tx = db.transaction(FS_STORE_NAME, "readwrite")
      tx.objectStore(FS_STORE_NAME).delete(FS_HANDLE_KEY)
    } catch (err) {
      console.warn("IDB handle clear failed:", err)
    }
  }

  async function writeStateToFolder(silent = false) {
    if (!fsDirHandle) return false
    try {
      const perm = await fsDirHandle.queryPermission({ mode: "readwrite" })
      if (perm !== "granted") {
        fsConnected = false
        updateStorageUI()
        if (!silent) showToast("フォルダへの書き込み権限が切れています。再接続してください。")
        return false
      }
      const fileHandle = await fsDirHandle.getFileHandle(FS_FILENAME, { create: true })
      const writable = await fileHandle.createWritable()
      const payload = {
        app: "notta-daitai",
        version: 1,
        savedAt: new Date().toISOString(),
        ...state,
      }
      await writable.write(JSON.stringify(payload, null, 2))
      await writable.close()
      if (!silent) {
        showToast(`フォルダ「${fsDirHandle.name}」の ${FS_FILENAME} に保存しました`)
      }
      return true
    } catch (err) {
      console.warn("Folder write failed:", err)
      fsConnected = false
      updateStorageUI()
      if (!silent) {
        showToast("フォルダ保存に失敗しました（localStorageには保存済みです）")
      }
      return false
    }
  }

  async function readStateFromFolderIfPresent(dirHandle) {
    try {
      const fileHandle = await dirHandle.getFileHandle(FS_FILENAME, { create: false })
      const file = await fileHandle.getFile()
      const text = await file.text()
      const parsed = normalizeState(JSON.parse(text))
      if (parsed) {
        const shouldLoad = confirm(
          `選択したフォルダ内に既存の ${FS_FILENAME}（議事録 ${parsed.minutes.length}件）が見つかりました。\nこのファイルの内容を読み込みますか？\n（「キャンセル」を選ぶと現在の画面データをフォルダへ上書き保存します）`,
        )
        if (shouldLoad) {
          state = parsed
          resetAllEditStates()
          saveToLocalStorage()
          renderAll()
          showToast("フォルダ内のバックアップデータを読み込みました")
          return
        }
      }
    } catch {
      // File doesn't exist yet; will create on write.
    }
    await writeStateToFolder(false)
  }

  async function connectFolder() {
    if (!isFsApiSupported()) {
      showToast("お使いのブラウザはローカルフォルダ自動保存に未対応です（localStorageを使用中）")
      return
    }
    try {
      const handle = await window.showDirectoryPicker({ mode: "readwrite" })
      fsDirHandle = handle
      fsSavedHandle = handle
      fsConnected = true
      await saveHandleToIdb(handle)
      updateStorageUI()
      await readStateFromFolderIfPresent(handle)
    } catch (err) {
      if (err && err.name === "AbortError") return
      console.warn("Directory picker error:", err)
      showToast("フォルダ選択に失敗しました")
    }
  }

  async function reconnectFolder() {
    if (!fsSavedHandle) return
    try {
      const perm = await fsSavedHandle.requestPermission({ mode: "readwrite" })
      if (perm === "granted") {
        fsDirHandle = fsSavedHandle
        fsConnected = true
        updateStorageUI()
        await writeStateToFolder(false)
      } else {
        showToast("フォルダへのアクセス権限が許可されませんでした")
      }
    } catch (err) {
      console.warn("Reconnect error:", err)
      showToast("再接続に失敗しました。フォルダを選び直してください。")
    }
  }

  async function disconnectFolder() {
    if (
      !confirm("ローカルフォルダとの自動保存接続を解除しますか？（データはlocalStorageに残ります）")
    ) {
      return
    }
    fsDirHandle = null
    fsSavedHandle = null
    fsConnected = false
    await clearHandleFromIdb()
    updateStorageUI()
    showToast("フォルダ接続を解除しました（localStorage保存へ切替）")
  }

  async function initFsHandleCheck() {
    if (!isFsApiSupported()) {
      updateStorageUI()
      return
    }
    const saved = await loadHandleFromIdb()
    if (saved) {
      fsSavedHandle = saved
      try {
        const perm = await saved.queryPermission({ mode: "readwrite" })
        if (perm === "granted") {
          fsDirHandle = saved
          fsConnected = true
        }
      } catch {
        // Needs user gesture to reconnect
      }
    }
    updateStorageUI()
  }

  function updateStorageUI() {
    const bar = document.getElementById("storageBar")
    const statusText = document.getElementById("storageStatusText")
    const barReconnectBtn = document.getElementById("barReconnectBtn")
    const barConnectBtn = document.getElementById("barConnectBtn")

    const fsStateLine = document.getElementById("fsStateLine")
    const dataConnectBtn = document.getElementById("dataConnectFolderBtn")
    const dataReconnectBtn = document.getElementById("dataReconnectFolderBtn")
    const dataSaveNowBtn = document.getElementById("dataSaveNowBtn")
    const dataDisconnectBtn = document.getElementById("dataDisconnectBtn")

    bar.classList.remove("is-connected", "is-reconnect")

    if (!isFsApiSupported()) {
      statusText.textContent =
        "保存先：ブラウザ内保存（localStorage）※フォルダ自動保存はChrome/Edge対応"
      barReconnectBtn.classList.add("hidden")
      barConnectBtn.classList.add("hidden")
      fsStateLine.textContent =
        "現在の状態：localStorage保存（このブラウザは File System Access API 非対応です）"
      dataConnectBtn.disabled = true
      dataReconnectBtn.classList.add("hidden")
      dataSaveNowBtn.classList.add("hidden")
      dataDisconnectBtn.classList.add("hidden")
      return
    }

    dataConnectBtn.disabled = false

    if (fsConnected && fsDirHandle) {
      bar.classList.add("is-connected")
      statusText.textContent = `保存先：ローカルフォルダ自動保存中（${fsDirHandle.name} / ${FS_FILENAME}）＋ localStorage`
      barReconnectBtn.classList.add("hidden")
      barConnectBtn.textContent = "保存先フォルダを変更"
      barConnectBtn.classList.remove("hidden")

      fsStateLine.textContent = `現在の状態：フォルダ「${fsDirHandle.name}」へ自動保存中`
      dataReconnectBtn.classList.add("hidden")
      dataSaveNowBtn.classList.remove("hidden")
      dataDisconnectBtn.classList.remove("hidden")
    } else if (fsSavedHandle) {
      bar.classList.add("is-reconnect")
      statusText.textContent = `保存先：localStorage（前回のフォルダ「${fsSavedHandle.name}」へ再接続できます）`
      barReconnectBtn.classList.remove("hidden")
      barConnectBtn.textContent = "別のフォルダを選択"
      barConnectBtn.classList.remove("hidden")

      fsStateLine.textContent = `現在の状態：localStorage保存（前回フォルダ「${fsSavedHandle.name}」は再接続待ち）`
      dataReconnectBtn.classList.remove("hidden")
      dataSaveNowBtn.classList.add("hidden")
      dataDisconnectBtn.classList.remove("hidden")
    } else {
      statusText.textContent = "保存先：ブラウザ内保存（localStorage）"
      barReconnectBtn.classList.add("hidden")
      barConnectBtn.textContent = "ローカルフォルダ自動保存を設定"
      barConnectBtn.classList.remove("hidden")

      fsStateLine.textContent = "現在の状態：localStorage保存（フォルダ未接続）"
      dataReconnectBtn.classList.add("hidden")
      dataSaveNowBtn.classList.add("hidden")
      dataDisconnectBtn.classList.add("hidden")
    }
  }

  /* ---------- Tab Navigation ---------- */

  function switchTab(tabName) {
    activeTab = tabName
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      const isMatch = btn.dataset.tab === tabName
      btn.classList.toggle("active", isMatch)
      btn.setAttribute("aria-pressed", String(isMatch))
    })
    document.querySelectorAll(".tab-panel").forEach((panel) => {
      panel.classList.toggle("hidden", panel.dataset.panel !== tabName)
    })
  }

  /* ---------- Rendering: KPIs & List ---------- */

  function renderKPIs() {
    const total = state.minutes.length
    const shared = state.minutes.filter((m) => m.status === "共有済").length
    const openTodos = state.minutes.reduce((sum, m) => sum + countOpenTodos(m), 0)
    const currentYM = getCurrentYearMonth()
    const thisMonth = state.minutes.filter((m) => String(m.date || "").startsWith(currentYM)).length

    document.getElementById("kpiTotal").textContent = `${total}件`
    document.getElementById("kpiShared").textContent = `${shared}件`
    document.getElementById("kpiOpenTodos").textContent = `${openTodos}件`
    document.getElementById("kpiThisMonth").textContent = `${thisMonth}件`
  }

  function renderFilterOptions() {
    const categories = getCategoryOptions()
    const filterSelect = document.getElementById("filterCategory")
    const prevFilter = filters.category

    filterSelect.innerHTML =
      `<option value="">すべての種別</option>` +
      categories
        .map((cat) => `<option value="${escapeHtml(cat)}">${escapeHtml(cat)}</option>`)
        .join("")
    filterSelect.value = categories.includes(prevFilter) ? prevFilter : ""
    if (filterSelect.value !== prevFilter) {
      filters.category = ""
    }

    const formCategory = document.getElementById("inputCategory")
    const prevFormCat = formCategory.value
    formCategory.innerHTML = categories
      .map((cat) => `<option value="${escapeHtml(cat)}">${escapeHtml(cat)}</option>`)
      .join("")
    if (prevFormCat && categories.includes(prevFormCat)) {
      formCategory.value = prevFormCat
    }
  }

  function renderStatusChips() {
    const container = document.getElementById("statusChips")
    const counts = {
      "": state.minutes.length,
      共有済: state.minutes.filter((m) => m.status === "共有済").length,
      確認待ち: state.minutes.filter((m) => m.status === "確認待ち").length,
      下書き: state.minutes.filter((m) => m.status === "下書き").length,
    }

    const items = [
      { value: "", label: "すべて", color: "#0f766e" },
      { value: "共有済", label: "共有済", color: "#15803d" },
      { value: "確認待ち", label: "確認待ち", color: "#b45309" },
      { value: "下書き", label: "下書き", color: "#64748b" },
    ]

    container.innerHTML = items
      .map((item) => {
        const isActive = filters.status === item.value
        return `<button type="button" class="chip-btn${isActive ? " active" : ""}" data-status-chip="${escapeHtml(item.value)}">
          <span class="chip-dot" style="background:${isActive ? "#ffffff" : item.color}"></span>
          <span>${escapeHtml(item.label)} (${counts[item.value]})</span>
        </button>`
      })
      .join("")
  }

  function getFilteredMinutes() {
    const q = filters.search.trim().toLowerCase()

    const filtered = state.minutes.filter((m) => {
      if (filters.category && m.category !== filters.category) return false
      if (filters.status && m.status !== filters.status) return false

      const openCount = countOpenTodos(m)
      if (filters.todo === "open" && openCount === 0) return false
      if (filters.todo === "done" && openCount > 0) return false

      if (q) {
        const haystack = [
          m.id,
          m.title,
          m.category,
          m.status,
          m.participants,
          m.transcript,
          ...(m.decisions || []),
          ...(m.todos || []).map((t) => t.text),
        ]
          .join(" ")
          .toLowerCase()
        if (!haystack.includes(q)) return false
      }

      return true
    })

    filtered.sort((a, b) => {
      if (filters.sort === "date_asc") {
        return String(a.date).localeCompare(String(b.date))
      }
      if (filters.sort === "updated_desc") {
        return String(b.updatedAt || "").localeCompare(String(a.updatedAt || ""))
      }
      const dateCmp = String(b.date).localeCompare(String(a.date))
      if (dateCmp !== 0) return dateCmp
      return String(b.updatedAt || "").localeCompare(String(a.updatedAt || ""))
    })

    return filtered
  }

  function getStatusClass(status) {
    if (status === "共有済") return "shared"
    if (status === "確認待ち") return "review"
    return "draft"
  }

  function renderRecordList() {
    const listEl = document.getElementById("recordList")
    const countEl = document.getElementById("listCountText")
    const filtered = getFilteredMinutes()

    countEl.textContent = `表示中：${filtered.length}件 / 全${state.minutes.length}件`

    if (state.minutes.length === 0) {
      listEl.innerHTML = `
        <div class="empty-state">
          <p>登録されている議事録はまだありません。</p>
          <div class="btn-row" style="justify-content:center;">
            <button type="button" class="btn btn-primary btn-sm" data-empty-action="new">
              ＋ 新規議事録を作成する
            </button>
            <button type="button" class="btn btn-warning btn-sm" data-empty-action="seed">
              サンプルデータを再投入する
            </button>
          </div>
        </div>
      `
      return
    }

    if (filtered.length === 0) {
      listEl.innerHTML = `
        <div class="empty-state">
          <p>検索・絞り込み条件に一致する議事録がありません。</p>
          <button type="button" class="btn btn-sm" data-empty-action="clear-filters">
            絞り込み条件をリセット
          </button>
        </div>
      `
      return
    }

    listEl.innerHTML = filtered
      .map((m) => {
        const statusSlug = getStatusClass(m.status)
        const totalTodos = m.todos.length
        const openTodos = countOpenTodos(m)
        const doneTodos = totalTodos - openTodos
        const isExpanded = expandedIds.has(m.id)

        const decisionsHtml =
          m.decisions.length > 0
            ? `<ul class="decision-list">${m.decisions
                .map((d) => `<li>${escapeHtml(d)}</li>`)
                .join("")}</ul>`
            : `<p class="detail-empty">決定事項は未登録です。</p>`

        const todosHtml =
          m.todos.length > 0
            ? `<ul class="todo-list">${m.todos
                .map(
                  (t, idx) => `
                  <li class="todo-item${t.done ? " is-done" : ""}">
                    <label>
                      <input
                        type="checkbox"
                        data-todo-toggle="true"
                        data-minute-id="${escapeHtml(m.id)}"
                        data-todo-index="${idx}"
                        ${t.done ? "checked" : ""}
                      />
                      <span>${escapeHtml(t.text)}</span>
                    </label>
                  </li>`,
                )
                .join("")}</ul>`
            : `<p class="detail-empty">次回アクション・宿題は未登録です。</p>`

        const todoBadgeHtml =
          openTodos > 0
            ? `<span class="badge badge-todo-open">未完了ToDo ${openTodos}件</span>`
            : `<span class="badge badge-todo-done">ToDo完了</span>`

        return `
          <article class="record-card status-${statusSlug}" data-record-id="${escapeHtml(m.id)}">
            <div class="record-top">
              <div class="record-title-wrap">
                <div class="record-id">${escapeHtml(m.id)}</div>
                <h3 class="record-title">${escapeHtml(m.title)}</h3>
              </div>
              <div class="record-badges">
                <span class="badge badge-category">${escapeHtml(m.category)}</span>
                <span class="badge badge-status-${statusSlug}">${escapeHtml(m.status)}</span>
                ${todoBadgeHtml}
              </div>
            </div>

            <div class="record-meta">
              <div class="meta-item">
                <span class="meta-label">開催日</span>
                <span class="meta-value">${escapeHtml(m.date)}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">参加者</span>
                <span class="meta-value">${escapeHtml(m.participants || "未設定")}</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">決定事項</span>
                <span class="meta-value">${m.decisions.length}件</span>
              </div>
              <div class="meta-item">
                <span class="meta-label">ToDo進捗</span>
                <span class="meta-value">${doneTodos} / ${totalTodos}件完了</span>
              </div>
            </div>

            <div class="record-details${isExpanded ? "" : " hidden"}">
              <div class="detail-section">
                <h4 class="detail-heading">文字起こし・要点メモ</h4>
                ${
                  m.transcript
                    ? `<p class="detail-text">${escapeHtml(m.transcript)}</p>`
                    : `<p class="detail-empty">メモは未入力です。</p>`
                }
              </div>
              <div class="detail-section">
                <h4 class="detail-heading">決定事項（${m.decisions.length}件）</h4>
                ${decisionsHtml}
              </div>
              <div class="detail-section">
                <h4 class="detail-heading">次回アクション・宿題（ToDo：チェックで完了切替）</h4>
                ${todosHtml}
              </div>
            </div>

            <div class="record-footer">
              <div class="quick-status-wrap">
                <label class="sr-only" for="quickStatus-${escapeHtml(m.id)}">ステータス変更</label>
                <select
                  id="quickStatus-${escapeHtml(m.id)}"
                  class="quick-status-select"
                  data-quick-status="${escapeHtml(m.id)}"
                >
                  ${STATUS_LIST.map(
                    (st) =>
                      `<option value="${escapeHtml(st)}"${m.status === st ? " selected" : ""}>${escapeHtml(st)}</option>`,
                  ).join("")}
                </select>
                <button
                  type="button"
                  class="btn btn-sm"
                  data-action="toggle-detail"
                  data-id="${escapeHtml(m.id)}"
                  aria-expanded="${isExpanded ? "true" : "false"}"
                >
                  ${isExpanded ? "詳細を閉じる" : "詳細・ToDoを開く"}
                </button>
              </div>
              <div class="btn-row">
                <button
                  type="button"
                  class="btn btn-secondary btn-sm"
                  data-action="copy-md"
                  data-id="${escapeHtml(m.id)}"
                >
                  Markdownコピー
                </button>
                <button
                  type="button"
                  class="btn btn-sm"
                  data-action="edit"
                  data-id="${escapeHtml(m.id)}"
                >
                  編集
                </button>
                <button
                  type="button"
                  class="btn btn-danger btn-sm"
                  data-action="delete"
                  data-id="${escapeHtml(m.id)}"
                >
                  削除
                </button>
              </div>
            </div>
          </article>
        `
      })
      .join("")
  }

  /* ---------- Markdown Copy ---------- */

  function buildMinuteMarkdown(m) {
    const lines = [
      `# ${m.title}`,
      "",
      `- **開催日**: ${m.date}`,
      `- **会議種別**: ${m.category}`,
      `- **ステータス**: ${m.status}`,
      `- **参加者**: ${m.participants || "未設定"}`,
      "",
      "## 文字起こし・要点メモ",
      m.transcript || "（未入力）",
      "",
      "## 決定事項",
      ...(m.decisions.length > 0 ? m.decisions.map((d) => `- ${d}`) : ["- なし"]),
      "",
      "## 次回アクション・宿題（ToDo）",
      ...(m.todos.length > 0
        ? m.todos.map((t) => `- [${t.done ? "x" : " "}] ${t.text}`)
        : ["- なし"]),
    ]
    return lines.join("\n")
  }

  async function copyMinuteAsMarkdown(id) {
    const target = state.minutes.find((m) => m.id === id)
    if (!target) return
    const md = buildMinuteMarkdown(target)

    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(md)
      } else {
        const ta = document.createElement("textarea")
        ta.value = md
        ta.setAttribute("readonly", "")
        ta.style.position = "fixed"
        ta.style.opacity = "0"
        document.body.appendChild(ta)
        ta.select()
        document.execCommand("copy")
        document.body.removeChild(ta)
      }
      showToast(`「${target.title}」をMarkdown形式でコピーしました`)
    } catch {
      showToast("クリップボードへのコピーに失敗しました")
    }
  }

  /* ---------- Rendering: Form helpers & CRUD ---------- */

  function renderFormHelpers() {
    const tplSelect = document.getElementById("templateApplySelect")
    const prevTpl = tplSelect.value
    tplSelect.innerHTML =
      `<option value="">テンプレートを選択...</option>` +
      state.templates
        .map((t) => `<option value="${escapeHtml(t.id)}">${escapeHtml(t.name)}</option>`)
        .join("")
    if (prevTpl && state.templates.some((t) => t.id === prevTpl)) {
      tplSelect.value = prevTpl
    }

    const picker = document.getElementById("participantPicker")
    if (state.participants.length === 0) {
      picker.innerHTML = `<span class="picker-empty">参加者マスタは0件です（「テンプレート・参加者マスタ」タブから登録できます）</span>`
      return
    }

    picker.innerHTML = state.participants
      .map(
        (p) =>
          `<button type="button" class="picker-chip" data-add-participant="${escapeHtml(p.name)}">＋ ${escapeHtml(p.name)}（${escapeHtml(p.role)}）</button>`,
      )
      .join("")
  }

  function resetMinuteForm() {
    editingMinuteId = null
    document.getElementById("minuteId").value = ""
    document.getElementById("minuteForm").reset()
    document.getElementById("inputDate").value = getTodayYMD()
    document.getElementById("inputStatus").value = "下書き"
    document.getElementById("formHeading").textContent = "新規議事録の作成"
    document.getElementById("submitMinuteBtn").textContent = "議事録を保存する"
    document.getElementById("editBanner").classList.add("hidden")
  }

  function startEditMinute(id) {
    const target = state.minutes.find((m) => m.id === id)
    if (!target) return

    editingMinuteId = target.id
    renderFilterOptions()
    document.getElementById("minuteId").value = target.id
    document.getElementById("inputTitle").value = target.title
    document.getElementById("inputDate").value = target.date
    document.getElementById("inputCategory").value = target.category
    document.getElementById("inputStatus").value = target.status
    document.getElementById("inputParticipants").value = target.participants
    document.getElementById("inputTranscript").value = target.transcript
    document.getElementById("inputDecisions").value = target.decisions.join("\n")
    document.getElementById("inputTodos").value = formatTodosForTextarea(target.todos)

    document.getElementById("formHeading").textContent = `議事録の編集（${target.id}）`
    document.getElementById("submitMinuteBtn").textContent = "変更を保存する"
    document.getElementById("editBannerText").textContent = `「${target.title}」を編集中です`
    document.getElementById("editBanner").classList.remove("hidden")

    switchTab("form")
    window.scrollTo({ top: 0, behavior: "smooth" })
  }

  async function handleMinuteSubmit(event) {
    event.preventDefault()
    const title = document.getElementById("inputTitle").value.trim()
    const date = document.getElementById("inputDate").value.trim()
    const category = document.getElementById("inputCategory").value.trim()
    const status = document.getElementById("inputStatus").value.trim()
    const participants = document.getElementById("inputParticipants").value.trim()
    const transcript = document.getElementById("inputTranscript").value.trim()
    const decisions = splitLines(document.getElementById("inputDecisions").value)
    const todos = parseTodosFromTextarea(document.getElementById("inputTodos").value)

    if (!title) {
      showToast("会議タイトルを入力してください")
      document.getElementById("inputTitle").focus()
      return
    }
    if (!date) {
      showToast("開催日を選択してください")
      document.getElementById("inputDate").focus()
      return
    }

    const nowIso = new Date().toISOString()

    if (editingMinuteId) {
      const idx = state.minutes.findIndex((m) => m.id === editingMinuteId)
      if (idx !== -1) {
        state.minutes[idx] = {
          ...state.minutes[idx],
          title,
          date,
          category: category || "定例",
          status: STATUS_LIST.includes(status) ? status : "下書き",
          participants,
          transcript,
          decisions,
          todos,
          updatedAt: nowIso,
        }
        expandedIds.add(editingMinuteId)
        showToast(`議事録「${title}」を更新しました`)
      }
    } else {
      const newId = generateId("MTG")
      state.minutes.unshift({
        id: newId,
        title,
        date,
        category: category || "定例",
        status: STATUS_LIST.includes(status) ? status : "下書き",
        participants,
        transcript,
        decisions,
        todos,
        updatedAt: nowIso,
      })
      expandedIds.add(newId)
      showToast(`議事録「${title}」を登録しました`)
    }

    resetMinuteForm()
    await persistState(true)
    renderAll()
    switchTab("list")
  }

  async function deleteMinute(id) {
    const target = state.minutes.find((m) => m.id === id)
    if (!target) return
    if (!confirm(`議事録「${target.title}」を削除しますか？\nこの操作は取り消せません。`)) {
      return
    }

    state.minutes = state.minutes.filter((m) => m.id !== id)
    expandedIds.delete(id)
    if (editingMinuteId === id) {
      resetMinuteForm()
    }

    await persistState(true)
    renderAll()
    showToast(`議事録「${target.title}」を削除しました`)
  }

  /* ---------- Rendering & CRUD: Master (Templates & Participants) ---------- */

  function renderMasterLists() {
    const tplListEl = document.getElementById("templateList")
    if (state.templates.length === 0) {
      tplListEl.innerHTML = `<div class="empty-state empty-state-compact">会議種別テンプレートは0件です。下のフォームから追加できます。</div>`
    } else {
      tplListEl.innerHTML = state.templates
        .map(
          (t) => `
          <div class="master-item">
            <div class="master-info">
              <div class="master-name">${escapeHtml(t.name)}</div>
              <div class="master-desc">${escapeHtml(t.prompt)}</div>
            </div>
            <div class="btn-row">
              <button type="button" class="btn btn-sm" data-tpl-action="edit" data-id="${escapeHtml(t.id)}">
                編集
              </button>
              <button type="button" class="btn btn-danger btn-sm" data-tpl-action="delete" data-id="${escapeHtml(t.id)}">
                削除
              </button>
            </div>
          </div>
        `,
        )
        .join("")
    }

    const prtListEl = document.getElementById("participantList")
    if (state.participants.length === 0) {
      prtListEl.innerHTML = `<div class="empty-state empty-state-compact">参加者マスタは0件です。下のフォームから追加できます。</div>`
    } else {
      prtListEl.innerHTML = state.participants
        .map(
          (p) => `
          <div class="master-item">
            <div class="master-info">
              <div class="master-name">${escapeHtml(p.name)}</div>
              <div class="master-desc">${escapeHtml(p.role)}</div>
            </div>
            <div class="btn-row">
              <button type="button" class="btn btn-sm" data-prt-action="edit" data-id="${escapeHtml(p.id)}">
                編集
              </button>
              <button type="button" class="btn btn-danger btn-sm" data-prt-action="delete" data-id="${escapeHtml(p.id)}">
                削除
              </button>
            </div>
          </div>
        `,
        )
        .join("")
    }
  }

  function resetTemplateForm() {
    editingTemplateId = null
    document.getElementById("templateId").value = ""
    document.getElementById("templateForm").reset()
    document.getElementById("templateEditBanner").classList.add("hidden")
    document.getElementById("submitTemplateBtn").textContent = "テンプレートを追加"
  }

  function startEditTemplate(id) {
    const target = state.templates.find((t) => t.id === id)
    if (!target) return
    editingTemplateId = target.id
    document.getElementById("templateId").value = target.id
    document.getElementById("templateName").value = target.name
    document.getElementById("templatePrompt").value = target.prompt
    document.getElementById("templateEditBannerText").textContent = `「${target.name}」を編集中`
    document.getElementById("templateEditBanner").classList.remove("hidden")
    document.getElementById("submitTemplateBtn").textContent = "テンプレートを更新"
    document.getElementById("templateName").focus()
  }

  async function handleTemplateSubmit(event) {
    event.preventDefault()
    const name = document.getElementById("templateName").value.trim()
    const prompt = document.getElementById("templatePrompt").value.trim()
    if (!name || !prompt) {
      showToast("種別名と定型アジェンダ・プロンプトひな形を入力してください")
      return
    }

    if (editingTemplateId) {
      const idx = state.templates.findIndex((t) => t.id === editingTemplateId)
      if (idx !== -1) {
        state.templates[idx] = { ...state.templates[idx], name, prompt }
        showToast(`テンプレート「${name}」を更新しました`)
      }
    } else {
      state.templates.push({ id: generateId("TPL"), name, prompt })
      showToast(`テンプレート「${name}」を追加しました`)
    }

    resetTemplateForm()
    await persistState(true)
    renderAll()
  }

  async function deleteTemplate(id) {
    const target = state.templates.find((t) => t.id === id)
    if (!target) return
    if (!confirm(`テンプレート「${target.name}」を削除しますか？`)) {
      return
    }
    state.templates = state.templates.filter((t) => t.id !== id)
    if (editingTemplateId === id) {
      resetTemplateForm()
    }
    await persistState(true)
    renderAll()
    showToast(`テンプレート「${target.name}」を削除しました`)
  }

  function resetParticipantForm() {
    editingParticipantId = null
    document.getElementById("participantId").value = ""
    document.getElementById("participantForm").reset()
    document.getElementById("participantEditBanner").classList.add("hidden")
    document.getElementById("submitParticipantBtn").textContent = "参加者を追加"
  }

  function startEditParticipant(id) {
    const target = state.participants.find((p) => p.id === id)
    if (!target) return
    editingParticipantId = target.id
    document.getElementById("participantId").value = target.id
    document.getElementById("participantName").value = target.name
    document.getElementById("participantRole").value = target.role
    document.getElementById("participantEditBannerText").textContent = `「${target.name}」を編集中`
    document.getElementById("participantEditBanner").classList.remove("hidden")
    document.getElementById("submitParticipantBtn").textContent = "参加者を更新"
    document.getElementById("participantName").focus()
  }

  async function handleParticipantSubmit(event) {
    event.preventDefault()
    const name = document.getElementById("participantName").value.trim()
    const role = document.getElementById("participantRole").value.trim()
    if (!name || !role) {
      showToast("氏名と役職・部署を入力してください")
      return
    }

    if (editingParticipantId) {
      const idx = state.participants.findIndex((p) => p.id === editingParticipantId)
      if (idx !== -1) {
        state.participants[idx] = { ...state.participants[idx], name, role }
        showToast(`参加者「${name}」を更新しました`)
      }
    } else {
      state.participants.push({ id: generateId("PRT"), name, role })
      showToast(`参加者「${name}」を追加しました`)
    }

    resetParticipantForm()
    await persistState(true)
    renderAll()
  }

  async function deleteParticipant(id) {
    const target = state.participants.find((p) => p.id === id)
    if (!target) return
    if (!confirm(`参加者「${target.name}」をマスタから削除しますか？`)) {
      return
    }
    state.participants = state.participants.filter((p) => p.id !== id)
    if (editingParticipantId === id) {
      resetParticipantForm()
    }
    await persistState(true)
    renderAll()
    showToast(`参加者「${target.name}」を削除しました`)
  }

  function resetAllEditStates() {
    resetMinuteForm()
    resetTemplateForm()
    resetParticipantForm()
  }

  /* ---------- CSV / JSON Export, Import, Seed, Reset ---------- */

  function csvCell(val) {
    const s = String(val ?? "")
    if (/[",\r\n]/.test(s)) {
      return `"${s.replace(/"/g, '""')}"`
    }
    return s
  }

  function downloadBlob(blob, filename) {
    const url = URL.createObjectURL(blob)
    const a = document.createElement("a")
    a.href = url
    a.download = filename
    document.body.appendChild(a)
    a.click()
    document.body.removeChild(a)
    setTimeout(() => URL.revokeObjectURL(url), 1000)
  }

  function exportCsv() {
    const headers = [
      "ID",
      "会議タイトル",
      "開催日",
      "会議種別",
      "ステータス",
      "参加者",
      "決定事項",
      "次回アクション・宿題",
      "未完了ToDo件数",
      "文字起こし・要点メモ",
      "更新日時",
    ]

    const rows = state.minutes.map((m) => [
      m.id,
      m.title,
      m.date,
      m.category,
      m.status,
      m.participants,
      m.decisions.join(" / "),
      m.todos.map((t) => `${t.done ? "[完了]" : "[未完了]"} ${t.text}`).join(" / "),
      countOpenTodos(m),
      m.transcript,
      m.updatedAt || "",
    ])

    const csvString =
      "\uFEFF" + [headers, ...rows].map((row) => row.map(csvCell).join(",")).join("\r\n")

    const blob = new Blob([csvString], { type: "text/csv;charset=utf-8;" })
    downloadBlob(blob, `meeting-minutes-${getTodayYMD()}.csv`)
    showToast(`UTF-8 BOM付きCSV（${state.minutes.length}件）をダウンロードしました`)
  }

  function exportJson() {
    const payload = {
      app: "notta-daitai",
      version: 1,
      exportedAt: new Date().toISOString(),
      ...state,
    }
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: "application/json;charset=utf-8;",
    })
    downloadBlob(blob, `notta-daitai-backup-${getTodayYMD()}.json`)
    showToast("JSONバックアップをダウンロードしました")
  }

  async function importJsonFile(file) {
    if (!file) return
    try {
      const text = await file.text()
      const parsed = normalizeState(JSON.parse(text))
      if (!parsed) {
        showToast("JSON形式が正しくありません（minutes配列が必要です）")
        return
      }
      if (
        !confirm(
          `選択したJSONファイル（議事録 ${parsed.minutes.length}件・テンプレート ${parsed.templates.length}件・参加者 ${parsed.participants.length}名）で現在のデータを上書き復元しますか？`,
        )
      ) {
        return
      }

      state = parsed
      expandedIds = new Set(state.minutes[0] ? [state.minutes[0].id] : [])
      resetAllEditStates()
      resetFilters()
      await persistState(true)
      renderAll()
      showToast("JSONバックアップからデータを復元しました")
    } catch {
      showToast("JSONファイルの読み込みに失敗しました")
    }
  }

  async function reseedSampleData() {
    if (
      !confirm(
        "現在のデータを上書きし、体験用サンプルデータ（議事録6件・テンプレート3件・参加者4名）を再投入しますか？",
      )
    ) {
      return
    }
    state = createSeedData()
    expandedIds = new Set(state.minutes[0] ? [state.minutes[0].id] : [])
    resetAllEditStates()
    resetFilters()
    await persistState(true)
    renderAll()
    showToast("サンプルデータを再投入しました")
  }

  async function resetAllData() {
    if (
      !confirm(
        "議事録・テンプレート・参加者マスタのすべてを0件に初期化します。\n本当に実行しますか？",
      )
    ) {
      return
    }
    state = { minutes: [], templates: [], participants: [] }
    expandedIds.clear()
    resetAllEditStates()
    resetFilters()
    await persistState(true)
    renderAll()
    showToast("全データを0件に初期化しました")
  }

  function resetFilters() {
    filters = {
      search: "",
      category: "",
      status: "",
      todo: "",
      sort: "date_desc",
    }
    document.getElementById("searchInput").value = ""
    document.getElementById("filterCategory").value = ""
    document.getElementById("filterStatus").value = ""
    document.getElementById("filterTodo").value = ""
    document.getElementById("sortSelect").value = "date_desc"
  }

  /* ---------- Full Render ---------- */

  function renderAll() {
    renderKPIs()
    renderFilterOptions()
    renderStatusChips()
    renderRecordList()
    renderFormHelpers()
    renderMasterLists()
  }

  /* ---------- Event Wiring ---------- */

  function bindEvents() {
    // Tabs
    document.querySelectorAll(".tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => switchTab(btn.dataset.tab))
    })

    // Header new button
    document.getElementById("headerNewBtn").addEventListener("click", () => {
      resetMinuteForm()
      switchTab("form")
      document.getElementById("inputTitle").focus()
    })

    // Storage bar buttons
    document.getElementById("barConnectBtn").addEventListener("click", connectFolder)
    document.getElementById("barReconnectBtn").addEventListener("click", reconnectFolder)

    // Filter controls
    document.getElementById("searchInput").addEventListener("input", (e) => {
      filters.search = e.target.value
      renderRecordList()
    })
    document.getElementById("filterCategory").addEventListener("change", (e) => {
      filters.category = e.target.value
      renderRecordList()
    })
    document.getElementById("filterStatus").addEventListener("change", (e) => {
      filters.status = e.target.value
      renderStatusChips()
      renderRecordList()
    })
    document.getElementById("filterTodo").addEventListener("change", (e) => {
      filters.todo = e.target.value
      renderRecordList()
    })
    document.getElementById("sortSelect").addEventListener("change", (e) => {
      filters.sort = e.target.value
      renderRecordList()
    })
    document.getElementById("resetFiltersBtn").addEventListener("click", () => {
      resetFilters()
      renderStatusChips()
      renderRecordList()
    })

    // Status quick chips
    document.getElementById("statusChips").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-status-chip]")
      if (!btn) return
      filters.status = btn.dataset.statusChip
      document.getElementById("filterStatus").value = filters.status
      renderStatusChips()
      renderRecordList()
    })

    // Expand / Collapse all
    document.getElementById("expandAllBtn").addEventListener("click", () => {
      getFilteredMinutes().forEach((m) => expandedIds.add(m.id))
      renderRecordList()
    })
    document.getElementById("collapseAllBtn").addEventListener("click", () => {
      expandedIds.clear()
      renderRecordList()
    })

    // Record list delegated actions
    const recordListEl = document.getElementById("recordList")
    recordListEl.addEventListener("click", (e) => {
      const emptyBtn = e.target.closest("[data-empty-action]")
      if (emptyBtn) {
        const act = emptyBtn.dataset.emptyAction
        if (act === "new") {
          resetMinuteForm()
          switchTab("form")
        } else if (act === "seed") {
          reseedSampleData()
        } else if (act === "clear-filters") {
          resetFilters()
          renderStatusChips()
          renderRecordList()
        }
        return
      }

      const btn = e.target.closest("[data-action]")
      if (!btn) return
      const action = btn.dataset.action
      const id = btn.dataset.id

      if (action === "toggle-detail") {
        if (expandedIds.has(id)) {
          expandedIds.delete(id)
        } else {
          expandedIds.add(id)
        }
        renderRecordList()
      } else if (action === "copy-md") {
        copyMinuteAsMarkdown(id)
      } else if (action === "edit") {
        startEditMinute(id)
      } else if (action === "delete") {
        deleteMinute(id)
      }
    })

    recordListEl.addEventListener("change", async (e) => {
      // Quick status change
      const statusSel = e.target.closest("[data-quick-status]")
      if (statusSel) {
        const id = statusSel.dataset.quickStatus
        const target = state.minutes.find((m) => m.id === id)
        if (!target) return
        target.status = statusSel.value
        target.updatedAt = new Date().toISOString()
        await persistState(true)
        renderKPIs()
        renderStatusChips()
        renderRecordList()
        showToast(`ステータスを「${target.status}」に変更しました`)
        return
      }

      // ToDo checkbox toggle
      const todoCheck = e.target.closest("[data-todo-toggle]")
      if (todoCheck) {
        const id = todoCheck.dataset.minuteId
        const idx = Number(todoCheck.dataset.todoIndex)
        const target = state.minutes.find((m) => m.id === id)
        if (!target || !target.todos[idx]) return
        target.todos[idx].done = todoCheck.checked
        target.updatedAt = new Date().toISOString()
        await persistState(true)
        renderKPIs()
        renderRecordList()
      }
    })

    // Minute form
    document.getElementById("minuteForm").addEventListener("submit", handleMinuteSubmit)
    document.getElementById("resetFormBtn").addEventListener("click", () => {
      resetMinuteForm()
      showToast("フォームの入力をクリアしました")
    })
    document.getElementById("cancelEditBtn").addEventListener("click", () => {
      resetMinuteForm()
      showToast("編集をキャンセルしました")
    })

    // Apply template in form
    document.getElementById("applyTemplateBtn").addEventListener("click", () => {
      const tplId = document.getElementById("templateApplySelect").value
      if (!tplId) {
        showToast("挿入するテンプレートを選択してください")
        return
      }
      const tpl = state.templates.find((t) => t.id === tplId)
      if (!tpl) return

      const ta = document.getElementById("inputTranscript")
      if (ta.value.trim()) {
        if (
          !confirm("文字起こし・要点メモに既に入力があります。末尾にテンプレートを追記しますか？")
        ) {
          return
        }
        ta.value = `${ta.value.trim()}\n\n${tpl.prompt}`
      } else {
        ta.value = tpl.prompt
      }

      const catSelect = document.getElementById("inputCategory")
      if (Array.from(catSelect.options).some((opt) => opt.value === tpl.name)) {
        catSelect.value = tpl.name
      }
      showToast(`テンプレート「${tpl.name}」を挿入しました`)
    })

    // Participant quick-add chips
    document.getElementById("participantPicker").addEventListener("click", (e) => {
      const chip = e.target.closest("[data-add-participant]")
      if (!chip) return
      const name = chip.dataset.addParticipant
      const input = document.getElementById("inputParticipants")
      const current = input.value
        .split(/[,、]/)
        .map((s) => s.trim())
        .filter(Boolean)
      if (current.includes(name)) {
        showToast(`「${name}」は既に追加されています`)
        return
      }
      current.push(name)
      input.value = current.join(", ")
    })

    // Master: Templates
    document.getElementById("templateForm").addEventListener("submit", handleTemplateSubmit)
    document.getElementById("resetTemplateBtn").addEventListener("click", resetTemplateForm)
    document.getElementById("cancelTemplateEditBtn").addEventListener("click", resetTemplateForm)
    document.getElementById("templateList").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-tpl-action]")
      if (!btn) return
      if (btn.dataset.tplAction === "edit") {
        startEditTemplate(btn.dataset.id)
      } else if (btn.dataset.tplAction === "delete") {
        deleteTemplate(btn.dataset.id)
      }
    })

    // Master: Participants
    document.getElementById("participantForm").addEventListener("submit", handleParticipantSubmit)
    document.getElementById("resetParticipantBtn").addEventListener("click", resetParticipantForm)
    document
      .getElementById("cancelParticipantEditBtn")
      .addEventListener("click", resetParticipantForm)
    document.getElementById("participantList").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-prt-action]")
      if (!btn) return
      if (btn.dataset.prtAction === "edit") {
        startEditParticipant(btn.dataset.id)
      } else if (btn.dataset.prtAction === "delete") {
        deleteParticipant(btn.dataset.id)
      }
    })

    // Data tab actions
    document.getElementById("dataConnectFolderBtn").addEventListener("click", connectFolder)
    document.getElementById("dataReconnectFolderBtn").addEventListener("click", reconnectFolder)
    document
      .getElementById("dataSaveNowBtn")
      .addEventListener("click", () => writeStateToFolder(false))
    document.getElementById("dataDisconnectBtn").addEventListener("click", disconnectFolder)
    document.getElementById("exportCsvBtn").addEventListener("click", exportCsv)
    document.getElementById("exportJsonBtn").addEventListener("click", exportJson)
    document.getElementById("importJsonInput").addEventListener("change", async (e) => {
      const file = e.target.files && e.target.files[0]
      await importJsonFile(file)
      e.target.value = ""
    })
    document.getElementById("reseedSampleBtn").addEventListener("click", reseedSampleData)
    document.getElementById("resetAllDataBtn").addEventListener("click", resetAllData)

    // Voice transcription (Web Speech API) & audio recording (MediaRecorder API)
    initVoiceControls()
  }

  function initVoiceControls() {
    const speechBtn = document.getElementById("btnSpeechToggle")
    const recordBtn = document.getElementById("btnRecordToggle")
    const statusEl = document.getElementById("voiceStatus")
    const interimEl = document.getElementById("voiceInterim")
    const transcriptEl = document.getElementById("inputTranscript")
    if (!speechBtn || !recordBtn || !statusEl || !transcriptEl) return

    const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition
    let recognition = null
    let isListening = false

    if (!SpeechRecognition) {
      speechBtn.disabled = true
      speechBtn.title = "このブラウザはWeb Speech APIに非対応です（Chrome／Edge推奨）"
    } else {
      speechBtn.addEventListener("click", () => {
        if (isListening) {
          isListening = false
          if (recognition) recognition.stop()
          speechBtn.textContent = "🎙️ リアルタイム文字起こし開始"
          speechBtn.classList.remove("is-recording")
          statusEl.textContent = "文字起こしを停止しました"
          if (interimEl) {
            interimEl.textContent = ""
            interimEl.classList.add("hidden")
          }
          return
        }

        recognition = new SpeechRecognition()
        recognition.lang = "ja-JP"
        recognition.continuous = true
        recognition.interimResults = true

        recognition.onstart = () => {
          isListening = true
          speechBtn.textContent = "⏹️ 文字起こしを停止"
          speechBtn.classList.add("is-recording")
          statusEl.textContent = "認識中…マイクに向かって話すと下欄へ自動追記されます"
        }

        recognition.onresult = (event) => {
          let finalChunk = ""
          let interimChunk = ""
          for (let i = event.resultIndex; i < event.results.length; i += 1) {
            const text = event.results[i][0].transcript
            if (event.results[i].isFinal) {
              finalChunk += text
            } else {
              interimChunk += text
            }
          }
          if (finalChunk) {
            const now = new Date()
            const hh = String(now.getHours()).padStart(2, "0")
            const mm = String(now.getMinutes()).padStart(2, "0")
            const prefix = transcriptEl.value.trim() ? "\n" : ""
            transcriptEl.value += `${prefix}[${hh}:${mm}] ${finalChunk.trim()}`
            transcriptEl.scrollTop = transcriptEl.scrollHeight
          }
          if (interimEl) {
            if (interimChunk) {
              interimEl.textContent = `認識中：${interimChunk}`
              interimEl.classList.remove("hidden")
            } else {
              interimEl.textContent = ""
              interimEl.classList.add("hidden")
            }
          }
        }

        recognition.onerror = (event) => {
          statusEl.textContent = `音声認識エラー（${event.error}）：マイク権限をご確認ください`
        }

        recognition.onend = () => {
          if (isListening) {
            try {
              recognition.start()
            } catch (_) {
              isListening = false
              speechBtn.textContent = "🎙️ リアルタイム文字起こし開始"
              speechBtn.classList.remove("is-recording")
            }
          }
        }

        try {
          recognition.start()
        } catch (err) {
          statusEl.textContent = "マイクを起動できませんでした。ブラウザの権限をご確認ください。"
        }
      })
    }

    let mediaRecorder = null
    let audioChunks = []
    let activeStream = null
    let isRecordingAudio = false

    recordBtn.addEventListener("click", async () => {
      if (isRecordingAudio && mediaRecorder) {
        mediaRecorder.stop()
        return
      }
      if (
        !navigator.mediaDevices ||
        !navigator.mediaDevices.getUserMedia ||
        !window.MediaRecorder
      ) {
        showToast("このブラウザは音声録音（MediaRecorder）に非対応です")
        return
      }
      try {
        activeStream = await navigator.mediaDevices.getUserMedia({ audio: true })
        audioChunks = []
        const mimeType = MediaRecorder.isTypeSupported("audio/webm") ? "audio/webm" : ""
        mediaRecorder = mimeType
          ? new MediaRecorder(activeStream, { mimeType })
          : new MediaRecorder(activeStream)

        mediaRecorder.ondataavailable = (e) => {
          if (e.data && e.data.size > 0) audioChunks.push(e.data)
        }

        mediaRecorder.onstop = () => {
          isRecordingAudio = false
          recordBtn.textContent = "⏺️ 音声を録音して保存"
          recordBtn.classList.remove("is-recording")
          if (activeStream) {
            activeStream.getTracks().forEach((t) => t.stop())
            activeStream = null
          }
          if (audioChunks.length > 0) {
            const blob = new Blob(audioChunks, { type: mimeType || "audio/webm" })
            const url = URL.createObjectURL(blob)
            const a = document.createElement("a")
            const stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-")
            a.href = url
            a.download = `meeting-audio-${stamp}.webm`
            a.click()
            setTimeout(() => URL.revokeObjectURL(url), 3000)
            statusEl.textContent = "録音ファイルを保存しました（配布GASフォルダへ投入可能）"
            showToast("録音ファイル（.webm）をダウンロードしました")
          }
        }

        mediaRecorder.start()
        isRecordingAudio = true
        recordBtn.textContent = "⏹️ 録音を終了して保存"
        recordBtn.classList.add("is-recording")
        statusEl.textContent = "録音中…停止すると音声ファイル（.webm）をPCへ保存します"
      } catch (err) {
        statusEl.textContent = "マイクへのアクセスが拒否されました。ブラウザ設定をご確認ください。"
      }
    })
  }

  /* ---------- Init ---------- */

  function init() {
    loadInitialState()
    if (state.minutes.length > 0) {
      expandedIds.add(state.minutes[0].id)
    }
    resetMinuteForm()
    bindEvents()
    renderAll()
    initFsHandleCheck()
  }

  document.addEventListener("DOMContentLoaded", init)
})()
