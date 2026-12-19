import { useEffect, useRef, useState } from 'react'

const fmtSize = (b) => (b >= 1048576 ? `${(b / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(b / 1024))} KB`)
const fmtTime = (t, lang) =>
  new Date(t * 1000).toLocaleString(lang === 'ko' ? 'ko-KR' : 'en-US', { dateStyle: 'short', timeStyle: 'short' })

// ── 화면 문구 (EN / KO) ─────────────────────────────────────────────────
const T = {
  en: {
    title: 'Financial Data Excel Builder',
    subtitle: 'Enter a company and period to build an Excel file from DART disclosures.',
    tabBuild: 'EXCEL BUILDER', tabSettings: 'FOLDER SETTINGS',
    options: 'OUTPUT OPTIONS', unit: 'UNIT', detail: 'DETAIL LEVEL', price: 'STOCK PRICE (KRX)',
    include: 'Include', exclude: 'Exclude',
    overview: 'OVERVIEW',
    overviewText:
      'Collects consolidated financial statements, notes and business disclosures from DART for the selected period, ' +
      'and builds a formatted Excel workbook: annual and quarterly results, detailed breakdowns (operating costs by nature, SG&A, ' +
      'working capital), financial ratios (per-share, valuation, profitability, growth, stability), stock price data, charts, ' +
      'and a check sheet that flags any difference from the disclosed totals. Every value is the disclosed figure; ' +
      'everything else is an Excel formula.',
    core: 'Core', full: 'Full',
    coreHint: 'Key items + others in one line', fullHint: 'Every detailed account',
    inputs: 'COMPANY', period: 'PERIOD',
    company: 'Company code',
    companyTip: 'Enter a 6-digit stock code (e.g., 005930) or the company name (e.g., 삼성전자). Listed companies only. If a name matches several companies, you will be asked to use the stock code instead.',
    start: 'Start',
    startTip: 'First period in the workbook. A year (2023) starts from that whole year — its annual column and Q1. A quarter (2023Q1, 20231Q) starts from that quarter. A date (20230101) starts from the quarter containing it. Leave empty for the last 5 years (quarters: last 3 years).',
    end: 'End',
    endTip: 'Last period in the workbook. A year (2025) runs through Q4 of that year. A quarter (2025Q4) ends at that quarter. A date (20251231) ends at the last quarter finished by that date. Periods not yet disclosed are skipped automatically. Leave empty for the latest disclosure.',
    build: 'Build Excel', building: 'Building…', clear: 'Clear',
    result: 'BUILD STATUS', idleHint: 'Results appear here.',
    running: 'COLLECTING & BUILDING', runningHint: 'A company fetched for the first time can take tens of minutes.',
    done: 'COMPLETED', blocked: 'PAUSED — DART BLOCKED',
    blockedHint: 'Downloaded data is cached. Build again later with the same inputs to resume.',
    error: 'FAILED', download: 'Download', elapsed: 'Elapsed', log: 'Run log', lines: 'lines',
    history: 'EXCEL OUTPUT', noFiles: 'No Excel files have been built yet.',
    keys: { dart: 'DART key', krx: 'KRX login', pkg: 'Package', missing: 'missing', noPrice: 'missing (no prices)' },
    offline: 'Cannot reach the Python server — run it with npm run dev.',
    envDir: 'API KEY FOLDER',
    envDirHint: 'Folder that contains API.env.local (DART_API_KEY, and KRX_ID / KRX_PW for prices). The server reads the keys from this file as soon as you save; they are never sent to the browser.',
    moduleDir: 'MODULE FOLDER',
    moduleDirHint: 'The folder that contains dart_excel_pipeline.py (e.g., ...\\DART 데이터 불러오기\\model_package). dart_utils.py can be in the same folder or its parent. If you change it after building a file, restart the server (Ctrl+C, then run it again).',
    noPipeline: 'dart_excel_pipeline.py not found',
    noUtils: 'dart_utils.py not found — put it in this folder or its parent',
    outDir: 'EXCEL OUTPUT FOLDER',
    outDirHint: 'Where built Excel files and the download cache (.dart_cache) are saved. Leave empty to use the output folder next to the module folder (its parent\\output). Files in this folder appear in the Excel output list.',
    browse: 'Browse', save: 'Save Settings', saved: 'Saved',
    restart: 'Saved — the data folder changed, so restart the server (Ctrl+C, then npm run dev).',
    picking: 'A folder dialog has opened — check the taskbar if you cannot see it.',
    notFound: 'Not found',
    usingDefault: 'Not saved yet — using the default folder',
    settingsNote: 'Settings are stored in settings.json and kept for the next run. API keys are read only by the server and never sent to the browser.',
    tips: {
      unit: (u, ex) => `Shows every money amount in the workbook — revenue, profit, assets, liabilities, cash flows, SG&A and cost breakdowns — in ${u}. Example: revenue of KRW 1,234,567,890,000 appears as ${ex}. Per-share values and stock prices stay in won, and share counts stay in shares. The annual sheet also keeps its side table in 100-million-won (억원) units either way.`,
      core: 'Key items (cash, receivables, inventories, PP&E, borrowings, CAPEX, dividends…) get their own rows; everything else is one "Other" line computed as disclosed total − key items, with representative breakdown rows and a check row underneath. Totals always match the disclosure.\n\nCompared with Full: fewer rows, and unusual account names at a company only affect the "Other" line. Recommended.',
      full: 'Expands every "Other" line into individual account rows, including note-table items such as other receivables and accrued income.\n\nCompared with Core: more detail and more rows, but "Other" is the sum of the matched accounts, so a company with unusual account names can show differences on the check sheet. Cost breakdowns and ratios are the same in both modes.',
      include: 'Fetches prices from KRX and adds: the "Stock Price" sheet (period-end close, market cap, index, KRX PER/PBR/EPS/BPS/DPS), the daily price sheet, the price line on the Charts tab, and the valuation rows in Financial Ratios (PER, PBR, PCFR, PSR, dividend yield, EV/EBITDA). Needs KRX_ID / KRX_PW and takes a little longer.',
      exclude: 'Does not connect to KRX. Leaves out the stock price sheets, the price chart and the valuation rows (PER, PBR, EV/EBITDA…). Financial statements, per-share figures (EPS, BPS, DPS), profitability, growth and stability ratios are unchanged. Share counts use DART disclosures only, so quarters a company did not disclose stay blank.',
    },
  },
  ko: {
    title: 'Financial Data Excel Builder',
    subtitle: '기업과 기간을 입력하면 DART 공시로 실적 엑셀을 만들어 드립니다.',
    tabBuild: '엑셀 만들기', tabSettings: '폴더 설정',
    options: '출력 옵션', unit: '단위', detail: '세부항목 수준', price: '주가 (KRX)',
    include: '포함', exclude: '제외',
    overview: '개요',
    overviewText:
      '선택한 기간의 연결 재무제표·주석·사업보고서 내용을 DART에서 받아 정해진 양식의 엑셀로 만듭니다. ' +
      '연간·분기 실적, 세부항목(영업비용 성격별·판관비·운전자본), 재무비율(주당지표·밸류에이션·수익성·성장성·안정성), ' +
      '주가, 차트, 그리고 공시 합계와 다른 곳을 표시하는 검증 시트가 들어갑니다. 값은 모두 공시 숫자 그대로이고, 나머지는 엑셀 수식입니다.',
    core: 'Core', full: 'Full',
    coreHint: '주요 항목 + 기타 한 줄', fullHint: '세부 계정 전부',
    inputs: '기업', period: '기간',
    company: '기업 코드',
    companyTip: '종목코드 6자리(예: 005930) 또는 회사명(예: 삼성전자)을 넣습니다. 상장사만 됩니다. 회사명이 여러 회사와 겹치면 종목코드로 넣으라는 안내가 뜹니다.',
    start: '시작',
    startTip: '엑셀에 넣을 첫 기간입니다. 연도(2023)면 그해 전체(연간 열과 1분기부터), 분기(2023Q1·20231Q)면 그 분기부터, 날짜(20230101)면 그 날짜가 속한 분기부터입니다. 비우면 최근 5년(분기는 최근 3년)입니다.',
    end: '종료',
    endTip: '엑셀에 넣을 마지막 기간입니다. 연도(2025)면 그해 4분기까지, 분기(2025Q4)면 그 분기까지, 날짜(20251231)면 그 날짜까지 끝난 분기까지입니다. 아직 공시되지 않은 기간은 자동으로 빠집니다. 비우면 최신 공시까지입니다.',
    build: '엑셀 만들기', building: '만드는 중…', clear: '지우기',
    result: '진행 상황', idleHint: '결과가 여기에 표시됩니다.',
    running: '수집 · 작성 중', runningHint: '처음 받는 회사는 수십 분 걸릴 수 있습니다.',
    done: '완료', blocked: '멈춤 — DART 차단',
    blockedHint: '받은 데이터는 캐시에 저장됐습니다. 나중에 같은 값으로 다시 만들면 이어서 진행합니다.',
    error: '실패', download: '내려받기', elapsed: '경과', log: '실행 로그', lines: '줄',
    history: '만든 엑셀', noFiles: '아직 만든 엑셀이 없습니다.',
    keys: { dart: 'DART 키', krx: 'KRX 로그인', pkg: '패키지', missing: '없음', noPrice: '없음 (주가 생략)' },
    offline: '파이썬 서버에 연결할 수 없습니다 — npm run dev로 실행했는지 확인하세요.',
    envDir: 'API 키 폴더',
    envDirHint: 'API.env.local(DART_API_KEY, 주가용 KRX_ID·KRX_PW)이 있는 폴더입니다. 설정을 저장하면 서버가 바로 이 파일에서 키를 읽고, 키는 브라우저로 보내지 않습니다.',
    moduleDir: '모듈 폴더',
    moduleDirHint: 'dart_excel_pipeline.py가 들어 있는 폴더입니다(예: ...\\DART 데이터 불러오기\\model_package). dart_utils.py는 같은 폴더나 그 상위 폴더에 있으면 됩니다. 엑셀을 한 번 만든 뒤 바꾸면 서버를 다시 시작해야 합니다(Ctrl+C 후 다시 실행).',
    noPipeline: 'dart_excel_pipeline.py 없음',
    noUtils: 'dart_utils.py를 찾지 못함 — 이 폴더나 그 상위 폴더에 두세요',
    outDir: '엑셀 저장 폴더',
    outDirHint: '만든 엑셀과 다운로드 캐시(.dart_cache)가 저장되는 폴더입니다. 비우면 모듈 폴더의 상위 폴더\\output을 씁니다. 이 폴더의 엑셀이 \'만든 엑셀\' 목록에 나옵니다.',
    browse: '찾아보기', save: '설정 저장', saved: '저장됨',
    restart: '저장됨 — 데이터 폴더가 바뀌어 서버를 다시 시작해야 합니다 (Ctrl+C 후 npm run dev).',
    picking: '폴더 선택 창이 열렸습니다 — 안 보이면 작업 표시줄을 확인하세요.',
    notFound: '없음',
    usingDefault: '저장된 설정 없음 — 기본 폴더 사용 중',
    settingsNote: '설정은 settings.json에 저장되어 다음 실행 때도 유지됩니다. API 키는 서버만 읽고 브라우저로 보내지 않습니다.',
    tips: {
      unit: (u, ex) => `엑셀의 모든 금액(매출·이익·자산·부채·현금흐름·판관비·원가 세부 등)을 ${u} 단위로 표시합니다. 예: 매출 1,234,567,890,000원 → ${ex}. 주가·주당지표(원)와 주식수(주)는 단위와 상관없이 그대로이고, 연간 실적 표 오른쪽의 억원 환산표도 함께 들어갑니다.`,
      core: '주요 항목(현금·매출채권·재고·유형자산·차입금·CAPEX·배당 등)은 따로 두고, 나머지는 "기타 = 공시 합계 − 주요 항목" 한 줄(수식)로 묶습니다. 기타 아래에 대표 내역과 정합 검증 행이 붙고, 합계는 항상 공시와 일치합니다.\n\nFull과 차이: 행이 적고, 회사마다 다른 낯선 계정명의 영향이 기타 한 줄 안에만 머뭅니다. (권장)',
      full: '기타유동자산·기타투자활동 같은 "기타"를 세부 계정 행으로 모두 펼칩니다(주석 표의 미수금·미수수익 등 포함).\n\nCore와 차이: 더 자세하지만 행이 많고, 기타가 찾아낸 계정들의 합이라 계정명이 낯선 회사는 검증 시트에 차이가 날 수 있습니다. 영업비용·판관비 세부와 재무비율은 두 모드가 같습니다.',
      include: 'KRX에서 주가를 받아 추가합니다: 주가 시트(연말·분기말 종가, 시가총액, 지수, KRX PER·PBR·EPS·BPS·DPS), 주가(일별) 시트, 차트 탭의 주가 그래프, 비율 분석의 주가배수(PER·PBR·PCFR·PSR·배당수익률·EV/EBITDA). KRX 로그인(KRX_ID/KRX_PW)이 필요하고 시간이 조금 더 걸립니다.',
      exclude: 'KRX에 접속하지 않습니다. 주가·주가(일별) 시트, 주가 차트, 비율 분석의 주가배수 행(PER·PBR·EV/EBITDA 등)이 빠집니다. 재무제표, 주당지표(EPS·BPS·DPS), 수익성·성장성·안정성 비율은 그대로입니다. 주식수는 DART 공시값만 써서, 회사가 공시하지 않은 분기는 빈칸이 됩니다.',
    },
  },
}

const UNIT_EX = { '천원': ['thousand won (천원)', '1,234,567,890'], '백만원': ['million won (백만원)', '1,234,568'], '억원': ['100-million won (억원)', '12,346'], '원': ['won (원)', '1,234,567,890,000'] }   // 단위 설명용: 영어 이름, 1,234,567,890,000원의 표시값

const store = {
  get: (k, d) => { try { return localStorage.getItem(k) || d } catch { return d } },
  set: (k, v) => { try { localStorage.setItem(k, v) } catch { /* 저장 불가(사생활 보호 모드 등) — 무시 */ } },
}

async function api(path, opts) {
  const r = await fetch(path, opts)
  const body = await r.json().catch(() => ({}))
  if (!r.ok) throw new Error(body.detail || `HTTP ${r.status}`)
  return body
}

// 입력칸 ⓘ — 옵션 버튼과 같은 설명 팝업 (라벨 아래에 입력칸 너비로 표시)
function Info({ id, tip }) {
  return (
    <span className="infowrap">
      <button type="button" className="info" aria-describedby={`tip-${id}`} aria-label="?">i</button>
      <span className="tip" role="tooltip" id={`tip-${id}`}><TipBody text={tip} /></span>
    </span>
  )
}

// 설명 팝업 본문 — 빈 줄('\n\n')로 문단을 나누고, 둘째 문단부터 머리말('Full과 차이:' 등)은 굵게
function TipBody({ text }) {
  return text.split('\n\n').map((para, i) => {
    const m = i > 0 && para.match(/^([^:]{1,30}:)\s*(.*)$/s)
    return (
      <span key={i} className="tp">
        {m ? <><b>{m[1]}</b> {m[2]}</> : para}
      </span>
    )
  })
}

// 옵션 버튼 + 설명 팝업 (마우스를 올리거나 키보드·탭으로 선택하면 버튼 줄 아래에 표시)
function Opt({ id, on, disabled, onClick, tip, children }) {
  return (
    <span className="opt">
      <button type="button" disabled={disabled} className={on ? 'on' : ''} onClick={onClick} aria-describedby={`tip-${id}`}>
        {children}
      </button>
      <span className="tip" role="tooltip" id={`tip-${id}`}><TipBody text={tip} /></span>
    </span>
  )
}

export default function App() {
  const [lang, setLang] = useState(store.get('lang', 'ko'))
  const [tab, setTab] = useState('build')
  const [form, setForm] = useState({ company: '', start: '', end: '', unit: '천원', detail: 'core', use_price: true })
  const [status, setStatus] = useState(null)
  const [job, setJob] = useState(null)
  const [files, setFiles] = useState([])
  const [error, setError] = useState('')
  const [dirs, setDirs] = useState({ env_dir: '', module_dir: '', out_dir: '' })
  const [setMsg, setSetMsg] = useState('')
  const logRef = useRef(null)
  const t = T[lang]

  const changeLang = (l) => { setLang(l); store.set('lang', l) }
  const setField = (k) => (e) => setForm({ ...form, [k]: e.target.value })
  const loadFiles = () => api('/api/files').then(setFiles).catch(() => {})

  useEffect(() => {
    api('/api/status')
      .then((s) => {
        setStatus(s)
        setDirs({ env_dir: s.settings.env_dir, module_dir: s.settings.module_dir, out_dir: s.settings.out_dir || '' })
        if (!s.check.dart || !s.check.package) setTab('settings')         // 키·패키지를 못 찾으면 설정 탭부터
        if (s.running) setJob({ id: s.running, state: 'running', log: [] })   // 새로고침해도 진행 중 작업 이어서
      })
      .catch(() => setStatus({ offline: true }))
    loadFiles()
  }, [])

  useEffect(() => {                                 // 진행 중인 작업 상태를 1초마다 확인
    if (!job || job.state !== 'running') return
    const id = setInterval(async () => {
      try {
        const j = await api(`/api/jobs/${job.id}`)
        setJob(j)
        if (j.state !== 'running') loadFiles()
      } catch (e) { setError(e.message) }
    }, 1000)
    return () => clearInterval(id)
  }, [job?.id, job?.state])

  useEffect(() => {
    if (logRef.current) logRef.current.scrollTop = logRef.current.scrollHeight
  }, [job?.log?.length])

  const running = job?.state === 'running'
  const offline = status?.offline

  const submit = async (e) => {
    e.preventDefault()
    setError('')
    try {
      const { job_id } = await api('/api/build', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(form),
      })
      setJob({ id: job_id, state: 'running', log: [], company: form.company, elapsed: 0 })
    } catch (err) { setError(err.message) }
  }

  const clear = () => {
    setForm({ ...form, company: '', start: '', end: '' })
    setError('')
    if (!running) setJob(null)
  }

  const pick = (key, title) => async () => {
    setSetMsg(t.picking)
    try {
      const q = new URLSearchParams({ title, initial: dirs[key] || '' })
      const { path } = await api(`/api/pick-folder?${q}`, { method: 'POST' })
      if (path) setDirs((d) => ({ ...d, [key]: path }))
      setSetMsg('')
    } catch (e) { setSetMsg(e.message) }
  }

  const saveSettings = async () => {
    setSetMsg('')
    try {
      const s = await api('/api/settings', {
        method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(dirs),
      })
      setStatus(s)
      setSetMsg(s.check.restart ? t.restart : t.saved)
      loadFiles()
    } catch (e) { setSetMsg(e.message) }
  }

  const mmss = (s = 0) => `${Math.floor(s / 60)}:${String(s % 60).padStart(2, '0')}`
  const chk = status && !offline ? status.check : null

  return (
    <div className="page">
      <header className="top">
        <div className="lang">
          {['en', 'ko'].map((l) => (
            <button key={l} className={lang === l ? 'on' : ''} onClick={() => changeLang(l)}>{l.toUpperCase()}</button>
          ))}
        </div>
        <h1>{t.title}</h1>
        <p className="subtitle">{t.subtitle}</p>
        {chk && (
          <p className="keys">
            <span className={chk.dart ? 'ok' : 'bad'}>● {t.keys.dart} {chk.dart ? '' : t.keys.missing}</span>
            <span className={chk.krx ? 'ok' : 'warn'}>● {t.keys.krx} {chk.krx ? '' : t.keys.noPrice}</span>
            <span className={chk.package ? 'ok' : 'bad'}>● {t.keys.pkg} {chk.package ? '' : t.keys.missing}</span>
          </p>
        )}
      </header>

      <nav className="tabs">
        <button className={tab === 'build' ? 'on' : ''} onClick={() => setTab('build')}>{t.tabBuild}</button>
        <button className={tab === 'settings' ? 'on' : ''} onClick={() => setTab('settings')}>{t.tabSettings}</button>
      </nav>

      {offline && <p className="banner">{t.offline}</p>}

      {tab === 'build' && (
        <div className="grid">
          {/* ── 왼쪽: 출력 옵션 + 개요 ── */}
          <section className="col">
            <h3>{t.options}</h3>
            <p className="label">{t.unit}</p>
            <div className="btn-grid four">
              {['천원', '백만원', '억원', '원'].map((u) => {
                const [nameEn, ex] = UNIT_EX[u]
                return (
                  <Opt key={u} id={`unit-${u}`} on={form.unit === u} disabled={running}
                       onClick={() => setForm({ ...form, unit: u })} tip={t.tips.unit(lang === 'ko' ? u : nameEn, ex)}>{u}</Opt>
                )
              })}
            </div>
            <p className="label">{t.detail}</p>
            <div className="btn-grid two">
              {[['core', t.core], ['full', t.full]].map(([v, label]) => (
                <Opt key={v} id={`detail-${v}`} on={form.detail === v} disabled={running}
                     onClick={() => setForm({ ...form, detail: v })} tip={t.tips[v]}>{label}</Opt>
              ))}
            </div>
            <p className="label">{t.price}</p>
            <div className="btn-grid two">
              {[[true, t.include, 'include'], [false, t.exclude, 'exclude']].map(([v, label, k]) => (
                <Opt key={k} id={`price-${k}`} on={form.use_price === v} disabled={running}
                     onClick={() => setForm({ ...form, use_price: v })} tip={t.tips[k]}>{label}</Opt>
              ))}
            </div>
            <div className="panel overview">
              <h3>{t.overview}</h3>
              <p>{t.overviewText}</p>
            </div>
          </section>

          {/* ── 가운데: 입력 ── */}
          <section className="col">
            <form onSubmit={submit}>
              <h3>{t.inputs}</h3>
              <label className="field">
                <span>{t.company} <Info id="company" tip={t.companyTip} /></span>
                <input value={form.company} onChange={setField('company')} placeholder="e.g., 005930" required disabled={running} />
              </label>
              <hr />
              <h3>{t.period}</h3>
              <label className="field">
                <span>{t.start} <Info id="start" tip={t.startTip} /></span>
                <input value={form.start} onChange={setField('start')} placeholder="e.g., 2023Q1" disabled={running} />
              </label>
              <label className="field">
                <span>{t.end} <Info id="end" tip={t.endTip} /></span>
                <input value={form.end} onChange={setField('end')} placeholder="e.g., 2025Q4" disabled={running} />
              </label>
              <button type="submit" className="primary" disabled={running || offline}>{running ? t.building : t.build}</button>
              <button type="button" className="secondary" onClick={clear}>{t.clear}</button>
              {error && <p className="err">{error}</p>}
            </form>
          </section>

          {/* ── 오른쪽: 진행 상황 + 만든 엑셀 ── */}
          <section className="col">
            <div className={`panel result ${job?.state || 'idle'}`}>
              {!job && (<><h3>{t.result}</h3><div className="big">—</div><p className="muted">{t.idleHint}</p></>)}
              {job?.state === 'running' && (
                <>
                  <h3>{t.running}</h3>
                  <div className="big">{mmss(job.elapsed)}</div>
                  <p className="muted">{job.company} · {t.runningHint}</p>
                  <div className="bar"><span /></div>
                </>
              )}
              {job?.state === 'done' && (
                <>
                  <h3>{t.done}</h3>
                  <div className="big file">{job.file}</div>
                  <p className="muted">{t.elapsed} {mmss(job.elapsed)}</p>
                  <a className="primary as-btn" href={`/api/files/${encodeURIComponent(job.file)}`} download={job.file}>{t.download}</a>
                </>
              )}
              {job?.state === 'blocked' && (<><h3>{t.blocked}</h3><div className="big">!</div><p className="muted">{t.blockedHint}</p></>)}
              {job?.state === 'error' && (<><h3>{t.error}</h3><div className="big">×</div><p className="muted">{job.message}</p></>)}
              {job?.log?.length > 0 && (
                <details className="log">
                  <summary>{t.log} ({job.log.length}{lang === 'ko' ? t.lines : ` ${t.lines}`})</summary>
                  <pre ref={logRef}>{job.log.join('\n')}</pre>
                </details>
              )}
            </div>

            <div className="panel history">
              <h3>{t.history}</h3>
              {files.length === 0 ? <p className="muted center">{t.noFiles}</p> : (
                <ul>
                  {files.map((f) => (
                    <li key={f.name} className={f.name === job?.file ? 'new' : ''}>
                      <div>
                        <span className="name">{f.name}</span>
                        <span className="meta">{fmtTime(f.mtime, lang)} · {fmtSize(f.size)}</span>
                      </div>
                      <a className="dl" href={`/api/files/${encodeURIComponent(f.name)}`} download={f.name}
                         title={t.download} aria-label={t.download}>↓</a>
                    </li>
                  ))}
                </ul>
              )}
            </div>
          </section>
        </div>
      )}

      {tab === 'settings' && chk && (
        <div className="settings">
          {[['env_dir', t.envDir, t.envDirHint, status.paths.env_file, chk.env_file],
            ['module_dir', t.moduleDir, t.moduleDirHint, status.paths.module_dir, chk.package],
            ['out_dir', t.outDir, t.outDirHint, status.paths.out_dir, null]].map(([key, label, hint, path, ok]) => (
            <label className="field" key={key}>
              <span>{label} <Info id={key} tip={hint} /></span>
              <div className="row">
                <input value={dirs[key]}
                       onChange={(e) => setDirs({ ...dirs, [key]: e.target.value })} />
                <button type="button" className="secondary" onClick={pick(key, label)}>{t.browse}</button>
              </div>
              {!status.settings[key] && <small className="muted">{t.usingDefault}</small>}
              {ok !== null && <small className={ok ? 'ok' : 'bad'}>
                {ok ? `✓ ${path}`
                  : key === 'module_dir' && chk.pipeline_file ? `${t.noUtils}: ${path}`
                  : key === 'module_dir' ? `${t.noPipeline}: ${path}`
                  : `${t.notFound}: ${path}`}
              </small>}
              {ok === null && !status.settings[key] && <small className="muted">{path}</small>}
            </label>
          ))}
          <button type="button" className="primary" onClick={saveSettings} disabled={running}>{t.save}</button>
          {setMsg && <p className="muted">{setMsg}</p>}
          <p className="muted small">{t.settingsNote}</p>
        </div>
      )}
    </div>
  )
}
