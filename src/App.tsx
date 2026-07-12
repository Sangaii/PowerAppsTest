import { useEffect, useMemo, useState } from 'react'
import type { FormEvent } from 'react'
import './App.css'
import { ApplicationListService } from './generated/services/ApplicationListService'
import { ApprovalHistoryService } from './generated/services/ApprovalHistoryService'
import { Office365UsersService } from './generated/services/Office365UsersService'
import type { ApplicationListRead, ApplicationListWrite } from './generated/models/ApplicationListModel'
import type { ApprovalHistoryRead, ApprovalHistoryWrite } from './generated/models/ApprovalHistoryModel'
import type { User } from './generated/models/Office365UsersModel'

type Route = 'home' | 'work' | 'input'
type WorkMode = 'new' | 'detail'
type WorkTab = 'mine' | 'approval'
type Toast = { type: 'success' | 'error'; text: string } | null
type DialogAction = 'submit' | 'approve' | 'reject' | 'delete' | 'logout'
type ConfirmDialog = { action: DialogAction; title: string; text: string } | null

const requestTypes = ['休暇申請', '会議室申請', '設備申請', 'その他'] as const
const statuses = ['すべて', '承認待ち', '承認済み', '差戻し済み'] as const
const pageSizes = [20, 50, 100]
const allOption = 'すべて'

const todayInput = () => new Date().toISOString().slice(0, 10)
const monthAgoInput = () => {
  const date = new Date()
  date.setMonth(date.getMonth() - 1)
  return date.toISOString().slice(0, 10)
}
const sixMonthsAgo = () => {
  const date = new Date()
  date.setMonth(date.getMonth() - 6)
  return date
}
const nowIso = () => new Date().toISOString()
const choiceText = (value?: { Value?: string } | string) => (typeof value === 'string' ? value : value?.Value ?? '')
const getId = (record?: ApplicationListRead) => String(record?.['{Identifier}'] ?? record?.ID ?? '')
const same = (a?: string, b?: string) => (a ?? '').toLowerCase() === (b ?? '').toLowerCase()
const includesText = (source?: string, query?: string) => !query || (source ?? '').toLowerCase().includes(query.toLowerCase())
const isDeleted = (record: ApplicationListRead) => ['true', 'はい', '1'].includes(choiceText(record.field_15).toLowerCase())
const requestNo = () => `REQ-${new Date().toISOString().slice(0, 10).replaceAll('-', '')}-${Math.floor(Math.random() * 10000).toString().padStart(4, '0')}`
const withTimeout = <T,>(task: Promise<T>, fallback: T, ms = 6000) =>
  new Promise<T>((resolve) => {
    const timer = window.setTimeout(() => resolve(fallback), ms)
    task
      .then((value) => {
        window.clearTimeout(timer)
        resolve(value)
      })
      .catch(() => {
        window.clearTimeout(timer)
        resolve(fallback)
      })
  })

const demoApplications: ApplicationListRead[] = [
  {
    ID: 1,
    Title: 'APP-DEMO-001',
    field_1: 'REQ-20260619-0001',
    field_2: { '@odata.type': '', Id: 0, Value: '休暇申請' },
    field_3: '6月末に休暇を取得したいです。',
    field_5: 'applicant@contoso.com',
    field_6: '申請 太郎',
    field_7: 'applicant@contoso.com',
    field_8: 'approver@contoso.com',
    field_9: '承認 花子',
    field_10: 'approver@contoso.com',
    field_11: { '@odata.type': '', Id: 0, Value: '承認待ち' },
    field_12: nowIso(),
    field_14: nowIso(),
    field_15: { '@odata.type': '', Id: 0, Value: 'false' },
  },
  {
    ID: 2,
    Title: 'APP-DEMO-002',
    field_1: 'REQ-20260612-0002',
    field_2: { '@odata.type': '', Id: 1, Value: '設備申請' },
    field_3: '開発用モニターの追加を申請します。',
    field_5: 'local.user@contoso.com',
    field_6: 'ローカルユーザー',
    field_7: 'local.user@contoso.com',
    field_8: 'approver@contoso.com',
    field_9: '承認 花子',
    field_10: 'approver@contoso.com',
    field_11: { '@odata.type': '', Id: 1, Value: '承認済み' },
    field_12: new Date(Date.now() - 7 * 86400000).toISOString(),
    field_13: new Date(Date.now() - 5 * 86400000).toISOString(),
    field_14: nowIso(),
    field_15: { '@odata.type': '', Id: 0, Value: 'false' },
  },
]

const demoHistory: ApprovalHistoryRead[] = [
  {
    ID: 1,
    Title: 'HIS-DEMO-001',
    field_1: 'APP-DEMO-001',
    field_2: 'REQ-20260619-0001',
    field_3: 'applicant@contoso.com',
    field_4: '申請 太郎',
    field_5: 'applicant@contoso.com',
    field_6: { '@odata.type': '', Id: 0, Value: '申請' },
    field_7: '',
    field_8: nowIso(),
  },
]

function App() {
  const [route, setRoute] = useState<Route>('home')
  const [workMode, setWorkMode] = useState<WorkMode>('new')
  const [workTab, setWorkTab] = useState<WorkTab>('mine')
  const [applications, setApplications] = useState<ApplicationListRead[]>([])
  const [histories, setHistories] = useState<ApprovalHistoryRead[]>([])
  const [selectedId, setSelectedId] = useState('')
  const [selectedIds, setSelectedIds] = useState<string[]>([])
  const [user, setUser] = useState<User | null>(null)
  const [toast, setToast] = useState<Toast>(null)
  const [dialog, setDialog] = useState<ConfirmDialog>(null)
  const [loading, setLoading] = useState(true)
  const [saving, setSaving] = useState(false)
  const [menuOpen, setMenuOpen] = useState(false)
  const [pageSize, setPageSize] = useState(20)
  const [page, setPage] = useState(1)
  const [jumpPage, setJumpPage] = useState('1')
  const [filters, setFilters] = useState({
    status: allOption,
    type: allOption,
    startDate: monthAgoInput(),
    endDate: todayInput(),
    number: '',
    applicant: '',
  })
  const [form, setForm] = useState({
    type: '休暇申請',
    content: '',
    approverName: '承認 花子',
    approverEmail: 'approver@contoso.com',
    files: [] as string[],
  })
  const [approvalComment, setApprovalComment] = useState('')

  const currentUser = {
    id: user?.Mail ?? user?.UserPrincipalName ?? user?.Id ?? 'local.user@contoso.com',
    name: user?.DisplayName ?? 'ローカルユーザー',
    email: user?.Mail ?? user?.UserPrincipalName ?? 'local.user@contoso.com',
  }

  const isApprover = useMemo(
    () =>
      applications.some((item) => same(item.field_10 ?? item.field_8, currentUser.email)) ||
      currentUser.email.includes('approver'),
    [applications, currentUser.email],
  )

  const cleanApplications = useMemo(
    () =>
      applications
        .filter((item) => !isDeleted(item))
        .sort((a, b) => String(b.field_12 ?? b.Created ?? '').localeCompare(String(a.field_12 ?? a.Created ?? ''))),
    [applications],
  )

  const selected = useMemo(
    () => cleanApplications.find((item) => getId(item) === selectedId),
    [cleanApplications, selectedId],
  )

  const selectedHistory = useMemo(
    () =>
      histories
        .filter((item) => item.field_1 === selected?.Title || item.field_2 === selected?.field_1)
        .sort((a, b) => String(b.field_8 ?? '').localeCompare(String(a.field_8 ?? ''))),
    [histories, selected],
  )

  const visibleApplications = useMemo(() => {
    const minDate = sixMonthsAgo()
    const start = new Date(filters.startDate || monthAgoInput())
    const end = new Date(filters.endDate || todayInput())
    const normalizedStart = start < minDate ? minDate : start
    end.setHours(23, 59, 59, 999)

    return cleanApplications.filter((item) => {
      const created = new Date(item.field_12 ?? item.Created ?? '')
      const statusOk = filters.status === allOption || choiceText(item.field_11) === filters.status
      const typeOk = filters.type === allOption || choiceText(item.field_2) === filters.type
      const dateOk = Number.isNaN(created.getTime()) || (created >= normalizedStart && created <= end)
      const numberOk = includesText(item.field_1, filters.number)
      const applicantOk = !isApprover || includesText(item.field_6, filters.applicant)
      const mineOk = route !== 'work' || workTab === 'approval' || same(item.field_7 ?? item.field_5, currentUser.email)
      const approvalOk = route !== 'work' || workTab !== 'approval' || isApprover
      return statusOk && typeOk && dateOk && numberOk && applicantOk && mineOk && approvalOk
    })
  }, [cleanApplications, currentUser.email, filters, isApprover, route, workTab])

  const totalPages = Math.max(1, Math.ceil(visibleApplications.length / pageSize))
  const pageItems = visibleApplications.slice((page - 1) * pageSize, page * pageSize)
  const canEditNew = workMode === 'new'
  const canApprove = Boolean(isApprover && selected && choiceText(selected.field_11) === '承認待ち')

  useEffect(() => {
    void loadData()
  }, [])

  useEffect(() => {
    setPage(1)
    setJumpPage('1')
    setSelectedIds([])
  }, [filters, pageSize, route, workTab])

  useEffect(() => {
    if (toast) {
      const timer = window.setTimeout(() => setToast(null), 3000)
      return () => window.clearTimeout(timer)
    }
  }, [toast])

  async function loadData() {
    console.log('loadData start')
    setLoading(true)
    try {
      console.log('loadData try start')
      const [profile, appResult, historyResult] = await Promise.all([
        withTimeout(Office365UsersService.MyProfile(), null),
        withTimeout(ApplicationListService.getAll({ orderBy: ['field_12 desc'], top: 500 }), null),
        withTimeout(ApprovalHistoryService.getAll({ orderBy: ['field_8 desc'], top: 1000 }), null),
      ])
      console.log('loadData result', {
        profile: profile?.success ?? false,
        applications: appResult?.success ? appResult.data.length : 0,
        histories: historyResult?.success ? historyResult.data.length : 0,
      })

      console.log(123)

      if (profile?.success) {
        setUser(profile.data)
      }
      setApplications(appResult?.success ? appResult.data : demoApplications)
      setHistories(historyResult?.success ? historyResult.data : demoHistory)
      if (!appResult?.success) {
        setToast({ type: 'error', text: '処理に失敗しました。時間をおいて再実行してください' })
      }
    } finally {
      setLoading(false)
    }
  }

  function navigate(nextRoute: Route) {
    setRoute(nextRoute)
    setMenuOpen(false)
    if (nextRoute === 'work') setWorkTab('mine')
  }

  function startNewApplication() {
    setWorkMode('new')
    setSelectedId('')
    setApprovalComment('')
    setForm({
      type: '休暇申請',
      content: '',
      approverName: '承認 花子',
      approverEmail: 'approver@contoso.com',
      files: [],
    })
    setRoute('input')
    setWorkTab('mine')
  }

  function openDetail(item: ApplicationListRead) {
    if (!isApprover && !same(item.field_7 ?? item.field_5, currentUser.email)) {
      return
    }
    setSelectedId(getId(item))
    setWorkMode('detail')
    setRoute('input')
    setApprovalComment('')
  }

  function changeFilter(key: keyof typeof filters, value: string) {
    if (key === 'startDate') {
      const min = sixMonthsAgo().toISOString().slice(0, 10)
      setFilters((current) => ({ ...current, startDate: value < min ? min : value }))
      return
    }
    setFilters((current) => ({ ...current, [key]: value }))
  }

  function clearFilters() {
    setFilters({
      status: allOption,
      type: allOption,
      startDate: monthAgoInput(),
      endDate: todayInput(),
      number: '',
      applicant: '',
    })
  }

  function searchApplications() {
    setPage(1)
    setJumpPage('1')
    void loadData()
  }

  function toggleSelection(id: string) {
    setSelectedIds((current) => (current.includes(id) ? current.filter((item) => item !== id) : [...current, id]))
  }

  function requestDialog(action: DialogAction) {
    if (action === 'submit' && (!form.type || !form.content.trim())) {
      setToast({ type: 'error', text: '入力内容を確認してください' })
      return
    }
    if (action === 'reject' && !approvalComment.trim()) {
      setToast({ type: 'error', text: '入力内容を確認してください' })
      return
    }
    if (action === 'delete' && selectedIds.length === 0) {
      setToast({ type: 'error', text: '入力内容を確認してください' })
      return
    }

    const copy: Record<DialogAction, ConfirmDialog> = {
      submit: { action, title: '申請確認', text: 'この内容で申請しますか？' },
      approve: { action, title: '承認確認', text: '選択した申請を承認しますか？' },
      reject: { action, title: '差戻し確認', text: 'コメントを付けて差戻ししますか？' },
      delete: { action, title: '削除確認', text: `${selectedIds.length}件の申請を削除しますか？` },
      logout: { action, title: 'ログアウト確認', text: 'アプリをクローズしますか？' },
    }
    setDialog(copy[action])
  }

  async function runDialogAction() {
    if (!dialog) return
    const action = dialog.action
    setDialog(null)
    if (action === 'submit') await submitApplication()
    if (action === 'approve') await updateApproval('承認済み', '承認', '承認しました')
    if (action === 'reject') await updateApproval('差戻し済み', '差戻し', '差戻ししました')
    if (action === 'delete') await deleteSelected()
    if (action === 'logout') window.close()
  }

  async function createHistory(app: ApplicationListRead, result: string, comment = '') {
    const payload: Omit<ApprovalHistoryWrite, 'ID'> = {
      Title: `HIS-${Date.now()}`,
      field_1: app.Title,
      field_2: app.field_1,
      field_3: currentUser.id,
      field_4: currentUser.name,
      field_5: currentUser.email,
      field_6: result,
      field_7: comment,
      field_8: nowIso(),
    }
    const response = await ApprovalHistoryService.create(payload)
    if (!response.success) throw new Error('history failed')
    setHistories((current) => [response.data, ...current])
  }

  async function submitApplication() {
    setSaving(true)
    try {
      const payload: Omit<ApplicationListWrite, 'ID'> = {
        Title: `APP-${Date.now()}`,
        field_1: requestNo(),
        field_2: {Value: form.type},
        field_3: form.content.trim(),
        field_5: currentUser.id,
        field_6: currentUser.name,
        field_7: currentUser.email,
        field_8: form.approverEmail,
        field_9: form.approverName,
        field_10: form.approverEmail,
        field_11: {Value: '承認待ち'},
        field_12: nowIso(),
        field_14: nowIso(),
        field_15: {Value: 'false'},
      }
      console.log(payload)
      const response = await ApplicationListService.create(payload)
      if (!response.success) throw new Error('create failed')
      await createHistory(response.data, '申請')
      setApplications((current) => [response.data, ...current])
      setSelectedId(getId(response.data))
      setWorkMode('detail')
      setRoute('home')
      setToast({ type: 'success', text: '申請しました' })
    } catch (error) {
      console.error(error)
      setToast({ type: 'error', text: '処理に失敗しました。時間をおいて再実行してください' })
    } finally {
      setSaving(false)
    }
  }

  async function updateApproval(status: '承認済み' | '差戻し済み', result: '承認' | '差戻し', message: string) {
    if (!selected) return
    setSaving(true)
    try {
      const response = await ApplicationListService.update(getId(selected), {
        field_11: status,
        field_13: status === '承認済み' ? nowIso() : selected.field_13,
        field_14: nowIso(),
      })
      if (!response.success) throw new Error('update failed')
      await createHistory(response.data, result, approvalComment)
      setApplications((current) => current.map((item) => (getId(item) === getId(selected) ? response.data : item)))
      setApprovalComment('')
      setToast({ type: 'success', text: message })
    } catch (error) {
      console.error(error)
      setToast({ type: 'error', text: '処理に失敗しました。時間をおいて再実行してください' })
    } finally {
      setSaving(false)
    }
  }

  async function deleteSelected() {
    setSaving(true)
    try {
      await Promise.all(
        selectedIds.map(async (id) => {
          const response = await ApplicationListService.update(id, { field_15: 'true', field_14: nowIso() })
          if (!response.success) throw new Error('delete failed')
          return response.data
        }),
      )
      setApplications((current) => current.filter((item) => !selectedIds.includes(getId(item))))
      setSelectedIds([])
      setToast({ type: 'success', text: '削除しました' })
    } catch (error) {
      console.error(error)
      setToast({ type: 'error', text: '処理に失敗しました。時間をおいて再実行してください' })
    } finally {
      setSaving(false)
    }
  }

  function onJump(event: FormEvent) {
    event.preventDefault()
    const next = Math.min(Math.max(Number(jumpPage) || 1, 1), totalPages)
    setPage(next)
    setJumpPage(String(next))
  }

  return (
    <div className="app">
      <Header currentUser={currentUser.name} onProfile={() => navigate('work')} onLogout={() => requestDialog('logout')} onMenu={() => setMenuOpen(true)} />
      <SideMenu route={route} open={menuOpen} onClose={() => setMenuOpen(false)} onNavigate={navigate} />

      <main className="main">
        {toast && <div className={`toast ${toast.type}`}>{toast.text}</div>}

        {route === 'home' ? (
          <section className="page">
            <div className="page-head">
              <div>
                <p className="kicker">ホームページ</p>
                <h1>申請一覧</h1>
              </div>
              <button className="primary" onClick={startNewApplication}>
                <span className="plus">+</span>
                新規申請
              </button>
            </div>

            <ApplicationListView
              isApprover={isApprover}
              filters={filters}
              selectedIds={selectedIds}
              loading={loading}
              page={page}
              totalPages={totalPages}
              pageSize={pageSize}
              jumpPage={jumpPage}
              items={pageItems}
              onFilter={changeFilter}
              onClear={clearFilters}
              onSearch={searchApplications}
              onOpen={openDetail}
              onSelect={toggleSelection}
              onDelete={() => requestDialog('delete')}
              onPage={setPage}
              onPageSize={setPageSize}
              onJumpPage={setJumpPage}
              onJump={onJump}
            />
          </section>
        ) : (
          <section className="page">
            <div className="page-head">
              <div>
                <p className="kicker">申請・承認</p>
                <h1>{route === 'work' ? '申請・承認' : workMode === 'new' ? '新規申請' : selected?.field_1 ?? '申請詳細'}</h1>
              </div>
              {route === 'input' && <button onClick={() => setRoute('home')}>ホームへ戻る</button>}
            </div>

            {route === 'work' && isApprover && (
              <div className="tabs">
                <button className={workTab === 'mine' ? 'active' : ''} onClick={() => setWorkTab('mine')}>
                  マイ申請
                </button>
                <button className={workTab === 'approval' ? 'active' : ''} onClick={() => setWorkTab('approval')}>
                  承認
                </button>
              </div>
            )}

            {route === 'work' && (
              <ApplicationListView
                isApprover={isApprover}
                filters={filters}
                selectedIds={selectedIds}
                loading={loading}
                page={page}
                totalPages={totalPages}
                pageSize={pageSize}
                jumpPage={jumpPage}
                items={pageItems}
                onFilter={changeFilter}
                onClear={clearFilters}
                onSearch={searchApplications}
                onOpen={openDetail}
                onSelect={toggleSelection}
                onDelete={() => requestDialog('delete')}
                onPage={setPage}
                onPageSize={setPageSize}
                onJumpPage={setJumpPage}
                onJump={onJump}
              />
            )}

            {route === 'input' && (
            <div className="work-grid">
              <section className="panel form-panel">
                <div className="section-title">
                  <h2>入力フォーム</h2>
                  <span>{canEditNew ? '新規作成モード' : choiceText(selected?.field_11)}</span>
                </div>
                <form className="form" onSubmit={(event) => event.preventDefault()}>
                  <label>
                    申請タイプ
                    <select disabled={!canEditNew} value={canEditNew ? form.type : choiceText(selected?.field_2)} onChange={(event) => setForm({ ...form, type: event.target.value })}>
                      {requestTypes.map((type) => (
                        <option key={type}>{type}</option>
                      ))}
                    </select>
                  </label>
                  <label>
                    申請内容
                    <textarea
                      disabled={!canEditNew}
                      rows={8}
                      value={canEditNew ? form.content : selected?.field_3 ?? ''}
                      maxLength={1000}
                      onChange={(event) => setForm({ ...form, content: event.target.value })}
                    />
                  </label>
                  <label>
                    添付ファイル（任意）
                    <input
                      disabled={!canEditNew}
                      type="file"
                      multiple
                      onChange={(event) => setForm({ ...form, files: Array.from(event.target.files ?? []).map((file) => file.name) })}
                    />
                    {form.files.length > 0 && <span className="file-note">{form.files.join(', ')}</span>}
                  </label>
                  <div className="two-col">
                    <label>
                      現在承認者
                      <input disabled={!canEditNew} value={canEditNew ? form.approverName : selected?.field_9 ?? ''} onChange={(event) => setForm({ ...form, approverName: event.target.value })} />
                    </label>
                    <label>
                      承認者メール
                      <input disabled={!canEditNew} value={canEditNew ? form.approverEmail : selected?.field_10 ?? ''} onChange={(event) => setForm({ ...form, approverEmail: event.target.value })} />
                    </label>
                  </div>

                  {!canEditNew && isApprover && (
                    <label>
                      承認・差戻しコメント
                      <textarea rows={4} value={approvalComment} onChange={(event) => setApprovalComment(event.target.value)} disabled={!canApprove} />
                    </label>
                  )}

                  <div className="actions">
                    {canEditNew && (
                      <button className="primary" disabled={saving} onClick={() => requestDialog('submit')}>
                        申請
                      </button>
                    )}
                    {!canEditNew && isApprover && (
                      <>
                        <button className="primary" disabled={saving || !canApprove} onClick={() => requestDialog('approve')}>
                          承認
                        </button>
                        <button disabled={saving || !canApprove} onClick={() => requestDialog('reject')}>
                          差戻し
                        </button>
                      </>
                    )}
                  </div>
                </form>
              </section>

              <HistoryPanel histories={selectedHistory} />
            </div>
            )}
          </section>
        )}
      </main>

      <footer className="footer">Copyright 2026 Approval System</footer>
      {dialog && <ConfirmDialogView dialog={dialog} busy={saving} onCancel={() => setDialog(null)} onOk={runDialogAction} />}
    </div>
  )
}

function Header({ currentUser, onProfile, onLogout, onMenu }: { currentUser: string; onProfile: () => void; onLogout: () => void; onMenu: () => void }) {
  return (
    <header className="header">
      <button className="hamburger" aria-label="メニュー" onClick={onMenu}>
        <span />
        <span />
        <span />
      </button>
      <div className="site-title">承認システム</div>
      <div className="user-menu">
        <button className="avatar" aria-label="ユーザーメニュー">
          {currentUser.slice(0, 1)}
        </button>
        <div className="user-popover">
          <button onClick={onProfile}>マイ申請・承認</button>
          <button onClick={onLogout}>ログアウト</button>
        </div>
      </div>
    </header>
  )
}

function SideMenu({ route, open, onClose, onNavigate }: { route: Route; open: boolean; onClose: () => void; onNavigate: (route: Route) => void }) {
  return (
    <>
      <aside className={`side ${open ? 'open' : ''}`}>
        <div className="logo-mark">AS</div>
        <button className={route === 'home' ? 'nav active' : 'nav'} onClick={() => onNavigate('home')} aria-label="ホームページ">
          <span className="nav-icon">H</span>
          <span className="nav-text">ホームページ</span>
        </button>
        <button className={route === 'work' ? 'nav active' : 'nav'} onClick={() => onNavigate('work')} aria-label="申請・承認">
          <span className="nav-icon">A</span>
          <span className="nav-text">申請・承認</span>
        </button>
      </aside>
      {open && <button className="menu-backdrop" aria-label="メニューを閉じる" onClick={onClose} />}
    </>
  )
}

function ApplicationListView(props: {
  compact?: boolean
  isApprover: boolean
  filters: { status: string; type: string; startDate: string; endDate: string; number: string; applicant: string }
  selectedIds: string[]
  loading: boolean
  page: number
  totalPages: number
  pageSize: number
  jumpPage: string
  items: ApplicationListRead[]
  onFilter: (key: keyof AppFilters, value: string) => void
  onClear: () => void
  onSearch: () => void
  onOpen: (item: ApplicationListRead) => void
  onSelect: (id: string) => void
  onDelete: () => void
  onPage: (page: number) => void
  onPageSize: (size: number) => void
  onJumpPage: (page: string) => void
  onJump: (event: FormEvent) => void
}) {
  return (
    <section className={props.compact ? 'panel list-panel compact' : 'panel list-panel'}>
      <div className="section-title">
        <h2>リスト</h2>
        {props.isApprover && <button className="danger" onClick={props.onDelete}>削除</button>}
      </div>
      <div className="filters">
        <label>
          申請ステータス
          <select value={props.filters.status} onChange={(event) => props.onFilter('status', event.target.value)}>
            {statuses.map((status) => (
              <option key={status}>{status}</option>
            ))}
          </select>
        </label>
        <label>
          申請タイプ
          <select value={props.filters.type} onChange={(event) => props.onFilter('type', event.target.value)}>
            {[allOption, ...requestTypes].map((type) => (
              <option key={type}>{type}</option>
            ))}
          </select>
        </label>
        <label>
          申請期間 From
          <input type="date" value={props.filters.startDate} onChange={(event) => props.onFilter('startDate', event.target.value)} />
        </label>
        <label>
          申請期間 To
          <input type="date" value={props.filters.endDate} onChange={(event) => props.onFilter('endDate', event.target.value)} />
        </label>
        <label>
          申請番号
          <input value={props.filters.number} onChange={(event) => props.onFilter('number', event.target.value)} />
        </label>
        {props.isApprover && (
          <label>
            申請者
            <input value={props.filters.applicant} onChange={(event) => props.onFilter('applicant', event.target.value)} />
          </label>
        )}
        <div className="filter-actions">
          <button onClick={props.onClear}>クリア</button>
          <button className="primary" onClick={props.onSearch}>検索</button>
        </div>
      </div>

      <div className="table-wrap">
        <table>
          <thead>
            <tr>
              {props.isApprover && <th className="check-col">選択</th>}
              <th>申請番号</th>
              <th>申請タイプ</th>
              <th>申請日</th>
              <th>申請者</th>
              <th>現在承認者</th>
              <th>申請ステータス</th>
              <th>申請内容</th>
              <th>承認時間</th>
            </tr>
          </thead>
          <tbody>
            {props.items.map((item) => (
              <tr key={getId(item)} onClick={() => props.onOpen(item)}>
                {props.isApprover && (
                  <td className="check-col" onClick={(event) => event.stopPropagation()}>
                    <input type="checkbox" checked={props.selectedIds.includes(getId(item))} onChange={() => props.onSelect(getId(item))} />
                  </td>
                )}
                <td>{item.field_1}</td>
                <td>{choiceText(item.field_2)}</td>
                <td>{formatDate(item.field_12 ?? item.Created)}</td>
                <td>{item.field_6}</td>
                <td>{item.field_9}</td>
                <td><span className={`status s-${choiceText(item.field_11)}`}>{choiceText(item.field_11)}</span></td>
                <td className="content-cell">{item.field_3}</td>
                <td>{formatDate(item.field_13)}</td>
              </tr>
            ))}
          </tbody>
        </table>
        {!props.loading && props.items.length === 0 && <p className="empty">該当する申請はありません</p>}
      </div>

      <div className="pager">
        <select value={props.pageSize} onChange={(event) => props.onPageSize(Number(event.target.value))}>
          {pageSizes.map((size) => (
            <option key={size} value={size}>{size}件</option>
          ))}
        </select>
        <button disabled={props.page <= 1} onClick={() => props.onPage(props.page - 1)}>前へ</button>
        <span>{props.page} / {props.totalPages}</span>
        <button disabled={props.page >= props.totalPages} onClick={() => props.onPage(props.page + 1)}>次へ</button>
        <form onSubmit={props.onJump} className="jump">
          <input value={props.jumpPage} onChange={(event) => props.onJumpPage(event.target.value)} inputMode="numeric" />
          <button>ジャンプ</button>
        </form>
      </div>
    </section>
  )
}

type AppFilters = {
  status: string
  type: string
  startDate: string
  endDate: string
  number: string
  applicant: string
}

function HistoryPanel({ histories }: { histories: ApprovalHistoryRead[] }) {
  return (
    <section className="panel history-panel">
      <div className="section-title">
        <h2>承認履歴</h2>
        <span>{histories.length}件</span>
      </div>
      <div className="timeline">
        {histories.map((item) => (
          <article className="timeline-item" key={`${item.ID}-${item.field_8}`}>
            <strong>{choiceText(item.field_6)}</strong>
            <span>{item.field_4}</span>
            <time>{formatDate(item.field_8)}</time>
            {item.field_7 && <p>{item.field_7}</p>}
          </article>
        ))}
        {histories.length === 0 && <p className="empty">履歴はありません</p>}
      </div>
    </section>
  )
}

function ConfirmDialogView({ dialog, busy, onCancel, onOk }: { dialog: NonNullable<ConfirmDialog>; busy: boolean; onCancel: () => void; onOk: () => void }) {
  return (
    <div className="dialog-layer" role="dialog" aria-modal="true">
      <div className="dialog">
        <h2>{dialog.title}</h2>
        <p>{dialog.text}</p>
        <div className="actions">
          <button onClick={onCancel}>キャンセル</button>
          <button className="primary" disabled={busy} onClick={onOk}>OK</button>
        </div>
      </div>
    </div>
  )
}

function formatDate(value?: string) {
  if (!value) return '-'
  const date = new Date(value)
  if (Number.isNaN(date.getTime())) return value
  return new Intl.DateTimeFormat('ja-JP', {
    year: 'numeric',
    month: '2-digit',
    day: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  }).format(date)
}

export default App
