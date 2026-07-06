import { useCallback, useEffect, useRef, useState } from 'react'
import './App.css'
import { WorkprogresstrackerService } from './generated/services/WorkprogresstrackerService'
import { Office365UsersService } from './generated/services/Office365UsersService'
import type {
  WorkprogresstrackerRead,
  WorkprogresstrackerWrite,
} from './generated/models/WorkprogresstrackerModel'
import type { User } from './generated/models/Office365UsersModel'

type LoadState = 'loading' | 'loaded' | 'error'
type SortDir = 'asc' | 'desc'
type SortKey = 'ID' | 'Title' | 'Progress' | 'Priority' | 'DueDate'
type FilterKind = 'number' | 'text' | 'choice' | 'date' | 'none'

interface SortState {
  key: SortKey
  dir: SortDir
}

interface Filters {
  ID: string
  Title: string
  Progress: string
  Priority: string
  DueDate: string
  DueDateOp: 'ge' | 'le' | 'eq'
}

interface ColumnDef {
  key: SortKey | 'Category' | 'AssignedTo'
  label: string
  sortable: boolean
  filter: FilterKind
}

// A choice/lookup option ({ Id, Value }) from getReferencedEntity.
interface ChoiceOption {
  Id: number
  Value: string
}

interface ChoiceSets {
  Progress: ChoiceOption[]
  Priority: ChoiceOption[]
  Category: ChoiceOption[]
}

// A selected person (from Office365Users / SharePoint AssignedTo).
interface Assignee {
  claims: string
  displayName: string
  email: string
}

// Editable fields surfaced in the slide-over form.
interface FormValues {
  Title: string
  Description: string
  Categories: string[]
  Progress: string
  Priority: string
  StartDate: string
  DueDate: string
  Assignee: Assignee | null
}

type ToastKind = 'success' | 'error'
interface ToastItem {
  id: number
  kind: ToastKind
  message: string
}

const SPLIST_REF = '#Microsoft.Azure.Connectors.SharePoint.SPListExpandedReference'
const SPLIST_REF_COLLECTION = `#Collection(Microsoft.Azure.Connectors.SharePoint.SPListExpandedReference)`
const SPLIST_USER = '#Microsoft.Azure.Connectors.SharePoint.SPListExpandedUser'

// SharePoint resolves a person column by its login claim. Office365Users gives
// us the email/UPN, so build the standard membership claim from it.
function claimFromEmail(email: string): string {
  return `i:0#.f|membership|${email.toLowerCase()}`
}

const PAGE_SIZE_OPTIONS = [10, 50, 100, 500, 5000]
const DEFAULT_PAGE_SIZE = 10
// SharePoint's max rows per request. When a filter is active we fetch the whole
// matching set in one large server scan (filter applied server-side), then
// paginate the display locally — otherwise SharePoint's per-request scan window
// (= $top) would drop matches that fall outside a small page.
const FETCH_LIMIT = 5000
const DEFAULT_SORT: SortState = { key: 'ID', dir: 'desc' }
const EMPTY_FILTERS: Filters = {
  ID: '',
  Title: '',
  Progress: '',
  Priority: '',
  DueDate: '',
  DueDateOp: 'ge',
}

const COLUMNS: ColumnDef[] = [
  { key: 'ID', label: 'ID', sortable: true, filter: 'number' },
  { key: 'Title', label: 'Título', sortable: true, filter: 'text' },
  { key: 'Category', label: 'Categoría', sortable: false, filter: 'none' },
  { key: 'Progress', label: 'Progreso', sortable: true, filter: 'choice' },
  { key: 'Priority', label: 'Prioridad', sortable: true, filter: 'choice' },
  { key: 'AssignedTo', label: 'Asignado a', sortable: false, filter: 'none' },
  { key: 'DueDate', label: 'Fecha de vencimiento', sortable: true, filter: 'date' },
]

/* ---------- OData query builders (all server-side) ---------- */

// Escape single quotes for OData string literals.
const odataStr = (s: string) => s.replace(/'/g, "''")

function buildOrderBy(sort: SortState): string[] {
  // SharePoint's GetItems only honors a SINGLE $orderby column — a multi-column
  // order (e.g. "Title asc,ID asc") is ignored. ID is still the paging
  // tiebreaker via the skiptoken's p_ID, so a single column here is correct.
  return [`${sort.key} ${sort.dir}`]
}

function buildFilter(f: Filters): string | undefined {
  const clauses: string[] = []
  const id = f.ID.trim()
  if (id && /^\d+$/.test(id)) clauses.push(`ID eq ${id}`) // ID supports eq only
  const title = f.Title.trim()
  if (title) clauses.push(`startswith(Title,'${odataStr(title)}')`)
  // Single-choice columns: the connector compares the column directly to the
  // choice's display value (eq on the column, not on a /Value sub-property).
  if (f.Progress) clauses.push(`Progress eq '${odataStr(f.Progress)}'`)
  if (f.Priority) clauses.push(`Priority eq '${odataStr(f.Priority)}'`)
  if (f.DueDate) clauses.push(`DueDate ${f.DueDateOp} '${f.DueDate}T00:00:00Z'`)
  return clauses.length ? clauses.join(' and ') : undefined
}

// SharePoint pages with a $skiptoken of the form "Paged=TRUE&p_<Field>=<lastValue>&p_ID=<lastId>".
// The token must reflect the active sort field so the next page continues correctly.
function buildSkipToken(row: WorkprogresstrackerRead, sort: SortState): string {
  const id = row.ID ?? ''
  switch (sort.key) {
    case 'Title':
      return `Paged=TRUE&p_Title=${row.Title ?? ''}&p_ID=${id}`
    case 'DueDate':
      return `Paged=TRUE&p_DueDate=${row.DueDate ?? ''}&p_ID=${id}`
    case 'Priority':
      return `Paged=TRUE&p_Priority=${row['Priority#Id'] ?? ''}&p_ID=${id}`
    case 'Progress':
      return `Paged=TRUE&p_Progress=${row['Progress#Id'] ?? ''}&p_ID=${id}`
    case 'ID':
    default:
      return `Paged=TRUE&p_ID=${id}`
  }
}

function nextSort(current: SortState, key: SortKey): SortState {
  // Predictable per-column toggle: a new column starts ascending, and clicking
  // the active column flips its direction. (Use "Clear sort & filters" to reset.)
  if (current.key !== key) return { key, dir: 'asc' }
  return { key, dir: current.dir === 'asc' ? 'desc' : 'asc' }
}

// Fetch the choice/lookup options for a column (used for filters and the form).
// Falls back to an empty list if the lookup fails.
async function fetchChoiceOptions(
  entity: 'Progress' | 'Priority' | 'Category',
): Promise<ChoiceOption[]> {
  try {
    const res = await WorkprogresstrackerService.getReferencedEntity('', entity)
    const raw = (res.data as { value?: unknown[] })?.value ?? res.data
    const arr = Array.isArray(raw) ? raw : []
    return arr
      .map((o) => o as { Id?: number; Value?: string })
      .filter((o): o is ChoiceOption => typeof o.Value === 'string' && o.Value.length > 0)
      .map((o) => ({ Id: o.Id ?? 0, Value: o.Value }))
  } catch {
    return []
  }
}

// Convert a stored ISO date (or date-time) to a yyyy-mm-dd value for <input type="date">.
function toDateInput(value?: string): string {
  if (!value) return ''
  return value.slice(0, 10)
}

function initForm(item: WorkprogresstrackerRead | null): FormValues {
  const person = item?.AssignedTo
  return {
    Title: item?.Title ?? '',
    Description: item?.Description ?? '',
    Categories: categoryValues(item?.Category),
    Progress: item?.Progress?.Value ?? '',
    Priority: item?.Priority?.Value ?? '',
    StartDate: toDateInput(item?.StartDate),
    DueDate: toDateInput(item?.DueDate),
    Assignee: person?.Claims
      ? {
          claims: person.Claims,
          displayName: person.DisplayName ?? person.Email ?? 'Unknown',
          email: person.Email ?? '',
        }
      : null,
  }
}

// Build the expanded reference object the SharePoint connector expects for a
// choice/lookup column, e.g. { "@odata.type": ..., Id, Value }. Returns null to clear.
function expandedRef(value: string, options: ChoiceOption[]) {
  if (!value) return null
  const opt = options.find((o) => o.Value === value)
  return { '@odata.type': SPLIST_REF, Id: opt?.Id, Value: value }
}

// Build the SharePoint write payload from form values, following the connector rules:
// omit "#" internal fields, and send choice columns as expanded reference objects
// (single object for Priority/Progress, a collection for the multi-select Category)
// rather than bare strings — bare strings don't persist.
function buildWritePayload(
  v: FormValues,
  choices: ChoiceSets,
): Partial<Omit<WorkprogresstrackerWrite, 'ID'>> {
  const categories = v.Categories.map(
    (val) => expandedRef(val, choices.Category) as object,
  )

  const payload = {
    Title: v.Title.trim(),
    Description: v.Description.trim() ? v.Description.trim() : null,
    Priority: expandedRef(v.Priority, choices.Priority),
    Progress: expandedRef(v.Progress, choices.Progress),
    StartDate: v.StartDate || null,
    DueDate: v.DueDate || null,
    'Category@odata.type': SPLIST_REF_COLLECTION,
    Category: categories,
    AssignedTo: v.Assignee
      ? {
          '@odata.type': SPLIST_USER,
          Claims: v.Assignee.claims,
          DisplayName: v.Assignee.displayName,
          Email: v.Assignee.email,
        }
      : null,
  }

  return payload as unknown as Partial<Omit<WorkprogresstrackerWrite, 'ID'>>
}

// Office365Users profile-photo cache (keyed by email/UPN) so we fetch each
// person's photo at most once across the whole app. `null` = no photo / failed.
const photoCache = new Map<string, string | null>()

async function fetchPhoto(email: string): Promise<string | null> {
  if (photoCache.has(email)) return photoCache.get(email)!
  try {
    const res = await Office365UsersService.UserPhoto_V2(email)
    const data = res.data
    const uri = data
      ? data.startsWith('data:')
        ? data
        : `data:image/jpeg;base64,${data}`
      : null
    photoCache.set(email, uri)
    return uri
  } catch {
    photoCache.set(email, null)
    return null
  }
}

function usePhoto(email?: string): string | null {
  const [url, setUrl] = useState<string | null>(() =>
    email ? photoCache.get(email) ?? null : null,
  )
  useEffect(() => {
    if (!email || photoCache.has(email)) return
    let active = true
    void fetchPhoto(email).then((uri) => {
      if (active) setUrl(uri)
    })
    return () => {
      active = false
    }
  }, [email])
  return url
}

function App() {
  const [items, setItems] = useState<WorkprogresstrackerRead[]>([])
  const [status, setStatus] = useState<LoadState>('loading')
  const [pageIndex, setPageIndex] = useState(0)
  const [hasNext, setHasNext] = useState(false)
  const [sort, setSort] = useState<SortState>(DEFAULT_SORT)
  const [filters, setFilters] = useState<Filters>(EMPTY_FILTERS)
  const [choices, setChoices] = useState<ChoiceSets>({
    Progress: [],
    Priority: [],
    Category: [],
  })

  const [pageSize, setPageSize] = useState(DEFAULT_PAGE_SIZE)

  // CRUD slide-over + dialogs.
  const [panelOpen, setPanelOpen] = useState(false)
  const [panelItem, setPanelItem] = useState<WorkprogresstrackerRead | null>(null)
  const [confirmItem, setConfirmItem] = useState<WorkprogresstrackerRead | null>(null)
  const [deleting, setDeleting] = useState(false)
  const [toasts, setToasts] = useState<ToastItem[]>([])

  // Refs mirror the active query so fetchPage always reads the latest values
  // (state updates are async). tokens[i] is the skiptoken to fetch page i.
  const sortRef = useRef<SortState>(DEFAULT_SORT)
  const filtersRef = useRef<Filters>(EMPTY_FILTERS)
  const tokensRef = useRef<(string | undefined)[]>([undefined])
  const pageSizeRef = useRef(DEFAULT_PAGE_SIZE)
  const toastIdRef = useRef(0)
  // When a filter is active, the full matching set lives here and the display is
  // paged locally. null = no-filter mode (server skiptoken paging).
  const bufferRef = useRef<WorkprogresstrackerRead[] | null>(null)
  const [total, setTotal] = useState<number | null>(null)

  // Slice the current page out of the in-memory filtered buffer (filter mode).
  const showBufferPage = useCallback((index: number) => {
    const buf = bufferRef.current ?? []
    const size = pageSizeRef.current
    setItems(buf.slice(index * size, index * size + size))
    setPageIndex(index)
    setHasNext((index + 1) * size < buf.length)
    setTotal(buf.length)
    setStatus('loaded')
  }, [])

  // Load a page. `fresh` forces a new server request (sort/filter changed).
  // Filter mode: one big server scan -> buffer -> local paging.
  // No-filter mode: server skiptoken paging (can browse the whole list).
  const load = useCallback(
    async (index: number, fresh: boolean) => {
      const size = pageSizeRef.current
      const filter = buildFilter(filtersRef.current)
      try {
        if (filter) {
          if (fresh || bufferRef.current === null) {
            const result = await WorkprogresstrackerService.getAll({
              top: FETCH_LIMIT,
              orderBy: buildOrderBy(sortRef.current),
              filter,
            })
            if (!result.data) {
              setStatus('error')
              return
            }
            bufferRef.current = result.data
          }
          showBufferPage(index)
        } else {
          bufferRef.current = null
          const result = await WorkprogresstrackerService.getAll({
            top: size,
            orderBy: buildOrderBy(sortRef.current),
            skipToken: tokensRef.current[index],
          })
          if (!result.data) {
            setStatus('error')
            return
          }
          const rows = result.data
          setItems(rows)
          setPageIndex(index)
          const last = rows[rows.length - 1]
          // A full page means there's very likely another; record its skiptoken.
          if (rows.length === size && last?.ID != null) {
            tokensRef.current[index + 1] = buildSkipToken(last, sortRef.current)
            setHasNext(true)
          } else {
            setHasNext(false)
          }
          setTotal(null)
          setStatus('loaded')
        }
      } catch {
        setStatus('error')
      }
    },
    [showBufferPage],
  )

  // Apply a new sort/filter query: reset paging and re-fetch from the server.
  // Runs only from event handlers, so flipping to loading synchronously is fine.
  const runQuery = useCallback(
    (nextSortState: SortState, nextFilters: Filters) => {
      sortRef.current = nextSortState
      filtersRef.current = nextFilters
      tokensRef.current = [undefined]
      bufferRef.current = null
      setSort(nextSortState)
      setFilters(nextFilters)
      setStatus('loading')
      void load(0, true)
    },
    [load],
  )

  const goToPage = useCallback(
    (index: number) => {
      // Buffered (filter) pages are sliced locally; server pages need a fetch.
      if (bufferRef.current !== null) {
        showBufferPage(index)
        return
      }
      setStatus('loading')
      void load(index, false)
    },
    [load, showBufferPage],
  )

  const loadChoices = useCallback(async () => {
    const [progress, priority, category] = await Promise.all([
      fetchChoiceOptions('Progress'),
      fetchChoiceOptions('Priority'),
      fetchChoiceOptions('Category'),
    ])
    setChoices({ Progress: progress, Priority: priority, Category: category })
  }, [])

  // Re-run the current query from page 1 (used after a create/update/delete).
  const reload = useCallback(() => {
    runQuery(sortRef.current, filtersRef.current)
  }, [runQuery])

  const pushToast = useCallback((kind: ToastKind, message: string) => {
    const id = (toastIdRef.current += 1)
    setToasts((t) => [...t, { id, kind, message }])
    setTimeout(() => setToasts((t) => t.filter((x) => x.id !== id)), 4500)
  }, [])

  const dismissToast = useCallback(
    (id: number) => setToasts((t) => t.filter((x) => x.id !== id)),
    [],
  )

  const openNew = useCallback(() => {
    setPanelItem(null)
    setPanelOpen(true)
  }, [])

  const openEdit = useCallback((item: WorkprogresstrackerRead) => {
    setPanelItem(item)
    setPanelOpen(true)
  }, [])

  const closePanel = useCallback(() => setPanelOpen(false), [])

  // Create or update. Returns true on success so the panel can stay open on error.
  const handleSave = useCallback(
    async (values: FormValues): Promise<boolean> => {
      const payload = buildWritePayload(values, choices)
      const editing = panelItem?.ID != null
      try {
        if (editing) {
          await WorkprogresstrackerService.update(String(panelItem!.ID), payload)
        } else {
          await WorkprogresstrackerService.create(
            payload as Omit<WorkprogresstrackerWrite, 'ID'>,
          )
        }
        pushToast('success', editing ? 'Tarea actualizada' : 'Tarea creada')
        setPanelOpen(false)
        reload()
        return true
      } catch {
        pushToast('error', editing ? 'No se pudo actualizar la tarea' : 'No se pudo crear la tarea')
        return false
      }
    },
    [choices, panelItem, pushToast, reload],
  )

  const confirmDelete = useCallback(async () => {
    if (confirmItem?.ID == null) return
    setDeleting(true)
    try {
      await WorkprogresstrackerService.delete(String(confirmItem.ID))
      pushToast('success', 'Tarea eliminada')
      setConfirmItem(null)
      setPanelOpen(false)
      reload()
    } catch {
      pushToast('error', 'No se pudo eliminar la tarea')
    } finally {
      setDeleting(false)
    }
  }, [confirmItem, pushToast, reload])

  useEffect(() => {
    // Initial load. Both calls await their requests before any setState, so the
    // updates are asynchronous — not the synchronous cascade the rule guards against.
    // At mount no filter is set, so load() takes the no-filter branch and only
    // calls setState after its awaited request (not a synchronous cascade).
    // eslint-disable-next-line react-hooks/set-state-in-effect
    void load(0, false)
    void loadChoices()
  }, [load, loadChoices])

  const filterActive = Boolean(buildFilter(filters))
  const sortActive = sort.key !== DEFAULT_SORT.key || sort.dir !== DEFAULT_SORT.dir
  const isFirstPage = pageIndex === 0
  const noResults = status === 'loaded' && items.length === 0 && isFirstPage

  const rangeStart = pageIndex * pageSize + 1
  // In filter mode `total` is the exact match count; in no-filter mode we only
  // know how many we've loaded through the current page.
  const rangeEnd =
    total != null
      ? Math.min((pageIndex + 1) * pageSize, total)
      : pageIndex * pageSize + items.length

  const setDraft = (patch: Partial<Filters>) =>
    setFilters((f) => ({ ...f, ...patch }))

  const clearAll = () => runQuery(DEFAULT_SORT, EMPTY_FILTERS)

  // Change rows-per-page: re-slice (filter mode) or re-page from the server.
  const changePageSize = (size: number) => {
    pageSizeRef.current = size
    tokensRef.current = [undefined]
    setPageSize(size)
    if (bufferRef.current !== null) {
      showBufferPage(0)
    } else {
      setStatus('loading')
      void load(0, false)
    }
  }

  return (
    <div>
      <header className="appbar">
        <span className="appbar__mark" aria-hidden="true">
          <CheckIcon />
        </span>
        <span className="appbar__title">Seguimiento de trabajo</span>
        <span className="appbar__spacer" />
        {status === 'loaded' && !noResults && (
          <span className="appbar__count">
            {total != null
              ? `${total} ${total === 1 ? 'coincidencia' : 'coincidencias'}`
              : `${rangeEnd} ${rangeEnd === 1 ? 'elemento cargado' : 'elementos cargados'}`}
          </span>
        )}
      </header>

      <main className="page">
        <div className="page__header">
          <div>
            <h1 className="page__title">Tareas</h1>
            <p className="page__subtitle">
              Haz seguimiento del progreso, las prioridades y la responsabilidad de tu equipo.
            </p>
          </div>
          <button type="button" className="btn btn--primary" onClick={openNew}>
            <PlusIcon />
            Nueva tarea
          </button>
        </div>

        <section className="card">
          {status === 'error' ? (
            <ErrorState onRetry={() => goToPage(pageIndex)} />
          ) : noResults ? (
            <EmptyState
              filtered={filterActive}
              onClear={filterActive ? clearAll : undefined}
            />
          ) : (
            <>
              <div className="toolbar">
                <div className="toolbar__left">
                  {(filterActive || sortActive) && (
                    <button type="button" className="link-btn" onClick={clearAll}>
                      Limpiar orden y filtros
                    </button>
                  )}
                </div>
                <label className="toolbar__pagesize">
                  Filas por página
                  <select
                    className="filter-input"
                    value={pageSize}
                    onChange={(e) => changePageSize(Number(e.target.value))}
                    disabled={status === 'loading'}
                  >
                    {PAGE_SIZE_OPTIONS.map((n) => (
                      <option key={n} value={n}>
                        {n}
                      </option>
                    ))}
                  </select>
                </label>
              </div>

              <div className="table-scroll">
                <table className="table">
                  <thead>
                    <tr>
                      {COLUMNS.map((col) => (
                        <th
                          key={col.key}
                          aria-sort={
                            col.sortable && sort.key === col.key
                              ? sort.dir === 'asc'
                                ? 'ascending'
                                : 'descending'
                              : undefined
                          }
                        >
                          {col.sortable ? (
                            <button
                              type="button"
                              className="th-sort"
                              onClick={() =>
                                runQuery(nextSort(sort, col.key as SortKey), filters)
                              }
                            >
                              {col.label}
                              <SortIcon
                                dir={sort.key === col.key ? sort.dir : undefined}
                              />
                            </button>
                          ) : (
                            col.label
                          )}
                        </th>
                      ))}
                    </tr>
                    <tr className="filter-row">
                      {COLUMNS.map((col) => (
                        <th key={col.key}>
                          <ColumnFilter
                            col={col}
                            filters={filters}
                            choices={{
                              Progress: choices.Progress.map((o) => o.Value),
                              Priority: choices.Priority.map((o) => o.Value),
                            }}
                            onDraft={setDraft}
                            onCommit={(nf) => runQuery(sort, nf)}
                          />
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody>
                    {status === 'loading'
                      ? Array.from({ length: 8 }).map((_, i) => <SkeletonRow key={i} />)
                      : items.map((item) => (
                          <WorkRow key={item.ID} item={item} onOpen={openEdit} />
                        ))}
                  </tbody>
                </table>
              </div>

              <div className="pagination">
                <div className="pagination__left">
                  <span className="pagination__range">
                    {status === 'loading'
                      ? 'Cargando…'
                      : items.length === 0
                        ? 'No hay más elementos'
                        : `Mostrando ${rangeStart}–${rangeEnd}${total != null ? ` de ${total}` : ''}`}
                  </span>
                </div>
                <div className="pagination__controls">
                  <button
                    type="button"
                    className="btn btn--ghost"
                    disabled={pageIndex === 0 || status === 'loading'}
                    onClick={() => goToPage(pageIndex - 1)}
                  >
                    <ChevronLeftIcon />
                    Anterior
                  </button>
                  <span className="pagination__page">Página {pageIndex + 1}</span>
                  <button
                    type="button"
                    className="btn btn--ghost"
                    disabled={!hasNext || status === 'loading'}
                    onClick={() => goToPage(pageIndex + 1)}
                  >
                    Siguiente
                    <ChevronRightIcon />
                  </button>
                </div>
              </div>
            </>
          )}
        </section>
      </main>

      {panelOpen && (
        <WorkItemPanel
          key={panelItem?.ID ?? 'new'}
          item={panelItem}
          choices={choices}
          onClose={closePanel}
          onSave={handleSave}
          onDelete={(item) => setConfirmItem(item)}
        />
      )}

      {confirmItem && (
        <ConfirmDialog
          title="¿Eliminar tarea?"
          message={`“${confirmItem.Title || 'Sin título'}” se eliminará de forma permanente. Esta acción no se puede deshacer.`}
          confirmLabel="Eliminar"
          busy={deleting}
          onCancel={() => setConfirmItem(null)}
          onConfirm={confirmDelete}
        />
      )}

      <ToastStack toasts={toasts} onDismiss={dismissToast} />
    </div>
  )
}

/* ---------- Column filter control ---------- */

function ColumnFilter({
  col,
  filters,
  choices,
  onDraft,
  onCommit,
}: {
  col: ColumnDef
  filters: Filters
  choices: { Progress: string[]; Priority: string[] }
  onDraft: (patch: Partial<Filters>) => void
  onCommit: (next: Filters) => void
}) {
  // Commit free-text/number filters on Enter or blur (keeps requests off every keystroke).
  const commitDraft = () => onCommit(filters)

  if (col.filter === 'number') {
    return (
      <input
        className="filter-input"
        type="number"
        inputMode="numeric"
        placeholder="= ID"
        value={filters.ID}
        onChange={(e) => onDraft({ ID: e.target.value })}
        onKeyDown={(e) => e.key === 'Enter' && commitDraft()}
        onBlur={commitDraft}
        aria-label="Filtrar por ID"
      />
    )
  }

  if (col.filter === 'text') {
    return (
      <input
        className="filter-input"
        type="text"
        placeholder="Empieza por…"
        value={filters.Title}
        onChange={(e) => onDraft({ Title: e.target.value })}
        onKeyDown={(e) => e.key === 'Enter' && commitDraft()}
        onBlur={commitDraft}
        aria-label="Filtrar por título"
      />
    )
  }

  if (col.filter === 'choice') {
    const key = col.key as 'Progress' | 'Priority'
    const options = choices[key]
    if (options.length > 0) {
      return (
        <select
          className="filter-input"
          value={filters[key]}
          onChange={(e) => onCommit({ ...filters, [key]: e.target.value })}
          aria-label={`Filtrar por ${col.label.toLowerCase()}`}
        >
          <option value="">Todos</option>
          {options.map((opt) => (
            <option key={opt} value={opt}>
              {opt}
            </option>
          ))}
        </select>
      )
    }
    // Fallback: free-text exact match if choices didn't load.
    return (
      <input
        className="filter-input"
        type="text"
        placeholder="Igual a…"
        value={filters[key]}
        onChange={(e) => onDraft({ [key]: e.target.value } as Partial<Filters>)}
        onKeyDown={(e) => e.key === 'Enter' && commitDraft()}
        onBlur={commitDraft}
        aria-label={`Filtrar por ${col.label.toLowerCase()}`}
      />
    )
  }

  if (col.filter === 'date') {
    return (
      <div className="filter-date">
        <select
          className="filter-input filter-input--op"
          value={filters.DueDateOp}
          onChange={(e) =>
            onCommit({ ...filters, DueDateOp: e.target.value as Filters['DueDateOp'] })
          }
          aria-label="Comparación de fecha de vencimiento"
        >
          <option value="ge">Desde</option>
          <option value="le">Hasta</option>
          <option value="eq">El</option>
        </select>
        <input
          className="filter-input"
          type="date"
          value={filters.DueDate}
          onChange={(e) => onCommit({ ...filters, DueDate: e.target.value })}
          aria-label="Filtrar por fecha de vencimiento"
        />
      </div>
    )
  }

  return null
}

/* ---------- Row ---------- */

function WorkRow({
  item,
  onOpen,
}: {
  item: WorkprogresstrackerRead
  onOpen: (item: WorkprogresstrackerRead) => void
}) {
  const categories = categoryValues(item.Category)
  const priority = item.Priority?.Value
  const progress = item.Progress?.Value
  const person = item.AssignedTo

  return (
    <tr
      className="row-clickable"
      tabIndex={0}
      onClick={() => onOpen(item)}
      onKeyDown={(e) => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault()
          onOpen(item)
        }
      }}
    >
      <td className="cell-id">{item.ID ?? <span className="cell-muted">—</span>}</td>

      <td className="cell-title">{item.Title || <span className="cell-muted">Sin título</span>}</td>

      <td>
        {categories.length > 0 ? (
          <div className="badge-group">
            {categories.map((c) => (
              <span key={c} className="badge badge--accent">
                {c}
              </span>
            ))}
          </div>
        ) : (
          <span className="cell-muted">—</span>
        )}
      </td>

      <td>
        <ProgressCell value={progress} />
      </td>

      <td>
        <PriorityBadge value={priority} />
      </td>

      <td>
        {person?.DisplayName ? (
          <div className="person">
            <Avatar name={person.DisplayName} email={person.Email} />
            <span className="person__name">{person.DisplayName}</span>
          </div>
        ) : (
          <span className="cell-muted">Sin asignar</span>
        )}
      </td>

      <td className="cell-date">{formatDate(item.DueDate)}</td>
    </tr>
  )
}

/* ---------- Cells ---------- */

// Avatar showing the Office365Users profile photo (fetched by email), with
// initials as the fallback while loading or when no photo exists.
function Avatar({ name, email, size }: { name: string; email?: string; size?: number }) {
  const photo = usePhoto(email)
  const dim = size ? { width: size, height: size } : undefined
  return (
    <span
      className="avatar"
      style={{ ...dim, ...(photo ? { backgroundImage: `url(${photo})` } : {}) }}
      aria-hidden="true"
    >
      {!photo && initials(name)}
    </span>
  )
}

function ProgressCell({ value }: { value?: string }) {
  if (!value) return <span className="cell-muted">—</span>
  const { percent, color } = progressMeta(value)
  return (
    <div className="progress">
      <span className="progress__label">{value}</span>
      <span className="progress__track">
        <span
          className="progress__bar"
          style={{ width: `${percent}%`, background: color }}
        />
      </span>
    </div>
  )
}

function PriorityBadge({ value }: { value?: string }) {
  if (!value) return <span className="cell-muted">—</span>
  const tone = priorityTone(value)
  return (
    <span className={`badge badge--${tone}`}>
      <span className="badge__dot" />
      {value}
    </span>
  )
}

/* ---------- Skeleton / states ---------- */

function SkeletonRow() {
  return (
    <tr>
      <td>
        <span className="skeleton skeleton--text" style={{ width: 32 }} />
      </td>
      <td>
        <span className="skeleton skeleton--text" style={{ width: '70%' }} />
      </td>
      <td>
        <span className="skeleton skeleton--text" style={{ width: 72, height: 20, borderRadius: 999 }} />
      </td>
      <td>
        <span className="skeleton skeleton--text" style={{ width: '50%', marginBottom: 6 }} />
        <span className="skeleton" style={{ display: 'block', width: '100%', height: 6, borderRadius: 999 }} />
      </td>
      <td>
        <span className="skeleton skeleton--text" style={{ width: 64, height: 20, borderRadius: 999 }} />
      </td>
      <td>
        <div className="person">
          <span className="skeleton skel-circle" />
          <span className="skeleton skeleton--text" style={{ width: 96 }} />
        </div>
      </td>
      <td>
        <span className="skeleton skeleton--text" style={{ width: 80 }} />
      </td>
    </tr>
  )
}

function ErrorState({ onRetry }: { onRetry: () => void }) {
  return (
    <div className="state">
      <span className="state__icon state__icon--error" aria-hidden="true">
        <AlertIcon />
      </span>
      <h2 className="state__title">No se pudieron cargar tus tareas</h2>
      <p className="state__desc">
        Algo salió mal al conectar con SharePoint. Comprueba la conexión e inténtalo de nuevo.
      </p>
      <button type="button" className="btn btn--primary" onClick={onRetry}>
        <RetryIcon />
        Volver a intentar
      </button>
    </div>
  )
}

function EmptyState({ filtered, onClear }: { filtered?: boolean; onClear?: () => void }) {
  return (
    <div className="state">
      <span className="state__icon state__icon--empty" aria-hidden="true">
        <InboxIcon />
      </span>
      <h2 className="state__title">
        {filtered ? 'No hay tareas que coincidan con tus filtros' : 'Aún no hay tareas'}
      </h2>
      <p className="state__desc">
        {filtered
          ? 'Prueba a ajustar o limpiar tus filtros para ver más resultados.'
          : 'Cuando se añadan elementos a la lista, aparecerán aquí.'}
      </p>
      {filtered && onClear && (
        <button type="button" className="btn btn--primary" onClick={onClear}>
          Limpiar filtros
        </button>
      )}
    </div>
  )
}

/* ---------- Slide-over CRUD panel ---------- */

function WorkItemPanel({
  item,
  choices,
  onClose,
  onSave,
  onDelete,
}: {
  item: WorkprogresstrackerRead | null
  choices: ChoiceSets
  onClose: () => void
  onSave: (values: FormValues) => Promise<boolean>
  onDelete: (item: WorkprogresstrackerRead) => void
}) {
  const editing = item?.ID != null
  const [form, setForm] = useState<FormValues>(() => initForm(item))
  const [saving, setSaving] = useState(false)
  const [titleError, setTitleError] = useState(false)

  const set = <K extends keyof FormValues>(key: K, value: FormValues[K]) =>
    setForm((f) => ({ ...f, [key]: value }))

  const toggleCategory = (value: string) =>
    setForm((f) => ({
      ...f,
      Categories: f.Categories.includes(value)
        ? f.Categories.filter((c) => c !== value)
        : [...f.Categories, value],
    }))

  const submit = async (e: { preventDefault: () => void }) => {
    e.preventDefault()
    if (!form.Title.trim()) {
      setTitleError(true)
      return
    }
    setSaving(true)
    const ok = await onSave(form)
    if (!ok) setSaving(false) // success unmounts the panel; on error keep it open
  }

  return (
    <div className="overlay" onClick={onClose}>
      <aside
        className="panel"
        role="dialog"
        aria-modal="true"
        aria-label={editing ? 'Editar tarea' : 'Nueva tarea'}
        onClick={(e) => e.stopPropagation()}
      >
        <header className="panel__header">
          <h2 className="panel__title">{editing ? 'Editar tarea' : 'Nueva tarea'}</h2>
          <button type="button" className="icon-btn" onClick={onClose} aria-label="Cerrar">
            <CloseIcon />
          </button>
        </header>

        <form className="panel__body" onSubmit={submit} id="work-item-form">
          <div className="field">
            <label className="label" htmlFor="f-title">
              Título <span className="req">*</span>
            </label>
            <input
              id="f-title"
              className={`input${titleError ? ' input--error' : ''}`}
              value={form.Title}
              onChange={(e) => {
                set('Title', e.target.value)
                if (titleError) setTitleError(false)
              }}
              placeholder="¿Qué necesita hacerse?"
              autoFocus
            />
            {titleError && <span className="field-error">El título es obligatorio.</span>}
          </div>

          <div className="field">
            <label className="label" htmlFor="f-desc">
              Descripción
            </label>
            <textarea
              id="f-desc"
              className="input textarea"
              value={form.Description}
              onChange={(e) => set('Description', e.target.value)}
              placeholder="Añade más detalle…"
              rows={4}
            />
          </div>

          <div className="field">
            <span className="label">Categoría</span>
            {choices.Category.length > 0 ? (
              <div className="chip-group">
                {choices.Category.map((opt) => {
                  const on = form.Categories.includes(opt.Value)
                  return (
                    <button
                      type="button"
                      key={opt.Value}
                      className={`chip${on ? ' chip--on' : ''}`}
                      aria-pressed={on}
                      onClick={() => toggleCategory(opt.Value)}
                    >
                      {opt.Value}
                    </button>
                  )
                })}
              </div>
            ) : (
              <span className="cell-muted">No hay categorías disponibles</span>
            )}
          </div>

          <div className="field-row">
            <div className="field">
              <label className="label" htmlFor="f-progress">
                Progreso
              </label>
              <select
                id="f-progress"
                className="input"
                value={form.Progress}
                onChange={(e) => set('Progress', e.target.value)}
              >
                <option value="">—</option>
                {choices.Progress.map((o) => (
                  <option key={o.Value} value={o.Value}>
                    {o.Value}
                  </option>
                ))}
              </select>
            </div>

            <div className="field">
              <label className="label" htmlFor="f-priority">
                Prioridad
              </label>
              <select
                id="f-priority"
                className="input"
                value={form.Priority}
                onChange={(e) => set('Priority', e.target.value)}
              >
                <option value="">—</option>
                {choices.Priority.map((o) => (
                  <option key={o.Value} value={o.Value}>
                    {o.Value}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div className="field">
            <span className="label">Asignado a</span>
            <PeoplePicker
              value={form.Assignee}
              onChange={(a) => set('Assignee', a)}
            />
          </div>

          <div className="field-row">
            <div className="field">
              <label className="label" htmlFor="f-start">
                Fecha de inicio
              </label>
              <input
                id="f-start"
                type="date"
                className="input"
                value={form.StartDate}
                onChange={(e) => set('StartDate', e.target.value)}
              />
            </div>

            <div className="field">
              <label className="label" htmlFor="f-due">
                Fecha de vencimiento
              </label>
              <input
                id="f-due"
                type="date"
                className="input"
                value={form.DueDate}
                onChange={(e) => set('DueDate', e.target.value)}
              />
            </div>
          </div>
        </form>

        <footer className="panel__footer">
          {editing ? (
            <button
              type="button"
              className="btn btn--danger-ghost"
              onClick={() => onDelete(item!)}
              disabled={saving}
            >
              <TrashIcon />
              Eliminar
            </button>
          ) : (
            <span />
          )}
          <div className="panel__footer-right">
            <button type="button" className="btn btn--ghost" onClick={onClose} disabled={saving}>
              Cancelar
            </button>
            <button
              type="submit"
              form="work-item-form"
              className="btn btn--primary"
              disabled={saving}
            >
              {saving && <Spinner />}
              {editing ? 'Guardar cambios' : 'Crear tarea'}
            </button>
          </div>
        </footer>
      </aside>
    </div>
  )
}

/* ---------- People picker (Office365Users) ---------- */

function PeoplePicker({
  value,
  onChange,
}: {
  value: Assignee | null
  onChange: (a: Assignee | null) => void
}) {
  const [term, setTerm] = useState('')
  const [results, setResults] = useState<User[]>([])
  const [open, setOpen] = useState(false)
  const [loading, setLoading] = useState(false)
  const timerRef = useRef<number | undefined>(undefined)

  useEffect(() => () => window.clearTimeout(timerRef.current), [])

  const search = (q: string) => {
    setTerm(q)
    window.clearTimeout(timerRef.current)
    if (!q.trim()) {
      setResults([])
      setOpen(false)
      return
    }
    setOpen(true)
    setLoading(true)
    timerRef.current = window.setTimeout(async () => {
      try {
        const res = await Office365UsersService.SearchUser(q, 12)
        setResults(Array.isArray(res.data) ? res.data : [])
      } catch {
        setResults([])
      } finally {
        setLoading(false)
      }
    }, 300)
  }

  const pick = (u: User) => {
    const email = u.Mail || u.UserPrincipalName || ''
    onChange({
      claims: claimFromEmail(email),
      displayName: u.DisplayName || email || 'Sin nombre',
      email,
    })
    setTerm('')
    setResults([])
    setOpen(false)
  }

  if (value) {
    return (
      <div className="picker-selected">
        <Avatar name={value.displayName} email={value.email} size={32} />
        <div className="picker-selected__info">
          <span className="picker-selected__name">{value.displayName}</span>
          {value.email && <span className="picker-selected__email">{value.email}</span>}
        </div>
        <button
          type="button"
          className="icon-btn icon-btn--sm"
          onClick={() => onChange(null)}
          aria-label="Quitar asignación"
        >
          <CloseIcon />
        </button>
      </div>
    )
  }

  return (
    <div className="picker">
      <input
        className="input"
        placeholder="Buscar personas…"
        value={term}
        onChange={(e) => search(e.target.value)}
        onFocus={() => term.trim() && setOpen(true)}
      />
      {open && (
        <div className="picker-menu">
          {loading ? (
            <div className="picker-empty">Buscando…</div>
          ) : results.length === 0 ? (
            <div className="picker-empty">No hay personas que coincidan</div>
          ) : (
            results.map((u) => (
              <button
                type="button"
                key={u.Id}
                className="picker-option"
                onClick={() => pick(u)}
              >
                <Avatar
                  name={u.DisplayName || ''}
                  email={u.Mail || u.UserPrincipalName}
                  size={32}
                />
                <div className="picker-option__info">
                  <span className="picker-option__name">{u.DisplayName}</span>
                  <span className="picker-option__email">
                    {u.Mail || u.UserPrincipalName}
                  </span>
                </div>
              </button>
            ))
          )}
        </div>
      )}
    </div>
  )
}

/* ---------- Confirmation dialog ---------- */

function ConfirmDialog({
  title,
  message,
  confirmLabel,
  busy,
  onCancel,
  onConfirm,
}: {
  title: string
  message: string
  confirmLabel: string
  busy?: boolean
  onCancel: () => void
  onConfirm: () => void
}) {
  return (
    <div className="modal-overlay" onClick={onCancel}>
      <div
        className="modal"
        role="alertdialog"
        aria-modal="true"
        aria-label={title}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="modal__icon" aria-hidden="true">
          <AlertIcon />
        </div>
        <h2 className="modal__title">{title}</h2>
        <p className="modal__message">{message}</p>
        <div className="modal__actions">
          <button type="button" className="btn btn--ghost" onClick={onCancel} disabled={busy}>
            Cancelar
          </button>
          <button type="button" className="btn btn--danger" onClick={onConfirm} disabled={busy}>
            {busy && <Spinner />}
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  )
}

/* ---------- Toasts ---------- */

function ToastStack({
  toasts,
  onDismiss,
}: {
  toasts: ToastItem[]
  onDismiss: (id: number) => void
}) {
  return (
    <div className="toast-stack" role="region" aria-live="polite">
      {toasts.map((t) => (
        <div key={t.id} className={`toast toast--${t.kind}`}>
          <span className="toast__icon" aria-hidden="true">
            {t.kind === 'success' ? <CheckIcon /> : <AlertIcon />}
          </span>
          <span className="toast__msg">{t.message}</span>
          <button
            type="button"
            className="toast__close"
            onClick={() => onDismiss(t.id)}
            aria-label="Cerrar"
          >
            <CloseIcon />
          </button>
        </div>
      ))}
    </div>
  )
}

/* ---------- Helpers ---------- */

// Category is a multi-select choice, so it comes back as an array of
// { Value, Id } at runtime even though the generated model types it as a
// single object. Normalize to a list of display values.
function categoryValues(category: WorkprogresstrackerRead['Category']): string[] {
  if (!category) return []
  const arr = Array.isArray(category) ? category : [category]
  return arr
    .map((c) => (c as { Value?: string })?.Value)
    .filter((v): v is string => typeof v === 'string' && v.length > 0)
}

function initials(name: string): string {
  const parts = name.trim().split(/\s+/)
  const first = parts[0]?.[0] ?? ''
  const last = parts.length > 1 ? parts[parts.length - 1][0] : ''
  return (first + last).toUpperCase()
}

function formatDate(value?: string): string {
  if (!value) return '—'
  // Date-only fields come back like "2026-06-25" or "2026-06-25T00:00:00Z".
  // Build a LOCAL date from the calendar parts so it doesn't shift a day when
  // rendered in a timezone behind UTC (e.g. June 25 showing as June 24).
  const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(value)
  const d = m
    ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]))
    : new Date(value)
  if (Number.isNaN(d.getTime())) return '—'
  return d.toLocaleDateString(undefined, { year: 'numeric', month: 'short', day: 'numeric' })
}

function priorityTone(value: string): 'red' | 'amber' | 'sky' | 'neutral' {
  const v = value.toLowerCase()
  if (v.includes('high') || v.includes('urgent') || v.includes('critical')) return 'red'
  if (v.includes('med')) return 'amber'
  if (v.includes('low')) return 'sky'
  return 'neutral'
}

function progressMeta(value: string): { percent: number; color: string } {
  const v = value.toLowerCase()
  if (v.includes('complet') || v.includes('done') || v.includes('finish'))
    return { percent: 100, color: 'var(--green-600)' }
  if (v.includes('progress') || v.includes('doing') || v.includes('active'))
    return { percent: 55, color: 'var(--accent-600)' }
  if (v.includes('hold') || v.includes('block') || v.includes('wait'))
    return { percent: 35, color: 'var(--amber-600)' }
  if (v.includes('review') || v.includes('test'))
    return { percent: 80, color: 'var(--sky-600)' }
  if (v.includes('not') || v.includes('start') || v.includes('new') || v.includes('todo'))
    return { percent: 8, color: 'var(--neutral-400)' }
  return { percent: 50, color: 'var(--accent-600)' }
}

/* ---------- Icons (inline SVG, no deps) ---------- */

function CheckIcon() {
  return (
    <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
      <path d="M20 6 9 17l-5-5" />
    </svg>
  )
}

function SortIcon({ dir }: { dir?: SortDir }) {
  if (dir === 'asc') {
    return (
      <svg className="sort-ind sort-ind--active" width="14" height="14" viewBox="0 0 24 24"
        fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
        <path d="m18 15-6-6-6 6" />
      </svg>
    )
  }
  if (dir === 'desc') {
    return (
      <svg className="sort-ind sort-ind--active" width="14" height="14" viewBox="0 0 24 24"
        fill="none" stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
        <path d="m6 9 6 6 6-6" />
      </svg>
    )
  }
  return (
    <svg className="sort-ind" width="14" height="14" viewBox="0 0 24 24"
      fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="m8 9 4-4 4 4" />
      <path d="m16 15-4 4-4-4" />
    </svg>
  )
}

function AlertIcon() {
  return (
    <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="M10.29 3.86 1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0Z" />
      <line x1="12" y1="9" x2="12" y2="13" />
      <line x1="12" y1="17" x2="12.01" y2="17" />
    </svg>
  )
}

function RetryIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="M3 12a9 9 0 1 0 3-6.7L3 8" />
      <path d="M3 3v5h5" />
    </svg>
  )
}

function ChevronLeftIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="m15 18-6-6 6-6" />
    </svg>
  )
}

function ChevronRightIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="m9 18 6-6-6-6" />
    </svg>
  )
}

function InboxIcon() {
  return (
    <svg width="26" height="26" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="M22 12h-6l-2 3h-4l-2-3H2" />
      <path d="M5.45 5.11 2 12v6a2 2 0 0 0 2 2h16a2 2 0 0 0 2-2v-6l-3.45-6.89A2 2 0 0 0 16.76 4H7.24a2 2 0 0 0-1.79 1.11Z" />
    </svg>
  )
}

function PlusIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2.5" strokeLinecap="round" strokeLinejoin="round">
      <path d="M12 5v14M5 12h14" />
    </svg>
  )
}

function CloseIcon() {
  return (
    <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="M18 6 6 18M6 6l12 12" />
    </svg>
  )
}

function TrashIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="2" strokeLinecap="round" strokeLinejoin="round">
      <path d="M3 6h18M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2m3 0v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6" />
      <path d="M10 11v6M14 11v6" />
    </svg>
  )
}

function Spinner() {
  return (
    <svg className="spinner" width="16" height="16" viewBox="0 0 24 24" fill="none"
      stroke="currentColor" strokeWidth="2.5" strokeLinecap="round" aria-hidden="true">
      <path d="M21 12a9 9 0 1 1-6.219-8.56" />
    </svg>
  )
}

export default App
