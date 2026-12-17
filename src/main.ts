import { PGlite } from '@electric-sql/pglite';
import initSqlJs from 'sql.js';
import sqlWasmUrl from 'sql.js/dist/sql-wasm.wasm?url';
import { LANGUAGES, detectLanguage, translate, type Language, type MessageKey } from './i18n';
import { toCsv, toCsvFile } from './lib/csv';
import { decodeText } from './lib/encoding';
import { exportCsv, exportSql } from './lib/export';
import { clearDatabase, importCsv, importSql, type ImportReport } from './lib/import';
import { importSqlite } from './lib/import-sqlite';
import { isReadOnly, runSql, type ResultSet } from './lib/query';
import {
  ReferencedError,
  allRows,
  browse,
  deleteRow,
  insertRow,
  undoChange,
  updateRow,
  type BrowseOptions,
  type Change,
  type Row,
} from './lib/rows';
import { readSchema, tableKey, type Table } from './lib/schema';
import { diagramView } from './ui/diagram';
import { dialog, download, h } from './ui/dom';
import { createSheetView, type SheetView } from './ui/sheet';
import './style.css';

type View = 'diagram' | 'rows' | 'sql' | 'sheet';
const VIEWS: View[] = ['diagram', 'rows', 'sql', 'sheet'];
const PAGE_SIZE = 50;
const MAX_RESULT_ROWS = 1000;
const LANGUAGE_KEY = 'tc-db:lang';

const root = document.querySelector<HTMLDivElement>('#app')!;

let lang: Language = detectLanguage(localStorage.getItem(LANGUAGE_KEY), navigator.language);
let db: PGlite;
let tables: Table[] = [];
let view: View = 'diagram';
let selected: string | null = null;
let options: BrowseOptions = freshOptions();
let page: { rows: Row[]; total: number } = { rows: [], total: 0 };
let history: Change[] = [];
let sqlText = '';
let results: ResultSet[] = [];
let sqlError = '';
let busy = false;
let sheetView: SheetView | null = null;

const status = h('p', { class: 'status', role: 'status', 'aria-live': 'polite' });

function freshOptions(): BrowseOptions {
  return { page: 0, pageSize: PAGE_SIZE, filter: '', filterColumn: null, sort: null };
}

const t = (key: MessageKey, values?: Record<string, string | number>): string => translate(lang, key, values);
const confirmAction = (message: MessageKey): Promise<boolean> => dialog(t(message), [], t('ok'), t('cancel'));
const currentTable = (): Table | undefined => tables.find((x) => tableKey(x.schema, x.name) === selected);
const displayName = (x: Table): string => (x.schema === 'public' ? x.name : `${x.schema}.${x.name}`);

const describeError = (e: unknown): string => {
  if (e instanceof ReferencedError) return t('referenced', { table: e.table });
  return e instanceof Error ? e.message : String(e);
};

/** One database task at a time; errors are announced. */
async function task(work: () => Promise<void>): Promise<void> {
  if (busy) return;
  busy = true;
  root.setAttribute('aria-busy', 'true');
  status.classList.remove('error');
  status.textContent = t('loading');
  try {
    // Let the status paint before PostgreSQL occupies the main thread.
    await new Promise((resolve) => setTimeout(resolve, 20));
    await work();
    if (status.textContent === t('loading')) status.textContent = '';
  } catch (e) {
    status.classList.add('error');
    status.textContent = describeError(e);
  } finally {
    busy = false;
    root.removeAttribute('aria-busy');
  }
}

async function refresh(): Promise<void> {
  tables = await readSchema(db);
  if (!currentTable()) {
    selected = tables[0] ? tableKey(tables[0].schema, tables[0].name) : null;
    options = freshOptions();
  }
  await loadPage();
  render();
}

async function loadPage(): Promise<void> {
  const table = currentTable();
  if (!table) {
    page = { rows: [], total: 0 };
    return;
  }
  page = await browse(db, table, options);
  const last = Math.max(0, Math.ceil(page.total / PAGE_SIZE) - 1);
  if (options.page > last) {
    options.page = last;
    page = await browse(db, table, options);
  }
}

const reload = (): Promise<void> =>
  task(async () => {
    await loadPage();
    render();
  });

// --- import / export ---

async function importFile(file: File): Promise<void> {
  const head = new TextDecoder().decode(await file.slice(0, 16).arrayBuffer());
  if (head.startsWith('PGDMP')) throw new Error(t('customFormat'));
  let report: ImportReport | null = null;
  try {
    if (head === 'SQLite format 3\0') {
      const sqlJs = await initSqlJs({ locateFile: () => sqlWasmUrl });
      report = await importSqlite(db, sqlJs, new Uint8Array(await file.arrayBuffer()));
    } else if (/\.csv$/i.test(file.name)) {
      await importCsv(db, file.name, decodeText(new Uint8Array(await file.arrayBuffer())).text);
      status.textContent = t('done');
    } else {
      report = await importSql(db, await file.text());
    }
  } finally {
    history = [];
    await refresh();
  }
  if (!report) return;
  const summary = t('imported', { ok: report.executed, skipped: report.skipped, failed: report.errors.length });
  status.textContent = summary;
  if (report.errors.length) {
    const list = h(
      'ul',
      { class: 'errors' },
      ...report.errors.slice(0, 50).map((e) => h('li', {}, h('code', {}, e.sql), h('br'), e.message)),
    );
    void dialog(summary, [list], t('close'), null);
  }
}

function pickFile(input: HTMLInputElement): void {
  const file = input.files?.[0];
  input.value = '';
  if (!file) return;
  void task(async () => {
    if (tables.length && !(await confirmAction('confirmImport'))) return;
    await importFile(file);
  });
}

// --- row editing ---

async function rowForm(table: Table, row: Row | null): Promise<Row | null> {
  const fields = table.columns
    .filter((c) => !c.generated && !(row && c.identity === 'a'))
    .map((column, i) => {
      const original = row?.[column.name] ?? null;
      const mode = h(
        'select',
        { 'aria-label': `${column.name}: ${t('value')} / NULL` },
        !row && h('option', { value: 'default' }, t('defaultValue')),
        h('option', { value: 'value' }, t('value')),
        h('option', { value: 'null' }, 'NULL'),
      );
      mode.value = !row ? 'default' : original === null ? 'null' : 'value';
      let dirty = false;
      const input = h('textarea', {
        id: `field-${i}`,
        rows: 1,
        oninput: () => {
          dirty = true;
          mode.value = 'value';
        },
      });
      input.value = original ?? '';
      const element = h(
        'div',
        { class: 'field' },
        h('label', { for: `field-${i}` }, column.name, ' ', h('small', {}, column.type)),
        input,
        mode,
      );
      /** `undefined` leaves the column untouched. */
      const read = (): string | null | undefined => {
        if (mode.value === 'default') return undefined;
        const value = mode.value === 'null' ? null : input.value;
        if (!row) return value;
        const unchanged = value === original || (value !== null && original !== null && !dirty);
        // A textarea rewrites line endings, so untouched text is never sent back.
        return unchanged ? undefined : value;
      };
      return { name: column.name, element, read };
    });

  const title = row ? t('editRow') : t('addRow');
  if (!(await dialog(title, fields.map((f) => f.element), t('save'), t('cancel')))) return null;
  const values: Row = {};
  for (const field of fields) {
    const value = field.read();
    if (value !== undefined) values[field.name] = value;
  }
  return values;
}

function editRow(table: Table, row: Row | null): void {
  void task(async () => {
    const values = await rowForm(table, row);
    if (!values || (row && !Object.keys(values).length)) return;
    if (!(await confirmAction(row ? 'confirmUpdate' : 'confirmInsert'))) return;
    history.push(row ? await updateRow(db, tables, table, row, values) : await insertRow(db, table, values));
    await refresh();
    status.textContent = t('done');
  });
}

function removeRow(table: Table, row: Row): void {
  void task(async () => {
    if (!(await confirmAction('confirmDelete'))) return;
    history.push(await deleteRow(db, tables, table, row));
    await refresh();
    status.textContent = t('done');
  });
}

function undo(): void {
  void task(async () => {
    const change = history.at(-1);
    if (!change || !(await confirmAction('confirmUndo'))) return;
    await undoChange(db, tables, change);
    history.pop();
    await refresh();
    status.textContent = t('done');
  });
}

// --- views ---

function dataTable(columns: Node[], rows: Node[]): HTMLElement {
  return h(
    'div',
    { class: 'scroll' },
    h('table', {}, h('thead', {}, h('tr', {}, ...columns)), h('tbody', {}, ...rows)),
  );
}

const valueCell = (value: string | null): HTMLElement =>
  value === null
    ? h('td', { class: 'null' }, 'NULL')
    : h('td', {}, value.length > 200 ? `${value.slice(0, 200)}…` : value);

function rowsView(): Node[] {
  const table = currentTable()!;
  const picker = h(
    'select',
    {
      'aria-label': t('table'),
      'data-key': 'table',
      onchange: () => {
        selected = picker.value;
        options = freshOptions();
        void reload();
      },
    },
    ...tables.map((x) => h('option', { value: tableKey(x.schema, x.name) }, displayName(x))),
  );
  picker.value = selected!;

  const filter = h('input', { type: 'search', 'aria-label': t('filter'), placeholder: t('filter'), 'data-key': 'filter' });
  filter.value = options.filter;
  const filterColumn = h(
    'select',
    { 'aria-label': t('column'), 'data-key': 'filter-column' },
    h('option', { value: '' }, t('allColumns')),
    ...table.columns.map((c) => h('option', { value: c.name }, c.name)),
  );
  filterColumn.value = options.filterColumn ?? '';
  const search = h(
    'form',
    {
      role: 'search',
      onsubmit: (event) => {
        event.preventDefault();
        options = { ...options, page: 0, filter: filter.value, filterColumn: filterColumn.value || null };
        void reload();
      },
    },
    filter,
    filterColumn,
    h('button', {}, t('filter')),
  );

  const headers = table.columns.map((c) => {
    const active = options.sort?.column === c.name ? options.sort.dir : null;
    return h(
      'th',
      { scope: 'col', 'aria-sort': active === 'asc' ? 'ascending' : active === 'desc' ? 'descending' : 'none' },
      h(
        'button',
        {
          'data-key': `sort:${c.name}`,
          onclick: () => {
            // ascending → descending → default order
            options.sort =
              active === 'desc' ? null : { column: c.name, dir: active === 'asc' ? 'desc' : 'asc' };
            options.page = 0;
            void reload();
          },
        },
        c.name,
        active === 'asc' ? ' ▲' : active === 'desc' ? ' ▼' : '',
      ),
    );
  });

  const body = page.rows.map((row, i) =>
    h(
      'tr',
      {},
      h(
        'td',
        { class: 'row-actions' },
        h(
          'button',
          {
            'aria-label': `${t('edit')} ${i + 1}`,
            title: t('edit'),
            'data-key': `edit:${i}`,
            onclick: () => editRow(table, row),
          },
          '✎',
        ),
        h(
          'button',
          {
            'aria-label': `${t('remove')} ${i + 1}`,
            title: t('remove'),
            'data-key': `remove:${i}`,
            onclick: () => removeRow(table, row),
          },
          '✕',
        ),
      ),
      ...table.columns.map((c) => valueCell(row[c.name] ?? null)),
    ),
  );

  const pages = Math.max(1, Math.ceil(page.total / PAGE_SIZE));
  const turn = (delta: number): void => {
    options.page += delta;
    void reload();
  };

  return [
    h(
      'div',
      { class: 'toolbar' },
      picker,
      search,
      h('button', { 'data-key': 'add', onclick: () => editRow(table, null) }, t('addRow')),
      h(
        'button',
        {
          onclick: () =>
            void task(async () =>
              download(`${displayName(table)}.csv`, await exportCsv(db, table), 'text/csv;charset=utf-8'),
            ),
        },
        t('exportCsv'),
      ),
      sheetView &&
        h('button', { 'data-key': 'open-sheet', onclick: () => openTableInSheet(table) }, t('openInSheet')),
    ),
    dataTable([h('th', { scope: 'col' }, h('span', { class: 'sr-only' }, t('actions'))), ...headers], body),
    h(
      'div',
      { class: 'toolbar' },
      h('button', { 'data-key': 'prev', disabled: options.page === 0, onclick: () => turn(-1) }, t('prev')),
      h('span', {}, t('pageInfo', { page: options.page + 1, pages, total: page.total })),
      h('button', { 'data-key': 'next', disabled: options.page + 1 >= pages, onclick: () => turn(1) }, t('next')),
    ),
  ];
}

function execute(): void {
  const sql = sqlText.trim();
  if (!sql) return;
  void task(async () => {
    sqlError = '';
    results = [];
    let writes = false;
    try {
      writes = !isReadOnly(sql);
      if (writes && !(await confirmAction('confirmSql'))) return;
      results = await runSql(db, sql);
      status.textContent = t('done');
    } catch (e) {
      sqlError = describeError(e);
    }
    // Undo entries may no longer match the data.
    if (writes) history = [];
    await refresh();
  });
}

function sqlView(): Node[] {
  const editor = h('textarea', {
    class: 'editor',
    'aria-label': 'SQL',
    'data-key': 'editor',
    rows: 8,
    spellcheck: 'false',
    oninput: () => (sqlText = editor.value),
    onkeydown: (event) => {
      const e = event as KeyboardEvent;
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        execute();
      }
    },
  });
  editor.value = sqlText;

  const output = results.flatMap((result): HTMLElement[] => {
    if (!result.columns.length) return [h('p', {}, t('affected', { n: result.affected }))];
    return [
      h(
        'div',
        { class: 'toolbar' },
        result.rows.length > MAX_RESULT_ROWS && h('span', {}, t('truncated', { n: MAX_RESULT_ROWS })),
        h(
          'button',
          {
            onclick: () =>
              download('result.csv', toCsvFile([result.columns, ...result.rows]), 'text/csv;charset=utf-8'),
          },
          t('exportCsv'),
        ),
        sheetView &&
          h(
            'button',
            {
              onclick: () => {
                sheetView!.addSheetFromRows('SQL', result.columns, result.rows);
                show('sheet');
              },
            },
            t('openInSheet'),
          ),
      ),
      dataTable(
        result.columns.map((c) => h('th', { scope: 'col' }, c)),
        result.rows.slice(0, MAX_RESULT_ROWS).map((row) => h('tr', {}, ...row.map(valueCell))),
      ),
    ];
  });

  return [
    editor,
    h('div', { class: 'toolbar' }, h('button', { class: 'primary', 'data-key': 'run', onclick: execute }, t('run'))),
    ...(sqlError ? [h('pre', { class: 'error', role: 'alert' }, sqlError)] : []),
    ...output,
  ];
}

function show(next: View): void {
  view = next;
  render();
}

function tabs(): HTMLElement {
  return h(
    'div',
    {
      role: 'tablist',
      'aria-label': t('views'),
      onkeydown: (event) => {
        const { key } = event as KeyboardEvent;
        const step = key === 'ArrowRight' ? 1 : key === 'ArrowLeft' ? -1 : 0;
        if (!step) return;
        show(VIEWS[(VIEWS.indexOf(view) + step + VIEWS.length) % VIEWS.length]!);
        root.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.focus();
      },
    },
    ...VIEWS.map((v) =>
      h(
        'button',
        {
          role: 'tab',
          id: `tab-${v}`,
          'data-key': `tab:${v}`,
          'aria-selected': String(v === view),
          'aria-controls': 'panel',
          tabindex: v === view ? 0 : -1,
          onclick: () => show(v),
        },
        t(v),
      ),
    ),
  );
}

let renderedView: View | null = null;

function render(): void {
  const focused = (document.activeElement as HTMLElement | null)?.dataset?.key;
  document.documentElement.lang = lang;

  const file = h('input', {
    type: 'file',
    class: 'sr-only',
    accept: '.sql,.csv,.db,.sqlite,.sqlite3',
    'data-key': 'import',
    onchange: () => pickFile(file),
  });
  const language = h(
    'select',
    {
      'aria-label': t('language'),
      'data-key': 'language',
      onchange: () => {
        lang = language.value as Language;
        localStorage.setItem(LANGUAGE_KEY, lang);
        render();
      },
    },
    ...Object.entries(LANGUAGES).map(([value, label]) => h('option', { value }, label)),
  );
  language.value = lang;

  const header = h(
    'header',
    {},
    h('h1', {}, 'TC DB'),
    h('label', { class: 'button primary' }, t('import'), file),
    h(
      'button',
      {
        'data-key': 'export',
        disabled: !tables.length,
        onclick: () => void task(async () => download('tc-db.sql', await exportSql(db), 'application/sql')),
      },
      t('exportSql'),
    ),
    h('button', { 'data-key': 'undo', disabled: !history.length, onclick: undo }, t('undo')),
    h(
      'button',
      {
        'data-key': 'clear',
        onclick: () =>
          void task(async () => {
            if (!(await confirmAction('confirmClear'))) return;
            await clearDatabase(db);
            history = [];
            results = [];
            await refresh();
          }),
      },
      t('clear'),
    ),
    language,
  );

  let content: Node[];
  if (view === 'sql') content = sqlView();
  else if (view === 'sheet') content = sheetView ? [sheetView.element] : [h('p', { class: 'empty' }, t('loading'))];
  else if (!tables.length) content = [h('p', { class: 'empty' }, t('empty'))];
  else if (view === 'rows') content = rowsView();
  else {
    content = [
      diagramView(tables, t('diagram'), (table) => {
        selected = tableKey(table.schema, table.name);
        options = freshOptions();
        view = 'rows';
        void reload();
      }),
    ];
  }

  const panel = h(
    'main',
    // Animate only when switching views, not on every redraw.
    { id: 'panel', role: 'tabpanel', 'aria-labelledby': `tab-${view}`, class: view !== renderedView ? 'enter' : '' },
    ...content,
  );
  renderedView = view;
  root.replaceChildren(header, tabs(), status, panel);
  if (view === 'sheet') sheetView?.update();
  if (focused) root.querySelector<HTMLElement>(`[data-key="${CSS.escape(focused)}"]`)?.focus({ preventScroll: true });
}

// --- spreadsheet ---

function openTableInSheet(table: Table): void {
  void task(async () => {
    const rows = await allRows(db, table);
    const names = table.columns.map((c) => c.name);
    sheetView?.addSheetFromRows(
      table.name,
      names,
      rows.map((row) => names.map((n) => row[n] ?? null)),
    );
    view = 'sheet';
    render();
  });
}

async function startSheets(): Promise<void> {
  sheetView = await createSheetView({
    t,
    announce: (text, error = false) => {
      status.classList.toggle('error', error);
      status.textContent = text;
    },
    confirm: confirmAction,
    tables: () => (db ? tables.map((x) => [tableKey(x.schema, x.name), displayName(x)]) : []),
    loadTable: (key) => {
      const table = tables.find((x) => tableKey(x.schema, x.name) === key);
      if (table) openTableInSheet(table);
    },
    saveAsTable: (name, rows) =>
      void task(async () => {
        if (!db) throw new Error(t('noDatabase'));
        const created = await importCsv(db, `${name}.csv`, toCsv(rows));
        await refresh();
        status.textContent = t('tableCreated', { name: created });
      }),
  });
}

/** Two tabs writing the same stored database would corrupt it. */
function acquireLock(): Promise<boolean> {
  if (!navigator.locks) return Promise.resolve(true);
  return new Promise((resolve) => {
    void navigator.locks.request('tc-db', { ifAvailable: true }, (lock) => {
      resolve(lock !== null);
      return lock ? new Promise<never>(() => {}) : undefined;
    });
  });
}

/** Explains that the app is open elsewhere; resolves once a retry gets the lock. */
async function waitForRetry(): Promise<void> {
  const retry = h('button', { type: 'button', class: 'primary' }, t('retry'));
  status.textContent = t('locked');
  root.replaceChildren(h('h1', {}, 'TC DB'), status, h('div', { class: 'toolbar' }, retry));
  for (;;) {
    // One attempt at a time: a double click must not compete with itself for the lock.
    await new Promise((resolve) => retry.addEventListener('click', resolve, { once: true }));
    status.textContent = t('loading');
    if (await acquireLock()) break;
    status.textContent = t('stillLocked');
  }
  root.replaceChildren(status);
}

async function start(): Promise<void> {
  document.documentElement.lang = lang;
  root.replaceChildren(status);
  if (!(await acquireLock())) await waitForRetry();
  // Sheets live in their own storage, so they work even if the database cannot start.
  await startSheets().catch((e: unknown) => console.error(e));
  await task(async () => {
    db = await PGlite.create('idb://tc-db');
    void navigator.storage?.persist?.();
    await refresh();
  });
  if (!db) render();
}

void start();
