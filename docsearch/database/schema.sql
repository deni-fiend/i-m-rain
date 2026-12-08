PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS files (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name TEXT NOT NULL,
    file_path TEXT NOT NULL,
    path_key TEXT NOT NULL UNIQUE,
    file_ext TEXT NOT NULL,
    file_type TEXT NOT NULL
        CHECK(file_type IN ('document', 'spreadsheet')),
    file_size INTEGER NOT NULL DEFAULT 0,
    mtime_ns INTEGER,
    modified_time TEXT,
    sha256 TEXT,
    parser_name TEXT,
    parser_version TEXT,
    status TEXT NOT NULL DEFAULT 'pending',
    indexed_at TEXT,
    error_message TEXT,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
);

CREATE INDEX IF NOT EXISTS idx_files_sha256
ON files(sha256);

CREATE INDEX IF NOT EXISTS idx_files_type_status
ON files(file_type, status);


CREATE TABLE IF NOT EXISTS document_chunks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER NOT NULL,
    chunk_no INTEGER NOT NULL,
    chunk_type TEXT NOT NULL DEFAULT 'text',
    page_no INTEGER,
    paragraph_no INTEGER,
    heading_path TEXT,
    content TEXT NOT NULL,
    normalized_content TEXT,
    source_locator_json TEXT,
    char_start INTEGER,
    char_end INTEGER,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE,
    UNIQUE(file_id, chunk_no)
);

CREATE INDEX IF NOT EXISTS idx_chunks_file
ON document_chunks(file_id);

CREATE INDEX IF NOT EXISTS idx_chunks_page
ON document_chunks(file_id, page_no);


CREATE TABLE IF NOT EXISTS spreadsheet_sheets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER NOT NULL,
    sheet_name TEXT NOT NULL,
    sheet_order INTEGER,
    header_row INTEGER,
    headers_json TEXT,
    max_row INTEGER,
    max_column INTEGER,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE,
    UNIQUE(file_id, sheet_name)
);


CREATE TABLE IF NOT EXISTS spreadsheet_rows (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sheet_id INTEGER NOT NULL,
    row_number INTEGER NOT NULL,
    row_data_json TEXT,
    row_text TEXT,
    normalized_row_text TEXT,
    FOREIGN KEY(sheet_id)
        REFERENCES spreadsheet_sheets(id) ON DELETE CASCADE,
    UNIQUE(sheet_id, row_number)
);

CREATE INDEX IF NOT EXISTS idx_rows_sheet_number
ON spreadsheet_rows(sheet_id, row_number);


CREATE TABLE IF NOT EXISTS spreadsheet_cells (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    sheet_id INTEGER NOT NULL,
    row_id INTEGER NOT NULL,
    column_index INTEGER NOT NULL,
    column_name TEXT,
    column_name_norm TEXT,
    cell_address TEXT,
    value_type TEXT,
    value_text TEXT,
    normalized_text TEXT,
    value_number REAL,
    value_date TEXT,
    formula_text TEXT,
    cached_value_text TEXT,
    FOREIGN KEY(sheet_id)
        REFERENCES spreadsheet_sheets(id) ON DELETE CASCADE,
    FOREIGN KEY(row_id)
        REFERENCES spreadsheet_rows(id) ON DELETE CASCADE,
    UNIQUE(row_id, column_index)
);

CREATE INDEX IF NOT EXISTS idx_cells_exact
ON spreadsheet_cells(sheet_id, column_name_norm, normalized_text);

CREATE INDEX IF NOT EXISTS idx_cells_number
ON spreadsheet_cells(sheet_id, column_name_norm, value_number);

CREATE INDEX IF NOT EXISTS idx_cells_date
ON spreadsheet_cells(sheet_id, column_name_norm, value_date);


CREATE TABLE IF NOT EXISTS categories (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    parent_id INTEGER,
    description TEXT,
    FOREIGN KEY(parent_id)
        REFERENCES categories(id) ON DELETE SET NULL
);

CREATE INDEX IF NOT EXISTS idx_categories_parent
ON categories(parent_id);


CREATE TABLE IF NOT EXISTS file_categories (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER NOT NULL,
    category_id INTEGER NOT NULL,
    source TEXT NOT NULL DEFAULT 'manual',
    confidence REAL,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE,
    FOREIGN KEY(category_id) REFERENCES categories(id) ON DELETE CASCADE,
    UNIQUE(file_id, category_id)
);


CREATE TABLE IF NOT EXISTS summaries (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER NOT NULL,
    content_hash TEXT NOT NULL,
    summary TEXT,
    keywords_json TEXT,
    provider TEXT,
    model TEXT,
    prompt_version TEXT,
    status TEXT NOT NULL DEFAULT 'pending',
    generated_at TEXT,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE,
    UNIQUE(file_id, content_hash, provider, model, prompt_version)
);


CREATE TABLE IF NOT EXISTS search_items (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER NOT NULL,
    entity_type TEXT NOT NULL,
    entity_id INTEGER NOT NULL,
    title TEXT,
    body TEXT,
    locator_json TEXT,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE CASCADE,
    UNIQUE(entity_type, entity_id)
);

CREATE INDEX IF NOT EXISTS idx_search_items_file
ON search_items(file_id);


CREATE VIRTUAL TABLE IF NOT EXISTS search_fts
USING fts5(
    title_tokens,
    body_tokens,
    tokenize = 'unicode61'
);


CREATE TABLE IF NOT EXISTS index_tasks (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    file_id INTEGER,
    file_path_snapshot TEXT,
    task_type TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'pending',
    progress INTEGER NOT NULL DEFAULT 0,
    error_message TEXT,
    created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    started_at TEXT,
    finished_at TEXT,
    FOREIGN KEY(file_id) REFERENCES files(id) ON DELETE SET NULL
);

CREATE INDEX IF NOT EXISTS idx_tasks_status
ON index_tasks(status);


CREATE TABLE IF NOT EXISTS app_settings (
    key TEXT PRIMARY KEY,
    value TEXT
);

PRAGMA user_version = 1;