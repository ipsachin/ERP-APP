CREATE TABLE IF NOT EXISTS parts (
    part_id TEXT PRIMARY KEY,
    part_number TEXT,
    part_name TEXT,
    description TEXT,
    unit_price DOUBLE PRECISION,
    lead_time_days INTEGER,
    preferred_supplier TEXT,
    stock_on_hand DOUBLE PRECISION,
    manufacturer TEXT,
    category TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS modules (
    module_code TEXT PRIMARY KEY,
    quote_ref TEXT,
    module_name TEXT,
    description TEXT,
    instruction_text TEXT,
    estimated_hours DOUBLE PRECISION,
    stock_on_hand DOUBLE PRECISION,
    status TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS tasks (
    task_id TEXT PRIMARY KEY,
    owner_type TEXT,
    owner_code TEXT,
    task_name TEXT,
    department TEXT,
    estimated_hours DOUBLE PRECISION,
    parent_task_id TEXT,
    dependency_task_id TEXT,
    stage TEXT,
    status TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS components (
    component_id TEXT PRIMARY KEY,
    owner_type TEXT,
    owner_code TEXT,
    component_name TEXT,
    qty DOUBLE PRECISION,
    soh_qty DOUBLE PRECISION,
    preferred_supplier TEXT,
    lead_time_days INTEGER,
    unit_price DOUBLE PRECISION,
    part_number TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS documents (
    doc_id TEXT PRIMARY KEY,
    owner_type TEXT,
    owner_code TEXT,
    section_name TEXT,
    doc_name TEXT,
    doc_type TEXT,
    file_path TEXT,
    instruction_text TEXT,
    added_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS products (
    product_code TEXT PRIMARY KEY,
    quote_ref TEXT,
    product_name TEXT,
    description TEXT,
    revision TEXT,
    status TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS product_modules (
    link_id TEXT PRIMARY KEY,
    product_code TEXT,
    module_code TEXT,
    module_order INTEGER,
    module_qty DOUBLE PRECISION,
    dependency_module_code TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS product_documents (
    prod_doc_id TEXT PRIMARY KEY,
    product_code TEXT,
    section_name TEXT,
    doc_name TEXT,
    doc_type TEXT,
    file_path TEXT,
    instruction_text TEXT,
    added_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS projects (
    project_code TEXT PRIMARY KEY,
    quote_ref TEXT,
    project_name TEXT,
    client_name TEXT,
    location TEXT,
    description TEXT,
    linked_product_code TEXT,
    status TEXT,
    start_date TEXT,
    due_date TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS project_modules (
    link_id TEXT PRIMARY KEY,
    project_code TEXT,
    module_code TEXT,
    source_type TEXT,
    source_code TEXT,
    module_order INTEGER,
    module_qty DOUBLE PRECISION,
    stage TEXT,
    status TEXT,
    dependency_module_code TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS project_tasks (
    project_task_id TEXT PRIMARY KEY,
    project_code TEXT,
    module_code TEXT,
    source_task_id TEXT,
    parent_project_task_id TEXT,
    task_name TEXT,
    department TEXT,
    estimated_hours DOUBLE PRECISION,
    stage TEXT,
    status TEXT,
    dependency_task_id TEXT,
    assigned_to TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS project_documents (
    project_doc_id TEXT PRIMARY KEY,
    project_code TEXT,
    section_name TEXT,
    doc_name TEXT,
    doc_type TEXT,
    file_path TEXT,
    instruction_text TEXT,
    added_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS workorders (
    workorder_id TEXT PRIMARY KEY,
    owner_type TEXT,
    owner_code TEXT,
    workorder_name TEXT,
    stage TEXT,
    owner TEXT,
    due_date TEXT,
    status TEXT,
    notes TEXT,
    created_on TEXT,
    updated_on TEXT
);

CREATE TABLE IF NOT EXISTS completed_jobs (
    snapshot_id TEXT PRIMARY KEY,
    project_code TEXT,
    quote_ref TEXT,
    product_code TEXT,
    product_name TEXT,
    client_name TEXT,
    completed_on TEXT,
    labour_hours DOUBLE PRECISION,
    parts_total DOUBLE PRECISION,
    grand_total DOUBLE PRECISION,
    notes TEXT
);

CREATE TABLE IF NOT EXISTS completed_job_lines (
    snapshot_line_id TEXT PRIMARY KEY,
    snapshot_id TEXT,
    line_type TEXT,
    code TEXT,
    description TEXT,
    part_number TEXT,
    qty DOUBLE PRECISION,
    hours DOUBLE PRECISION,
    unit_price DOUBLE PRECISION,
    line_total DOUBLE PRECISION,
    source TEXT
);

CREATE TABLE IF NOT EXISTS document_blobs (
    sheet_name TEXT NOT NULL,
    record_id TEXT NOT NULL,
    file_name TEXT NOT NULL,
    original_path TEXT,
    content_type TEXT,
    file_data BYTEA NOT NULL,
    file_size INTEGER,
    created_on TEXT,
    updated_on TEXT,
    PRIMARY KEY (sheet_name, record_id)
);

CREATE TABLE IF NOT EXISTS app_change_log (
    id BIGSERIAL PRIMARY KEY,
    table_name TEXT NOT NULL,
    record_key TEXT,
    action TEXT NOT NULL,
    changed_at TIMESTAMPTZ NOT NULL DEFAULT now()
);

CREATE INDEX IF NOT EXISTS idx_app_change_log_id ON app_change_log (id);
CREATE INDEX IF NOT EXISTS idx_app_change_log_changed_at ON app_change_log (changed_at);

CREATE OR REPLACE FUNCTION log_app_table_change()
RETURNS trigger AS $$
DECLARE
    changed_key TEXT;
BEGIN
    IF TG_OP = 'DELETE' THEN
        changed_key := to_jsonb(OLD) ->> TG_ARGV[0];
    ELSE
        changed_key := to_jsonb(NEW) ->> TG_ARGV[0];
    END IF;

    INSERT INTO app_change_log (table_name, record_key, action)
    VALUES (TG_TABLE_NAME, changed_key, lower(TG_OP));

    IF TG_OP = 'DELETE' THEN
        RETURN OLD;
    END IF;
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

DROP TRIGGER IF EXISTS trg_app_change_log_parts ON parts;
CREATE TRIGGER trg_app_change_log_parts AFTER INSERT OR UPDATE OR DELETE ON parts
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('part_id');

DROP TRIGGER IF EXISTS trg_app_change_log_modules ON modules;
CREATE TRIGGER trg_app_change_log_modules AFTER INSERT OR UPDATE OR DELETE ON modules
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('module_code');

DROP TRIGGER IF EXISTS trg_app_change_log_tasks ON tasks;
CREATE TRIGGER trg_app_change_log_tasks AFTER INSERT OR UPDATE OR DELETE ON tasks
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('task_id');

DROP TRIGGER IF EXISTS trg_app_change_log_components ON components;
CREATE TRIGGER trg_app_change_log_components AFTER INSERT OR UPDATE OR DELETE ON components
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('component_id');

DROP TRIGGER IF EXISTS trg_app_change_log_documents ON documents;
CREATE TRIGGER trg_app_change_log_documents AFTER INSERT OR UPDATE OR DELETE ON documents
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('doc_id');

DROP TRIGGER IF EXISTS trg_app_change_log_products ON products;
CREATE TRIGGER trg_app_change_log_products AFTER INSERT OR UPDATE OR DELETE ON products
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('product_code');

DROP TRIGGER IF EXISTS trg_app_change_log_product_modules ON product_modules;
CREATE TRIGGER trg_app_change_log_product_modules AFTER INSERT OR UPDATE OR DELETE ON product_modules
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('link_id');

DROP TRIGGER IF EXISTS trg_app_change_log_product_documents ON product_documents;
CREATE TRIGGER trg_app_change_log_product_documents AFTER INSERT OR UPDATE OR DELETE ON product_documents
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('prod_doc_id');

DROP TRIGGER IF EXISTS trg_app_change_log_projects ON projects;
CREATE TRIGGER trg_app_change_log_projects AFTER INSERT OR UPDATE OR DELETE ON projects
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('project_code');

DROP TRIGGER IF EXISTS trg_app_change_log_project_modules ON project_modules;
CREATE TRIGGER trg_app_change_log_project_modules AFTER INSERT OR UPDATE OR DELETE ON project_modules
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('link_id');

DROP TRIGGER IF EXISTS trg_app_change_log_project_tasks ON project_tasks;
CREATE TRIGGER trg_app_change_log_project_tasks AFTER INSERT OR UPDATE OR DELETE ON project_tasks
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('project_task_id');

DROP TRIGGER IF EXISTS trg_app_change_log_project_documents ON project_documents;
CREATE TRIGGER trg_app_change_log_project_documents AFTER INSERT OR UPDATE OR DELETE ON project_documents
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('project_doc_id');

DROP TRIGGER IF EXISTS trg_app_change_log_workorders ON workorders;
CREATE TRIGGER trg_app_change_log_workorders AFTER INSERT OR UPDATE OR DELETE ON workorders
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('workorder_id');

DROP TRIGGER IF EXISTS trg_app_change_log_completed_jobs ON completed_jobs;
CREATE TRIGGER trg_app_change_log_completed_jobs AFTER INSERT OR UPDATE OR DELETE ON completed_jobs
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('snapshot_id');

DROP TRIGGER IF EXISTS trg_app_change_log_completed_job_lines ON completed_job_lines;
CREATE TRIGGER trg_app_change_log_completed_job_lines AFTER INSERT OR UPDATE OR DELETE ON completed_job_lines
FOR EACH ROW EXECUTE FUNCTION log_app_table_change('snapshot_line_id');

CREATE INDEX IF NOT EXISTS idx_tasks_owner_code ON tasks (owner_code);
CREATE INDEX IF NOT EXISTS idx_tasks_owner_type_code ON tasks (owner_type, owner_code);
CREATE INDEX IF NOT EXISTS idx_components_owner_code ON components (owner_code);
CREATE INDEX IF NOT EXISTS idx_components_owner_type_code ON components (owner_type, owner_code);
CREATE INDEX IF NOT EXISTS idx_documents_owner_code ON documents (owner_code);
CREATE INDEX IF NOT EXISTS idx_documents_owner_type_code ON documents (owner_type, owner_code);
CREATE INDEX IF NOT EXISTS idx_product_modules_product_code ON product_modules (product_code);
CREATE INDEX IF NOT EXISTS idx_product_modules_module_code ON product_modules (module_code);
CREATE INDEX IF NOT EXISTS idx_product_documents_product_code ON product_documents (product_code);
CREATE INDEX IF NOT EXISTS idx_projects_linked_product_code ON projects (linked_product_code);
CREATE INDEX IF NOT EXISTS idx_project_modules_project_code ON project_modules (project_code);
CREATE INDEX IF NOT EXISTS idx_project_modules_module_code ON project_modules (module_code);
CREATE INDEX IF NOT EXISTS idx_project_tasks_project_code ON project_tasks (project_code);
CREATE INDEX IF NOT EXISTS idx_project_tasks_module_code ON project_tasks (module_code);
CREATE INDEX IF NOT EXISTS idx_project_documents_project_code ON project_documents (project_code);
CREATE INDEX IF NOT EXISTS idx_workorders_owner_code ON workorders (owner_code);
CREATE INDEX IF NOT EXISTS idx_workorders_owner_type_code ON workorders (owner_type, owner_code);
CREATE INDEX IF NOT EXISTS idx_completed_jobs_project_code ON completed_jobs (project_code);
CREATE INDEX IF NOT EXISTS idx_completed_job_lines_snapshot_id ON completed_job_lines (snapshot_id);
CREATE INDEX IF NOT EXISTS idx_document_blobs_sheet_name ON document_blobs (sheet_name);
CREATE INDEX IF NOT EXISTS idx_modules_updated_on ON modules (updated_on);
CREATE INDEX IF NOT EXISTS idx_products_updated_on ON products (updated_on);
CREATE INDEX IF NOT EXISTS idx_projects_updated_on ON projects (updated_on);
CREATE INDEX IF NOT EXISTS idx_tasks_updated_on ON tasks (updated_on);
CREATE INDEX IF NOT EXISTS idx_components_updated_on ON components (updated_on);
CREATE INDEX IF NOT EXISTS idx_project_tasks_updated_on ON project_tasks (updated_on);
CREATE INDEX IF NOT EXISTS idx_workorders_updated_on ON workorders (updated_on);
CREATE INDEX IF NOT EXISTS idx_projects_status ON projects (status);
CREATE INDEX IF NOT EXISTS idx_project_tasks_status ON project_tasks (status);
CREATE INDEX IF NOT EXISTS idx_workorders_status ON workorders (status);

DO $$
BEGIN
    ALTER TABLE tasks
        ADD CONSTRAINT fk_tasks_module_owner
        FOREIGN KEY (owner_code) REFERENCES modules(module_code)
        ON UPDATE CASCADE ON DELETE CASCADE NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;

DO $$
BEGIN
    ALTER TABLE product_modules
        ADD CONSTRAINT fk_product_modules_product
        FOREIGN KEY (product_code) REFERENCES products(product_code)
        ON UPDATE CASCADE ON DELETE CASCADE NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;

DO $$
BEGIN
    ALTER TABLE product_modules
        ADD CONSTRAINT fk_product_modules_module
        FOREIGN KEY (module_code) REFERENCES modules(module_code)
        ON UPDATE CASCADE ON DELETE RESTRICT NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;

DO $$
BEGIN
    ALTER TABLE project_modules
        ADD CONSTRAINT fk_project_modules_project
        FOREIGN KEY (project_code) REFERENCES projects(project_code)
        ON UPDATE CASCADE ON DELETE CASCADE NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;

DO $$
BEGIN
    ALTER TABLE project_tasks
        ADD CONSTRAINT fk_project_tasks_project
        FOREIGN KEY (project_code) REFERENCES projects(project_code)
        ON UPDATE CASCADE ON DELETE CASCADE NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;

DO $$
BEGIN
    ALTER TABLE completed_job_lines
        ADD CONSTRAINT fk_completed_job_lines_snapshot
        FOREIGN KEY (snapshot_id) REFERENCES completed_jobs(snapshot_id)
        ON UPDATE CASCADE ON DELETE CASCADE NOT VALID;
EXCEPTION
    WHEN duplicate_object THEN NULL;
END $$;
