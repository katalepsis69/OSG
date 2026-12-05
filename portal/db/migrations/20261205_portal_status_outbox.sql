-- Portal-side storage for ordered status revisions.
-- The desktop writes the outbox in SQL Server; the portal only needs the accepted
-- revision and one milestone per revision. Safe to re-run on MySQL 8.
SET @has_rev := (SELECT COUNT(*) FROM information_schema.columns
    WHERE table_schema = DATABASE() AND table_name = 'documents' AND column_name = 'portal_revision');
SET @sql := IF(@has_rev = 0,
    'ALTER TABLE documents ADD COLUMN portal_revision INT UNSIGNED NOT NULL DEFAULT 0',
    'SELECT 1');
PREPARE stmt FROM @sql; EXECUTE stmt; DEALLOCATE PREPARE stmt;

SET @has_ms_rev := (SELECT COUNT(*) FROM information_schema.columns
    WHERE table_schema = DATABASE() AND table_name = 'public_milestones' AND column_name = 'revision');
SET @sql := IF(@has_ms_rev = 0,
    'ALTER TABLE public_milestones ADD COLUMN revision INT UNSIGNED NOT NULL DEFAULT 0',
    'SELECT 1');
PREPARE stmt FROM @sql; EXECUTE stmt; DEALLOCATE PREPARE stmt;

SET @has_uq := (SELECT COUNT(*) FROM information_schema.statistics
    WHERE table_schema = DATABASE() AND table_name = 'public_milestones' AND index_name = 'uq_milestone_doc_revision');
SET @sql := IF(@has_uq = 0,
    'ALTER TABLE public_milestones ADD UNIQUE KEY uq_milestone_doc_revision (document_id, revision)',
    'SELECT 1');
PREPARE stmt FROM @sql; EXECUTE stmt; DEALLOCATE PREPARE stmt;
