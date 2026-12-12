-- 2026-12-10: Restricted / prohibited document tracking and public notice columns.
ALTER TABLE documents
    ADD COLUMN IF NOT EXISTS is_restricted TINYINT(1) NOT NULL DEFAULT 0 AFTER public_status,
    ADD COLUMN IF NOT EXISTS public_notice VARCHAR(255) NULL AFTER is_restricted;

CREATE OR REPLACE VIEW public_documents AS
SELECT
    control_number,
    category,
    document_title,
    public_status,
    is_restricted,
    public_notice,
    created_at
FROM documents;
