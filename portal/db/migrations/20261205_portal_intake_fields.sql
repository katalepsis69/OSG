-- Additive portal intake snapshots and one document per verified submission.
ALTER TABLE pending_submissions
    ADD COLUMN submitter_type ENUM('individual', 'organization') NOT NULL DEFAULT 'individual',
    ADD COLUMN organization_name VARCHAR(190) NULL,
    ADD COLUMN subcategory VARCHAR(40) NULL,
    ADD COLUMN description VARCHAR(1000) NULL;

ALTER TABLE documents
    ADD COLUMN submission_id CHAR(32) NULL,
    ADD COLUMN requester_name VARCHAR(150) NULL,
    ADD COLUMN requester_email VARCHAR(190) NULL,
    ADD COLUMN requester_phone VARCHAR(20) NULL,
    ADD COLUMN requester_gender VARCHAR(30) NULL,
    ADD COLUMN submitter_type ENUM('individual', 'organization') NULL,
    ADD COLUMN organization_name VARCHAR(190) NULL,
    ADD COLUMN subcategory VARCHAR(40) NULL,
    ADD COLUMN description VARCHAR(1000) NULL;

UPDATE documents d
JOIN requesters r ON r.id = d.requester_id
SET d.requester_name = COALESCE(d.requester_name, r.full_name),
    d.requester_email = COALESCE(d.requester_email, r.email),
    d.requester_phone = COALESCE(d.requester_phone, r.phone),
    d.requester_gender = COALESCE(d.requester_gender, r.gender)
WHERE d.requester_name IS NULL OR d.requester_email IS NULL OR d.requester_phone IS NULL OR d.requester_gender IS NULL;

CREATE UNIQUE INDEX uq_documents_submission ON documents (submission_id);
