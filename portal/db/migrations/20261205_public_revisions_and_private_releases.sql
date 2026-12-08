-- Ordered public-status revisions and private, versioned PDF release storage.
ALTER TABLE documents
    ADD COLUMN portal_revision INT UNSIGNED NOT NULL DEFAULT 0;

ALTER TABLE public_milestones ADD COLUMN revision INT UNSIGNED NULL;

UPDATE public_milestones m
JOIN (
    SELECT id, ROW_NUMBER() OVER (PARTITION BY document_id ORDER BY id) - 1 AS revision_no
    FROM public_milestones
) ranked ON ranked.id = m.id
SET m.revision = ranked.revision_no;

ALTER TABLE public_milestones
    MODIFY revision INT UNSIGNED NOT NULL DEFAULT 0,
    ADD UNIQUE KEY uq_milestone_doc_revision (document_id, revision);

UPDATE documents d
LEFT JOIN (
    SELECT document_id, MAX(revision) AS max_revision FROM public_milestones GROUP BY document_id
) m ON m.document_id = d.id
SET d.portal_revision = COALESCE(m.max_revision, 0);

CREATE TABLE release_files (
    id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    document_id INT UNSIGNED NOT NULL,
    stored_name VARCHAR(100) NOT NULL UNIQUE,
    sha256 CHAR(64) NOT NULL,
    file_size INT UNSIGNED NOT NULL,
    is_current TINYINT(1) NOT NULL DEFAULT 1,
    uploaded_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    KEY idx_release_current (document_id, is_current),
    CONSTRAINT fk_release_file_document FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE release_tokens (
    id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    token_hash CHAR(64) NOT NULL UNIQUE,
    document_id INT UNSIGNED NOT NULL,
    file_id BIGINT UNSIGNED NOT NULL,
    recipient_email VARCHAR(190) NOT NULL,
    expires_at DATETIME NOT NULL,
    consumed_at DATETIME NULL,
    revoked_at DATETIME NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    KEY idx_release_token_document (document_id, file_id),
    CONSTRAINT fk_release_token_document FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE,
    CONSTRAINT fk_release_token_file FOREIGN KEY (file_id) REFERENCES release_files(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

CREATE TABLE release_deliveries (
    id BIGINT UNSIGNED AUTO_INCREMENT PRIMARY KEY,
    document_id INT UNSIGNED NOT NULL,
    file_id BIGINT UNSIGNED NOT NULL,
    recipient_email VARCHAR(190) NOT NULL,
    status ENUM('queued', 'sending', 'accepted', 'failed', 'revoked') NOT NULL DEFAULT 'queued',
    attempts TINYINT UNSIGNED NOT NULL DEFAULT 0,
    last_error VARCHAR(255) NULL,
    provider_message_id VARCHAR(190) NULL,
    queued_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    accepted_at DATETIME NULL,
    updated_at DATETIME NULL,
    UNIQUE KEY uq_release_delivery_file (document_id, file_id),
    KEY idx_release_delivery_status (status, updated_at),
    CONSTRAINT fk_release_delivery_document FOREIGN KEY (document_id) REFERENCES documents(id) ON DELETE CASCADE,
    CONSTRAINT fk_release_delivery_file FOREIGN KEY (file_id) REFERENCES release_files(id) ON DELETE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=utf8mb4 COLLATE=utf8mb4_unicode_ci;

REVOKE UPDATE ON osg.documents FROM 'portal'@'localhost';
GRANT UPDATE (public_status, imported_at, portal_revision) ON osg.documents TO 'portal'@'localhost';
GRANT SELECT, INSERT, UPDATE ON osg.public_milestones TO 'portal'@'localhost';
GRANT SELECT, INSERT, UPDATE ON osg.release_files TO 'portal'@'localhost';
GRANT SELECT, INSERT, UPDATE ON osg.release_tokens TO 'portal'@'localhost';
GRANT SELECT, INSERT, UPDATE ON osg.release_deliveries TO 'portal'@'localhost';
