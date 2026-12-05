-- 020: Transactional, revisioned public status outbox.
IF COL_LENGTH('dbo.tbl_Documents', 'PortalRevision') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD PortalRevision BIGINT NOT NULL CONSTRAINT DF_tbl_Documents_PortalRevision DEFAULT (0);
GO

IF OBJECT_ID('dbo.tbl_PortalStatusOutbox', 'U') IS NULL
BEGIN
    CREATE TABLE dbo.tbl_PortalStatusOutbox (
        OutboxID BIGINT IDENTITY(1,1) NOT NULL CONSTRAINT PK_tbl_PortalStatusOutbox PRIMARY KEY,
        DocumentID INT NOT NULL,
        Revision BIGINT NOT NULL,
        ControlNumber VARCHAR(24) NOT NULL,
        PreviousPublicStatus VARCHAR(40) NULL,
        PublicStatus VARCHAR(40) NOT NULL,
        CreatedAtUTC DATETIME2(0) NOT NULL CONSTRAINT DF_tbl_PortalStatusOutbox_CreatedAtUTC DEFAULT SYSUTCDATETIME(),
        DeliveredAtUTC DATETIME2(0) NULL,
        LastError NVARCHAR(255) NULL,
        CONSTRAINT UQ_tbl_PortalStatusOutbox_DocumentRevision UNIQUE (DocumentID, Revision),
        CONSTRAINT FK_tbl_PortalStatusOutbox_Document FOREIGN KEY (DocumentID) REFERENCES dbo.tbl_Documents(DocumentID)
    );
    CREATE INDEX IX_tbl_PortalStatusOutbox_Pending ON dbo.tbl_PortalStatusOutbox(DeliveredAtUTC, OutboxID);
END
GO

CREATE OR ALTER TRIGGER dbo.trg_tbl_Documents_PortalStatusOutbox
ON dbo.tbl_Documents
AFTER UPDATE
AS
BEGIN
    SET NOCOUNT ON;
    -- The revision bump below updates this same table. Recursion is off by default,
    -- but fail safe on servers that enable it so one status change queues one event.
    IF TRIGGER_NESTLEVEL() > 1 RETURN;

    ;WITH Changed AS (
        SELECT i.DocumentID, i.ExternalControlNumber,
            CASE UPPER(oldS.StatusCode)
                WHEN 'RECEIVED' THEN 'Received'
                WHEN 'FOR_REVIEW' THEN 'Under Review'
                WHEN 'FOR_REVISION' THEN 'Under Review'
                WHEN 'APPROVED' THEN 'Approved'
                WHEN 'ROUTED' THEN 'For Processing'
                WHEN 'IN_PROGRESS' THEN 'For Processing'
                WHEN 'RELEASED' THEN 'Ready for Release'
                WHEN 'FILED' THEN 'Ready for Release'
                WHEN 'COMPLETED' THEN 'Ready for Release'
                WHEN 'ARCHIVED' THEN 'Ready for Release'
                WHEN 'REJECTED' THEN 'Rejected'
                WHEN 'CANCELLED' THEN 'Cancelled'
                ELSE NULL
            END AS PreviousPublicStatus,
            CASE UPPER(s.StatusCode)
                WHEN 'RECEIVED' THEN 'Received'
                WHEN 'FOR_REVIEW' THEN 'Under Review'
                WHEN 'FOR_REVISION' THEN 'Under Review'
                WHEN 'APPROVED' THEN 'Approved'
                WHEN 'ROUTED' THEN 'For Processing'
                WHEN 'IN_PROGRESS' THEN 'For Processing'
                WHEN 'RELEASED' THEN 'Ready for Release'
                WHEN 'FILED' THEN 'Ready for Release'
                WHEN 'COMPLETED' THEN 'Ready for Release'
                WHEN 'ARCHIVED' THEN 'Ready for Release'
                WHEN 'REJECTED' THEN 'Rejected'
                WHEN 'CANCELLED' THEN 'Cancelled'
                ELSE NULL
            END AS PublicStatus
        FROM inserted i
        JOIN deleted old ON old.DocumentID = i.DocumentID
        JOIN dbo.tbl_DocumentStatuses s ON s.StatusID = i.StatusID
        LEFT JOIN dbo.tbl_DocumentStatuses oldS ON oldS.StatusID = old.StatusID
        WHERE ISNULL(old.StatusID, -1) <> ISNULL(i.StatusID, -1)
          AND NULLIF(LTRIM(RTRIM(i.ExternalControlNumber)), '') IS NOT NULL
    )
    UPDATE d SET PortalRevision = d.PortalRevision + 1
    FROM dbo.tbl_Documents d
    JOIN Changed c ON c.DocumentID = d.DocumentID
    WHERE c.PublicStatus IS NOT NULL;

    INSERT INTO dbo.tbl_PortalStatusOutbox(DocumentID, Revision, ControlNumber, PreviousPublicStatus, PublicStatus)
    SELECT d.DocumentID, d.PortalRevision, c.ExternalControlNumber, c.PreviousPublicStatus, c.PublicStatus
    FROM inserted i
    JOIN deleted old ON old.DocumentID = i.DocumentID
    JOIN dbo.tbl_DocumentStatuses s ON s.StatusID = i.StatusID
    LEFT JOIN dbo.tbl_DocumentStatuses oldS ON oldS.StatusID = old.StatusID
    JOIN dbo.tbl_Documents d ON d.DocumentID = i.DocumentID
    CROSS APPLY (SELECT
        CASE UPPER(s.StatusCode)
            WHEN 'RECEIVED' THEN 'Received' WHEN 'FOR_REVIEW' THEN 'Under Review'
            WHEN 'FOR_REVISION' THEN 'Under Review' WHEN 'APPROVED' THEN 'Approved'
            WHEN 'ROUTED' THEN 'For Processing' WHEN 'IN_PROGRESS' THEN 'For Processing'
            WHEN 'RELEASED' THEN 'Ready for Release' WHEN 'FILED' THEN 'Ready for Release'
            WHEN 'COMPLETED' THEN 'Ready for Release' WHEN 'ARCHIVED' THEN 'Ready for Release'
            WHEN 'REJECTED' THEN 'Rejected' WHEN 'CANCELLED' THEN 'Cancelled' ELSE NULL
        END) c(PublicStatus)
    CROSS APPLY (SELECT
        CASE UPPER(oldS.StatusCode)
            WHEN 'RECEIVED' THEN 'Received' WHEN 'FOR_REVIEW' THEN 'Under Review'
            WHEN 'FOR_REVISION' THEN 'Under Review' WHEN 'APPROVED' THEN 'Approved'
            WHEN 'ROUTED' THEN 'For Processing' WHEN 'IN_PROGRESS' THEN 'For Processing'
            WHEN 'RELEASED' THEN 'Ready for Release' WHEN 'FILED' THEN 'Ready for Release'
            WHEN 'COMPLETED' THEN 'Ready for Release' WHEN 'ARCHIVED' THEN 'Ready for Release'
            WHEN 'REJECTED' THEN 'Rejected' WHEN 'CANCELLED' THEN 'Cancelled' ELSE NULL
        END) prev(PreviousPublicStatus)
    WHERE ISNULL(old.StatusID, -1) <> ISNULL(i.StatusID, -1)
      AND NULLIF(LTRIM(RTRIM(i.ExternalControlNumber)), '') IS NOT NULL
      AND c.PublicStatus IS NOT NULL;
END
GO
