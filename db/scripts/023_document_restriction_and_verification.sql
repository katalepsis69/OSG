-- 023: Document restriction (prohibited release) and staff validation/verification metadata.
IF COL_LENGTH('dbo.tbl_Documents', 'IsRestricted') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD IsRestricted BIT NOT NULL CONSTRAINT DF_tbl_Documents_IsRestricted DEFAULT (0);
GO

IF COL_LENGTH('dbo.tbl_Documents', 'RestrictionReason') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD RestrictionReason NVARCHAR(500) NULL;
GO

IF COL_LENGTH('dbo.tbl_Documents', 'VerifiedByUserID') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD VerifiedByUserID INT NULL;
GO

IF COL_LENGTH('dbo.tbl_Documents', 'VerifiedByName') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD VerifiedByName NVARCHAR(150) NULL;
GO

IF COL_LENGTH('dbo.tbl_Documents', 'VerifiedAtUTC') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD VerifiedAtUTC DATETIME2(0) NULL;
GO

IF COL_LENGTH('dbo.tbl_Documents', 'VerificationNotes') IS NULL
    ALTER TABLE dbo.tbl_Documents ADD VerificationNotes NVARCHAR(500) NULL;
GO

IF OBJECT_ID('dbo.tbl_PortalStatusOutbox', 'U') IS NOT NULL
BEGIN
    IF COL_LENGTH('dbo.tbl_PortalStatusOutbox', 'IsRestricted') IS NULL
        ALTER TABLE dbo.tbl_PortalStatusOutbox ADD IsRestricted BIT NOT NULL CONSTRAINT DF_tbl_PortalStatusOutbox_IsRestricted DEFAULT (0);
    IF COL_LENGTH('dbo.tbl_PortalStatusOutbox', 'PublicNotice') IS NULL
        ALTER TABLE dbo.tbl_PortalStatusOutbox ADD PublicNotice NVARCHAR(255) NULL;
END
GO

CREATE OR ALTER TRIGGER dbo.trg_tbl_Documents_PortalStatusOutbox
ON dbo.tbl_Documents
AFTER UPDATE
AS
BEGIN
    SET NOCOUNT ON;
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
    WHERE c.PublicStatus IS NOT NULL
      AND NOT (ISNULL(d.IsRestricted, 0) = 1 AND c.PublicStatus = 'Ready for Release');

    INSERT INTO dbo.tbl_PortalStatusOutbox(DocumentID, Revision, ControlNumber, PreviousPublicStatus, PublicStatus, IsRestricted, PublicNotice)
    SELECT d.DocumentID, d.PortalRevision, i.ExternalControlNumber, prev.PreviousPublicStatus, c.PublicStatus,
        ISNULL(i.IsRestricted, 0),
        CASE WHEN ISNULL(i.IsRestricted, 0) = 1
            THEN N'The requested document is classified as restricted or prohibited from public release.'
            ELSE NULL END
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
      AND c.PublicStatus IS NOT NULL
      AND NOT (ISNULL(i.IsRestricted, 0) = 1 AND c.PublicStatus = 'Ready for Release');
END
GO
