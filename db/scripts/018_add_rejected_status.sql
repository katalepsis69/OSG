SET NOCOUNT ON;

IF NOT EXISTS (SELECT 1 FROM dbo.tbl_DocumentStatuses WHERE StatusCode = 'REJECTED')
    INSERT INTO dbo.tbl_DocumentStatuses (StatusCode, StatusName, SortOrder) VALUES ('REJECTED', 'Rejected', 8);
GO
