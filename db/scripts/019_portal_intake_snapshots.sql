-- 019: Immutable portal requester and intake snapshots on internal documents.
IF COL_LENGTH('dbo.tbl_Documents', 'RequesterName') IS NULL ALTER TABLE dbo.tbl_Documents ADD RequesterName NVARCHAR(150) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'RequesterEmail') IS NULL ALTER TABLE dbo.tbl_Documents ADD RequesterEmail NVARCHAR(190) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'RequesterPhone') IS NULL ALTER TABLE dbo.tbl_Documents ADD RequesterPhone NVARCHAR(20) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'SubmitterType') IS NULL ALTER TABLE dbo.tbl_Documents ADD SubmitterType NVARCHAR(20) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'OrganizationName') IS NULL ALTER TABLE dbo.tbl_Documents ADD OrganizationName NVARCHAR(190) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'Subcategory') IS NULL ALTER TABLE dbo.tbl_Documents ADD Subcategory NVARCHAR(40) NULL;
IF COL_LENGTH('dbo.tbl_Documents', 'Description') IS NULL ALTER TABLE dbo.tbl_Documents ADD Description NVARCHAR(1000) NULL;
GO
