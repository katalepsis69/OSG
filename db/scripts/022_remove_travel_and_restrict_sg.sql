USE BTA_OSG_DB;
GO

-- Retire Travel Section role and bundle Travel into Regular Communication (Secretariat).
DECLARE @SecretariatRoleID INT = (SELECT TOP 1 RoleID FROM dbo.tbl_Roles WHERE RoleCode = 'SECRETARIAT');
DECLARE @TravelRoleID INT = (SELECT TOP 1 RoleID FROM dbo.tbl_Roles WHERE RoleCode = 'TRAVEL');

IF @TravelRoleID IS NOT NULL AND @SecretariatRoleID IS NOT NULL
BEGIN
    INSERT INTO dbo.tbl_UserRoles (UserID, RoleID, AssignedByUserID, IsActive)
    SELECT ur.UserID, @SecretariatRoleID, ur.AssignedByUserID, 1
    FROM dbo.tbl_UserRoles ur
    WHERE ur.RoleID = @TravelRoleID
      AND ur.IsActive = 1
      AND NOT EXISTS (
          SELECT 1 FROM dbo.tbl_UserRoles existing
          WHERE existing.UserID = ur.UserID AND existing.RoleID = @SecretariatRoleID
      );

    UPDATE dbo.tbl_UserRoles
    SET IsActive = 1
    WHERE RoleID = @SecretariatRoleID
      AND IsActive = 0
      AND EXISTS (
          SELECT 1 FROM dbo.tbl_UserRoles oldUr
          WHERE oldUr.UserID = dbo.tbl_UserRoles.UserID AND oldUr.RoleID = @TravelRoleID AND oldUr.IsActive = 1
      );

    UPDATE dbo.tbl_UserRoles
    SET IsActive = 0
    WHERE RoleID = @TravelRoleID AND IsActive = 1;

    UPDATE dbo.tbl_DocumentAssignments
    SET AssignedOffice = N'Secretariat',
        AssignedRoleID = @SecretariatRoleID
    WHERE AssignedOffice = N'Travel Section' OR AssignedRoleID = @TravelRoleID;
END

UPDATE dbo.tbl_Roles
SET IsActive = 0,
    ModifiedAtUTC = SYSUTCDATETIME()
WHERE RoleCode = 'TRAVEL' AND IsActive = 1;

UPDATE dbo.tbl_Users
SET Office = N'Secretariat',
    ModifiedAtUTC = SYSUTCDATETIME()
WHERE Office = N'Travel Section';
GO

DECLARE @RegCommTypeID INT = (SELECT TOP 1 DocumentTypeID FROM dbo.tbl_DocumentTypes WHERE TypeCode = 'REG_COMM');
DECLARE @TravelTypeID INT = (SELECT TOP 1 DocumentTypeID FROM dbo.tbl_DocumentTypes WHERE TypeCode = 'TRAVEL');

IF @TravelTypeID IS NOT NULL AND @RegCommTypeID IS NOT NULL
BEGIN
    UPDATE dbo.tbl_Documents
    SET DocumentTypeID = @RegCommTypeID,
        ModifiedAtUTC = SYSUTCDATETIME()
    WHERE DocumentTypeID = @TravelTypeID;
END

UPDATE dbo.tbl_DocumentTypes
SET IsActive = 0
WHERE TypeCode = 'TRAVEL' AND IsActive = 1;
GO

-- Normalize section names and backfill missing AssignedSection values.
UPDATE d
SET d.AssignedSection = CASE
        WHEN LTRIM(RTRIM(ISNULL(d.AssignedSection, N''))) = N'Secretary-General' THEN N'Office of the Secretary-General'
        WHEN LTRIM(RTRIM(ISNULL(d.AssignedSection, N''))) = N'Travel Section' THEN N'Secretariat'
        WHEN LTRIM(RTRIM(ISNULL(d.AssignedSection, N''))) <> N'' THEN LTRIM(RTRIM(d.AssignedSection))
        WHEN dt.TypeCode IN ('LEG', 'BLL', 'RES') THEN N'Legislative Section'
        WHEN dt.TypeCode = 'FIN' THEN N'Finance Section'
        ELSE N'Secretariat'
    END
FROM dbo.tbl_Documents d
LEFT JOIN dbo.tbl_DocumentTypes dt ON dt.DocumentTypeID = d.DocumentTypeID
WHERE LTRIM(RTRIM(ISNULL(d.AssignedSection, N''))) IN (N'', N'Secretary-General', N'Travel Section');
GO

-- Secretary-General oversees, approves/directs, and administers; SG does not register, route, edit, move, or archive documents.
UPDATE rp
SET rp.IsActive = 0
FROM dbo.tbl_RolePermissions rp
INNER JOIN dbo.tbl_Roles r ON r.RoleID = rp.RoleID
INNER JOIN dbo.tbl_Permissions p ON p.PermissionID = rp.PermissionID
WHERE r.RoleCode = 'SG'
  AND p.PermissionCode IN ('DOC_CREATE', 'DOC_EDIT', 'DOC_ROUTE', 'STORAGE_MANAGE', 'DOC_ARCHIVE')
  AND rp.IsActive = 1;
GO
