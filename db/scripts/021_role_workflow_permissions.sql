USE BTA_OSG_DB;
GO

INSERT INTO dbo.tbl_Permissions (PermissionCode, PermissionName)
SELECT required.PermissionCode, required.PermissionName
FROM (VALUES
    ('PDF_OPEN', 'Open Document Soft Copies'),
    ('REFERENCE_MANAGE', 'Manage Reference Data')
) AS required(PermissionCode, PermissionName)
WHERE NOT EXISTS (
    SELECT 1 FROM dbo.tbl_Permissions p
    WHERE p.PermissionCode = required.PermissionCode
);
GO

-- Existing inactive grants represent revocations and must survive provisioning.
INSERT INTO dbo.tbl_RolePermissions (RoleID, PermissionID, IsActive)
SELECT r.RoleID, p.PermissionID, 1
FROM dbo.tbl_Roles r
CROSS JOIN dbo.tbl_Permissions p
WHERE r.IsActive = 1 AND p.IsActive = 1
  AND r.RoleCode IN ('RECORDS', 'SECRETARIAT', 'LEGISLATIVE', 'FINANCE', 'TRAVEL',
                     'ADMIN_STAFF', 'SG', 'OSG_CHIEF', 'SYSADMIN')
  AND (
      p.PermissionCode IN ('DOC_VIEW', 'DOC_CREATE', 'DOC_EDIT', 'DOC_ROUTE',
                            'DASHBOARD_VIEW', 'STORAGE_MANAGE', 'PDF_OPEN')
      OR (r.RoleCode IN ('RECORDS', 'TRAVEL', 'SG', 'OSG_CHIEF', 'SYSADMIN')
          AND p.PermissionCode = 'DOC_ARCHIVE')
      OR (r.RoleCode IN ('SG', 'OSG_CHIEF', 'SYSADMIN')
          AND p.PermissionCode IN ('DOC_DIRECTIVE', 'AUDIT_VIEW', 'REP_VIEW'))
      OR (r.RoleCode IN ('SG', 'SYSADMIN')
          AND p.PermissionCode IN ('USER_MANAGE', 'RFID_MANAGE', 'ROLE_MANAGE',
                                    'REFERENCE_MANAGE', 'SYS_CONFIG'))
      OR (r.RoleCode = 'SYSADMIN' AND p.PermissionCode = 'DOC_DELETE')
  )
  AND NOT EXISTS (
      SELECT 1 FROM dbo.tbl_RolePermissions rp
      WHERE rp.RoleID = r.RoleID AND rp.PermissionID = p.PermissionID
  );
GO
