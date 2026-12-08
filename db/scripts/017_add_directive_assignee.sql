-- 017: Persist assigned staff officer directly on tbl_ActionDirectives.
-- Connected directives previously mirrored IssuedByUserID as AssignedTo because the table
-- carried no assignee column, locking assigned officers out of Acknowledge Directive.
-- Idempotent: safe to re-run on any server generation.

IF COL_LENGTH('dbo.tbl_ActionDirectives', 'AssignedTo') IS NULL
BEGIN
    ALTER TABLE dbo.tbl_ActionDirectives ADD AssignedTo NVARCHAR(150) NULL;
END
GO
