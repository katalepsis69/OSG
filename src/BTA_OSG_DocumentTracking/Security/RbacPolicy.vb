Option Explicit On
Option Strict On

Imports System.Collections.Generic

Namespace BTA_OSG
    Public Class RbacPolicy
        ' App codes (spec) + DB seed aliases (007) both accepted - seed uses DOC_* variants
        Public Const DOCUMENT_VIEW_ALL As String = "DOCUMENT_VIEW_ALL"
        Public Const DOC_VIEW As String = "DOC_VIEW"
        Public Const DOCUMENT_VIEW_ASSIGNED As String = "DOCUMENT_VIEW_ASSIGNED"
        Public Const DOCUMENT_CREATE As String = "DOCUMENT_CREATE"
        Public Const DOC_CREATE As String = "DOC_CREATE"
        Public Const DOCUMENT_UPDATE As String = "DOCUMENT_UPDATE"
        Public Const DOC_EDIT As String = "DOC_EDIT"
        Public Const DOCUMENT_DELETE_OR_DISABLE As String = "DOCUMENT_DELETE_OR_DISABLE"
        Public Const DOC_DELETE As String = "DOC_DELETE"
        Public Const DIRECTIVE_ISSUE As String = "DIRECTIVE_ISSUE"
        Public Const DOC_DIRECTIVE As String = "DOC_DIRECTIVE"
        Public Const DOC_ARCHIVE As String = "DOC_ARCHIVE"
        Public Const ROUTING_CREATE As String = "ROUTING_CREATE"
        Public Const DOC_ROUTE As String = "DOC_ROUTE"
        Public Const STORAGE_UPDATE As String = "STORAGE_UPDATE"
        Public Const STORAGE_MANAGE As String = "STORAGE_MANAGE"
        Public Const PDF_OPEN As String = "PDF_OPEN"
        Public Const AUDIT_VIEW As String = "AUDIT_VIEW"
        Public Const USER_MANAGE As String = "USER_MANAGE"
        Public Const RFID_MANAGE As String = "RFID_MANAGE"
        Public Const ROLE_MANAGE As String = "ROLE_MANAGE"
        Public Const REFERENCE_MANAGE As String = "REFERENCE_MANAGE"
        Public Const SYS_CONFIG As String = "SYS_CONFIG"
        Public Const REPORT_EXPORT As String = "REPORT_EXPORT"
        Public Const REP_VIEW As String = "REP_VIEW"
        Public Const DASHBOARD_VIEW As String = "DASHBOARD_VIEW"

        ' Standard System Role Codes (matches db/scripts/007 seed)
        Public Const ROLE_SG As String = "SG"
        Public Const ROLE_SYSADMIN As String = "SYSADMIN"
        Public Const ROLE_OSG_CHIEF As String = "OSG_CHIEF"
        Public Const ROLE_RECORDS As String = "RECORDS"
        Public Const ROLE_SECRETARIAT As String = "SECRETARIAT"
        Public Const ROLE_LEGISLATIVE As String = "LEGISLATIVE"
        Public Const ROLE_FINANCE As String = "FINANCE"

        Public Const ROLE_ADMIN_STAFF As String = "ADMIN_STAFF"

        Public Shared Function GetDefaultPermissions(roleCodeOrName As String, Optional office As String = "") As HashSet(Of String)
            Dim permissions As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            Dim role = If(roleCodeOrName, "").Trim().ToUpperInvariant()
            Dim isManager As Boolean = False
            Dim isAdmin As Boolean = False
            Dim canArchive As Boolean = False
            Select Case role
                Case ROLE_SG, "SECRETARY-GENERAL"
                    ' Secretary-General oversees, approves/issues directives, and administers users/stations;
                    ' sections handle document registration, routing, processing, release, and filing.
                    permissions.UnionWith({
                        DOC_VIEW, DASHBOARD_VIEW, PDF_OPEN,
                        DOC_DIRECTIVE, AUDIT_VIEW, REP_VIEW,
                        USER_MANAGE, RFID_MANAGE, ROLE_MANAGE, REFERENCE_MANAGE, SYS_CONFIG
                    })
                    Return permissions
                Case ROLE_SYSADMIN, "SYSTEM ADMINISTRATOR"
                    isManager = True
                    isAdmin = True
                    canArchive = True
                Case ROLE_OSG_CHIEF, "OSG CHIEF"
                    isManager = True
                    canArchive = True
                Case ROLE_RECORDS, "RECORDS SECTION"
                    canArchive = True
                Case ROLE_SECRETARIAT, ROLE_LEGISLATIVE, "LEGISLATIVE SECTION", ROLE_FINANCE, "FINANCE SECTION"
                Case ROLE_ADMIN_STAFF, "ADMINISTRATIVE STAFF"
                    canArchive = RoutingStepService.SameOffice(office, SectionNames.Records)

                Case Else
                    Return permissions
            End Select

            permissions.UnionWith({DOC_VIEW, DOC_CREATE, DOC_EDIT, DOC_ROUTE, DASHBOARD_VIEW, PDF_OPEN, STORAGE_MANAGE})
            If canArchive Then permissions.Add(DOC_ARCHIVE)
            If isManager Then permissions.UnionWith({DOC_DIRECTIVE, AUDIT_VIEW, REP_VIEW})
            If isAdmin Then permissions.UnionWith({USER_MANAGE, RFID_MANAGE, ROLE_MANAGE, REFERENCE_MANAGE, SYS_CONFIG})
            If role = ROLE_SYSADMIN OrElse role = "SYSTEM ADMINISTRATOR" Then permissions.Add(DOC_DELETE)
            Return permissions
        End Function

        ''' <summary>
        ''' Secretary-General is the office head and primary station administrator; legacy
        ''' SYSADMIN badges remain accepted so pre-existing databases stay operable.
        ''' </summary>
        Public Shared Function IsAdminRole(role As String) As Boolean
            Dim r = If(role, "").Trim()
            Return r.Equals("Secretary-General", StringComparison.OrdinalIgnoreCase) OrElse
                   r.Equals(ROLE_SG, StringComparison.OrdinalIgnoreCase) OrElse
                   r.Equals("System Administrator", StringComparison.OrdinalIgnoreCase) OrElse
                   r.Equals(ROLE_SYSADMIN, StringComparison.OrdinalIgnoreCase)
        End Function
    End Class
End Namespace
