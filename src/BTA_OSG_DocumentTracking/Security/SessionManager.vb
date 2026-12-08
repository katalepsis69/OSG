Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Namespace BTA_OSG
    Public Class SessionManager
        Public Shared Property CurrentSession As SessionContext

        Public Shared Sub Login(session As SessionContext)
            CurrentSession = session
        End Sub

        Public Shared Sub Logout(Optional auditRepo As Object = Nothing)
            If CurrentSession IsNot Nothing Then
                CurrentSession = Nothing
            End If
        End Sub

        Public Shared Sub Touch()
            If CurrentSession IsNot Nothing Then
                CurrentSession.LastActivityUTC = DateTime.UtcNow
            End If
        End Sub

        ' Permission alias map ensuring backward-compatible permission code checks
        Private Shared ReadOnly _aliasMap As New Dictionary(Of String, String()) From {
            {RbacPolicy.DOCUMENT_VIEW_ALL, {RbacPolicy.DOC_VIEW, "DASHBOARD_VIEW"}},
            {RbacPolicy.DOCUMENT_CREATE, {RbacPolicy.DOC_CREATE}},
            {RbacPolicy.DOCUMENT_UPDATE, {RbacPolicy.DOC_EDIT}},
            {RbacPolicy.DIRECTIVE_ISSUE, {RbacPolicy.DOC_DIRECTIVE}},
            {RbacPolicy.ROUTING_CREATE, {RbacPolicy.DOC_ROUTE}},
            {RbacPolicy.STORAGE_UPDATE, {RbacPolicy.STORAGE_MANAGE}},
            {RbacPolicy.ROLE_MANAGE, {RbacPolicy.SYS_CONFIG}},
            {RbacPolicy.REPORT_EXPORT, {RbacPolicy.REP_VIEW}}
        }
        Public Shared Function HasPermission(code As String) As Boolean
            If CurrentSession Is Nothing OrElse CurrentSession.Permissions Is Nothing Then Return False
            Return PermissionSetHas(CurrentSession.Permissions, code)
        End Function

        Public Shared Function ActorHasPermission(userId As Integer, code As String) As Boolean
            If CurrentSession IsNot Nothing Then
                Return CurrentSession.User IsNot Nothing AndAlso
                       CurrentSession.User.UserID = userId AndAlso
                       HasPermission(code)
            End If
            If AppStartup.UserRepo Is Nothing Then Return False
            Return PermissionSetHas(AppStartup.UserRepo.GetUserPermissions(userId), code)
        End Function

        Public Shared Function StoredActorHasPermission(userId As Integer, code As String) As Boolean
            Return userId > 0 AndAlso AppStartup.UserRepo IsNot Nothing AndAlso
                   PermissionSetHas(AppStartup.UserRepo.GetUserPermissions(userId), code)
        End Function

        Public Shared Function SignedInActorHasPermission(userId As Integer, code As String) As Boolean
            Return CurrentSession IsNot Nothing AndAlso
                   CurrentSession.User IsNot Nothing AndAlso
                   CurrentSession.User.UserID = userId AndAlso
                   HasPermission(code)
        End Function

        Public Shared Function GetActorOffice(userId As Integer) As String
            Dim actor = GetActorUser(userId)
            Return If(actor Is Nothing, "", If(actor.Office, "").Trim())
        End Function

        Public Shared Function ActorCanRouteAcrossSections(userId As Integer) As Boolean
            Dim actor = GetActorUser(userId)
            Return actor IsNot Nothing AndAlso actor.CanRoute
        End Function

        Private Shared Function GetActorUser(userId As Integer) As User
            If CurrentSession IsNot Nothing Then
                If CurrentSession.User Is Nothing OrElse CurrentSession.User.UserID <> userId Then Return Nothing
                Return CurrentSession.User
            End If
            If AppStartup.UserRepo Is Nothing Then Return Nothing
            Return AppStartup.UserRepo.GetById(userId)
        End Function

        Public Shared Function ActorHasManagerRole(userId As Integer) As Boolean
            Dim roles As IEnumerable(Of Role)
            If CurrentSession IsNot Nothing Then
                If CurrentSession.User Is Nothing OrElse CurrentSession.User.UserID <> userId Then Return False
                roles = If(CurrentSession.Roles, New List(Of Role)())
            Else
                If AppStartup.UserRepo Is Nothing Then Return False
                roles = AppStartup.UserRepo.GetUserRoles(userId)
            End If

            For Each role In roles
                Dim roleCode = If(role.RoleCode, "")
                Dim roleName = If(role.RoleName, "")
                If RbacPolicy.IsAdminRole(roleCode) OrElse
                   roleCode.Equals(RbacPolicy.ROLE_OSG_CHIEF, StringComparison.OrdinalIgnoreCase) OrElse
                   roleName.Equals("OSG Chief", StringComparison.OrdinalIgnoreCase) Then Return True
            Next
            Return False
        End Function

        Public Shared Function ActorIsSecretaryGeneral(userId As Integer) As Boolean
            Dim roles As IEnumerable(Of Role)
            If CurrentSession IsNot Nothing Then
                If CurrentSession.User Is Nothing OrElse CurrentSession.User.UserID <> userId Then Return False
                roles = If(CurrentSession.Roles, New List(Of Role)())
            Else
                If AppStartup.UserRepo Is Nothing Then Return False
                roles = AppStartup.UserRepo.GetUserRoles(userId)
            End If

            For Each role In roles
                Dim roleCode = If(role.RoleCode, "").Trim()
                Dim roleName = If(role.RoleName, "").Trim()
                If roleCode.Equals(RbacPolicy.ROLE_SG, StringComparison.OrdinalIgnoreCase) OrElse
                   roleCode.Equals("Secretary-General", StringComparison.OrdinalIgnoreCase) OrElse
                   roleName.Equals("Secretary-General", StringComparison.OrdinalIgnoreCase) Then Return True
            Next
            Return False
        End Function

        Public Shared Function StoredActorHasManagerRole(userId As Integer) As Boolean
            If userId <= 0 OrElse AppStartup.UserRepo Is Nothing Then Return False
            For Each role In AppStartup.UserRepo.GetUserRoles(userId)
                Dim roleCode = If(role.RoleCode, "")
                Dim roleName = If(role.RoleName, "")
                If RbacPolicy.IsAdminRole(roleCode) OrElse
                   roleCode.Equals(RbacPolicy.ROLE_OSG_CHIEF, StringComparison.OrdinalIgnoreCase) OrElse
                   roleName.Equals("OSG Chief", StringComparison.OrdinalIgnoreCase) Then Return True
            Next
            Return False
        End Function

        Private Shared Function PermissionSetHas(permissions As HashSet(Of String), code As String) As Boolean
            If permissions.Contains(code) Then Return True
            Dim aliases As String() = Nothing
            If _aliasMap.TryGetValue(code, aliases) Then
                For Each aliasCode In aliases
                    If permissions.Contains(aliasCode) Then Return True
                Next
            End If
            For Each entry In _aliasMap
                If Array.IndexOf(entry.Value, code) >= 0 AndAlso permissions.Contains(entry.Key) Then Return True
            Next
            Return False
        End Function

        Public Shared ReadOnly Property IsLoggedIn As Boolean
            Get
                Return CurrentSession IsNot Nothing
            End Get
        End Property
    End Class
End Namespace
