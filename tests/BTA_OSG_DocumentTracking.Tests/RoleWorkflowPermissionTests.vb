Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Linq
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public NotInheritable Class RoleWorkflowPermissionTests
        <TestMethod>
        <DataRow("RECORDS", "", True)>
        <DataRow(" Records Section ", "", True)>
        <DataRow("SECRETARIAT", "", False)>
        <DataRow("LEGISLATIVE", "", False)>
        <DataRow("Legislative Section", "", False)>
        <DataRow("FINANCE", "", False)>
        <DataRow("Finance Section", "", False)>
        <DataRow("ADMIN_STAFF", "", False)>
        <DataRow("Administrative Staff", "Records Section", True)>
        <DataRow("ADMIN_STAFF", "Finance Section", False)>
        <DataRow("ADMIN_STAFF", "Cashier / Disbursing Unit", False)>
        <DataRow("ADMIN_STAFF", "Secretariat", False)>
        Public Sub GetDefaultPermissions_OperationalDesk_ReturnsOnlyJobGrants(role As String, office As String, canArchive As Boolean)
            Dim expected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
                "DOC_VIEW", "DOC_CREATE", "DOC_EDIT", "DOC_ROUTE", "DASHBOARD_VIEW", "PDF_OPEN", "STORAGE_MANAGE"
            }
            If canArchive Then expected.Add("DOC_ARCHIVE")

            CollectionAssert.AreEquivalent(expected.ToArray(), RbacPolicy.GetDefaultPermissions(role, office).ToArray())
        End Sub

        <TestMethod>
        <DataRow("SG")>
        <DataRow("Secretary-General")>
        Public Sub GetDefaultPermissions_SecretaryGeneral_GrantsOversightAndApprovalWithoutCustodyActions(role As String)
            Dim expected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
                "DOC_VIEW", "DASHBOARD_VIEW", "PDF_OPEN",
                "DOC_DIRECTIVE", "AUDIT_VIEW", "REP_VIEW",
                "USER_MANAGE", "RFID_MANAGE", "ROLE_MANAGE", "REFERENCE_MANAGE", "SYS_CONFIG"
            }

            CollectionAssert.AreEquivalent(expected.ToArray(), RbacPolicy.GetDefaultPermissions(role).ToArray())
        End Sub

        <TestMethod>
        <DataRow("OSG_CHIEF", False, False)>
        <DataRow("OSG Chief", False, False)>
        <DataRow("SYSADMIN", True, True)>
        <DataRow("System Administrator", True, True)>
        Public Sub GetDefaultPermissions_OversightRole_PreservesWorkflowAndAdministration(role As String, administersStation As Boolean, deletesDocuments As Boolean)
            Dim expected As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase) From {
                "DOC_VIEW", "DOC_CREATE", "DOC_EDIT", "DOC_ROUTE", "DASHBOARD_VIEW", "PDF_OPEN", "STORAGE_MANAGE",
                "DOC_DIRECTIVE", "DOC_ARCHIVE", "AUDIT_VIEW", "REP_VIEW"
            }
            If administersStation Then expected.UnionWith({"USER_MANAGE", "RFID_MANAGE", "ROLE_MANAGE", "REFERENCE_MANAGE", "SYS_CONFIG"})
            If deletesDocuments Then expected.Add("DOC_DELETE")

            CollectionAssert.AreEquivalent(expected.ToArray(), RbacPolicy.GetDefaultPermissions(role).ToArray())
        End Sub

        <TestMethod>
        <DataRow("")>
        <DataRow("Unrecognized Role")>
        <DataRow("Records Supervisor")>
        Public Sub GetDefaultPermissions_UnknownRole_DeniesEvenWithRecordsOffice(role As String)
            Assert.AreEqual(0, RbacPolicy.GetDefaultPermissions(role, SectionNames.Records).Count)
        End Sub

        <TestMethod>
        Public Sub GetDefaultPermissions_NullRole_DeniesEvenWithRecordsOffice()
            Assert.AreEqual(0, RbacPolicy.GetDefaultPermissions(Nothing, SectionNames.Records).Count)
        End Sub

        <TestMethod>
        Public Sub GetDefaultPermissions_ReturnsIndependentCaseInsensitiveSets()
            Dim first = RbacPolicy.GetDefaultPermissions(" records ")
            Assert.IsTrue(first.Contains("doc_archive"))
            first.Clear()

            Assert.IsTrue(RbacPolicy.GetDefaultPermissions("RECORDS").Contains(RbacPolicy.DOC_ARCHIVE))
        End Sub

        <TestMethod>
        <DataRow("Records Section", "Records Section", True)>
        <DataRow("Secretariat", "Secretariat", False)>
        <DataRow("Legislative Section", "Legislative Section", False)>
        <DataRow("Finance Section", "Finance Section", False)>
        <DataRow("Administrative Staff", "Records Section", True)>
        <DataRow("Administrative Staff", "Secretariat", False)>
        <DataRow("Administrative Staff", "Finance Section", False)>
        Public Sub RefreshDesktopSession_DemoDesk_GrantsOrdinaryRoutingAndOnlyDeskFiling(role As String, office As String, canArchive As Boolean)
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("ROLEWORKFLOW", "Role Workflow Officer", role, office,
                                       canRoute:=False, canMove:=False, canSoftCopy:=False)
                    main.AuthenticateUser("ROLEWORKFLOW")

                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOCUMENT_VIEW_ALL))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOCUMENT_CREATE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOCUMENT_UPDATE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.ROUTING_CREATE), "Ordinary handoff does not require the cross-section flag.")
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DASHBOARD_VIEW))
                    Assert.AreEqual(canArchive, SessionManager.HasPermission(RbacPolicy.DOC_ARCHIVE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DIRECTIVE_ISSUE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.USER_MANAGE))
                    Assert.IsFalse(SessionManager.ActorCanRouteAcrossSections(main.CurrentStaffUserId()))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.STORAGE_UPDATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.PDF_OPEN))

                    main.CurrentUser("CanMove") = True
                    RefreshSession(main)

                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.STORAGE_UPDATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.PDF_OPEN))

                    main.CurrentUser("CanMove") = False
                    main.CurrentUser("CanSoftCopy") = True
                    RefreshSession(main)

                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.STORAGE_UPDATE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.PDF_OPEN))
                    Assert.IsFalse(SessionManager.ActorCanRouteAcrossSections(main.CurrentStaffUserId()))
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <TestMethod>
        <DataRow("Secretary-General")>
        <DataRow("OSG Chief")>
        <DataRow("System Administrator")>
        <DataRow("Records Section")>
        <DataRow("Secretariat")>
        Public Sub RefreshDesktopSession_SqlCache_RevokedGrantsStayRevoked(role As String)
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("ROLEREVOKED", "Revoked Role Officer", role, SectionNames.Records)
                    Dim row = EmbeddedDB.AuthenticateRFID("ROLEREVOKED")
                    row("PermissionCodes") = "DOC_VIEW,DOC_ROUTE,DOC_ARCHIVE"
                    row("CanRoute") = False
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = True
                    main.AuthenticateUser("ROLEREVOKED")
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.ROUTING_CREATE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOC_ARCHIVE))
                    Assert.IsFalse(SessionManager.ActorCanRouteAcrossSections(main.CurrentStaffUserId()))

                    row("PermissionCodes") = "DOC_VIEW"
                    RefreshSession(main)

                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOC_VIEW))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.ROUTING_CREATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOC_ARCHIVE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DIRECTIVE_ISSUE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOCUMENT_CREATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.STORAGE_UPDATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.PDF_OPEN))

                    row("PermissionCodes") = ""
                    RefreshSession(main)
                    Assert.AreEqual(0, SessionManager.CurrentSession.Permissions.Count)
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <TestMethod>
        Public Sub RefreshDesktopSession_DemoUnknownRole_DeniesAllGrantsDespiteFlags()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("ROLEUNKNOWN", "Unknown Role Officer", "Unrecognized Role", SectionNames.Records)
                    main.AuthenticateUser("ROLEUNKNOWN")
                    Assert.AreEqual(0, SessionManager.CurrentSession.Permissions.Count)
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <TestMethod>
        Public Sub RoleWorkflowMigration_IsEmbeddedAndRegisteredAfterExistingScripts()
            Const scriptName As String = "022_remove_travel_and_restrict_sg.sql"
            Const latestScript As String = "023_document_restriction_and_verification.sql"
            For Each requiredScript In {scriptName, latestScript}
                Using stream = GetType(DatabaseProvisioner).Assembly.GetManifestResourceStream("osgsql." & requiredScript)
                    Assert.IsNotNull(stream, "Provisioning must ship migration " & requiredScript & " inside the application.")
                    Assert.IsTrue(stream.Length > 0)
                End Using
            Next
            Dim catalog = GetType(DatabaseProvisioner).GetField("CatalogScripts", BindingFlags.Static Or BindingFlags.NonPublic)
            Assert.IsNotNull(catalog)
            Dim scripts = DirectCast(catalog.GetValue(Nothing), IEnumerable(Of Tuple(Of String, String))).ToArray()
            Assert.AreEqual(1, scripts.Count(Function(entry) entry.Item1 = "021_role_workflow_permissions.sql"))
            Assert.AreEqual(1, scripts.Count(Function(entry) entry.Item1 = scriptName))
            Assert.AreEqual(1, scripts.Count(Function(entry) entry.Item1 = latestScript))
            Assert.AreEqual(latestScript, scripts.Last().Item1)
            Assert.AreEqual(DatabaseProvisioner.AppDatabaseName, scripts.Last().Item2)
        End Sub

        Private Shared Sub RefreshSession(main As FormMain)
            Dim refresh = GetType(FormMain).GetMethod("RefreshDesktopSession", BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(refresh)
            refresh.Invoke(main, Nothing)
        End Sub
    End Class
End Namespace
