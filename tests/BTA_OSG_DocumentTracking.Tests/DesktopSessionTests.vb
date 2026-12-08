Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Linq
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class DesktopSessionTests
        <TestMethod>
        Public Sub AuthenticateUser_RouteToSgThenSwitchBadge_ShowsRoutedDocumentInDashboard()
            Dim previousSession = SessionManager.CurrentSession
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("VISSECSENDER", "Visibility Sender", "Secretariat", SectionNames.Secretariat)
                    EmbeddedDB.AddUser("VISSGRECEIVER", "Visibility Receiver", "Secretary-General", SectionNames.SGOffice)
                    main.AuthenticateUser("VISSECSENDER")
                    Dim docId = EmbeddedDB.AddDocument("VIS-SG-ROUTE", "Regular Communication", "Receiving badge visibility",
                                                       "Applicant", "Final recipient", "UNFILED", "", "", "", "RECEIVED",
                                                       "Visibility Sender", "INCOMING", SectionNames.Secretariat)
                    Using route As New FormRouteDocument(docId, SectionNames.Secretariat, "Visibility Sender", main.CurrentStaffUserId())
                        InvokePrivate(route, "OnSave", route, EventArgs.Empty)
                        Assert.AreEqual(DialogResult.OK, route.DialogResult)
                    End Using
                    Dim document = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
                    Assert.AreEqual(SectionNames.SGOffice, document("AssignedSection").ToString())
                    Assert.AreEqual("Visibility Sender", document("AssignedStaff").ToString(), "Office routing must retain named staff assignment.")
                    FieldValue(Of ComboBox)(main, "cmbDashCategory").SelectedItem = "Finance"
                    FieldValue(Of ComboBox)(main, "cmbDashStatus").SelectedItem = "For Revision"
                    FieldValue(Of CheckBox)(main, "chkDashOnlyMine").Checked = True

                    main.AuthenticateUser("VISSGRECEIVER")

                    Dim dashboard = TryCast(FieldValue(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView)
                    Assert.IsNotNull(dashboard)
                    Assert.IsTrue(dashboard.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = docId),
                                  "The receiving SG dashboard must show the routed document after switching badges.")
                    Assert.AreEqual(SectionNames.All, FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem.ToString())
                    Assert.AreEqual(0, FieldValue(Of ComboBox)(main, "cmbDashCategory").SelectedIndex)
                    Assert.AreEqual(0, FieldValue(Of ComboBox)(main, "cmbDashStatus").SelectedIndex)
                    Assert.IsFalse(FieldValue(Of CheckBox)(main, "chkDashOnlyMine").Checked)
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
            End Try
        End Sub

        <TestMethod>
        Public Sub AuthenticateUser_SwitchToSectionBadge_ResetsFiltersAndKeepsReceivingDeskScope()
            Dim previousSession = SessionManager.CurrentSession
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("VISMANAGER", "Visibility Manager", "Secretary-General", SectionNames.SGOffice)
                    EmbeddedDB.AddUser("VISRECORDS", "Visibility Records", "Administrative Staff", SectionNames.Records)
                    main.AuthenticateUser("VISMANAGER")
                    FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem = SectionNames.Finance
                    FieldValue(Of ComboBox)(main, "cmbDashCategory").SelectedItem = "Finance"
                    FieldValue(Of ComboBox)(main, "cmbDashStatus").SelectedItem = "For Revision"
                    FieldValue(Of CheckBox)(main, "chkDashOnlyMine").Checked = True
                    Dim incomingId = EmbeddedDB.AddDocument("VIS-RECORDS-IN", "Regular Communication", "Incoming records",
                                                            "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                                            "Previous Sender", "INCOMING", SectionNames.Records)
                    Dim otherId = EmbeddedDB.AddDocument("VIS-RECORDS-OUT", "Regular Communication", "Other desk",
                                                         "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                                         "Visibility Records", "INCOMING", SectionNames.Finance)

                    main.AuthenticateUser("VISRECORDS")

                    Dim dashboard = DirectCast(FieldValue(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView)
                    Assert.IsTrue(dashboard.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = incomingId))
                    Assert.IsFalse(dashboard.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = otherId))
                    Assert.AreEqual(SectionNames.Records, FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem.ToString())
                    Assert.IsFalse(FieldValue(Of ComboBox)(main, "cmbDashSection").Enabled)
                    InvokePrivate(main, "ResetDashboardFilters")
                    Assert.AreEqual(SectionNames.Records, FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem.ToString())
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
            End Try
        End Sub

        <TestMethod>
        Public Sub RebindCurrentUser_UnchangedRoleAndOffice_PreservesDashboardFilters()
            Dim previousSession = SessionManager.CurrentSession
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("VISMIRROR", "Visibility Mirror", "Secretary-General", SectionNames.SGOffice)
                    main.AuthenticateUser("VISMIRROR")
                    FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem = SectionNames.Finance
                    FieldValue(Of ComboBox)(main, "cmbDashCategory").SelectedItem = "Finance"
                    FieldValue(Of ComboBox)(main, "cmbDashStatus").SelectedItem = "For Revision"
                    FieldValue(Of CheckBox)(main, "chkDashOnlyMine").Checked = True

                    InvokePrivate(main, "RebindCurrentUser")
                    main.RefreshActiveTabGrid()

                    Assert.AreEqual(SectionNames.Finance, FieldValue(Of ComboBox)(main, "cmbDashSection").SelectedItem.ToString())
                    Assert.AreEqual("Finance", FieldValue(Of ComboBox)(main, "cmbDashCategory").SelectedItem.ToString())
                    Assert.AreEqual("For Revision", FieldValue(Of ComboBox)(main, "cmbDashStatus").SelectedItem.ToString())
                    Assert.IsTrue(FieldValue(Of CheckBox)(main, "chkDashOnlyMine").Checked)
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
            End Try
        End Sub

        <TestMethod>
        Public Sub AuthenticateUser_OfflineRoute_UsesSignedInActorWithoutSql()
            Dim previousRepo = AppStartup.UserRepo
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                SessionManager.Logout()
                AppStartup.UserRepo = New UserRepository(New SqlConnectionFactory("Server=.\NONEXISTENT_SQL_999;Database=Missing;Connection Timeout=1;"))
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SESSIONROUTE", "Session Route Officer", "Secretariat", SectionNames.Secretariat)
                    main.AuthenticateUser("SESSIONROUTE")
                    Dim actorId = main.CurrentStaffUserId()
                    Assert.AreEqual(SectionNames.Secretariat, SessionManager.GetActorOffice(actorId))
                    Assert.IsTrue(SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.ROUTING_CREATE))
                    Assert.IsFalse(SessionManager.SignedInActorHasPermission(actorId + 1, RbacPolicy.ROUTING_CREATE))
                    Dim docId = EmbeddedDB.AddDocument("SESSION-ROUTE", "Regular Communication", "Session routing regression",
                                                       "Applicant", "Final recipient", "UNFILED", "", "", "", "RECEIVED",
                                                       "Session Route Officer", "INCOMING", SectionNames.Secretariat)
                    Using route As New FormRouteDocument(docId, SectionNames.Secretariat, "Session Route Officer", actorId)
                        InvokePrivate(route, "OnSave", route, EventArgs.Empty)
                        Assert.AreEqual(DialogResult.OK, route.DialogResult)
                    End Using
                    Dim doc = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
                    Assert.AreEqual("FOR_REVIEW", doc("CurrentStatus").ToString())
                    Assert.AreEqual(SectionNames.SGOffice, doc("AssignedSection").ToString())
                    Assert.AreEqual("Final recipient", doc("DestinationOffice").ToString())
                    Assert.IsTrue(CBool(doc("PendingSync")))
                    Dim logs = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId & " AND ActionTaken = 'FOR_REVIEW'")
                    Assert.AreEqual(1, logs.Length)
                    Assert.AreEqual(actorId, CInt(logs(0)("RoutedByUserID")))
                    Assert.IsTrue(CBool(logs(0)("PendingSync")))
                    Dim audit = EmbeddedDB.DataSet.Tables("AuditTrail").Select("UserName = 'Session Route Officer' AND ActionType = 'ROUTE_LOGGED'")
                    Assert.AreEqual(1, audit.Length)
                    Assert.AreEqual(actorId, CInt(audit(0)("UserID")))
                    main.AuthenticateUser("")
                    Assert.IsNull(SessionManager.CurrentSession)
                End Using
            Finally
                AppStartup.UserRepo = previousRepo
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
            End Try
        End Sub

        <TestMethod>
        Public Sub AuthenticateUser_BadgeSwitchAndMirror_RefreshIdentityRoleAndFlags()
            Dim previousSession = SessionManager.CurrentSession
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SESSIONA1234", "Session One", "Secretariat", SectionNames.Secretariat)
                    EmbeddedDB.AddUser("SESSIONB1234", "Session Two", "Records Section", SectionNames.Records, canRoute:=False)
                    main.AuthenticateUser("SESSIONA1234")
                    Dim firstId = main.CurrentStaffUserId()
                    main.AuthenticateUser("SESSIONB1234")
                    Dim secondId = main.CurrentStaffUserId()
                    Assert.IsNotNull(SessionManager.CurrentSession)
                    Assert.AreEqual(secondId, SessionManager.CurrentSession.User.UserID)
                    Assert.IsFalse(SessionManager.SignedInActorHasPermission(firstId, RbacPolicy.ROUTING_CREATE))
                    Assert.IsFalse(SessionManager.ActorCanRouteAcrossSections(secondId))
                    Dim row = main.CurrentUser
                    row("UserID") = secondId + 10000
                    row("Role") = "OSG Chief"
                    row("Office") = SectionNames.SGOffice
                    row("CanRoute") = True
                    InvokePrivate(main, "RebindCurrentUser")
                    Assert.AreEqual(secondId + 10000, SessionManager.CurrentSession.User.UserID)
                    Assert.AreEqual(SectionNames.SGOffice, SessionManager.GetActorOffice(secondId + 10000))
                    Assert.IsTrue(SessionManager.ActorCanRouteAcrossSections(secondId + 10000))
                    Assert.IsTrue(SessionManager.ActorHasManagerRole(secondId + 10000))
                    row("IsActive") = False
                    InvokePrivate(main, "RebindCurrentUser")
                    Assert.IsNull(main.CurrentUser)
                    Assert.IsNull(SessionManager.CurrentSession)
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
            End Try
        End Sub

        <TestMethod>
        Public Sub AuthenticateUser_ProductionCache_UsesOnlyMirroredPermissionGrants()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousSession = SessionManager.CurrentSession
            Dim previousConnected = Program.IsDatabaseConnected
            Try
                Program.IsDatabaseConnected = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SESSIONPERM", "Session Permission Officer", "Secretariat", SectionNames.Secretariat)
                    Dim row = EmbeddedDB.AuthenticateRFID("SESSIONPERM")
                    Assert.IsTrue(row.Table.Columns.Contains("PermissionCodes"), "The cache must carry server grants for offline login.")
                    row("PermissionCodes") = RbacPolicy.DOC_ROUTE
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = True
                    main.AuthenticateUser("SESSIONPERM")
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.ROUTING_CREATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DIRECTIVE_ISSUE))
                    row("PermissionCodes") = ""
                    InvokePrivate(main, "RebindCurrentUser")
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.ROUTING_CREATE), "Revoked or absent server grants must not be inferred from CanRoute.")
                    row("IsLocked") = True
                    InvokePrivate(main, "RebindCurrentUser")
                    Assert.IsNull(SessionManager.CurrentSession)
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        Private Shared Function FieldValue(Of T)(instance As Object, fieldName As String) As T
            Return DirectCast(instance.GetType().GetField(fieldName, BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(instance), T)
        End Function

        Private Shared Sub InvokePrivate(instance As Object, methodName As String, ParamArray args As Object())
            Dim method = instance.GetType().GetMethod(methodName, BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(method, "Missing method: " & methodName)
            method.Invoke(instance, args)
        End Sub
    End Class
End Namespace
