Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class RoleJobWorkflowTests
        <DataTestMethod>
        <DataRow("COMM", "Regular Communication", SectionNames.Secretariat, SectionNames.Records, SectionNames.Records)>
        <DataRow("TO", "Travel Order", SectionNames.Secretariat, SectionNames.Records, SectionNames.Records)>
        <DataRow("FIN", "Finance", SectionNames.Finance, SectionNames.Finance, SectionNames.Records)>
        <DataRow("LEG", "Legislative", SectionNames.Legislative, SectionNames.Legislative, SectionNames.Records)>
        Public Sub RoleJobs_CategoryJourney_ExposesAndCompletesEachDeskAction(prefix As String, category As String, desk As String, processing As String, filing As String)
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument(prefix & "-ROLE-JOURNEY", category, "Role workflow regression",
                        "Applicant", "Final recipient", "UNFILED", "", "", "", "RECEIVED", "Records clerk", "INCOMING", SectionNames.Records,
                        isOffline:=True)
                    Dim row = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
                    SignIn(main, prefix & "INTAKE", SectionNames.Records)
                    Program.Coordinator.RouteDocument(docId, SectionNames.Records, desk, "FOR_REVIEW", "Intake verified",
                        main.CurrentUser("FullName").ToString(), main.CurrentStaffUserId())
                    SignIn(main, prefix & "DESK", desk, canRoute:=False)
                    AssertButton(main, docId, "btnRoute", True, True)
                    Program.Coordinator.RouteDocument(docId, desk, SectionNames.SGOffice, "FOR_REVIEW", "Desk review completed",
                        main.CurrentUser("FullName").ToString(), main.CurrentStaffUserId())
                    SignIn(main, prefix & "SG", SectionNames.SGOffice, "Secretary-General")
                    AssertButtons(main, docId, ("btnApprove", True, True), ("btnReject", True, True), ("btnRequestRevision", True, True))
                    Program.Coordinator.ApproveDocument(docId, main.CurrentUser("FullName").ToString(), "Approved for processing", main.CurrentStaffUserId())
                    Assert.IsTrue(RoutingStepService.SameOffice(processing, row("AssignedSection").ToString()))
                    Assert.AreEqual(60, Progress(docId))
                    AssertButton(main, docId, "btnStartProcessing", False, False)

                    SignIn(main, prefix & "PROCESS", processing)
                    AssertButtons(main, docId, ("btnStartProcessing", True, True), ("btnRelease", False, True), ("btnArchive", False, True))
                    StartProcessing(docId, main)
                    Assert.AreEqual("IN_PROGRESS", row("CurrentStatus").ToString())
                    AssertButtons(main, docId, ("btnStartProcessing", False, True), ("btnRelease", True, True))
                    Program.Coordinator.ReleaseDocument(docId, main.CurrentUser("FullName").ToString(), "Processing completed", main.CurrentStaffUserId())
                    Assert.AreEqual("RELEASED", row("CurrentStatus").ToString())
                    Assert.IsTrue(RoutingStepService.SameOffice(filing, row("AssignedSection").ToString()))
                    Assert.AreEqual(80, Progress(docId))

                    SignIn(main, prefix & "FILE", filing)
                    Assert.IsTrue(MainViewContains(main, docId), "The final desk must retain the released document for filing.")
                    AssertButton(main, docId, "btnArchive", True, True)
                    Program.Coordinator.ArchiveDocument(docId, main.CurrentUser("FullName").ToString(), "Final supporting records filed", main.CurrentStaffUserId())
                    Assert.AreEqual("FILED", row("CurrentStatus").ToString())
                    Assert.AreEqual(100, Progress(docId))
                    Assert.AreEqual("Final recipient", row("DestinationOffice").ToString())
                    AssertButtons(main, docId, ("btnRoute", False, False), ("btnStartProcessing", False, True), ("btnRelease", False, True), ("btnArchive", False, True))
                    Assert.IsTrue(EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length >= 6)
                    main.AuthenticateUser("")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <DataTestMethod>
        <DataRow("COMM", "Regular Communication", SectionNames.Records)>
        <DataRow("FIN", "Finance", SectionNames.Records)>
        <DataRow("LEG", "Legislative", SectionNames.Records)>
        <DataRow("TO", "Travel Order", SectionNames.Records)>
        Public Sub RoleJobs_LegacyReleasedDocument_FinalDeskCanSeeAndFile(prefix As String, category As String, filing As String)
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument(prefix & "-LEGACY-RELEASE", category, "Legacy released regression",
                        "Applicant", "Final recipient", "UNFILED", "", "", "", "RELEASED", "Sender", "INCOMING", "Archived / Released", isOffline:=True)
                    SignIn(main, prefix & "LEGACYWRONG", SectionNames.Secretariat)
                    Assert.IsFalse(MainViewContains(main, docId))
                    AssertButton(main, docId, "btnArchive", False, False)
                    SignIn(main, prefix & "LEGACYFINAL", filing)
                    Assert.IsTrue(MainViewContains(main, docId), "Legacy release custody must be visible to its category's filing desk.")
                    AssertButton(main, docId, "btnArchive", True, True)
                    Program.Coordinator.ArchiveDocument(docId, main.CurrentUser("FullName").ToString(), "Recover final filing", main.CurrentStaffUserId())
                    Assert.AreEqual(100, Progress(docId))
                    main.AuthenticateUser("")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <TestMethod>
        Public Sub RoleJobs_RevisionResubmitReject_OffersOnlyCurrentOwnerActions()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument("COMM-ROLE-REVISION", "Regular Communication", "Revision workflow regression",
                        "Applicant", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "Reviewer", "INCOMING", SectionNames.SGOffice, isOffline:=True)
                    SignIn(main, "REVISIONEXEC", SectionNames.SGOffice, "Secretary-General")
                    Program.Coordinator.RequestRevision(docId, "Attach signed supporting document", SectionNames.Secretariat,
                        main.CurrentUser("FullName").ToString(), main.CurrentStaffUserId())
                    SignIn(main, "REVISIONWRONG", SectionNames.Finance)
                    AssertButtons(main, docId, ("btnResubmit", False, False), ("btnApprove", False, False))
                    SignIn(main, "REVISIONOWNER", SectionNames.Secretariat, canRoute:=False)
                    AssertButtons(main, docId, ("btnResubmit", True, True), ("btnRoute", False, False))
                    Program.Coordinator.ResubmitDocument(docId, main.CurrentUser("FullName").ToString(), "Signed attachment included", main.CurrentStaffUserId())
                    Assert.AreEqual("FOR_REVIEW", EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)("CurrentStatus").ToString())
                    SignIn(main, "REVISIONFINALSG", SectionNames.SGOffice, "Secretary-General")
                    AssertButton(main, docId, "btnApprove", True, True)
                    Program.Coordinator.RejectDocument(docId, main.CurrentUser("FullName").ToString(), "Request outside mandate", main.CurrentStaffUserId())
                    Assert.AreEqual("REJECTED", EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)("CurrentStatus").ToString())
                    AssertButtons(main, docId, ("btnApprove", False, False), ("btnRoute", False, False), ("btnStartProcessing", False, False), ("btnRelease", False, False))
                    main.AuthenticateUser("")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        <DataTestMethod>
        <DataRow("FIN", "Finance", SectionNames.Finance)>
        <DataRow("LEG", "Legislative", SectionNames.Legislative)>
        Public Sub RoleJobs_LegacyProcessingAtRecords_TransfersToCategoryDesk(prefix As String, category As String, processing As String)
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument(prefix & "-LEGACY-PROCESSING", category, "Legacy processing regression",
                        "Applicant", "Final recipient", "UNFILED", "", "", "", "IN_PROGRESS", "Sender", "INCOMING", SectionNames.Records, isOffline:=True)
                    SignIn(main, prefix & "RECOVER", SectionNames.Records, canRoute:=False)
                    AssertButton(main, docId, "btnStartProcessing", True, True)
                    StartProcessing(docId, main)
                    Dim doc = EmbeddedDB.GetDocumentByID(docId)
                    Assert.AreEqual("IN_PROGRESS", doc.CurrentStatusCode)
                    Assert.IsTrue(RoutingStepService.SameOffice(processing, doc.AssignedSection))
                    Assert.AreEqual("Final recipient", doc.DestinationOffice)
                    Assert.AreEqual(60, Progress(docId))
                    Dim logs = EmbeddedDB.GetRoutingLogsForDocument(docId)
                    Assert.AreEqual(SectionNames.Records, logs(logs.Count - 1).FromOffice)
                    Assert.IsTrue(RoutingStepService.SameOffice(processing, logs(logs.Count - 1).ToOffice))
                    SignIn(main, prefix & "RECOVERPROCESS", processing)
                    AssertButtons(main, docId, ("btnStartProcessing", False, False), ("btnRelease", True, True))
                    Program.Coordinator.ReleaseDocument(docId, main.CurrentUser("FullName").ToString(), "Complete recovered processing", main.CurrentStaffUserId())
                    Assert.AreEqual("RELEASED", EmbeddedDB.GetDocumentByID(docId).CurrentStatusCode)
                    main.AuthenticateUser("")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
            End Try
        End Sub

        Private Shared Sub SignIn(main As FormMain, uid As String, office As String, Optional role As String = "", Optional canRoute As Boolean = True)
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser(uid, "Officer " & uid, If(role = "", office, role), office, canRoute:=canRoute)
            main.AuthenticateUser(uid)
            Assert.IsNotNull(main.CurrentUser)
        End Sub

        Private Shared Sub AssertButton(main As FormMain, docId As Integer, name As String, visible As Boolean, enabled As Boolean)
            AssertButtons(main, docId, (name, visible, enabled))
        End Sub

        Private Shared Function IsSelfVisible(ctrl As Control) As Boolean
            Dim mi = GetType(Control).GetMethod("GetState", BindingFlags.NonPublic Or BindingFlags.Instance)
            Return CBool(mi.Invoke(ctrl, New Object() {2}))
        End Function

        Private Shared Sub AssertButtons(main As FormMain, docId As Integer, ParamArray checks As (Name As String, Visible As Boolean, Enabled As Boolean)())
            Using detail As New FormDocumentDetail(docId, main)
                For Each chk In checks
                    Dim field = GetType(FormDocumentDetail).GetField(chk.Name, BindingFlags.Instance Or BindingFlags.NonPublic)
                    Assert.IsNotNull(field, "Missing workflow action " & chk.Name)
                    Dim button = DirectCast(field.GetValue(detail), Button)
                    Assert.AreEqual(chk.Visible, IsSelfVisible(button), "Unexpected visibility for " & chk.Name)
                    If chk.Visible Then Assert.AreEqual(chk.Enabled, button.Enabled, "Unexpected availability for " & chk.Name)
                Next
            End Using
        End Sub

        Private Shared Sub StartProcessing(docId As Integer, main As FormMain)
            Using detail As New FormDocumentDetail(docId, main)
                Dim button = DirectCast(GetType(FormDocumentDetail).GetField("btnStartProcessing", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                Assert.IsTrue(IsSelfVisible(button) AndAlso button.Enabled)
                Assert.AreSame(button, detail.AcceptButton)
                Dim onClick = GetType(Control).GetMethod("OnClick", BindingFlags.NonPublic Or BindingFlags.Instance)
                onClick.Invoke(button, New Object() {EventArgs.Empty})
            End Using
        End Sub

        Private Shared Function Progress(docId As Integer) As Integer
            Return RoutingStepService.GetProgressPercentage(RoutingStepService.GetStepsForDocument(EmbeddedDB.GetDocumentByID(docId)))
        End Function

        Private Shared Function MainViewContains(main As FormMain, docId As Integer) As Boolean
            Dim grid = DirectCast(GetType(FormMain).GetField("dgvDashRecent", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(main), DataGridView)
            Dim view = DirectCast(grid.DataSource, DataView)
            Assert.IsNotNull(view)
            For Each entry As DataRowView In view
                If CInt(entry("DocumentID")) = docId Then Return True
            Next
            Return False
        End Function
    End Class
End Namespace
