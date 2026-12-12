Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class SectionApprovalNotifierTests

        <TestMethod>
        Public Sub FindNewlyApprovedForSection_MatchesOnlyApprovedDocsForUserSection()
            EmbeddedDB.Initialize()
            Dim finApprovedId = EmbeddedDB.AddDocument("FIN-NOTIF-001", "Finance", "Budget Release Approval",
                                                       "Office A", "Cashier", "UNFILED", "", "", "",
                                                       "APPROVED", "Finance Officer", "INCOMING", SectionNames.Finance, isOffline:=True)
            Dim finReviewId = EmbeddedDB.AddDocument("FIN-NOTIF-002", "Finance", "Pending Review Budget",
                                                     "Office A", "Cashier", "UNFILED", "", "", "",
                                                     "FOR_REVIEW", "SG", "INCOMING", SectionNames.Finance, isOffline:=True)
            Dim legApprovedId = EmbeddedDB.AddDocument("LEG-NOTIF-003", "Legislative", "Approved Bill",
                                                       "Office B", "Plenary", "UNFILED", "", "", "",
                                                       "APPROVED", "Legislative Officer", "INCOMING", SectionNames.Legislative, isOffline:=True)
            Try
                Dim seen As New HashSet(Of Integer)()
                Dim alerts = SectionApprovalNotifier.FindNewlyApprovedForSection(EmbeddedDB.DataSet.Tables("Documents"), SectionNames.Finance, seen)
                Assert.IsTrue(alerts.Exists(Function(a) a.DocumentID = finApprovedId), "Approved Finance document must trigger section alert.")
                Assert.IsFalse(alerts.Exists(Function(a) a.DocumentID = finReviewId), "Non-approved document must not trigger approval alert.")
                Assert.IsFalse(alerts.Exists(Function(a) a.DocumentID = legApprovedId), "Another section's approved document must not trigger Finance alert.")

                seen.Add(finApprovedId)
                Dim secondPass = SectionApprovalNotifier.FindNewlyApprovedForSection(EmbeddedDB.DataSet.Tables("Documents"), SectionNames.Finance, seen)
                Assert.IsFalse(secondPass.Exists(Function(a) a.DocumentID = finApprovedId), "Already-notified document ID must not re-fire.")
            Finally
                CleanupDocument(finApprovedId)
                CleanupDocument(finReviewId)
                CleanupDocument(legApprovedId)
            End Try
        End Sub

        <TestMethod>
        Public Sub FindNewlyApprovedForSection_SecretaryGeneral_ReturnsEmpty()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("FIN-NOTIF-SG", "Finance", "SG Approved Doc",
                                               "Office A", "Cashier", "UNFILED", "", "", "",
                                               "APPROVED", "Finance Officer", "INCOMING", SectionNames.Finance, isOffline:=True)
            Try
                Dim alerts = SectionApprovalNotifier.FindNewlyApprovedForSection(EmbeddedDB.DataSet.Tables("Documents"), SectionNames.SGOffice, New HashSet(Of Integer)())
                Assert.AreEqual(0, alerts.Count, "Secretary-General must not receive section-processing approval alerts.")
            Finally
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_SwitchToAssignedSectionAfterSgApproval_ShowsApprovalBannerAndNavBadge()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim previousSuppress = FormMain.SuppressAudioAndTrayForTests
            Dim docId As Integer = 0
            Try
                FormMain.SuppressAudioAndTrayForTests = True
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)

                Using mainForm As New FormMain()
                    docId = EmbeddedDB.AddDocument("FIN-NOTIF-UI1", "Finance", "Disbursement Voucher 2026",
                                                   "Applicant", "Cashier", "UNFILED", "", "", "",
                                                   "FOR_REVIEW", "Secretary-General", "INCOMING", SectionNames.SGOffice, isOffline:=True)

                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("NOTIFSG1", "Secretary-General", "Secretary-General", SectionNames.SGOffice, canRoute:=True)
                    mainForm.AuthenticateUser("NOTIFSG1")
                    Program.Coordinator.ApproveDocument(docId, mainForm.CurrentUser("FullName").ToString(), "Approved for disbursement", mainForm.CurrentStaffUserId())

                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("NOTIFFIN1", "Finance Clerk", SectionNames.Finance, SectionNames.Finance, canRoute:=True)
                    mainForm.AuthenticateUser("NOTIFFIN1")

                    Dim banner = DirectCast(GetType(FormMain).GetField("pnlApprovalBanner", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Panel)
                    Assert.IsNotNull(banner, "Dashboard must contain pnlApprovalBanner.")
                    Assert.IsTrue(IsSelfVisible(banner), "Switching to Finance Section after SG approval must display the approval alert banner.")

                    Dim navList = DirectCast(GetType(FormMain).GetField("navButtons", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), List(Of Button))
                    Assert.IsTrue(navList(0).Text.Contains("approved"), "Dashboard nav button must display unread approved badge.")

                    ' Collapsing and expanding the sidebar must keep the unread approval badge intact.
                    Dim toggle = GetType(FormMain).GetMethod("ToggleSidebarCollapsed", BindingFlags.Instance Or BindingFlags.NonPublic)
                    Assert.IsNotNull(toggle)
                    toggle.Invoke(mainForm, Nothing)
                    toggle.Invoke(mainForm, Nothing)
                    Assert.IsTrue(navList(0).Text.Contains("approved"), "Expanding the sidebar must preserve the unread Dashboard approval badge.")

                    Dim btnView = DirectCast(GetType(FormMain).GetField("btnViewApprovedAlerts", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Button)
                    Assert.IsNotNull(btnView)
                    Dim onClick = GetType(Control).GetMethod("OnClick", BindingFlags.NonPublic Or BindingFlags.Instance)
                    onClick.Invoke(btnView, New Object() {EventArgs.Empty})

                    Assert.IsFalse(IsSelfVisible(banner), "Clicking View Approved must dismiss the banner.")
                    Assert.IsFalse(navList(0).Text.Contains("approved"), "Clicking View Approved must clear the Dashboard unread badge.")
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                FormMain.SuppressAudioAndTrayForTests = previousSuppress
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                SessionManager.CurrentSession = previousSession
                CleanupDocument(docId)
            End Try
        End Sub

        Private Shared Function IsSelfVisible(ctrl As Control) As Boolean
            Dim mi = GetType(Control).GetMethod("GetState", BindingFlags.NonPublic Or BindingFlags.Instance)
            Return CBool(mi.Invoke(ctrl, New Object() {2}))
        End Function

        Private Shared Sub CleanupDocument(docId As Integer)
            If docId <= 0 Then Return
            For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives", "PortalOutbox"}
                If EmbeddedDB.DataSet.Tables.Contains(tableName) Then
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                End If
            Next
            EmbeddedDB.Save()
        End Sub
    End Class
End Namespace
