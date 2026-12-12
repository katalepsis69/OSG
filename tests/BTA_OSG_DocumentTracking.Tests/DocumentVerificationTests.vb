Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Linq
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class DocumentVerificationTests

        <TestMethod>
        Public Sub VerifyDocument_RecordsVerifierTimestampNotes_AndAppendsAudit()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("COMM-VER-001", "Regular Communication", "Barangay Resolution Request",
                                               "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "RECEIVED", "Secretariat Officer", "INCOMING", SectionNames.Secretariat,
                                               externalControlNumber:="COMM-2026-8201-VER1", isOffline:=True)
            Try
                EmbeddedDB.VerifyDocument(docId, "Amina Secretariat", "Requester email and endorsement letter checked.", False, "", 3)

                Dim doc = EmbeddedDB.GetDocumentByID(docId)
                Assert.IsNotNull(doc)
                Assert.AreEqual(3, doc.VerifiedByUserID)
                Assert.AreEqual("Amina Secretariat", doc.VerifiedByName)
                Assert.IsTrue(doc.VerifiedAtUTC.HasValue, "VerifiedAtUTC must be recorded.")
                Assert.AreEqual("Requester email and endorsement letter checked.", doc.VerificationNotes)
                Assert.IsFalse(doc.IsRestricted)

                Dim audits = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_VERIFIED'")
                Assert.IsTrue(audits.Length > 0, "Verification must append a DOCUMENT_VERIFIED audit entry.")
            Finally
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub VerifyDocument_MarkedProhibited_RequiresReason_AndSetsRestricted()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("COMM-VER-002", "Regular Communication", "Sealed Executive Record Request",
                                               "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "RECEIVED", "Secretariat Officer", "INCOMING", SectionNames.Secretariat,
                                               externalControlNumber:="COMM-2026-8202-VER2", isOffline:=True)
            Try
                Dim threw As Boolean = False
                Try
                    EmbeddedDB.VerifyDocument(docId, "Amina Secretariat", "Checked request.", True, "  ", 3)
                Catch ex As ArgumentException
                    threw = True
                End Try
                Assert.IsTrue(threw, "Marking a document prohibited during verification must require a restriction reason.")

                EmbeddedDB.VerifyDocument(docId, "Amina Secretariat", "Flagged during desk intake check.", True, "Closed-session record prohibited from release.", 3)
                Dim doc = EmbeddedDB.GetDocumentByID(docId)
                Assert.IsNotNull(doc)
                Assert.IsTrue(doc.IsRestricted)
                Assert.AreEqual("Closed-session record prohibited from release.", doc.RestrictionReason)
                Assert.AreEqual("Amina Secretariat", doc.VerifiedByName)
                Assert.IsTrue(doc.VerifiedAtUTC.HasValue)
            Finally
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_ShowsVerifyButtonForSectionDesk_AndDisplaysVerificationForSG()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    docId = EmbeddedDB.AddDocument("COMM-VER-003", "Regular Communication", "Official Travel Verification",
                                                   "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                   "RECEIVED", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat,
                                                   isOffline:=True)
                    SignIn(mainForm, "VERSEC01", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)

                    Using detail As New FormDocumentDetail(docId, mainForm)
                        Dim btnVerify = FindControlByName(Of Button)(detail, "btnVerify")
                        Assert.IsNotNull(btnVerify, "FormDocumentDetail must expose btnVerify for staff validation.")
                        Assert.IsTrue(IsSelfVisible(btnVerify) AndAlso btnVerify.Enabled, "Section desk custodian must see enabled Validate & Verify button before SG review.")
                    End Using

                    Program.Coordinator.VerifyDocument(docId, "Secretariat Clerk", "All requirements verified.", False, "", mainForm.CurrentStaffUserId())
                    EmbeddedDB.AddRoutingLog(docId, SectionNames.Secretariat, SectionNames.SGOffice, "Secretariat Clerk", "FOR_REVIEW", "Endorsed to SG")

                    SignIn(mainForm, "VERSG01", "Secretary-General", "Secretary-General", SectionNames.SGOffice)

                    Using detailSg As New FormDocumentDetail(docId, mainForm)
                        Dim allLabels = FindAllControls(Of Label)(detailSg).Select(Function(l) If(l.Text, "")).ToList()
                        Assert.IsTrue(allLabels.Any(Function(t) t.Contains("Secretariat Clerk") AndAlso t.Contains("Verified")),
                                      "SG detail overview must show recorded staff verification summary.")
                    End Using
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortal
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub VerifyDocument_RefusesUnauthorizedRoleAndTerminalDocument()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim activeDocId As Integer = 0
            Dim terminalDocId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    activeDocId = EmbeddedDB.AddDocument("COMM-VER-RBAC1", "Regular Communication", "Active Verify Guard",
                                                         "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                         "RECEIVED", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    terminalDocId = EmbeddedDB.AddDocument("COMM-VER-TERM1", "Regular Communication", "Released Verify Guard",
                                                           "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                           "RELEASED", "Records Clerk", "INCOMING", SectionNames.Records, isOffline:=True)

                    ' Secretary-General lacks DOC_EDIT and must be refused by VerifyDocument.
                    SignIn(mainForm, "VERSG02", "Secretary-General", "Secretary-General", SectionNames.SGOffice)
                    Dim sgRefused As Boolean = False
                    Try
                        Program.Coordinator.VerifyDocument(activeDocId, "Secretary-General", "Should refuse", False, "", mainForm.CurrentStaffUserId())
                    Catch ex As GuardRefusedException
                        sgRefused = True
                    End Try
                    Assert.IsTrue(sgRefused, "Secretary-General without DOC_EDIT must not be allowed to invoke VerifyDocument.")

                    ' Section staff with DOC_EDIT must still be refused on a terminal RELEASED document.
                    SignIn(mainForm, "VERSEC02", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)
                    Dim terminalRefused As Boolean = False
                    Try
                        Program.Coordinator.VerifyDocument(terminalDocId, "Secretariat Clerk", "Should refuse terminal", False, "", mainForm.CurrentStaffUserId())
                    Catch ex As GuardRefusedException
                        terminalRefused = True
                    End Try
                    Assert.IsTrue(terminalRefused, "VerifyDocument must refuse documents in a terminal status.")
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(activeDocId)
                CleanupDocument(terminalDocId)
            End Try
        End Sub

        <TestMethod>
        Public Sub OfflineResubmit_LogsCanonicalDocumentResubmittedAuditAction()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("COMM-RESUB-AUD1", "Regular Communication", "Resubmit Action Type Check",
                                               "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "FOR_REVISION", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
            Try
                Dim beforeCount = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_RESUBMITTED'").Length
                EmbeddedDB.ResubmitDocument(docId, "Secretariat Clerk", "Corrected endorsement", 3)
                Dim afterCount = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_RESUBMITTED'").Length
                Assert.AreEqual(beforeCount + 1, afterCount, "Offline ResubmitDocument must log canonical DOCUMENT_RESUBMITTED ActionType.")
            Finally
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub RegisterUser_SanitizesControlCharactersFromCardUid()
            EmbeddedDB.Initialize()
            Dim coord As New DesktopDataCoordinator(False)
            Dim rawUid = ChrW(2) & "  sanit-9911" & ChrW(13) & ChrW(10)
            coord.RegisterUser("Sanitized Badge User", SectionNames.Records, SectionNames.Records, rawUid, True, False, False, "Admin", 1)
            Dim found = EmbeddedDB.AuthenticateRFID("SANIT-9911")
            Assert.IsNotNull(found, "RegisterUser must strip control characters via SanitizeCardUid so clean badge reads match.")
            Assert.AreEqual("Sanitized Badge User", found("FullName").ToString())
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_HasUniqueMnemonics_ForReopenAndAcknowledge()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    docId = EmbeddedDB.AddDocument("COMM-MNEM-001", "Regular Communication", "Mnemonic Collision Check",
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                   "APPROVED", "Records Clerk", "INCOMING", SectionNames.Records, isOffline:=True)
                    SignIn(mainForm, "MNEMADM1", "Sys Admin", "System Administrator", SectionNames.SGOffice)
                    Using detail As New FormDocumentDetail(docId, mainForm)
                        Dim reopen = DirectCast(GetType(FormDocumentDetail).GetField("btnReopen", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                        Dim editBtn = DirectCast(GetType(FormDocumentDetail).GetField("btnEditDetails", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                        Dim approveBtn = DirectCast(GetType(FormDocumentDetail).GetField("btnApprove", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                        Dim ackBtn = DirectCast(GetType(FormDocumentDetail).GetField("btnAckDirective", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                        Assert.AreEqual("Reope&n", reopen.Text)
                        Assert.AreEqual("&Edit Details", editBtn.Text)
                        Assert.AreEqual("&Approve", approveBtn.Text)
                        Assert.AreEqual("Ackno&wledge Directive", ackBtn.Text)
                    End Using
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub SearchOnOpenPdf_RefusesWhenPdfOpenPermissionMissing()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    docId = EmbeddedDB.AddDocument("COMM-SRCH-PDF1", "Regular Communication", "Search PDF Permission Gate",
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "https://drive.google.com/file/d/test-pdf-rbac/view",
                                                   "RECEIVED", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    SignIn(mainForm, "SRCHPDF1", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)
                    SessionManager.CurrentSession.Permissions.Remove(RbacPolicy.PDF_OPEN)

                    Dim dgvSearch = DirectCast(GetType(FormMain).GetField("dgvSearch", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), DataGridView)
                    dgvSearch.BindingContext = New BindingContext()
                    Dim txtSearch = DirectCast(GetType(FormMain).GetField("txtSearchKey", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), TextBox)
                    txtSearch.Text = "COMM-SRCH-PDF1"
                    Dim onSearch = GetType(FormMain).GetMethod("OnSearch", BindingFlags.Instance Or BindingFlags.NonPublic)
                    onSearch.Invoke(mainForm, New Object() {Nothing, EventArgs.Empty})
                    Assert.IsTrue(dgvSearch.Rows.Count >= 1, "Search grid must show the matching test document.")
                    Dim firstVisibleCell = dgvSearch.Rows(0).Cells.Cast(Of DataGridViewCell)().FirstOrDefault(Function(c) c.Visible)
                    If firstVisibleCell IsNot Nothing Then dgvSearch.CurrentCell = firstVisibleCell

                    Dim onOpenPdf = GetType(FormMain).GetMethod("OnOpenPDF", BindingFlags.Instance Or BindingFlags.NonPublic)
                    onOpenPdf.Invoke(mainForm, New Object() {Nothing, EventArgs.Empty})

                    Dim lblStatus = DirectCast(GetType(FormMain).GetField("lblStatusMessage", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), ToolStripStatusLabel)
                    Assert.IsTrue(lblStatus.Text.Contains("Access Denied"), "OnOpenPDF must refuse launch when PDF_OPEN permission is absent.")
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_SetupPreviewTab_EnforcesPdfOpenAndUsesThemeSurface()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    docId = EmbeddedDB.AddDocument("COMM-PREV-RBAC1", "Regular Communication", "Preview Tab Gate Check",
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "https://drive.google.com/file/d/test-prev-rbac/view",
                                                   "RECEIVED", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    SignIn(mainForm, "PREVPDF1", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)
                    SessionManager.CurrentSession.Permissions.Remove(RbacPolicy.PDF_OPEN)

                    Using detail As New FormDocumentDetail(docId, mainForm)
                        Dim btnOpenExt = DirectCast(GetType(FormDocumentDetail).GetField("btnPreviewOpenExt", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Button)
                        Dim wvPreview = DirectCast(GetType(FormDocumentDetail).GetField("wvPreview", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(detail), Microsoft.Web.WebView2.WinForms.WebView2)
                        Assert.IsFalse(btnOpenExt.Enabled, "btnPreviewOpenExt must stay disabled when PDF_OPEN permission is missing.")
                        Assert.AreEqual(CivicCalmTheme.ColorSurface, wvPreview.DefaultBackgroundColor, "WebView2 preview must use CivicCalmTheme.ColorSurface.")
                    End Using
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub ApprovalBannerAndRestrictionOverviewBadge_MeetWcagAaContrast()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    Dim pnlBanner = DirectCast(GetType(FormMain).GetField("pnlApprovalBanner", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Panel)
                    Dim lblBanner = DirectCast(GetType(FormMain).GetField("lblApprovalBannerText", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Label)
                    Assert.IsNotNull(pnlBanner, "Dashboard approval banner panel must exist.")
                    Assert.IsNotNull(lblBanner, "Dashboard approval banner text label must exist.")

                    Dim bannerPanelRatio = WcagContrastRatio(lblBanner.ForeColor, pnlBanner.BackColor)
                    Dim bannerParentRatio = WcagContrastRatio(lblBanner.ForeColor, lblBanner.Parent.BackColor)
                    Assert.IsTrue(bannerPanelRatio >= 4.5, String.Format("Approval banner text contrast ({0:0.00}:1) must meet WCAG 2.2 AA 4.5:1.", bannerPanelRatio))
                    Assert.IsTrue(bannerParentRatio >= 4.5, String.Format("Approval banner layout container contrast ({0:0.00}:1) must meet WCAG 2.2 AA 4.5:1.", bannerParentRatio))

                    docId = EmbeddedDB.AddDocument("COMM-WCAG-001", "Regular Communication", "Restricted Contrast Verification",
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                   "RECEIVED", "Secretariat Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    EmbeddedDB.VerifyDocument(docId, "Secretariat Clerk", "Verified restricted classification.", True, "Closed-session deliberative record.", 3)
                    SignIn(mainForm, "WCAGSEC1", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)

                    Using detail As New FormDocumentDetail(docId, mainForm)
                        Dim lblRestrictedVal = FindAllControls(Of Label)(detail).FirstOrDefault(Function(l) If(l.Text, "").StartsWith("RESTRICTED / PROHIBITED", StringComparison.Ordinal))
                        Assert.IsNotNull(lblRestrictedVal, "Restricted document overview must render RESTRICTED / PROHIBITED badge label.")
                        Dim restrictedRatio = WcagContrastRatio(lblRestrictedVal.ForeColor, lblRestrictedVal.BackColor)
                        Assert.IsTrue(restrictedRatio >= 4.5, String.Format("Restricted overview badge contrast ({0:0.00}:1) must meet WCAG 2.2 AA 4.5:1.", restrictedRatio))
                    End Using
                    mainForm.AuthenticateUser("")
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_DashboardSearchAndLockedWorkspace_HaveUniqueVisibleMnemonics()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousCoordinator = Program.Coordinator
            Dim previousSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)
                Using mainForm As New FormMain()
                    mainForm.AuthenticateUser("")
                    Dim viewLocked = DirectCast(GetType(FormMain).GetField("viewLocked", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Panel)
                    Dim btnScanRfid = DirectCast(GetType(FormMain).GetField("btnScanRFID", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Button)
                    Dim btnLockedSignIn = FindAllControls(Of Button)(viewLocked).FirstOrDefault()
                    Assert.IsNotNull(btnLockedSignIn, "Locked workspace must contain an RFID sign-in button.")
                    Assert.AreEqual("Sign &In with RFID Badge", btnLockedSignIn.Text, "Locked workspace CTA must use Alt+I so it does not collide with header Alt+S (&Sign In).")
                    Assert.AreNotEqual(ExtractMnemonic(btnScanRfid.Text), ExtractMnemonic(btnLockedSignIn.Text))

                    Dim chkOnlyMine = DirectCast(GetType(FormMain).GetField("chkDashOnlyMine", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), CheckBox)
                    Dim btnDismiss = DirectCast(GetType(FormMain).GetField("btnDismissApprovedAlerts", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Button)
                    Assert.AreEqual("&Dismiss", btnDismiss.Text, "Approval banner dismiss button must use Alt+D so it does not collide with Assigned to &Me.")
                    Assert.AreNotEqual(ExtractMnemonic(chkOnlyMine.Text), ExtractMnemonic(btnDismiss.Text))

                    Dim btnSearch = DirectCast(GetType(FormMain).GetField("btnSearch", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Button)
                    Dim btnSearchRoute = DirectCast(GetType(FormMain).GetField("btnSearchRoute", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(mainForm), Button)
                    Assert.AreEqual("Route Selec&tion", btnSearchRoute.Text, "Search view Route Selection button must use Alt+T so it does not collide with &Search.")
                    Assert.AreNotEqual(ExtractMnemonic(btnSearch.Text), ExtractMnemonic(btnSearchRoute.Text))
                End Using
            Finally
                SessionManager.CurrentSession = previousSession
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                Program.IsDatabaseConnected = previousConnected
                Program.Coordinator = previousCoordinator
            End Try
        End Sub

        <TestMethod>
        Public Sub OfflineMetadataEdits_UpdateDetailsAndSoftCopyLink_SurviveXmlReloadWithPendingSync()
            Dim previousPath = EmbeddedDB.DbPath
            Dim scratch = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "bta_meta_" & Guid.NewGuid().ToString("N") & ".xml")
            Try
                EmbeddedDB.DbPath = scratch
                EmbeddedDB.Initialize()
                Dim docId = EmbeddedDB.AddDocument("COMM-META-001", "Regular Communication", "Original Title",
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                   "RECEIVED", "Records Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=False)
                EmbeddedDB.UpdateDocumentDetails(docId, "Edited Title", "Barangay Hall", "Office of the Speaker", "outgoing", "Request for Travel", "", "Edited remarks", "Records Clerk", 3)
                EmbeddedDB.UpdateSoftCopyLink(docId, "https://drive.google.com/file/d/meta-roundtrip/view", "Records Clerk", 3)
                EmbeddedDB.Save()
                EmbeddedDB.Initialize()

                Dim doc = EmbeddedDB.GetDocumentByID(docId)
                Assert.IsNotNull(doc, "Edited document must survive an XML reload.")
                Assert.AreEqual("Edited Title", doc.Title)
                Assert.AreEqual("Barangay Hall", doc.OriginOffice)
                Assert.AreEqual("Office of the Speaker", doc.DestinationOffice)
                Assert.AreEqual("OUTGOING", doc.FlowDirection)
                Assert.AreEqual("Request for Travel", doc.Subcategory)
                Dim row = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
                Assert.AreEqual("https://drive.google.com/file/d/meta-roundtrip/view", row("GDriveURL").ToString())
                Assert.IsTrue(Convert.ToBoolean(row("PendingSync")), "Offline metadata edits must stay queued for replay after a reload.")
            Finally
                EmbeddedDB.DbPath = previousPath
                EmbeddedDB.Initialize()
                For Each leftover In System.IO.Directory.GetFiles(System.IO.Path.GetDirectoryName(scratch), System.IO.Path.GetFileName(scratch) & "*")
                    Try
                        System.IO.File.Delete(leftover)
                    Catch
                    End Try
                Next
            End Try
        End Sub

        <TestMethod>
        Public Sub TerminalStates_AllSixStatuses_RefuseOfflineEditVerifyAndRoute()
            EmbeddedDB.Initialize()
            For Each terminalCode In DocumentStatus.TerminalStatusCodes
                Dim docId = EmbeddedDB.AddDocument("COMM-TERM-" & terminalCode, "Regular Communication", "Terminal guard " & terminalCode,
                                                   "Records", SectionNames.SGOffice, "UNFILED", "", "", "",
                                                   "RECEIVED", "Records Clerk", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                Try
                    EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)("CurrentStatus") = terminalCode

                    Assert.Throws(Of InvalidOperationException)(
                        Sub() EmbeddedDB.UpdateDocumentDetails(docId, "Changed", "O", "D", "INCOMING", "", "", "", "Records Clerk", 3),
                        terminalCode & " must refuse offline detail edits.")
                    Assert.Throws(Of InvalidOperationException)(
                        Sub() EmbeddedDB.VerifyDocument(docId, "Records Clerk", "Late check.", False, "", 3),
                        terminalCode & " must refuse offline verification.")
                    Assert.Throws(Of InvalidOperationException)(
                        Sub() EmbeddedDB.AddRoutingLog(docId, SectionNames.Secretariat, SectionNames.SGOffice, "Records Clerk", "FOR_REVIEW", "Late route", enforceRoutingPolicy:=True),
                        terminalCode & " must refuse offline routing.")
                    Assert.AreEqual("Terminal guard " & terminalCode, EmbeddedDB.GetDocumentByID(docId).Title, "A refused edit must leave the title untouched.")
                Finally
                    CleanupDocument(docId)
                End Try
            Next
        End Sub

        Private Shared Function WcagContrastRatio(fg As Color, bg As Color) As Double
            Dim l1 = RelativeLuminance(fg)
            Dim l2 = RelativeLuminance(bg)
            Return (Math.Max(l1, l2) + 0.05) / (Math.Min(l1, l2) + 0.05)
        End Function

        Private Shared Function RelativeLuminance(c As Color) As Double
            Dim lin = Function(ch As Byte) As Double
                          Dim s = ch / 255.0
                          Return If(s <= 0.04045, s / 12.92, Math.Pow((s + 0.055) / 1.055, 2.4))
                      End Function
            Return (0.2126 * lin(c.R)) + (0.7152 * lin(c.G)) + (0.0722 * lin(c.B))
        End Function

        Private Shared Function ExtractMnemonic(text As String) As Char
            If String.IsNullOrEmpty(text) Then Return Char.MinValue
            Dim i As Integer = 0
            While i < text.Length - 1
                If text(i) = "&"c Then
                    If text(i + 1) = "&"c Then
                        i += 2
                        Continue While
                    End If
                    Return Char.ToUpperInvariant(text(i + 1))
                End If
                i += 1
            End While
            Return Char.MinValue
        End Function

        Private Shared Sub SignIn(mainForm As FormMain, uid As String, fullName As String, role As String, office As String)
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser(uid, fullName, role, office, canRoute:=True, canMove:=True, canSoftCopy:=True)
            mainForm.AuthenticateUser(uid)
            Assert.IsNotNull(mainForm.CurrentUser, "Test user must authenticate.")
        End Sub

        Private Shared Function IsSelfVisible(ctrl As Control) As Boolean
            Dim mi = GetType(Control).GetMethod("GetState", BindingFlags.NonPublic Or BindingFlags.Instance)
            Return CBool(mi.Invoke(ctrl, New Object() {2}))
        End Function

        Private Shared Function FindControlByName(Of T As Control)(root As Control, name As String) As T
            For Each c As Control In root.Controls
                If TypeOf c Is T AndAlso String.Equals(c.Name, name, StringComparison.OrdinalIgnoreCase) Then Return DirectCast(c, T)
                Dim nested = FindControlByName(Of T)(c, name)
                If nested IsNot Nothing Then Return nested
            Next
            Return Nothing
        End Function

        Private Shared Function FindAllControls(Of T As Control)(root As Control) As System.Collections.Generic.List(Of T)
            Dim result As New System.Collections.Generic.List(Of T)()
            For Each c As Control In root.Controls
                If TypeOf c Is T Then result.Add(DirectCast(c, T))
                result.AddRange(FindAllControls(Of T)(c))
            Next
            Return result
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
