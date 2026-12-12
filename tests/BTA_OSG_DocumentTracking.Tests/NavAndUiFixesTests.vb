Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Linq
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class NavAndUiFixesTests

        Private Shared Function FieldVal(Of T)(instance As Object, fieldName As String) As T
            Dim fi = instance.GetType().GetField(fieldName, BindingFlags.NonPublic Or BindingFlags.Instance)
            Assert.IsNotNull(fi, "Field not found: " & fieldName)
            Return DirectCast(fi.GetValue(instance), T)
        End Function

        Private Shared Sub InvokeMethod(instance As Object, methodName As String, ParamArray args As Object())
            Dim mi = instance.GetType().GetMethod(methodName, BindingFlags.NonPublic Or BindingFlags.Public Or BindingFlags.Instance)
            Assert.IsNotNull(mi, "Method not found: " & methodName)
            mi.Invoke(instance, args)
        End Sub

        <TestMethod>
        Public Sub DataGridStyler_HidesInternalSyncAndSecurityColumnsAcrossAllSchemas()
            EmbeddedDB.Initialize()

            Using dgvDoc As New DataGridView(), dgvUser As New DataGridView(), dgvDir As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgvDoc)
                DataGridStyler.ApplyCivicStyle(dgvUser)
                DataGridStyler.ApplyCivicStyle(dgvDir)

                Using dtDoc = EmbeddedDB.DataSet.Tables("Documents").Clone(),
                      dtUser = EmbeddedDB.DataSet.Tables("Users").Clone(),
                      dtDir = EmbeddedDB.DataSet.Tables("Directives").Clone()

                    dgvDoc.BindingContext = New BindingContext()
                    dgvDoc.Width = 1200
                    dgvDoc.DataSource = dtDoc
                    DataGridStyler.FormatDocumentColumns(dgvDoc)

                    For Each hiddenCol In {"CabinetID", "ShelfNo", "BoxCode", "RevisionPunchlist", "ExternalControlNumber",
                                           "RequesterGender", "CreatedByUserID", "ModifiedByUserID", "IsNewOfflineRecord", "PendingSync", "RowVersion"}
                        Assert.IsFalse(dgvDoc.Columns(hiddenCol).Visible, hiddenCol & " must stay hidden in document grids")
                    Next

                    dgvUser.BindingContext = New BindingContext()
                    dgvUser.Width = 1200
                    dgvUser.DataSource = dtUser
                    DataGridStyler.FormatUserColumns(dgvUser)

                    For Each hiddenCol In {"RFID_UID_HASH", "RFID_UID_RAW", "PendingSync", "CanRoute", "CanMove", "CanSoftCopy", "PermissionCodes"}
                        Assert.IsFalse(dgvUser.Columns(hiddenCol).Visible, hiddenCol & " must stay hidden in user grids")
                    Next
                    Assert.AreEqual("Locked", dgvUser.Columns("IsLocked").HeaderText)

                    dgvDir.BindingContext = New BindingContext()
                    dgvDir.Width = 1200
                    dgvDir.DataSource = dtDir
                    DataGridStyler.FormatDirectiveColumns(dgvDir)

                    For Each hiddenCol In {"DirectiveCode", "IssuedByUserID", "PendingSync"}
                        Assert.IsFalse(dgvDir.Columns(hiddenCol).Visible, hiddenCol & " must stay hidden in directives grids")
                    Next
                End Using
            End Using
        End Sub

        <TestMethod>
        Public Sub DataGridStyler_RecomputesFlowWidthAfterRowsArrive()
            EmbeddedDB.Initialize()
            Using dgv As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgv)
                Using dt = EmbeddedDB.DataSet.Tables("Documents").Clone()
                    dgv.BindingContext = New BindingContext()
                    dgv.Width = 1200
                    dgv.DataSource = dt
                    DataGridStyler.FormatDocumentColumns(dgv)

                    Dim headerOnlyFlowWidth = dgv.Columns("FlowDirection").MinimumWidth

                    Dim row = dt.NewRow()
                    row("DocumentID") = 1
                    row("DocCode") = "COMM-2026-001"
                    row("DocType") = "Regular Communication"
                    row("Title") = "Test subject"
                    row("FlowDirection") = "INCOMING"
                    row("CurrentStatus") = "FOR_REVIEW"
                    dt.Rows.Add(row)

                    DataGridStyler.FormatDocumentColumns(dgv)
                    Assert.IsTrue(dgv.Columns("FlowDirection").MinimumWidth > headerOnlyFlowWidth,
                                  "Re-formatting after rows arrive must expand FlowDirection past the 4-char header width")
                End Using
            End Using
        End Sub

        <TestMethod>
        Public Sub EmbeddedDB_AddDocument_PreservesRegistrationLastActionTaken()
            EmbeddedDB.Initialize()
            Dim code = "UIREG-" & Guid.NewGuid().ToString("N").Substring(0, 6).ToUpperInvariant()
            Dim docId = EmbeddedDB.AddDocument(code, "Regular Communication", "Registration action probe",
                                               "Origin", "Destination", "CAB-1", "S-1", "BOX-1", "",
                                               "FOR_REVIEW", "Staff", "INCOMING", "Secretariat",
                                               lastAction:="Registered by Records Section and auto-routed to Secretariat")
            Try
                Dim rows = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)
                Assert.AreEqual(1, rows.Length)
                Assert.AreEqual("Registered by Records Section and auto-routed to Secretariat", rows(0)("LastActionTaken").ToString())

                EmbeddedDB.AddMovementLog(docId, "CAB-1/S-1/BOX-1", "CAB-2/S-2/BOX-2", "Staff", "Physical transfer")
                Assert.AreEqual("Moved storage to CAB-2/S-2/BOX-2", rows(0)("LastActionTaken").ToString())
            Finally
                For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                    Dim tbl = EmbeddedDB.DataSet.Tables(tableName)
                    For Each r As DataRow In tbl.Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
            End Try
        End Sub

        Private Shared Function IsSelfVisible(ctrl As Control) As Boolean
            ' WinForms Control.Visible walks up to the top-level Form; on an unshown Form,
            ' reading STATE_VISIBLE (bit 2) checks the control's own Visible flag without
            ' triggering FormMain.Shown (which opens the modal RFID login dialog).
            Dim mi = GetType(Control).GetMethod("GetState", BindingFlags.NonPublic Or BindingFlags.Instance)
            Return CBool(mi.Invoke(ctrl, New Object() {2}))
        End Function

        Private Shared Sub RaiseClick(btn As Button)
            Dim mi = GetType(Control).GetMethod("OnClick", BindingFlags.NonPublic Or BindingFlags.Instance)
            mi.Invoke(btn, New Object() {EventArgs.Empty})
        End Sub

        <TestMethod>
        Public Sub FormMain_AuthChrome_TogglesSignInAndLogoutState()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIAUTH01", "Auth Chrome Admin", "System Administrator", "ICT / Systems Administration")
                form.Size = New Size(1380, 850)
                Dim btnSign = FieldVal(Of Button)(form, "btnScanRFID")
                Dim btnOut = FieldVal(Of Button)(form, "btnLogout")

                Assert.AreEqual("&Sign In", btnSign.Text)
                Assert.AreEqual(CivicCalmTheme.ColorPrimary, btnSign.BackColor)
                Assert.IsFalse(IsSelfVisible(btnOut), "Logout button must stay hidden while logged out")

                form.AuthenticateUser("UIAUTH01")
                Assert.AreEqual("Switch &Badge", btnSign.Text)
                Assert.AreEqual(CivicCalmTheme.ColorWell, btnSign.BackColor)
                Assert.IsTrue(IsSelfVisible(btnOut), "Logout button must appear once signed in")

                form.AuthenticateUser("")
                Assert.AreEqual("&Sign In", btnSign.Text)
                Assert.IsFalse(IsSelfVisible(btnOut), "Logout button must hide again after logout")
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_RfidLogoutAndBadgeSwitch_WriteLogoutAudit_AndSqlMirrorPreservesActionType()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UILOGOUT1", "Logout User One", "Records Section", "Records Section")
                EmbeddedDB.AddUser("UILOGOUT2", "Logout User Two", "Secretary-General", "Office of the Secretary-General")
                Try
                    form.AuthenticateUser("UILOGOUT1")
                    form.AuthenticateUser("UILOGOUT2")
                    form.AuthenticateUser("")

                    Dim dtAudit = EmbeddedDB.DataSet.Tables("AuditTrail")
                    Dim user1Logouts = dtAudit.Select("UserName = 'Logout User One' AND ActionType = 'LOGOUT'")
                    Dim user2Logouts = dtAudit.Select("UserName = 'Logout User Two' AND ActionType = 'LOGOUT'")
                    Assert.IsTrue(user1Logouts.Length >= 1, "Switching badges must log LOGOUT for the outgoing RFID user.")
                    Assert.IsTrue(user2Logouts.Length >= 1, "Explicit logout must log LOGOUT for the active RFID user.")

                    Dim auditSql = DesktopDataCoordinator.SqlFor("AuditTrail")
                    Assert.IsTrue(auditSql.Contains("a.ActionType"), "Mirrored AuditTrail SQL must select ActionType so LOGOUT badges and filters work in SQL mode.")
                    Assert.IsTrue(auditSql.Contains("a.NewValuesJson"), "Mirrored AuditTrail SQL must preserve plain-text audit descriptions.")
                Finally
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName IN ('Logout User One', 'Logout User Two')")
                        r.Delete()
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("AuditTrail").Select("UserName IN ('Logout User One', 'Logout User Two')")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_DashboardToolbar_AndEmptyState_AreAlignedAndConnected()
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIDASHBAR1", "Dashboard Toolbar Clerk", SectionNames.Records, SectionNames.Records)
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UIDASHBAR1", simulated:=True)
                    Dim btnClear = FieldVal(Of Button)(form, "btnDashResetFilters")
                    Dim btnRoute = FieldVal(Of Button)(form, "btnRouteSelected")
                    Dim lblMsg = FieldVal(Of ToolStripStatusLabel)(form, "lblStatusMessage")
                    Dim lblCount = FieldVal(Of ToolStripStatusLabel)(form, "lblStatusCount")

                    Assert.AreEqual("&Clear Filters", btnClear.Text)
                    Assert.AreEqual(btnRoute.Height, btnClear.Height, "Reset/Clear Filters button must match sibling toolbar button heights")
                    Assert.IsTrue(lblMsg.Text.StartsWith("Authenticated:", StringComparison.Ordinal), "Authenticated sign-in must update status message")
                    Assert.IsTrue(lblCount.Text.EndsWith("Document") OrElse lblCount.Text.EndsWith("Documents"), "Dashboard must update lblStatusCount with Documents")

                    Dim foundNewBtn = GetButtonByText(form, "&New Document")
                    Assert.IsNotNull(foundNewBtn, "Dashboard toolbar must provide a New Document jump to Registry")
                    RaiseClick(foundNewBtn)
                    Assert.AreEqual(2, FieldVal(Of Integer)(form, "activeNavIndex"), "Clicking New Document must navigate to Document Registry")
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Dashboard Toolbar Clerk'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_DashboardFilter_DoesNotLeakIntoRegistryOrDirectives()
            Dim docId As Integer = 0
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIFILT01", "Filter Isolation SG", "Secretary-General", "Office of the Secretary-General")
                    docId = EmbeddedDB.AddDocument("UIFILT-001", "Regular Communication", "Isolation Probe Doc",
                                                   "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "",
                                                   "FOR_REVIEW", "Filter Isolation SG", "INCOMING", "Secretariat")
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UIFILT01")

                    Dim cmbStatus = FieldVal(Of ComboBox)(form, "cmbDashStatus")
                    Dim revIdx = cmbStatus.Items.IndexOf("For Revision")
                    Assert.IsTrue(revIdx > 0)
                    cmbStatus.SelectedIndex = revIdx

                    Dim dgvDash = FieldVal(Of DataGridView)(form, "dgvDashRecent")
                    Assert.AreEqual(0, dgvDash.Rows.Count, "Dashboard filtered to For Revision should hide FOR_REVIEW row")

                    InvokeMethod(form, "SwitchNavView", 2)
                    Dim dgvReg = FieldVal(Of DataGridView)(form, "dgvRegistry")
                    Assert.IsTrue(dgvReg.Rows.Count >= 1, "Document Registry must show visible documents unaffected by Dashboard filters")

                    InvokeMethod(form, "SwitchNavView", 4)
                    Dim dgvSearch = FieldVal(Of DataGridView)(form, "dgvSearch")
                    Assert.IsTrue(dgvSearch.Rows.Count >= 1, "Search & Storage grid must not be hidden by Dashboard filters")

                    InvokeMethod(form, "SwitchNavView", 3)
                    Assert.AreEqual(4, FieldVal(Of Integer)(form, "activeNavIndex"), "Removed SG Directives sidebar tab must refuse direct navigation")
                End Using
            Finally
                For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                    Dim tbl = EmbeddedDB.DataSet.Tables(tableName)
                    For Each r As DataRow In tbl.Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_RolePromotion_ReleasesPinnedDeskFilter()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIPROMO1", "Promotion Probe", "Records Section", "Records Section")
                form.Size = New Size(1380, 850)
                form.AuthenticateUser("UIPROMO1")

                Dim cmb = FieldVal(Of ComboBox)(form, "cmbDashSection")
                Assert.IsFalse(cmb.Enabled, "A section desk starts pinned to its own section.")
                Assert.AreEqual("Records Section", Convert.ToString(cmb.SelectedItem))

                ' The mirror updates the held Users row in place before the session rebinds.
                Dim user = EmbeddedDB.AuthenticateRFID("UIPROMO1")
                Assert.IsNotNull(user)
                user("Role") = "Secretary-General"
                user("Office") = SectionNames.SGOffice

                InvokeMethod(form, "RebindCurrentUser")

                Assert.IsTrue(cmb.Enabled, "Promotion to a global role must release the pinned desk filter.")
                Assert.AreEqual(0, cmb.SelectedIndex, "Promotion must reset the desk filter to All Sections.")
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_SidebarToggle_CollapsesAndExpands()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Dim sidebar = FieldVal(Of Panel)(form, "pnlSidebar")
                Dim toggle = FieldVal(Of Button)(form, "btnNavToggle")

                Assert.AreEqual(196, sidebar.Width)
                RaiseClick(toggle)
                Assert.AreEqual(56, sidebar.Width)
                RaiseClick(toggle)
                Assert.AreEqual(196, sidebar.Width)
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_DirectivesAndSearch_HaveExpectedActionsAndAccessGating()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UICLERK1", "Section Clerk", "Secretariat", "Secretariat")
                form.Size = New Size(1380, 850)

                ' SG Directives sidebar tab is removed for all users; Search view still exposes expected actions
                form.AuthenticateUser("UICLERK1")
                Dim navButtons = FieldVal(Of List(Of Button))(form, "navButtons")
                Assert.IsFalse(navButtons(3).Visible, "SG Directives sidebar tab must remain hidden")
                InvokeMethod(form, "SwitchNavView", 3)
                Assert.AreEqual(0, FieldVal(Of Integer)(form, "activeNavIndex"), "SG Directives navigation must be blocked")

                ' Search view has Quick View, Print Slip, and Route Selection parity
                InvokeMethod(form, "SwitchNavView", 4)
                Assert.IsNotNull(GetButtonByText(form, "&Quick View"), "Search view must include Quick View button")
                Assert.IsNotNull(GetButtonByText(form, "&Print Slip"), "Search view must include Print Slip button")
                Assert.IsNotNull(GetButtonByText(form, "Route Selec&tion"), "Search view must include Route Selection button")
            End Using
        End Sub

        <TestMethod>
        Public Sub DataGridStyler_ApplyCivicStyle_DisablesBlueColumnHeaderSelection()
            Using dgv As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgv)
                Assert.AreEqual(CivicCalmTheme.ColorWell, dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor)
                Assert.AreEqual(CivicCalmTheme.ColorInk, dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor)
            End Using
        End Sub

        <TestMethod>
        Public Sub DataGridStyler_DocumentColumns_FitWithinDesktopViewportWithoutOverflow()
            EmbeddedDB.Initialize()
            Using dgv As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgv)
                Using dt = EmbeddedDB.DataSet.Tables("Documents").Clone()
                    Dim r = dt.NewRow()
                    r("DocumentID") = 1
                    r("DocCode") = "COMM-2026-001"
                    r("DocType") = "Regular Communication"
                    r("Title") = "a"
                    r("OriginatingOffice") = "a"
                    r("DestinationOffice") = "a"
                    r("CurrentStatus") = "FOR_REVIEW"
                    r("AssignedStaff") = "a"
                    r("DateReceived") = "2026-11-29 19:02:17"
                    r("FlowDirection") = "INCOMING"
                    r("AssignedSection") = "Secretariat"
                    r("TargetDeadlineUTC") = "2026-12-02 19:02:04"
                    r("LastActionTaken") = "Registered by Records Section and auto-routed to Secretariat"
                    dt.Rows.Add(r)

                    dgv.BindingContext = New BindingContext()
                    dgv.Width = 1140
                    dgv.DataSource = dt
                    DataGridStyler.FormatDocumentColumns(dgv)

                    Dim totalMin As Integer = 0
                    For Each col As DataGridViewColumn In dgv.Columns
                        If col.Visible Then totalMin += col.MinimumWidth
                    Next
                    Assert.IsTrue(totalMin <= 1140, "Visible column MinimumWidths (" & totalMin & ") must fit inside 1140px desktop grid")

                    ' Even on a narrow 740px Registry viewport, unbreakable token columns must keep
                    ' enough width for COMM-2026-001 and INCOMING so codes never clip mid-word.
                    dgv.Width = 740
                    DataGridStyler.FormatDocumentColumns(dgv)
                    Dim minDocCode = TextRenderer.MeasureText("COMM-2026-001", CivicCalmTheme.FontIdentifier).Width + 10
                    Dim minFlow = TextRenderer.MeasureText("INCOMING", CivicCalmTheme.FontTabular).Width + 10
                    Assert.IsTrue(dgv.Columns("DocCode").MinimumWidth >= minDocCode, "DocCode must never clip COMM-2026-001")
                    Assert.IsTrue(dgv.Columns("FlowDirection").MinimumWidth >= minFlow, "FlowDirection must never clip INCOMING")
                End Using
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_RegistryView_HasQuickViewButton()
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIREGVW1", "Registry View Clerk", SectionNames.Records, SectionNames.Records)
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UIREGVW1", simulated:=True)
                    InvokeMethod(form, "SwitchNavView", 2)
                    Dim viewRegistry = FieldVal(Of Panel)(form, "viewRegistry")
                    Assert.IsNotNull(GetButtonByText(viewRegistry, "&Quick View"), "Registry toolbar must include Quick View button")
                    Assert.IsNotNull(GetButtonByText(viewRegistry, "&Print Routing Slip"), "Registry toolbar must include Print Routing Slip button")
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Registry View Clerk'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_Analytics_PreservesAmpersandsAndDrillsDownToDashboard()
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIANA01", "Analytics Probe Clerk", "Secretary-General", SectionNames.SGOffice)
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UIANA01", simulated:=True)
                    InvokeMethod(form, "SwitchNavView", 1)

                Dim viewAnalytics = FieldVal(Of Panel)(form, "viewAnalytics")
                Dim headings = FindAllLabels(viewAnalytics).Where(Function(l) l.Text.Contains("&")).ToList()
                Assert.IsTrue(headings.Count >= 3, "Analytics headings with & must exist")
                For Each lbl In headings
                    Assert.IsFalse(lbl.UseMnemonic, "Analytics heading '" & lbl.Text & "' must have UseMnemonic=False so & is not stripped")
                Next

                Dim btnRefresh = FieldVal(Of Button)(form, "btnAnalyticsRefresh")
                Assert.AreEqual(28, btnRefresh.Height)
                Assert.IsNotNull(btnRefresh.Image, "Refresh Analytics button must carry its icon")

                InvokeMethod(form, "DrillDownToDashboard", "Secretariat", "Regular Communication", "For Review")
                Assert.AreEqual(0, FieldVal(Of Integer)(form, "activeNavIndex"))
                Assert.AreEqual("Secretariat", FieldVal(Of ComboBox)(form, "cmbDashSection").SelectedItem.ToString())
                Assert.AreEqual("Regular Communication", FieldVal(Of ComboBox)(form, "cmbDashCategory").SelectedItem.ToString())
                Assert.AreEqual("For Review", FieldVal(Of ComboBox)(form, "cmbDashStatus").SelectedItem.ToString())
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Analytics Probe Clerk'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_DocumentGrids_HaveContextMenuAndCompactRegistryColumns()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIGRIDCMP1", "Compact Grid Clerk", SectionNames.Records, SectionNames.Records)
                form.Size = New Size(1380, 850)
                Dim docId = EmbeddedDB.AddDocument("COMP-2026-001", "Regular Communication", "Compact Grid Row",
                                                   "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "",
                                                   "FOR_REVIEW", "Staff Officer", "INCOMING", "Secretariat")
                Try
                    form.AuthenticateUser("UIGRIDCMP1", simulated:=True)
                    Dim dgvDash = FieldVal(Of DataGridView)(form, "dgvDashRecent")
                    Dim dgvReg = FieldVal(Of DataGridView)(form, "dgvRegistry")
                    Dim dgvSearch = FieldVal(Of DataGridView)(form, "dgvSearch")

                    Assert.IsNotNull(dgvDash.ContextMenuStrip, "Dashboard grid must attach right-click context menu")
                    Assert.IsNotNull(dgvReg.ContextMenuStrip, "Registry grid must attach right-click context menu")
                    Assert.IsNotNull(dgvSearch.ContextMenuStrip, "Search grid must attach right-click context menu")

                    dgvReg.BindingContext = New BindingContext()
                    InvokeMethod(form, "SwitchNavView", 2)

                    Assert.IsTrue(dgvReg.Columns("DocCode").Visible, "Compact Registry grid must show Document Code")
                    Assert.IsTrue(dgvReg.Columns("Title").Visible, "Compact Registry grid must show Title")
                    Assert.IsTrue(dgvReg.Columns("CurrentStatus").Visible, "Compact Registry grid must show Status")
                    For Each hiddenCol In {"DocumentID", "OriginatingOffice", "DestinationOffice", "AssignedStaff", "DateReceived", "TargetDeadlineUTC"}
                        Assert.IsFalse(dgvReg.Columns(hiddenCol).Visible, "Compact Registry grid should hide secondary column " & hiddenCol)
                    Next
                Finally
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        Dim tbl = EmbeddedDB.DataSet.Tables(tableName)
                        For Each r As DataRow In tbl.Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Compact Grid Clerk'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_DashboardToolbar_CleanSingleRow_AndStatusDoesNotClip()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Assert.IsNull(GetType(FormMain).GetField("txtDashSearch", BindingFlags.NonPublic Or BindingFlags.Instance),
                              "Unlabeled Dashboard quick-search textbox must stay removed")

                Dim btnReset = FieldVal(Of Button)(form, "btnDashResetFilters")
                Dim btnRoute = FieldVal(Of Button)(form, "btnRouteSelected")
                Assert.IsTrue(Object.ReferenceEquals(btnReset.Parent, btnRoute.Parent),
                              "Dashboard Clear Filters and Route Selection must share one clean toolbar row")
            End Using

            EmbeddedDB.Initialize()
            Using dgv As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgv)
                Using dt = EmbeddedDB.DataSet.Tables("Documents").Clone()
                    Dim r = dt.NewRow()
                    r("DocumentID") = 1
                    r("DocCode") = "COMM-2026-001"
                    r("DocType") = "Regular Communication"
                    r("Title") = "a"
                    r("OriginatingOffice") = "a"
                    r("DestinationOffice") = "a"
                    r("CurrentStatus") = "FOR_REVIEW"
                    r("AssignedStaff") = "aa"
                    r("DateReceived") = "2026-11-29 19:28:02"
                    r("FlowDirection") = "INCOMING"
                    r("AssignedSection") = "Secretariat"
                    r("TargetDeadlineUTC") = "2026-12-02 19:27:35"
                    r("LastActionTaken") = "Registered by Records Section and auto-routed to Secretariat"
                    dt.Rows.Add(r)

                    dgv.BindingContext = New BindingContext()
                    dgv.Width = 1140
                    dgv.DataSource = dt
                    DataGridStyler.FormatDocumentColumns(dgv)

                    Dim minStatus = TextRenderer.MeasureText("For Review", CivicCalmTheme.FontFieldLabel).Width + 16
                    Assert.IsTrue(dgv.Columns("CurrentStatus").Width >= minStatus,
                                  "CurrentStatus width must fit 'For Review' with 8px horizontal padding without ellipsis")
                End Using
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_RegistrySuggestions_PreserveItemsWhenUnchanged()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Dim cmbOrigin = FieldVal(Of ComboBox)(form, "cmbOrigin")
                Dim sample As New List(Of String) From {"Office A", "Office B"}
                InvokeMethod(form, "FillSuggestionCombo", cmbOrigin, sample)
                Assert.AreEqual(2, cmbOrigin.Items.Count)

                ' Keep typed partial text untouched when the suggestion list has not changed.
                cmbOrigin.Text = "Off"
                InvokeMethod(form, "FillSuggestionCombo", cmbOrigin, sample)
                Assert.AreEqual("Off", cmbOrigin.Text, "Unchanged suggestion refresh must not rewrite or flash ComboBox text")
                Assert.AreEqual(2, cmbOrigin.Items.Count)
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_AdminAndAudit_HaveAlignedLayout_ActionTypes_AndFiltering()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIAUDIT1", "Audit Admin SG", "Secretary-General", "Office of the Secretary-General")
                Dim docId = EmbeddedDB.AddDocument("AUD-2026-001", "Regular Communication", "Audit Check Doc",
                                                   "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "",
                                                   "FOR_REVIEW", "Audit Admin SG", "INCOMING", "Secretariat")
                Try
                    form.AuthenticateUser("UIAUDIT1")

                    ' Admin layout: both right-hand cards have headers and aligned button widths
                    Dim viewAdmin = FieldVal(Of Panel)(form, "viewAdmin")
                    Assert.IsTrue(FindAllLabels(viewAdmin).Any(Function(l) l.Text = "REGISTERED USERS & RFID BADGES" AndAlso Not l.UseMnemonic),
                                  "Users panel must display REGISTERED USERS & RFID BADGES header with UseMnemonic=False")
                    Dim btnAdd = FieldVal(Of Button)(form, "btnAddUser")
                    Dim btnUnlock = FieldVal(Of Button)(form, "btnUnlockUser")
                    Dim btnRevoke = FieldVal(Of Button)(form, "btnRevokeCard")
                    Assert.AreEqual(btnAdd.Width, btnUnlock.Width + 8 + btnRevoke.Width,
                                    "Admin action buttons must align to the same 320px width column")

                    ' Audit Trail: DOCUMENT_REGISTERED populated on offline registration transition & searchable by ActionType
                    EmbeddedDB.ApproveDocument(docId, "Audit Admin SG", "Approved")
                    Dim approvedAudit = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'APPROVED'")
                    Assert.IsTrue(approvedAudit.Length >= 1, "ApproveDocument must populate ActionType='APPROVED'")

                    Dim coordinator As New DesktopDataCoordinator(isDatabaseConnected:=False)
                    coordinator.RegisterDocument("AUD-2026-002", "Regular Communication", "Doc Two", "O", "D", "", "", "", "", "FOR_REVIEW", "", "INCOMING", "Secretariat", "", "", "Registered", "Audit Admin SG", 1)
                    Dim regAudit = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_REGISTERED'")
                    Assert.IsTrue(regAudit.Length >= 1, "Document registration must populate ActionType='DOCUMENT_REGISTERED'")

                    InvokeMethod(form, "SwitchNavView", 6)
                    Dim dgvAudit = FieldVal(Of DataGridView)(form, "dgvAudit")
                    dgvAudit.BindingContext = New BindingContext()
                    InvokeMethod(form, "OnFilterAudit", Nothing, EventArgs.Empty)

                    Assert.IsTrue(dgvAudit.Columns("ActionType").DisplayIndex < dgvAudit.Columns("ActionDescription").DisplayIndex,
                                  "ActionType must appear before ActionDescription in Audit Trail")

                    Dim txtAuditSearch = FieldVal(Of TextBox)(form, "txtAuditSearch")
                    txtAuditSearch.Text = "DOCUMENT_REGISTERED"
                    InvokeMethod(form, "OnFilterAudit", Nothing, EventArgs.Empty)
                    Assert.IsTrue(dgvAudit.Rows.Count >= 1, "Audit filter must match ActionType values")
                Finally
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Documents").Select("DocCode LIKE 'AUD-2026-%'")
                        Dim delId = Convert.ToInt32(r("DocumentID"))
                        r.Delete()
                        For Each tableName In {"Directives", "RoutingLogs", "Movements"}
                            For Each rel As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & delId)
                                rel.Delete()
                            Next
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Audit Admin SG'")
                        r.Delete()
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionDescription LIKE '%AUD-2026-%' OR ActionDescription LIKE '%Audit Admin SG%' OR ActionDescription LIKE '%Audit Check Doc%' OR ActionDescription LIKE '%Doc Two%'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub DataGridStyler_AuditActionColors_MapsSemanticTokens()
            Dim bg As Color
            Dim fg As Color

            Assert.IsTrue(DataGridStyler.AuditActionColors("LOGIN_FAILURE", bg, fg))
            Assert.AreEqual(CivicCalmTheme.ColorBadgeRevisionBg, bg)
            Assert.AreEqual(CivicCalmTheme.ColorBadgeText, fg)

            Assert.IsTrue(DataGridStyler.AuditActionColors("DOCUMENT_REGISTERED", bg, fg))
            Assert.AreEqual(CivicCalmTheme.ColorBadgeApprovedBg, bg)
            Assert.AreEqual(CivicCalmTheme.ColorBadgeText, fg)

            Assert.IsTrue(DataGridStyler.AuditActionColors("ROUTE_LOGGED", bg, fg))
            Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, bg)
            Assert.AreEqual(CivicCalmTheme.ColorBadgeText, fg)

            Assert.IsTrue(DataGridStyler.AuditActionColors("DIRECTIVE_ADDED", bg, fg))
            Assert.AreEqual(CivicCalmTheme.ColorBadgeReviewBg, bg)
            Assert.AreEqual(CivicCalmTheme.ColorBadgeText, fg)
        End Sub

        <TestMethod>
        Public Sub FormMain_DashboardWatermarkClick_StaysOnDashboard_AndBadgesKeepBoldSelectionColors()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Dim lblDash = FieldVal(Of Label)(form, "lblDashWatermark")
                InvokeMethod(lblDash, "OnClick", EventArgs.Empty)
                Assert.AreEqual(0, FieldVal(Of Integer)(form, "activeNavIndex"),
                                "Clicking empty Dashboard watermark must never silently redirect to Document Registry")
            End Using

            ' Bold badge fills must survive selected-row highlight across document grids and directives.
            Using dgvDoc As New DataGridView(), dgvDir As New DataGridView()
                DataGridStyler.ApplyCivicStyle(dgvDoc)
                DataGridStyler.ApplyCivicStyle(dgvDir)

                Dim selBg As Color = Color.Empty
                Dim selFg As Color = Color.Empty
                AddHandler dgvDoc.CellFormatting, Sub(s, e)
                                                      If e.RowIndex = 0 AndAlso e.ColumnIndex >= 0 AndAlso dgvDoc.Columns(e.ColumnIndex).Name = "CurrentStatus" Then
                                                          selBg = e.CellStyle.SelectionBackColor
                                                          selFg = e.CellStyle.SelectionForeColor
                                                      End If
                                                  End Sub

                Using dtDoc As New DataTable()
                    dtDoc.Columns.Add("DocumentID", GetType(Integer))
                    dtDoc.Columns.Add("CurrentStatus", GetType(String))
                    dtDoc.Rows.Add(1, "FOR_REVIEW")
                    dgvDoc.BindingContext = New BindingContext()
                    dgvDoc.DataSource = dtDoc
                    DataGridStyler.FormatDocumentColumns(dgvDoc)
                    Dim unused = dgvDoc.Rows(0).Cells("CurrentStatus").FormattedValue
                    Assert.AreEqual(CivicCalmTheme.ColorBadgeReviewBg, selBg, "Selected row must keep bold status pill fill")
                    Assert.AreEqual(CivicCalmTheme.ColorBadgeText, selFg, "Selected row must keep crisp white badge text")
                End Using

                Dim dirBg As Color = Color.Empty
                AddHandler dgvDir.CellFormatting, Sub(s, e)
                                                      If e.RowIndex = 0 AndAlso e.ColumnIndex >= 0 AndAlso dgvDir.Columns(e.ColumnIndex).Name = "SGDirective" Then
                                                          dirBg = e.CellStyle.BackColor
                                                      End If
                                                  End Sub

                Using dtDir As New DataTable()
                    dtDir.Columns.Add("DirectiveID", GetType(Integer))
                    dtDir.Columns.Add("SGDirective", GetType(String))
                    dtDir.Rows.Add(1, "Approved & Archived")
                    dgvDir.BindingContext = New BindingContext()
                    dgvDir.DataSource = dtDir
                    DataGridStyler.FormatDirectiveColumns(dgvDir)
                    Dim unused2 = dgvDir.Rows(0).Cells("SGDirective").FormattedValue
                    Assert.AreEqual(CivicCalmTheme.ColorBadgeApprovedBg, dirBg, "Directives grid must render bold semantic action pills")
                End Using
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_NavbarButtons_AreDoubleBuffered_AndSkipUnchangedIconRebinds()
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UINAVDBL1", "Nav Buffer Clerk", SectionNames.Records, SectionNames.Records)
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UINAVDBL1", simulated:=True)
                    Dim navButtons = FieldVal(Of List(Of Button))(form, "navButtons")
                    Dim dblProp = GetType(Control).GetProperty("DoubleBuffered", BindingFlags.Instance Or BindingFlags.NonPublic)
                    Assert.IsNotNull(dblProp)
                    For Each btn In navButtons
                        Assert.IsTrue(CBool(dblProp.GetValue(btn, Nothing)), "Navbar button '" & btn.Name & "' must have DoubleBuffered enabled")
                    Next

                    ' Switching to Search changes only Dashboard and Search; unaffected tabs like Registry keep exact cached references.
                    Dim registryImgBefore = navButtons(2).Image
                    InvokeMethod(form, "SwitchNavView", 4)
                    Assert.IsTrue(Object.ReferenceEquals(registryImgBefore, navButtons(2).Image),
                                  "Unchanged sidebar buttons must not reallocate or reassign Image on tab switch")

                    Dim lblClock = FieldVal(Of ToolStripStatusLabel)(form, "lblStatusClock")
                    Assert.AreEqual(16, lblClock.Text.Length, "Status clock should render yyyy-MM-dd HH:mm so StatusStrip does not repaint every second")
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Nav Buffer Clerk'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub RoutingSlipPrintService_PreviewForm_RendersA4WithoutInstalledPrinters()
            Dim doc As New Document With {
                .DocumentID = 42,
                .DocCode = "COMM-2026-042",
                .DocumentTypeID = 1,
                .Title = "Printerless Preview Probe",
                .OriginOffice = "BARMM Ministry",
                .DestinationOffice = "OSG",
                .AssignedSection = "Secretariat",
                .FlowDirection = "INCOMING",
                .RegisteredAtUTC = DateTime.UtcNow
            }
            Dim service As New RoutingSlipPrintService(doc)
            Using bmp = service.RenderPreviewBitmap(1.0F)
                Assert.AreEqual(827, bmp.Width)
                Assert.AreEqual(1169, bmp.Height)
            End Using

            Using preview As New RoutingSlipPreviewForm(service, doc.DocCode)
                Assert.IsFalse(preview.MinimizeBox, "Modal preview dialog must disable MinimizeBox so minimizing it cannot minimize FormMain.")
                Assert.IsNotNull(GetButtonByText(preview, "Zoom &Out"))
                Assert.IsNotNull(GetButtonByText(preview, "Zoom &In"))
                Assert.IsNotNull(GetButtonByText(preview, "&Fit Width"))
                Assert.IsNotNull(GetButtonByText(preview, "&Print"))
                Assert.IsNotNull(GetButtonByText(preview, "&Save Image..."))
                Assert.IsNotNull(GetButtonByText(preview, "C&lose"))
            End Using
        End Sub

        <TestMethod>
        Public Sub FormRouteDocument_SingleVsBulk_AndActionBorderAreCorrect()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("RTE-UI-1", "Regular Communication", "Route UI Doc",
                                               "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "",
                                               "FOR_REVIEW", "Staff", "INCOMING", "Secretariat")
            Try
                Using singleDlg As New FormRouteDocument(docId, "", "Staff", 1, Nothing, "", New List(Of Integer) From {docId})
                    Assert.AreEqual("Log Document Office Routing Step", singleDlg.Text)
                    Dim txtFrom = FieldVal(Of TextBox)(singleDlg, "txtFrom")
                    Assert.AreEqual("Secretariat", txtFrom.Text, "Single-doc selection must resolve real section instead of bulk placeholder")
                    Dim cmbAction = FieldVal(Of ComboBox)(singleDlg, "cmbAction")
                    Assert.AreNotEqual(FlatStyle.Flat, cmbAction.FlatStyle, "Action Taken dropdown must keep standard border matching To Office")
                    Dim cmbTo = FieldVal(Of ComboBox)(singleDlg, "cmbTo")
                    Assert.AreEqual(1, cmbTo.Items.Count, "A normal route is locked to the next roadmap office, not the whole desk list.")
                    Assert.AreEqual(SectionNames.SGOffice, cmbTo.Items(0).ToString(),
                                    "A Secretariat-held document must route to the Office of the Secretary-General next.")
                    singleDlg.CreateControl()
                    singleDlg.PerformLayout()
                    Dim cmbToLeft = singleDlg.PointToClient(cmbTo.PointToScreen(Point.Empty)).X
                    Assert.IsTrue(cmbTo.DropDownWidth <= cmbTo.Width, $"To Office dropdown width ({cmbTo.DropDownWidth}) must not exceed its ComboBox width ({cmbTo.Width}).")
                    Assert.IsTrue(cmbToLeft + cmbTo.DropDownWidth <= singleDlg.ClientSize.Width, "To Office dropdown must not overflow the dialog right edge.")
                End Using

                Using bulkDlg As New FormRouteDocument(docId, "", "Staff", 1, Nothing, "", New List(Of Integer) From {docId, docId + 1})
                    Assert.AreEqual("Log Routing Step for 2 Documents", bulkDlg.Text)
                    Assert.AreEqual("(each document's current section desk)", FieldVal(Of TextBox)(bulkDlg, "txtFrom").Text)
                End Using

                Using mainFrm As New FormMain()
                    Dim portalDocId = EmbeddedDB.AddDocument("RTE-PORTAL-1", "Regular Communication", "Portal Doc",
                                                             "HALELE (usopcjfairoz@gmail.com)", "Office of the Secretary-General", "CAB-1", "S-1", "BOX-1", "",
                                                             "FOR_REVIEW", "Staff", "INCOMING", SectionNames.Secretariat)
                    Dim archivedDocId = EmbeddedDB.AddDocument("RTE-ARCH-1", "Regular Communication", "Archived Doc",
                                                               "Records Section", SectionNames.Archival, "CAB-1", "S-1", "BOX-1", "",
                                                               "FILED", "Staff", "INCOMING", "Archived / Filed")
                    Try
                        Dim history = mainFrm.OfficeHistoryForRouting()
                        Assert.IsFalse(history.Contains("HALELE (usopcjfairoz@gmail.com)"),
                                       "External requester OriginatingOffice must never appear in To Office suggestions.")
                        Assert.IsFalse(history.Contains(SectionNames.Archival),
                                       "Central Archival is a terminal filing stage and must not appear in To Office suggestions.")
                        Assert.IsTrue(history.Contains("Office of the Secretary-General"),
                                      "DestinationOffice history should still be suggested.")
                        Assert.AreEqual("", mainFrm.LastRoutedOfficeFor(archivedDocId),
                                        "LastRoutedOfficeFor must not prefill To Office with Central Archival.")
                    Finally
                        For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                            For Each idToDelete In {portalDocId, archivedDocId}
                                For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & idToDelete)
                                    r.Delete()
                                Next
                            Next
                        Next
                    End Try
                End Using
            Finally
                For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_AndQuickView_ExposeBoldHeaderPill_SingleActionBar_AndPrintButton()
            Using mainFrm As New FormMain()
                mainFrm.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIDETAIL1", "Detail SG", "Secretary-General", "Office of the Secretary-General")
                Dim docId = EmbeddedDB.AddDocument("DET-UI-1", "Regular Communication", "Detail Layout Doc",
                                                   "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "",
                                                   "FOR_REVIEW", "Detail SG", "INCOMING", "Secretariat")
                Try
                    mainFrm.AuthenticateUser("UIDETAIL1")
                    Using detail As New FormDocumentDetail(docId, mainFrm)
                        Assert.IsFalse(detail.MinimizeBox, "Modal Document Details dialog must disable MinimizeBox so minimizing it cannot minimize the whole app.")
                        Dim pill = FieldVal(Of Label)(detail, "lblHeaderPill")
                        Assert.AreEqual("For Review", pill.Text)
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeReviewBg, pill.BackColor)
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeText, pill.ForeColor)
                    End Using

                    Using qv As New FormDocumentQuickView(docId)
                        Assert.IsNotNull(GetButtonByText(qv, "&Print Slip"), "Quick View must offer direct Print Slip action")
                        Assert.IsNotNull(GetButtonByText(qv, "&Full Details"))
                    End Using
                Finally
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Detail SG'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_SearchView_ShowsStorageLandmarks_AndCleanDivider()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UISRCHVW1", "Search View Clerk", SectionNames.Records, SectionNames.Records)
                form.Size = New Size(1380, 850)
                Dim docId = EmbeddedDB.AddDocument("SRCH-STOR-1", "Regular Communication", "Vaulted Folder",
                                                   "Origin", "Dest", "CAB-7", "S-2", "BOX-09", "",
                                                   "FOR_REVIEW", "Staff Officer", "INCOMING", "Secretariat")
                Try
                    form.AuthenticateUser("UISRCHVW1", simulated:=True)
                    Dim dgvSearch = FieldVal(Of DataGridView)(form, "dgvSearch")
                    dgvSearch.BindingContext = New BindingContext()
                    InvokeMethod(form, "SwitchNavView", 4)

                    Assert.IsTrue(dgvSearch.Columns("CabinetID").Visible, "Search & Storage must show CabinetID")
                    Assert.IsTrue(dgvSearch.Columns("ShelfNo").Visible, "Search & Storage must show ShelfNo")
                    Assert.IsTrue(dgvSearch.Columns("BoxCode").Visible, "Search & Storage must show BoxCode")
                    Assert.AreEqual("Cabinet", dgvSearch.Columns("CabinetID").HeaderText)
                    Assert.IsFalse(dgvSearch.Columns("OriginatingOffice").Visible, "Search & Storage hides secondary origin column to fit storage landmarks")

                    Dim viewSearch = FieldVal(Of Panel)(form, "viewSearch")
                    Dim hasSeparator = FindAllPanels(viewSearch).Any(Function(p) p.Width = 1 AndAlso p.BackColor = CivicCalmTheme.ColorBorder)
                    Assert.IsTrue(hasSeparator, "Search & Storage toolbar must separate search actions from document actions")
                Finally
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Search View Clerk'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_AdminGridRowClick_LoadsUserWithoutMaskedUid_AndRemovesDoubleBorder()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIADMCARD1", "Admin Row Probe", "Section Officer / Clerk", "Finance Section", canRoute:=True, canMove:=False, canSoftCopy:=True)
                Try
                    form.AuthenticateUser("UIADMCARD1")
                    Dim dgvUsers = FieldVal(Of DataGridView)(form, "dgvUsers")
                    Dim dgvSeats = FieldVal(Of DataGridView)(form, "dgvSeats")
                    Assert.AreEqual(BorderStyle.None, dgvUsers.BorderStyle, "Users grid inside bordered card must avoid double borders")
                    Assert.AreEqual(BorderStyle.None, dgvSeats.BorderStyle, "Seats grid inside bordered card must avoid double borders")

                    dgvUsers.BindingContext = New BindingContext()
                    InvokeMethod(form, "RefreshAdminGrid")
                    Dim probeIdx As Integer = -1
                    For i As Integer = 0 To dgvUsers.Rows.Count - 1
                        If Convert.ToString(dgvUsers.Rows(i).Cells("FullName").Value) = "Admin Row Probe" Then
                            probeIdx = i
                            Exit For
                        End If
                    Next
                    Assert.IsTrue(probeIdx >= 0, "Expected seeded user in dgvUsers")

                    InvokeMethod(form, "OnUserGridRowClick", dgvUsers, New DataGridViewCellEventArgs(0, probeIdx))
                    Assert.AreEqual("Admin Row Probe", FieldVal(Of TextBox)(form, "txtNewUserName").Text)
                    Assert.AreEqual(0, FindAllControls(Of CheckBox)(FieldVal(Of Panel)(form, "viewAdmin")).Count,
                                    "Staff Operational Privileges checkboxes must be removed from Admin view")
                    Assert.AreEqual(String.Empty, FieldVal(Of TextBox)(form, "txtNewUserUID").Text,
                                    "Clicking user row must never inject masked UID characters into txtNewUserUID")
                Finally
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Admin Row Probe'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_RegistryPlaceholders_AndRequiredLabel_AreSet()
            Try
                Using form As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIREGPH1", "Registry Placeholders Clerk", SectionNames.Records, SectionNames.Records)
                    form.Size = New Size(1380, 850)
                    form.AuthenticateUser("UIREGPH1", simulated:=True)
                    InvokeMethod(form, "SwitchNavView", 2)

                    Dim viewRegistry = FieldVal(Of Panel)(form, "viewRegistry")
                    Dim txtTitle = FieldVal(Of TextBox)(form, "txtTitle")
                    Dim txtGDrive = FieldVal(Of TextBox)(form, "txtGDrive")

                    Assert.IsFalse(String.IsNullOrWhiteSpace(txtTitle.PlaceholderText), "Registry Title box should guide entry with PlaceholderText")
                    Assert.IsFalse(String.IsNullOrWhiteSpace(txtGDrive.PlaceholderText), "Registry soft-copy box should show PlaceholderText")
                    Assert.IsTrue(FindAllLabels(viewRegistry).Any(Function(l) l.Text = "Document Title / Subject *:"),
                                  "Required Title field must show asterisk marker")
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Registry Placeholders Clerk'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_Analytics_ComputesAndDisplaysSlaCompliance()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UISLA01", "SLA Probe Clerk", "Secretary-General", SectionNames.SGOffice)
                form.Size = New Size(1380, 850)
                Dim dtDocs = EmbeddedDB.DataSet.Tables("Documents")
                Try
                    form.AuthenticateUser("UISLA01", simulated:=True)
                    dtDocs.Clear()

                    Dim addRow = Sub(code As String, statusCode As String, deadlineUtc As DateTime)
                                     Dim r = dtDocs.NewRow()
                                     r("DocumentID") = dtDocs.Rows.Count + 1
                                     r("DocCode") = code
                                     r("DocType") = "Regular Communication"
                                     r("Title") = "SLA Probe " & code
                                     r("CurrentStatus") = statusCode
                                     r("DateReceived") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
                                     r("AssignedSection") = "Secretariat"
                                     r("TargetDeadlineUTC") = deadlineUtc.ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
                                     dtDocs.Rows.Add(r)
                                 End Sub

                    addRow("SLA-OVER", "FOR_REVIEW", DateTime.Now.AddHours(-6))
                    addRow("SLA-SOON", "FOR_REVIEW", DateTime.Now.AddHours(6))
                    addRow("SLA-DONE", "RELEASED", DateTime.Now.AddDays(-5))

                    InvokeMethod(form, "SwitchNavView", 1)

                    Assert.IsNotNull(FieldVal(Of Panel)(form, "pnlSlaHealth"), "Analytics must render SLA Compliance panel")
                    Assert.AreEqual("Total Period Documents: 3", FieldVal(Of Label)(form, "lblSlaSummary").Text)
                    Assert.IsTrue(FieldVal(Of Label)(form, "lblSlaOnTrack").Text.Contains("On-Time / Completed: 1"), "Terminal RELEASED doc should count as On-Time / Completed")
                    Assert.IsTrue(FieldVal(Of Label)(form, "lblSlaDueSoon").Text.Contains("Due Within 24h: 1"), "Doc due in 6h should count as Due Within 24h")
                    Assert.IsTrue(FieldVal(Of Label)(form, "lblSlaOverdue").Text.Contains("Overdue: 1"), "Active doc past deadline should count as Overdue")
                Finally
                    EmbeddedDB.Initialize()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_HidesOrphanAckDirective_AndDisablesExternalBrowserForInvalidUrl()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousSession = SessionManager.CurrentSession
            AppSettings.Instance.DatabaseSettings.UseSqlServer = False
            Using mainFrm As New FormMain()
                mainFrm.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIDETAILGATE1", "Detail Gate SG", "Secretary-General", "Office of the Secretary-General", canSoftCopy:=True)
                Dim badUrlDocId = EmbeddedDB.AddDocument("DET-GATE-BAD", "Regular Communication", "Bad Soft Copy",
                                                         "Origin", "Dest", "CAB-1", "S-1", "BOX-1", "a",
                                                         "FOR_REVIEW", "Detail Gate SG", "INCOMING", "Secretariat")
                Dim goodUrlDocId = EmbeddedDB.AddDocument("DET-GATE-OK", "Regular Communication", "Good Soft Copy",
                                                          "Origin", "Dest", "CAB-1", "S-1", "BOX-2", "https://drive.google.com/file/d/test123/view",
                                                          "FOR_REVIEW", "Detail Gate SG", "INCOMING", "Secretariat")
                Try
                    mainFrm.AuthenticateUser("UIDETAILGATE1")
                    Using badDetail As New FormDocumentDetail(badUrlDocId, mainFrm)
                        Dim btnAck = FieldVal(Of Button)(badDetail, "btnAckDirective")
                        Assert.IsFalse(btnAck.Visible, "Acknowledge Directive button must stay hidden when the document has zero directives")

                        Dim btnOpenExt = GetButtonByText(badDetail, "Open in E&xternal Browser")
                        Assert.IsNotNull(btnOpenExt, "Preview tab must expose Open in External Browser button")
                        Assert.IsNotNull(btnOpenExt.Image, "Open in External Browser button should use standard icon styling")
                        Assert.IsFalse(btnOpenExt.Enabled, "Invalid soft-copy URL ('a') must disable Open in External Browser")

                        Dim dgvRouting = FieldVal(Of DataGridView)(badDetail, "dgvRouting")
                        dgvRouting.BindingContext = New BindingContext()
                        Assert.IsFalse(dgvRouting.Columns("DocumentID").Visible, "Routing logs grid must hide internal DocumentID")
                        Assert.IsFalse(dgvRouting.Columns("RoutedByUserID").Visible, "Routing logs grid must hide internal RoutedByUserID")
                        Assert.IsFalse(dgvRouting.Columns("PendingSync").Visible, "Routing logs grid must hide internal PendingSync")

                        Dim dgvMovements = FieldVal(Of DataGridView)(badDetail, "dgvMovements")
                        dgvMovements.BindingContext = New BindingContext()
                        Assert.IsFalse(dgvMovements.Columns("DocumentID").Visible, "Movement history grid must hide internal DocumentID")
                        Assert.IsFalse(dgvMovements.Columns("MovedByUserID").Visible, "Movement history grid must hide internal MovedByUserID")
                        Assert.IsFalse(dgvMovements.Columns("PendingSync").Visible, "Movement history grid must hide internal PendingSync")

                        Dim dgvSteps = FieldVal(Of DataGridView)(badDetail, "dgvSteps")
                        dgvSteps.BindingContext = New BindingContext()
                        Assert.IsTrue(dgvSteps.Rows.Count >= 2, "Steps roadmap must populate pipeline rows")
                        Dim formatCell = GetType(DataGridView).GetMethod(
                            "OnCellFormatting",
                            System.Reflection.BindingFlags.Instance Or System.Reflection.BindingFlags.NonPublic,
                            Nothing,
                            New Type() {GetType(DataGridViewCellFormattingEventArgs)},
                            Nothing)
                        Assert.IsNotNull(formatCell)

                        Dim statusColIdx = dgvSteps.Columns("Status").Index
                        Dim completedArgs As New DataGridViewCellFormattingEventArgs(statusColIdx, 0, dgvSteps.Rows(0).Cells(statusColIdx).Value, GetType(String), New DataGridViewCellStyle())
                        formatCell.Invoke(dgvSteps, New Object() {completedArgs})
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeApprovedBg, completedArgs.CellStyle.BackColor, "COMPLETED step status must render bold approved green pill")
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeText, completedArgs.CellStyle.ForeColor)

                        Dim currentArgs As New DataGridViewCellFormattingEventArgs(statusColIdx, 1, dgvSteps.Rows(1).Cells(statusColIdx).Value, GetType(String), New DataGridViewCellStyle())
                        formatCell.Invoke(dgvSteps, New Object() {currentArgs})
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeReviewBg, currentArgs.CellStyle.BackColor, "CURRENT STATION step status must render bold review blue pill")
                        Assert.AreEqual(CivicCalmTheme.ColorBadgeText, currentArgs.CellStyle.ForeColor)
                    End Using

                    Using goodDetail As New FormDocumentDetail(goodUrlDocId, mainFrm)
                        Dim btnOpenExt = GetButtonByText(goodDetail, "Open in E&xternal Browser")
                        Assert.IsNotNull(btnOpenExt)
                        Assert.IsTrue(btnOpenExt.Enabled, "Valid HTTPS soft-copy URL must enable Open in External Browser when CanSoftCopy=True")
                    End Using
                Finally
                    For Each targetDocId In {badUrlDocId, goodUrlDocId}
                        For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                            For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & targetDocId)
                                r.Delete()
                            Next
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Detail Gate SG'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                    SessionManager.CurrentSession = previousSession
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormWhatsNew_StatusBadge_UsesBoldPaletteWithWhiteText()
            Using upToDate As New FormWhatsNew(hasUpdate:=False, latestVersion:="3.2", alreadyChecked:=True, checkSucceeded:=True)
                Dim badge = FieldVal(Of Label)(upToDate, "lblStatusBadge")
                Assert.AreEqual(CivicCalmTheme.ColorBadgeApprovedBg, badge.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, badge.ForeColor)
            End Using

            Using unavailable As New FormWhatsNew(hasUpdate:=False, latestVersion:="", alreadyChecked:=True, checkSucceeded:=False)
                Dim badge = FieldVal(Of Label)(unavailable, "lblStatusBadge")
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, badge.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, badge.ForeColor)
            End Using

            Using newVersion As New FormWhatsNew(hasUpdate:=True, latestVersion:="3.4.3", alreadyChecked:=True, checkSucceeded:=True, isRepublish:=False)
                newVersion.CreateControl()
                newVersion.PerformLayout()
                Dim badge = FieldVal(Of Label)(newVersion, "lblStatusBadge")
                Assert.AreEqual("Update Available (v3.4.3)", badge.Text)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, badge.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, badge.ForeColor)
            End Using

            Using reupdate As New FormWhatsNew(hasUpdate:=True, latestVersion:="3.4.3", alreadyChecked:=True, checkSucceeded:=True, isRepublish:=True)
                reupdate.CreateControl()
                reupdate.PerformLayout()
                Dim badge = FieldVal(Of Label)(reupdate, "lblStatusBadge")
                Assert.AreEqual("Re-update Available (v3.4.3)", badge.Text)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, badge.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, badge.ForeColor)
                Assert.IsTrue(badge.Width >= badge.PreferredWidth, "Re-update badge must size wide enough to avoid clipping text.")
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_SidebarNav_BoldActiveAndCollapsedAccessibility_AndAlignedFooter()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UISIDEC1", "Side Nav Clerk", "Secretariat", "Secretariat")
                Try
                    form.AuthenticateUser("UISIDEC1")
                    Dim sidebar = FieldVal(Of Panel)(form, "pnlSidebar")
                    Dim navButtons = FieldVal(Of List(Of Button))(form, "navButtons")
                    Dim toggle = FieldVal(Of Button)(form, "btnNavToggle")
                    Dim whatsNew = FieldVal(Of Button)(form, "btnCheckUpdate")
                    Dim tipNav = FieldVal(Of ToolTip)(form, "tipNav")

                    sidebar.PerformLayout()
                    If whatsNew.Parent IsNot Nothing Then whatsNew.Parent.PerformLayout()

                    ' Bold active state without grey hover flash
                    Assert.AreEqual(CivicCalmTheme.ColorPrimary, navButtons(0).BackColor, "Active nav item must use bold ColorPrimary fill")
                    Assert.AreEqual(CivicCalmTheme.ColorBadgeText, navButtons(0).ForeColor, "Active nav item must use white text")
                    Assert.AreEqual(CivicCalmTheme.ColorPrimary, navButtons(0).FlatAppearance.MouseOverBackColor, "Hovering active nav item must not flash grey")

                    ' Box-bordered allowed inactive item vs muted restricted item
                    Assert.AreEqual(CivicCalmTheme.ColorSurface, navButtons(2).BackColor)
                    Assert.AreEqual(CivicCalmTheme.ColorBorder, navButtons(2).FlatAppearance.BorderColor, "Inactive nav item must show crisp 1px box border")
                    Assert.AreEqual(CivicCalmTheme.ColorInk, navButtons(2).ForeColor)
                    Assert.AreEqual(Cursors.Hand, navButtons(2).Cursor)

                    Assert.IsFalse(navButtons(3).Visible, "SG Directives must stay hidden from section sidebar")
                    Assert.IsFalse(navButtons(5).Visible, "User & RFID Admin must be hidden from section staff")
                    Assert.IsFalse(navButtons(6).Visible, "Audit Trail must be hidden from section staff")

                    ' Width parity between nav rail buttons and footer What's New button
                    Assert.AreEqual(navButtons(0).Width, whatsNew.Width, "Expanded What's New button width must match nav buttons")
                    Assert.AreEqual("Collapse navigation sidebar", toggle.AccessibleName)

                    ' Collapsed mode preserves AccessibleName and tooltips on Registry (2) and Portal Intake (7)
                    RaiseClick(toggle)
                    sidebar.PerformLayout()
                    If whatsNew.Parent IsNot Nothing Then whatsNew.Parent.PerformLayout()

                    Assert.AreEqual("Expand navigation sidebar", toggle.AccessibleName)
                    Assert.AreEqual(44, whatsNew.Width, "Collapsed What's New button width must match 44px rail icons")
                    Assert.AreEqual("Document Registry", navButtons(2).AccessibleName)
                    Assert.AreEqual("Document Registry", tipNav.GetToolTip(navButtons(2)), "Collapsed Registry icon must keep tooltip")
                    Assert.AreEqual("Portal Intake", tipNav.GetToolTip(navButtons(7)), "Collapsed Portal Intake icon must keep tooltip")
                    Assert.AreEqual("What's New & Updates", tipNav.GetToolTip(whatsNew))
                Finally
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Side Nav Clerk'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_WhatsNewButton_LightsUpOnUpdateAvailable_AndRestoresWhenCleared()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Dim whatsNew = form.Controls.Find("btnNav_WhatsNew", True).OfType(Of Button)().FirstOrDefault()
                Dim toggle = FieldVal(Of Button)(form, "btnNavToggle")
                Dim tipNav = FieldVal(Of ToolTip)(form, "tipNav")
                Assert.IsNotNull(whatsNew)
                Assert.IsNotNull(toggle)
                Assert.IsNotNull(tipNav)

                Assert.AreEqual(CivicCalmTheme.ColorSurface, whatsNew.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorInk, whatsNew.ForeColor)
                Assert.AreEqual("What's New", whatsNew.Text)

                InvokeMethod(form, "ApplyUpdateAvailableIndicator", True, "v3.4.3")
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, whatsNew.BackColor, "Lit What's New button must use semantic amber-ochre badge background")
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, whatsNew.ForeColor, "Lit What's New button must keep AAA white text contrast")
                Assert.AreEqual("Update v3.4.3", whatsNew.Text)
                Assert.IsTrue(whatsNew.AccessibleName.Contains("v3.4.3"))
                Assert.IsTrue(tipNav.GetToolTip(whatsNew).Contains("v3.4.3"))

                ' Collapsed sidebar keeps lit background and tooltip while hiding text label
                RaiseClick(toggle)
                Assert.AreEqual("", whatsNew.Text)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, whatsNew.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeText, whatsNew.ForeColor)
                Assert.IsTrue(tipNav.GetToolTip(whatsNew).Contains("v3.4.3"))

                ' Expanding restores the lit update label
                RaiseClick(toggle)
                Assert.AreEqual("Update v3.4.3", whatsNew.Text)
                Assert.AreEqual(CivicCalmTheme.ColorBadgeReceivedBg, whatsNew.BackColor)

                ' Clearing update indicator restores calm surface styling
                InvokeMethod(form, "ApplyUpdateAvailableIndicator", False, "")
                Assert.AreEqual(CivicCalmTheme.ColorSurface, whatsNew.BackColor)
                Assert.AreEqual(CivicCalmTheme.ColorInk, whatsNew.ForeColor)
                Assert.AreEqual("What's New", whatsNew.Text)
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_Analytics_BorderlessGrids_ClearInitialSelection_AndBoldSemanticColors()
            Using form As New FormMain()
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIANABRD1", "Analytics Border Clerk", "Secretary-General", SectionNames.SGOffice)
                form.Size = New Size(1380, 850)
                Dim dtDocs = EmbeddedDB.DataSet.Tables("Documents")
                Try
                    form.AuthenticateUser("UIANABRD1", simulated:=True)
                    dtDocs.Clear()
                    Dim r = dtDocs.NewRow()
                    r("DocumentID") = 1
                    r("DocCode") = "REL-ANA-1"
                    r("DocType") = "Regular Communication"
                    r("Title") = "Released Analytics Probe"
                    r("CurrentStatus") = "RELEASED"
                    r("DateReceived") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", System.Globalization.CultureInfo.InvariantCulture)
                    r("AssignedSection") = "Secretariat"
                    dtDocs.Rows.Add(r)

                    InvokeMethod(form, "SwitchNavView", 1)

                    Dim dgvMost = FieldVal(Of DataGridView)(form, "dgvMostRequested")
                    Dim dgvSec = FieldVal(Of DataGridView)(form, "dgvSectionBreakdown")
                    dgvMost.BindingContext = New BindingContext()
                    dgvSec.BindingContext = New BindingContext()
                    InvokeMethod(form, "RefreshAnalyticsView")

                    Assert.AreEqual(BorderStyle.None, dgvMost.BorderStyle, "Most Requested grid inside card must avoid double borders")
                    Assert.AreEqual(BorderStyle.None, dgvSec.BorderStyle, "Section Breakdown grid inside card must avoid double borders")
                    Assert.AreEqual(0, dgvMost.SelectedRows.Count, "Read-only analytics grid must not pre-select row 0")
                    Assert.AreEqual(0, dgvSec.SelectedRows.Count, "Read-only section breakdown must not highlight 0-doc Records Section")
                    Assert.IsTrue(dgvSec.Height >= 150, "Section Breakdown grid must fit all 5 sections without vertical scrollbar clipping")

                    Assert.AreEqual(CivicCalmTheme.ColorBadgeApprovedBg, FieldVal(Of Label)(form, "lblSlaOnTrack").ForeColor)
                    Assert.AreEqual(CivicCalmTheme.ColorBadgeRevisionBg, FieldVal(Of Label)(form, "lblSlaOverdue").ForeColor)
                    Assert.IsTrue(FieldVal(Of Boolean)(form, "_lastPeriodHasReleased"))
                    Assert.IsFalse(FieldVal(Of Boolean)(form, "_lastPeriodHasApproved"))
                Finally
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Analytics Border Clerk'")
                        r.Delete()
                    Next
                    EmbeddedDB.Initialize()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMain_PortalIntake_PrimaryImportCta_BorderlessGrid_AndLocalTimestampFormat()
            Using form As New FormMain()
                form.Size = New Size(1380, 850)
                Dim btnOpen = FieldVal(Of Button)(form, "btnOpenPortal")
                Dim btnImport = FieldVal(Of Button)(form, "btnPortalImportSelected")
                Dim dgvPortal = FieldVal(Of DataGridView)(form, "dgvPortalQueue")

                Assert.AreEqual("&Open OPSEC Portal", btnOpen.Text)
                Assert.AreEqual(CivicCalmTheme.ColorPrimary, btnImport.BackColor, "Import Selected Submission must be the primary green CTA")
                Assert.IsFalse(btnImport.Enabled, "Import Selected Submission must start disabled when queue is empty")
                Assert.AreEqual(BorderStyle.None, dgvPortal.BorderStyle, "Portal queue grid inside bordered card must avoid double borders")
                Assert.IsNotNull(dgvPortal.ContextMenuStrip, "Portal queue grid must support right-click context actions")

                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIPORTALREC", "Portal Intake Clerk", SectionNames.Records, SectionNames.Records)
                EmbeddedDB.AddUser("UIPORTALSG", "Portal SG Reviewer", "Secretary-General", SectionNames.SGOffice)
                form.AuthenticateUser("UIPORTALREC")

                dgvPortal.BindingContext = New BindingContext()
                InvokeMethod(form, "SwitchNavView", 7)

                Dim items As New List(Of PortalSubmission) From {
                    New PortalSubmission With {
                        .ControlNumber = "COMM-2026-0001-ZYRF",
                        .Category = "COMM",
                        .Subcategory = "COMM_TRAVEL_REQUEST",
                        .DocumentTitle = "Travel Request",
                        .RequesterName = "Applicant",
                        .RequesterEmail = "applicant@example.com",
                        .RequesterPhone = "09061491085",
                        .RequesterGender = "Male",
                        .CreatedAt = New DateTime(2026, 11, 29, 21, 29, 0, DateTimeKind.Local)
                    }
                }
                form.UpdatePortalIntakeBadgeAndQueue(items)

                Assert.IsTrue(btnImport.Enabled, "Import button must enable for intake staff once pending submissions populate the queue")
                Assert.AreEqual(SectionNames.Secretariat, items(0).TargetSection)
                form.AuthenticateUser("UIPORTALSG")
                Assert.IsFalse(btnImport.Enabled, "Secretary-General must not import portal submissions")
                Assert.AreEqual("Submitted At", dgvPortal.Columns("CreatedAt").HeaderText, "Local timestamp must not display misleading (UTC) header")
                Assert.AreEqual("yyyy-MM-dd HH:mm", dgvPortal.Columns("CreatedAt").DefaultCellStyle.Format)
            End Using
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_AttachLink_RespectsSoftCopyPermission_AndUpdatesPreviewControls()
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousSession = SessionManager.CurrentSession
            Using mainFrm As New FormMain()
                mainFrm.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UIATTACHNO", "No Soft Copy Staff", "Secretariat", "Secretariat", canSoftCopy:=False)
                EmbeddedDB.AddUser("UIATTACHYES", "Soft Copy Staff", "Records Section", "Records Section", canSoftCopy:=True)
                Dim docId = EmbeddedDB.AddDocument("FIN-ATT-1", "Financial Matter", "Attach Link Probe",
                                                   "Applicant", "OSG", "CAB-1", "S-1", "BOX-1", "",
                                                   "APPROVED", "Soft Copy Staff", "INCOMING", "Records Section",
                                                   externalControlNumber:="FIN-2026-0777-ATT1")
                Try
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                    mainFrm.AuthenticateUser("UIATTACHNO")
                    Using noPermDetail As New FormDocumentDetail(docId, mainFrm)
                        Dim btnAttach = FieldVal(Of Button)(noPermDetail, "btnAttachLink")
                        Assert.IsFalse(btnAttach.Enabled, "Users without CanSoftCopy must not attach soft-copy links")
                    End Using

                    mainFrm.AuthenticateUser("UIATTACHYES")
                    Using approvedDetail As New FormDocumentDetail(docId, mainFrm)
                        Dim btnAttachApproved = FieldVal(Of Button)(approvedDetail, "btnAttachLink")
                        Assert.IsFalse(btnAttachApproved.Enabled, "Attach Link must stay disabled until the document is RELEASED")
                    End Using

                    EmbeddedDB.AddRoutingLog(docId, "Records Section", "Records Section", "Soft Copy Staff", "IN_PROGRESS", "Preparing release", isOffline:=True)
                    EmbeddedDB.ReleaseDocument(docId, "Soft Copy Staff", "Released for final attachment")

                    mainFrm.AuthenticateUser("UIATTACHNO")
                    Using releasedNoPermDetail As New FormDocumentDetail(docId, mainFrm)
                        Dim btnAttachNoPerm = FieldVal(Of Button)(releasedNoPermDetail, "btnAttachLink")
                        Assert.IsFalse(btnAttachNoPerm.Enabled, "Users without CanSoftCopy must stay blocked even after RELEASED")
                    End Using

                    mainFrm.AuthenticateUser("UIATTACHYES")
                    Using detail As New FormDocumentDetail(docId, mainFrm)
                        Dim btnAttach = FieldVal(Of Button)(detail, "btnAttachLink")
                        Dim btnExt = FieldVal(Of Button)(detail, "btnPreviewOpenExt")
                        Assert.IsTrue(btnAttach.Enabled, "Authorized CanSoftCopy users must see Attach Link enabled once RELEASED")
                        Assert.IsFalse(btnExt.Enabled, "Preview external browser button starts disabled before link is attached")

                        Dim newDriveUrl = "https://drive.google.com/file/d/attached-777/view"
                        EmbeddedDB.UpdateSoftCopyLink(docId, newDriveUrl, "Soft Copy Staff")
                        InvokeMethod(detail, "RefreshGrids")

                        Assert.IsTrue(btnExt.Enabled, "Updating soft-copy link must enable Preview external browser button after RefreshGrids")
                        Assert.IsTrue(FieldVal(Of Label)(detail, "lblPreviewUrlInfo").Text.Contains("drive.google.com"))
                    End Using
                Finally
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                    SessionManager.CurrentSession = previousSession
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each u In {"No Soft Copy Staff", "Soft Copy Staff"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = '" & u & "'")
                            r.Delete()
                        Next
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_OfflineExpectedFromStatus_DoesNotHitSql_AndActionRowFitsWithoutOrphanClose()
            Dim prevCoordinator = Program.Coordinator
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevRefRepo = AppStartup.ReferenceDataRepo
            Using mainFrm As New FormMain()
                mainFrm.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UISQLLESS", "Offline SG", "Secretary-General", "Office of the Secretary-General", canSoftCopy:=True)
                Dim docId = EmbeddedDB.AddDocument("COMM-OFF-1", "Regular Communication", "Offline Guard Probe",
                                                   "Applicant", "OSG", "UNFILED", "", "", "",
                                                   "RECEIVED", "Offline SG", "INCOMING", SectionNames.Secretariat)
                Try
                    Program.IsDatabaseConnected = False
                    Program.Coordinator = New DesktopDataCoordinator(False)
                    ' Point ReferenceDataRepo at a bogus non-existent SQL host so any accidental SQL probe fails fast.
                    AppStartup.ReferenceDataRepo = New ReferenceDataRepository(New SqlConnectionFactory("Server=.\NONEXISTENT_SQL_999;Database=Missing;Connection Timeout=1;"))
                    mainFrm.AuthenticateUser("UISQLLESS")

                    Using detail As New FormDocumentDetail(docId, mainFrm)
                        detail.Size = New Size(1060, 760)
                        detail.PerformLayout()

                        Dim flags = System.Reflection.BindingFlags.Instance Or System.Reflection.BindingFlags.NonPublic
                        Dim expected = CInt(GetType(FormDocumentDetail).GetMethod("ExpectedFromStatusId", flags).Invoke(detail, Nothing))
                        Assert.AreEqual(0, expected, "Offline coordinator must skip SQL status lookup instead of throwing Named Pipes error 40")
                        Dim guarded = CBool(GetType(FormDocumentDetail).GetMethod("GuardTransitionState", flags).Invoke(detail, New Object() {"approving"}))
                        Assert.IsFalse(guarded)

                        Dim btnRev = FieldVal(Of Button)(detail, "btnRequestRevision")
                        Dim btnClose = FieldVal(Of Button)(detail, "btnClose")
                        Assert.AreEqual(btnRev.Top, btnClose.Top, "Close button must stay on the same toolbar row without wrapping alone")
                    End Using
                Finally
                    Program.Coordinator = prevCoordinator
                    Program.IsDatabaseConnected = prevConnected
                    AppStartup.ReferenceDataRepo = prevRefRepo
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Offline SG'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        Private Shared Function FindAllLabels(root As Control) As List(Of Label)
            Dim list As New List(Of Label)()
            For Each c As Control In root.Controls
                Dim lbl = TryCast(c, Label)
                If lbl IsNot Nothing Then list.Add(lbl)
                list.AddRange(FindAllLabels(c))
            Next
            Return list
        End Function

        Private Shared Function FindAllPanels(root As Control) As List(Of Panel)
            Dim list As New List(Of Panel)()
            For Each c As Control In root.Controls
                Dim pnl = TryCast(c, Panel)
                If pnl IsNot Nothing Then list.Add(pnl)
                list.AddRange(FindAllPanels(c))
            Next
            Return list
        End Function

        Private Shared Function GetButtonByText(root As Control, exactText As String) As Button
            For Each c As Control In root.Controls
                Dim btn = TryCast(c, Button)
                If btn IsNot Nothing AndAlso btn.Text = exactText Then Return btn
                Dim nested = GetButtonByText(c, exactText)
                If nested IsNot Nothing Then Return nested
            Next
            Return Nothing
        End Function

        <TestMethod>
        Public Sub FormAttachSoftCopy_LoadsScansFolder_AndTogglesPortalUpload()
            EmbeddedDB.Initialize()
            Dim back As Color
            Dim fore As Color
            Assert.IsTrue(DataGridStyler.AuditActionColors("FOR_REVIEW", back, fore))
            Assert.AreEqual(CivicCalmTheme.ColorBadgeReviewBg, back, "FOR_REVIEW in transit logs must use the review badge color, not neutral grey")

            Dim prevScans = AppSettings.Instance.PdfLinkSettings.ScansFolder
            Dim prevPortalEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim tempDir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "BTA_OSG_ScanTest_" & Guid.NewGuid().ToString("N"))
            System.IO.Directory.CreateDirectory(tempDir)
            Dim scanPdf = System.IO.Path.Combine(tempDir, "Signed_TO_Scan.pdf")
            System.IO.File.WriteAllText(scanPdf, "%PDF-1.4 sample")

            Try
                AppSettings.Instance.PdfLinkSettings.ScansFolder = tempDir
                AppSettings.Instance.PortalSettings.PortalEnabled = True

                Using attachDlg As New FormAttachSoftCopy("", "TO-2026-0099-SCAN")
                    Dim cmb = FieldVal(Of ComboBox)(attachDlg, "cmbScans")
                    Dim txt = FieldVal(Of TextBox)(attachDlg, "txtPathOrUrl")
                    Dim chk = FieldVal(Of CheckBox)(attachDlg, "chkUploadPortal")

                    Assert.IsTrue(cmb.Items.Count >= 2, "ScansFolder dropdown should list existing scanned PDFs")
                    cmb.SelectedIndex = 1
                    Assert.AreEqual(scanPdf, txt.Text, "Selecting a file from ScansFolder dropdown must populate the path field")
                    Assert.IsTrue(chk.Enabled AndAlso chk.Checked, "Selecting a local PDF with an ExternalCN and enabled portal must auto-enable portal upload")

                    txt.Text = "https://drive.google.com/file/d/abc123/view"
                    Assert.IsFalse(chk.Enabled, "Google Drive HTTPS links must not trigger local PDF upload to portal")
                End Using
            Finally
                AppSettings.Instance.PdfLinkSettings.ScansFolder = prevScans
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortalEnabled
                Try
                    If System.IO.Directory.Exists(tempDir) Then System.IO.Directory.Delete(tempDir, recursive:=True)
                Catch
                End Try
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_Step5ArchiveAndReopenButtons_VisibleForReleasedDocument()
            Dim prevCoordinator = Program.Coordinator
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevRefRepo = AppStartup.ReferenceDataRepo
            Dim previousMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousSession = SessionManager.CurrentSession
            Using mainFrm As New FormMain()
                mainFrm.Size = New Size(1380, 850)
                EmbeddedDB.ResetTerminalLockout()
                EmbeddedDB.AddUser("UISTEP5SG", "Step5 Manager", "Secretary-General", "Office of the Secretary-General", canSoftCopy:=True)
                EmbeddedDB.AddUser("UISTEP5REC", "Step5 Records", SectionNames.Records, SectionNames.Records, canSoftCopy:=True)
                Dim docId = EmbeddedDB.AddDocument("COMM-STEP5-UI", "Regular Communication", "Step 5 UI Check",
                                                   "Requester", "OSG", "UNFILED", "", "", "",
                                                    "RELEASED", "Step5 Manager", "INCOMING", SectionNames.Records)
                Try
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                    Program.IsDatabaseConnected = False
                    Program.Coordinator = New DesktopDataCoordinator(False)
                    AppStartup.ReferenceDataRepo = New ReferenceDataRepository(New SqlConnectionFactory("Server=.\NONEXISTENT_SQL_999;Database=Missing;Connection Timeout=1;"))
                    mainFrm.AuthenticateUser("UISTEP5SG")

                    Using detail As New FormDocumentDetail(docId, mainFrm)
                        detail.Size = New Size(1160, 780)
                        detail.PerformLayout()

                        Dim btnArchive = FieldVal(Of Button)(detail, "btnArchive")
                        Dim btnReopen = FieldVal(Of Button)(detail, "btnReopen")
                        Assert.IsFalse(IsSelfVisible(btnArchive), "Mark Filed button must not be visible to Secretary-General")
                        Assert.IsTrue(IsSelfVisible(btnReopen), "Reopen button must be visible to Secretary-General on RELEASED documents")
                        Assert.AreEqual("Reope&n", btnReopen.Text)
                    End Using

                    mainFrm.AuthenticateUser("UISTEP5REC")
                    Using recDetail As New FormDocumentDetail(docId, mainFrm)
                        recDetail.Size = New Size(1160, 780)
                        recDetail.PerformLayout()

                        Dim recArchive = FieldVal(Of Button)(recDetail, "btnArchive")
                        Assert.IsTrue(IsSelfVisible(recArchive), "Mark Filed button must be visible to Records Section on RELEASED documents to complete Step 5")
                        Assert.AreEqual("Ma&rk Filed", recArchive.Text)
                    End Using
                Finally
                    AppSettings.Instance.DatabaseSettings.UseSqlServer = previousMode
                    SessionManager.CurrentSession = previousSession
                    Program.Coordinator = prevCoordinator
                    Program.IsDatabaseConnected = prevConnected
                    AppStartup.ReferenceDataRepo = prevRefRepo
                    For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Step5 Manager'")
                        r.Delete()
                    Next
                    EmbeddedDB.Save()
                End Try
            End Using
        End Sub

        <TestMethod>
        Public Sub FormAttachSoftCopy_LabelsCarryNoEmDash()
            Using dlg As New FormAttachSoftCopy("", "COMM-2026-0001-ABCD")
                Dim controls As New List(Of Control)()
                CollectControlTexts(dlg, controls)
                Assert.IsTrue(controls.Count >= 4, "expected the dialog's labels and buttons to be collected")
                For Each c As Control In controls
                    Assert.IsFalse(c.Text.Contains(ChrW(&H2014)), "R-02: no em dash in user-visible text of " & c.Name)
                Next
            End Using
        End Sub

        Private Shared Sub CollectControlTexts(root As Control, into As List(Of Control))
            If TypeOf root Is Label OrElse TypeOf root Is Button OrElse TypeOf root Is CheckBox Then
                into.Add(root)
            End If
            For Each child As Control In root.Controls
                CollectControlTexts(child, into)
            Next
        End Sub

        <TestMethod>
        Public Sub GridDataError_SuppressionStillLeavesATrace()
            Dim listener As New CollectingTraceListener()
            System.Diagnostics.Trace.Listeners.Add(listener)
            Try
                Using dt As New DataTable()
                    dt.Columns.Add("Blob", GetType(Byte()))
                    dt.Rows.Add(New Byte() {1, 2, 3})
                    Using dgv As New DataGridView()
                        DataGridStyler.ApplyCivicStyle(dgv)
                        dgv.BindingContext = New BindingContext()
                        dgv.Width = 800
                        dgv.DataSource = dt
                        ' Forcing FormattedValue on a text cell holding a Byte() reproduces the
                        ' RowVersion-probe failure class; the styled grid must swallow the modal
                        ' dialog but still leave a trace.
                        Dim ignored = dgv.Rows(0).Cells("Blob").FormattedValue
                        dgv.PerformLayout()
                    End Using
                End Using
                Assert.IsTrue(listener.Messages.Any(Function(m) m.Contains("grid data error")),
                              "a suppressed DataError must still reach Trace/error.log")
            Finally
                System.Diagnostics.Trace.Listeners.Remove(listener)
            End Try
        End Sub

        <TestMethod>
        Public Sub FormAttachSoftCopy_InvalidLinkUsesInlineErrorNotModal()
            Using dlg As New FormAttachSoftCopy("", "")
                Dim txt = FieldVal(Of TextBox)(dlg, "txtPathOrUrl")
                txt.Text = "http://untrusted-site.com/doc.pdf"
                InvokeMethod(dlg, "OnSave", Nothing, EventArgs.Empty)
                Dim err = FieldVal(Of ErrorProvider)(dlg, "errPath")
                Assert.IsTrue(err.GetError(txt).Length > 0, "an invalid soft-copy link must surface inline via ErrorProvider")
                Assert.AreNotEqual(DialogResult.OK, dlg.DialogResult, "a failed validation must not close the dialog as OK")
            End Using
        End Sub

        <TestMethod>
        Public Sub GridErrorState_NamesTheRetryAffordance()
            Using dgv As New DataGridView(), lbl As New Label()
                DataGridStyler.SetErrorState(dgv, lbl, "Test outage.")
                Assert.IsTrue(lbl.Text.Contains("Click this banner"), "error banner must name the click affordance")
                Assert.IsTrue(lbl.Text.Contains("Alt+R"), "error banner must name the retry shortcut")
                Assert.AreSame(Cursors.Hand, lbl.Cursor, "the clickable error banner must show the hand cursor")
                Assert.IsTrue(lbl.Text.StartsWith("Unable to retrieve records: Test outage."))
            End Using
        End Sub

        <TestMethod>
        Public Sub FormConnect_AdvancedSettings_NoLabelOrControlClippingAndRemoteHidesPrepare()
            Using dlg As New FormConnect()
                dlg.CreateControl()
                Dim txtServer = FieldVal(Of TextBox)(dlg, "txtServer")
                Dim btnPrepare = FieldVal(Of Button)(dlg, "btnPrepare")
                Dim btnBrowseScans = FieldVal(Of Button)(dlg, "btnBrowseScans")
                Dim btnClose = FieldVal(Of Button)(dlg, "btnClose")
                Dim txtSenderName = FieldVal(Of TextBox)(dlg, "txtBrevoSenderName")
                Dim pnlAdvanced = FieldVal(Of Panel)(dlg, "pnlAdvanced")

                txtServer.Text = "192.168.10.25"
                btnPrepare.Visible = False
                InvokeMethod(dlg, "ToggleAdvanced")
                dlg.PerformLayout()

                Assert.IsTrue(IsSelfVisible(pnlAdvanced), "Advanced panel should be visible after toggle.")
                Assert.IsFalse(IsSelfVisible(btnPrepare), "Remote server address must not surface local 'Set up this server' button.")
                Assert.IsNotNull(btnBrowseScans, "Browse button for scans folder must exist.")
                Assert.IsTrue(txtSenderName.Width >= 200, $"Sender Name textbox should have its own row width (>= 200px), got {txtSenderName.Width}.")
                Assert.IsTrue(btnClose.Bottom <= dlg.ClientSize.Height, "Close button must fit inside ClientSize.Height.")

                Dim scansLbl = FindAllControls(Of Label)(pnlAdvanced).FirstOrDefault(Function(l) l.Text.Contains("Scans folder"))
                Assert.IsNotNull(scansLbl, "Scans folder label must exist.")
                Assert.IsTrue(scansLbl.Width >= scansLbl.PreferredWidth - 2, $"Scans label '{scansLbl.Text}' must not clip (Width={scansLbl.Width}, Preferred={scansLbl.PreferredWidth}).")
            End Using

            Assert.AreEqual("DBHOST\SQLEXPRESS", FormConnect.ResolvePrepareTargetServer("DBHOST\SQLEXPRESS", ""))
            Assert.AreEqual("10.0.0.5", FormConnect.ResolvePrepareTargetServer("", "10.0.0.5"))

            Using confirmDlg = FormConnect.CreatePrepareConfirmationForm("SERVER\SQLEXPRESS")
                confirmDlg.CreateControl()
                confirmDlg.PerformLayout()
                Dim labels = FindAllControls(Of Label)(confirmDlg)
                Assert.IsTrue(labels.Any(Function(l) l.Text.Contains("SERVER\SQLEXPRESS")), "Confirmation dialog must display target SQL Server instance.")
                For Each btn In FindAllControls(Of Button)(confirmDlg)
                    Assert.IsTrue(btn.Bottom <= confirmDlg.ClientSize.Height, $"Confirmation button {btn.Text} clipped past ClientSize.Height.")
                Next
            End Using
        End Sub

        <TestMethod>
        Public Sub FormLogin_SyncDemoPickerState_TogglesBetweenSqlAndDemoCleanly()
            Dim prevUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = True
                Using dlg As New FormLogin()
                    dlg.CreateControl()
                    Assert.AreEqual(0, FindAllControls(Of ComboBox)(dlg).Count, "SQL mode must start with 0 ComboBoxes.")

                    dlg.SyncDemoPickerState(True)
                    dlg.PerformLayout()
                    Assert.AreEqual(1, FindAllControls(Of ComboBox)(dlg).Count, "Demo mode toggle must create demo account ComboBox.")

                    For Each btn In FindAllControls(Of Button)(dlg)
                        Assert.IsTrue(btn.Bottom <= dlg.ClientSize.Height, $"Button {btn.Text} clipped after toggling demo picker on.")
                    Next

                    dlg.SyncDemoPickerState(False)
                    dlg.PerformLayout()
                    Assert.AreEqual(0, FindAllControls(Of ComboBox)(dlg).Count, "Switching back to SQL mode must remove demo account ComboBox.")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevUseSql
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMainRegistry_ValidateRegistrationInputs_RejectsInvalidNonHttpSoftCopyPath()
            Dim prevUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIREGCHK1", "Registry Check Clerk", "Administrative Staff", "Records Section")
                    main.Size = New Size(1380, 850)
                    main.AuthenticateUser("UIREGCHK1", simulated:=True)
                    Assert.IsNotNull(main.CurrentUser, "Authenticated user must be set before ValidateRegistrationInputs.")
                    InvokeMethod(main, "SwitchNavView", 2)
                    Dim txtTitle = FieldVal(Of TextBox)(main, "txtTitle")
                    Dim txtGDrive = FieldVal(Of TextBox)(main, "txtGDrive")
                    Dim epValidation = FieldVal(Of ErrorProvider)(main, "epValidation")

                    txtTitle.Text = "Regression Test Resolution"

                    Dim mi = main.GetType().GetMethod("ValidateRegistrationInputs", BindingFlags.NonPublic Or BindingFlags.Instance)
                    Assert.IsNotNull(mi, "ValidateRegistrationInputs must exist.")

                    txtGDrive.Text = ""
                    Assert.IsFalse(CBool(mi.Invoke(main, Nothing)), "Blank soft-copy scan/link must fail ValidateRegistrationInputs.")
                    Assert.IsFalse(String.IsNullOrWhiteSpace(epValidation.GetError(txtGDrive)), "ErrorProvider must flag missing soft-copy scan/link.")

                    txtGDrive.Text = "C:\nonexistent\not-a-pdf.exe"
                    Dim valid = CBool(mi.Invoke(main, Nothing))

                    Assert.IsFalse(valid, "Non-existent non-PDF local path must fail ValidateRegistrationInputs.")
                    Assert.IsFalse(String.IsNullOrWhiteSpace(epValidation.GetError(txtGDrive)), "ErrorProvider must flag invalid soft-copy path.")

                    txtGDrive.Text = "https://drive.google.com/file/d/abc123/view"
                    Assert.IsTrue(CBool(mi.Invoke(main, Nothing)), "Valid soft-copy URL must pass ValidateRegistrationInputs.")
                    Assert.AreEqual("", epValidation.GetError(txtGDrive), "Valid soft-copy URL must clear ErrorProvider message.")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevUseSql
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDialogs_DynamicSizingAndErrorMargins_PreventClipping()
            Using prompt As New FormInputPrompt("Void Document",
                "Line one explanation for voiding this document." & Environment.NewLine &
                "Line two requires an explicit reason from an authorized officer." & Environment.NewLine &
                "Line three confirms the audit record cannot be deleted.")
                prompt.CreateControl()
                Dim txtInput = FieldVal(Of TextBox)(prompt, "txtInput")
                Dim btnSubmit = FieldVal(Of Button)(prompt, "btnSubmit")
                Assert.IsTrue(txtInput.Height >= 80, $"Multi-line input height squished: {txtInput.Height}")
                Assert.IsTrue(btnSubmit.Bottom <= prompt.ClientSize.Height, "Submit button clipped past dialog bottom.")
            End Using

            Using claim As New FormClaimAdmin()
                claim.CreateControl()
                Dim txtFullName = FieldVal(Of TextBox)(claim, "txtFullName")
                Dim txtCardUid = FieldVal(Of TextBox)(claim, "txtCardUid")
                Dim btnClaim = FieldVal(Of Button)(claim, "btnClaim")
                Assert.IsTrue(txtFullName.Margin.Right >= 20, "txtFullName needs right margin for ErrorProvider icon.")
                Assert.IsTrue(txtCardUid.Margin.Right >= 20, "txtCardUid needs right margin for ErrorProvider icon.")
                Assert.IsTrue(btnClaim.Bottom <= claim.ClientSize.Height, "Claim button must fit inside ClientSize.Height.")
            End Using

            Using attach As New FormAttachSoftCopy("", "OSG-2026-0001")
                attach.CreateControl()
                Dim txtPath = FieldVal(Of TextBox)(attach, "txtPathOrUrl")
                Dim btnSave = FieldVal(Of Button)(attach, "btnSave")
                Assert.IsTrue(txtPath.Margin.Right >= 20, "txtPathOrUrl needs right margin for ErrorProvider icon.")
                Assert.IsTrue(btnSave.Bottom <= attach.ClientSize.Height, "Save Attachment button must fit inside ClientSize.Height.")
            End Using
        End Sub

        <TestMethod>
        Public Sub FormMainAdmin_RoleDropdown_OmitsSecretaryGeneralOnceClaimed_AndFixesMnemonicAndPrivilegesUi()
            Dim removedAdmins As New List(Of (CardUID As String, FullName As String, Role As String, Office As String))()
            For Each existingRow As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("Role = 'Secretary-General' OR Role = 'SG' OR Role = 'System Administrator' OR Role = 'SYSADMIN'")
                removedAdmins.Add((
                    Convert.ToString(existingRow("RFID_UID")),
                    Convert.ToString(existingRow("FullName")),
                    Convert.ToString(existingRow("Role")),
                    Convert.ToString(existingRow("Office"))
                ))
                existingRow.Delete()
            Next
            EmbeddedDB.Save()

            Try
                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    main.Size = New Size(1380, 850)

                    Dim viewAdmin = FieldVal(Of Panel)(main, "viewAdmin")
                    Dim combos = FindAllControls(Of ComboBox)(viewAdmin)
                    Assert.AreEqual(1, combos.Count, "Admin form must show only the role dropdown without a redundant section dropdown.")
                    Assert.AreEqual(0, FindAllControls(Of CheckBox)(viewAdmin).Count, "Admin form must not render Staff Operational Privileges checkboxes.")
                    Assert.IsFalse(FieldVal(Of Label)(main, "lblSectionNotice").UseMnemonic, "Role notice label must set UseMnemonic=False so '& Admin' does not render as '_Admin'.")

                    Dim cmbRole = FieldVal(Of ComboBox)(main, "cmbNewUserRole")
                    Dim unclaimedExpected = New String() {
                        "Secretary-General",
                        SectionNames.Records,
                        SectionNames.Secretariat,
                        SectionNames.Legislative,
                        SectionNames.Finance
                    }
                    CollectionAssert.AreEqual(unclaimedExpected, cmbRole.Items.Cast(Of Object)().Select(Function(x) x.ToString()).ToArray())

                    EmbeddedDB.AddUser("SGADMIN01", "SG Admin", "Secretary-General", SectionNames.SGOffice)
                    EmbeddedDB.AddUser("RECHEAD02", "Records Head", SectionNames.Records, SectionNames.Records)

                    Dim miAdmin = GetType(FormMain).GetMethod("IsSystemAdminUser", BindingFlags.NonPublic Or BindingFlags.Instance)
                    Assert.IsNotNull(miAdmin)

                    main.AuthenticateUser("SGADMIN01", simulated:=True)
                    Assert.IsTrue(CBool(miAdmin.Invoke(main, Nothing)), "Secretary-General must have admin privileges.")

                    Dim claimedExpected = New String() {
                        SectionNames.Records,
                        SectionNames.Secretariat,
                        SectionNames.Legislative,
                        SectionNames.Finance
                    }
                    CollectionAssert.AreEqual(claimedExpected, cmbRole.Items.Cast(Of Object)().Select(Function(x) x.ToString()).ToArray(),
                                              "Once Secretary-General is claimed, Admin System Role dropdown must list only the four sections.")

                    Dim dgvUsers = FieldVal(Of DataGridView)(main, "dgvUsers")
                    dgvUsers.BindingContext = New BindingContext()
                    InvokeMethod(main, "RefreshAdminGrid")
                    Dim sgRowIdx As Integer = -1
                    For i As Integer = 0 To dgvUsers.Rows.Count - 1
                        If Convert.ToString(dgvUsers.Rows(i).Cells("FullName").Value) = "SG Admin" Then
                            sgRowIdx = i
                            Exit For
                        End If
                    Next
                    Assert.IsTrue(sgRowIdx >= 0, "Expected claimed SG row in dgvUsers.")
                    InvokeMethod(main, "OnUserGridRowClick", dgvUsers, New DataGridViewCellEventArgs(0, sgRowIdx))
                    Assert.AreEqual(-1, cmbRole.SelectedIndex, "Clicking claimed SG row must clear section selection instead of displaying Records Section.")
                    StringAssert.Contains(FieldVal(Of Label)(main, "lblSectionNotice").Text, "Claimed account")

                    main.AuthenticateUser("RECHEAD02", simulated:=True)
                    Assert.IsFalse(CBool(miAdmin.Invoke(main, Nothing)), "Section heads must not have admin privileges.")
                End Using
            Finally
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'SG Admin' OR FullName = 'Records Head'")
                    r.Delete()
                Next
                For Each restored In removedAdmins
                    EmbeddedDB.AddUser(restored.CardUID, restored.FullName, restored.Role, restored.Office)
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormMain_LoggedOut_LocksNavButtonsAndHidesDashboardUntilSignedIn()
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            AppSettings.Instance.PortalSettings.PortalEnabled = False
            Try
                Using main As New FormMain()
                    main.Size = New Size(1380, 850)
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UILOCKSG1", "Lock Test SG", "Secretary-General", SectionNames.SGOffice)
                    Dim pnlContent = FieldVal(Of Panel)(main, "pnlContent")
                    Dim pnlSidebar = FieldVal(Of Panel)(main, "pnlSidebar")
                    Dim viewLocked = FieldVal(Of Panel)(main, "viewLocked")
                    Dim navButtons = FieldVal(Of List(Of Button))(main, "navButtons")

                    Assert.IsFalse(IsSelfVisible(pnlSidebar), "Sidebar must stay hidden while logged out so internal sections do not appear before sign-in.")
                    Assert.IsTrue(pnlContent.Controls.Contains(viewLocked), "Logged-out workspace must display the locked sign-in view instead of the section dashboard.")
                    Assert.IsFalse(FieldVal(Of Button)(main, "btnDashNewDoc").Visible, "Dashboard New Document button must stay hidden while logged out.")
                    Assert.IsFalse(FieldVal(Of Button)(main, "btnRouteSelected").Visible, "Dashboard Route button must stay hidden while logged out.")
                    Assert.IsFalse(FieldVal(Of Button)(main, "btnRegister").Enabled, "Registry Save button must stay disabled while logged out.")

                    For Each btn In navButtons
                        Assert.AreEqual(CivicCalmTheme.ColorWell, btn.BackColor, "All nav buttons must render locked before sign-in: " & btn.Name)
                        Assert.AreEqual(CivicCalmTheme.ColorInkMuted, btn.ForeColor, "All nav buttons must render muted before sign-in: " & btn.Name)
                        Assert.AreEqual(Cursors.Default, btn.Cursor, "Locked nav button must not show clickable hand cursor: " & btn.Name)
                    Next

                    InvokeMethod(main, "SwitchNavView", 2)
                    Assert.IsTrue(pnlContent.Controls.Contains(viewLocked), "Switching tabs before sign-in must keep workspace locked.")
                    Assert.AreEqual(0, FieldVal(Of Integer)(main, "activeNavIndex"))

                    main.AuthenticateUser("UILOCKSG1", simulated:=True)
                    Dim viewDashboard = FieldVal(Of Panel)(main, "viewDashboard")
                    Assert.IsTrue(IsSelfVisible(pnlSidebar), "Signing in must reveal the navigation sidebar.")
                    Assert.IsTrue(pnlContent.Controls.Contains(viewDashboard), "Signing in must unlock and show the authorized Executive Home dashboard.")
                    Assert.IsFalse(navButtons(2).Visible, "Secretary-General login must hide Document Registry tab.")
                    Assert.IsFalse(navButtons(7).Visible, "Secretary-General login must hide Portal Intake tab.")
                    Assert.AreEqual(CivicCalmTheme.ColorPrimary, navButtons(0).BackColor, "Signed-in active tab must highlight normally.")

                    main.AuthenticateUser("")
                    Assert.IsFalse(IsSelfVisible(pnlSidebar), "Logging out must hide the navigation sidebar again.")
                    Assert.IsTrue(pnlContent.Controls.Contains(viewLocked), "Logging out must re-lock the main content panel.")
                    For Each btn In navButtons
                        Assert.AreEqual(CivicCalmTheme.ColorWell, btn.BackColor, "Logging out must re-lock nav button: " & btn.Name)
                    Next
                End Using
            Finally
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName = 'Lock Test SG'")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_CreatorEditAndReleaseSoftCopyPrompt_EnforceExpectedRules()
            Dim prevSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConn = Program.IsDatabaseConnected
            Dim prevCoord = Program.Coordinator
            Dim prevSession = SessionManager.CurrentSession
            AppSettings.Instance.DatabaseSettings.UseSqlServer = False
            AppSettings.Instance.PortalSettings.PortalEnabled = False
            Program.IsDatabaseConnected = False
            Program.Coordinator = New DesktopDataCoordinator(False)
            Dim docId As Integer = 0
            Try
                Using main As New FormMain()
                    main.Size = New Size(1380, 850)
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIEDITREC1", "Edit Creator Records", SectionNames.Records, SectionNames.Records)
                    EmbeddedDB.AddUser("UIEDITSEC1", "Edit Unrelated Secretariat", SectionNames.Secretariat, SectionNames.Secretariat)
                    EmbeddedDB.AddUser("UIEDITSG1", "Edit Overseer SG", "Secretary-General", SectionNames.SGOffice)
                    Dim recUser = EmbeddedDB.AuthenticateRFID("UIEDITREC1")
                    Dim recId = CInt(recUser("UserID"))
                    docId = EmbeddedDB.AddDocument("FIN-EDIT-001", "Finance", "Typo Title", "Records Origin", "Treasury",
                                                   "CAB-1", "S-1", "BOX-1", "https://drive.google.com/file/d/scan1/view",
                                                   "FOR_REVIEW", "Edit Creator Records", "INCOMING", SectionNames.Finance,
                                                   createdByUserId:=recId, createdByOffice:=SectionNames.Records)

                    main.AuthenticateUser("UIEDITREC1", simulated:=True)
                    Using detailRec As New FormDocumentDetail(docId, main)
                        Assert.IsTrue(FieldVal(Of Button)(detailRec, "btnEditDetails").Enabled, "Creator desk must be able to edit registered details.")
                    End Using

                    EmbeddedDB.UpdateDocumentDetails(docId, "Corrected Title", "Updated Origin", "Updated Dest", "OUTGOING", "Budget proposal",
                                                     "https://drive.google.com/file/d/scan1/view", "Fixed typo", "Edit Creator Records", recId)
                    Dim updated = EmbeddedDB.GetDocumentByID(docId)
                    Assert.AreEqual("Corrected Title", updated.Title)
                    Assert.AreEqual("Updated Origin", updated.OriginOffice)
                    Assert.AreEqual("OUTGOING", updated.FlowDirection)
                    Assert.IsTrue(EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_UPDATED'").Length >= 1)

                    main.AuthenticateUser("UIEDITSEC1", simulated:=True)
                    Using detailOther As New FormDocumentDetail(docId, main)
                        Assert.IsFalse(FieldVal(Of Button)(detailOther, "btnEditDetails").Enabled, "Unrelated non-creator section must not edit.")
                    End Using

                    main.AuthenticateUser("UIEDITSG1", simulated:=True)
                    Using detailSg As New FormDocumentDetail(docId, main)
                        Assert.IsFalse(FieldVal(Of Button)(detailSg, "btnEditDetails").Enabled, "Secretary-General must not edit document details.")
                    End Using

                    Assert.IsFalse(FormDocumentDetail.ShouldAutoPromptSoftCopyOnRelease("", "https://drive.google.com/file/d/scan1/view"),
                                   "Internal document that already has a scanned soft copy must not re-prompt on release.")
                    Assert.IsTrue(FormDocumentDetail.ShouldAutoPromptSoftCopyOnRelease("COMM-2026-9999-EXT1", "https://drive.google.com/file/d/scan1/view"),
                                  "Portal intake document must auto-prompt for release upload.")
                    Assert.IsTrue(FormDocumentDetail.ShouldAutoPromptSoftCopyOnRelease("", ""),
                                  "Internal document with no soft copy attached yet must still offer release attach prompt.")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevSql
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConn
                Program.Coordinator = prevCoord
                SessionManager.CurrentSession = prevSession
                For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_UPDATED'")
                    r.Delete()
                Next
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName IN ('Edit Creator Records', 'Edit Unrelated Secretariat', 'Edit Overseer SG')")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        <TestMethod>
        Public Sub FormDocumentDetail_IssueDirective_EnforcesExecutiveGatingAndExcludesApproveArchive()
            Dim prevSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConn = Program.IsDatabaseConnected
            Dim prevCoord = Program.Coordinator
            Dim prevSession = SessionManager.CurrentSession
            Dim docId As Integer = 0
            Dim archivedDocId As Integer = 0
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)

                Using main As New FormMain()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("UIDIRSG1", "Directive Exec SG", "Secretary-General", SectionNames.SGOffice)
                    EmbeddedDB.AddUser("UIDIRSEC1", "Directive Section Clerk", SectionNames.Secretariat, SectionNames.Secretariat)
                    docId = EmbeddedDB.AddDocument("DIR-TST-01", "Regular Communication", "Directive Test Doc",
                                                   "Origin", "Dest", "UNFILED", "", "", "https://drive.google.com/file/d/dir1/view",
                                                   "FOR_REVIEW", "Directive Section Clerk", "INCOMING", SectionNames.SGOffice,
                                                   isOffline:=True, createdByOffice:=SectionNames.Secretariat)
                    archivedDocId = EmbeddedDB.AddDocument("DIR-TST-02", "Regular Communication", "Closed Archived Doc",
                                                           "Origin", "Dest", "UNFILED", "", "", "https://drive.google.com/file/d/dir2/view",
                                                           "ARCHIVED", "Directive Section Clerk", "INCOMING", SectionNames.Records,
                                                           isOffline:=True, createdByOffice:=SectionNames.Records)

                    main.AuthenticateUser("UIDIRSEC1", simulated:=True)
                    Using detailClerk As New FormDocumentDetail(docId, main)
                        Dim btnClerk = FieldVal(Of Button)(detailClerk, "btnIssueDirective")
                        Assert.IsNotNull(btnClerk)
                        Assert.IsFalse(IsSelfVisible(btnClerk), "Section clerks must not see + Issue Directive.")
                    End Using

                    main.AuthenticateUser("UIDIRSG1", simulated:=True)
                    Using detailArchived As New FormDocumentDetail(archivedDocId, main)
                        Assert.IsFalse(IsSelfVisible(FieldVal(Of Button)(detailArchived, "btnIssueDirective")),
                                       "Closed terminal documents must hide + Issue Directive.")
                    End Using

                    Using detailSg As New FormDocumentDetail(docId, main)
                        Dim btnSg = FieldVal(Of Button)(detailSg, "btnIssueDirective")
                        Assert.IsTrue(IsSelfVisible(btnSg), "Secretary-General must see + Issue Directive on active documents.")
                        Assert.IsTrue(btnSg.Enabled)
                    End Using

                    Using dlg As New FormIssueDirective(docId, "DIR-TST-01", "Directive Test Doc", New String() {"Directive Section Clerk"})
                        Dim cmbType = FieldVal(Of ComboBox)(dlg, "cmbDirective")
                        Assert.IsNotNull(dlg.AcceptButton)
                        Assert.IsNotNull(dlg.CancelButton)
                        Assert.AreEqual(4, cmbType.Items.Count)
                        Assert.IsFalse(cmbType.Items.Contains(DesktopDataCoordinator.DirectiveNameApproveArchive),
                                       "Detail directive modal must exclude Approved & Archived so workflow cannot bypass release/filing.")
                        cmbType.SelectedItem = DesktopDataCoordinator.DirectiveNameReferCommittee
                        FieldVal(Of ComboBox)(dlg, "cmbStaff").SelectedItem = "Directive Section Clerk"
                        FieldVal(Of TextBox)(dlg, "txtRemarks").Text = "Prepare committee brief by Friday."
                        InvokeMethod(dlg, "OnSubmit", dlg, EventArgs.Empty)

                        Program.Coordinator.ApplyDirective(docId, dlg.SelectedDirective, dlg.SelectedStaff, dlg.Remarks,
                                                           "Directive Exec SG", main.CurrentStaffUserId())
                    End Using

                    Dim directives = EmbeddedDB.GetDirectivesForDocument(docId)
                    Assert.AreEqual(1, directives.Count)
                    Assert.AreEqual(DesktopDataCoordinator.DirectiveNameReferCommittee & " : Prepare committee brief by Friday.", directives(0).DirectiveText)
                    Dim dirRows = EmbeddedDB.DataSet.Tables("Directives").Select("DocumentID = " & docId)
                    Assert.AreEqual(1, dirRows.Length)
                    Assert.AreEqual("Directive Section Clerk", dirRows(0)("AssignedTo").ToString())
                    Assert.AreEqual("Prepare committee brief by Friday.", directives(0).Remarks)
                    Assert.AreEqual("FOR_REVIEW", EmbeddedDB.GetDocumentByID(docId).CurrentStatusCode,
                                    "Issuing a note directive must not mutate document workflow status.")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevSql
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConn
                Program.Coordinator = prevCoord
                SessionManager.CurrentSession = prevSession
                For Each tableName In {"Directives", "Documents", "RoutingLogs", "Movements"}
                    For Each idVal In {docId, archivedDocId}
                        For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & idVal)
                            r.Delete()
                        Next
                    Next
                Next
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DIRECTIVE_ADDED'")
                    r.Delete()
                Next
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName IN ('Directive Exec SG', 'Directive Section Clerk')")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub

        Private Shared Function FindAllControls(Of T As Control)(parent As Control) As List(Of T)
            Dim result As New List(Of T)()
            For Each c As Control In parent.Controls
                Dim typed = TryCast(c, T)
                If typed IsNot Nothing Then result.Add(typed)
                If c.HasChildren Then result.AddRange(FindAllControls(Of T)(c))
            Next
            Return result
        End Function

        Private NotInheritable Class CollectingTraceListener
            Inherits System.Diagnostics.TraceListener

            Public ReadOnly Messages As New List(Of String)()

            Public Overrides Sub Write(message As String)
                Messages.Add(If(message, ""))
            End Sub

            Public Overrides Sub WriteLine(message As String)
                Messages.Add(If(message, ""))
            End Sub
        End Class
    End Class
End Namespace
