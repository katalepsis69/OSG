Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Inherits Form

        Public CurrentUser As DataRow = Nothing

        ' Compose the whole control tree offscreen on repaint (see UiBuffering.WsExComposited).
        ' Without this, minimize/restore lets each child HWND paint separately and stale copies
        ' of grids and panels linger at their pre-restore positions.
        Protected Overrides ReadOnly Property CreateParams As CreateParams
            Get
                Dim cp As CreateParams = MyBase.CreateParams
                cp.ExStyle = cp.ExStyle Or UiBuffering.WsExComposited
                Return cp
            End Get
        End Property

        ' Layout Panels
        Private pnlSidebar As Panel
        Private pnlHeader As Panel
        Private pnlContent As Panel
        Private stsFooter As StatusStrip
        Private lblStatusMessage As ToolStripStatusLabel
        Private lblStatusCount As ToolStripStatusLabel
        Private lblStatusClock As ToolStripStatusLabel
        Private lblDbState As ToolStripStatusLabel
        Private epValidation As ErrorProvider
        Private tmrClock As Timer
        Private tmrPortalPoll As Timer
        Private tmrSqlSync As Timer

        ' One SQL snapshot pull at a time: a slow host skips ticks instead of queueing them.
        Private _sqlSyncInFlight As Integer

        ' Same guard for the portal bridge: its default timeout matches the poll floor, so an
        ' unreachable bridge would otherwise stack a fresh fetch every cycle.
        Private _portalPollInFlight As Integer
        Private _portalStartupTask As Task(Of Boolean)

        ' Bind-once state: grids keep their DataView across sync ticks and the in-place
        ' mirror merge updates them through row events instead of full rebinds. The view is
        ' recreated only when the session or the dashboard filters change.
        Private _activeDocsView As DataView
        Private _activeDocsViewKey As String
        Private _unfilteredDocsView As DataView
        Private _unfilteredDocsViewKey As String
        Private _auditView As DataView
        Private _lastHeartbeatSig As String = ""
        Private ReadOnly _lastBoundRowCounts As New Dictionary(Of DataGridView, Integer)()
        Private tmrResizeRefresh As Timer

        ' "New documents routed to me" signal: the sync diff feeds a nav badge plus one
        ' chime. _ownDocIds holds document ids this seat itself created (registration,
        ' portal import) so acting on a document never announces it back at you.
        Private _pendingNewForMe As Integer
        Private _lastMyDocIds As HashSet(Of Integer)
        Private ReadOnly _ownDocIds As New HashSet(Of Integer)()

        ' Transient confirmations: the clock timer watches the status text; when a neutral
        ' (ink-colored) message sits unchanged past the window it returns to the ready line.
        ' Warnings and refusals keep their color and never auto-expire by design.
        Private _lastStatusText As String = ""
        Private _statusShownAtUtc As DateTime = DateTime.UtcNow
        Private _readyStatusText As String = "Ready"

        ' Header Controls
        Private lblTitle As Label
        Private lblUserBadge As Label
        Private btnCheckUpdate As Button
        Private _hasAvailableUpdate As Boolean
        Private _availableUpdateVersion As String = ""
        Private btnScanRFID As Button
        Private btnLogout As Button
        Private btnRevokeCard As Button

        ' Sidebar Navigation Items
        Private navButtons As New List(Of Button)()
        Private navNames As New List(Of String)()
        Private navIconNames As New List(Of String)()
        Private activeNavIndex As Integer = 0
        Private activeViewRetry As Action = Nothing
        Private tipNav As ToolTip
        Private pnlBrand As Panel
        Private lblBrand As Label
        Private lblBrandSub As Label
        Private btnNavToggle As Button
        Private _sidebarCollapsed As Boolean = False

        ' Views (Panels)
        Private viewDashboard As Panel
        Private viewAnalytics As Panel
        Private viewRegistry As Panel
        Private viewDirectives As Panel
        Private viewSearch As Panel
        Private viewAdmin As Panel
        Private viewAudit As Panel
        Private viewPortalIntake As Panel
        Private viewLocked As Panel

        ' Portal Intake Controls
        Private dgvPortalQueue As DataGridView
        Private btnOpenPortal As Button
        Private btnPortalRefresh As Button
        Private btnPortalImportSelected As Button
        Private lblPortalStatus As Label
        Private lblPortalWatermark As Label
        Private _portalSubmissions As New List(Of PortalSubmission)()

        ' Dashboard Controls
        Private lblStatTotalDocs As Label
        Private lblStatForReview As Label
        Private lblStatForRevision As Label
        Private lblStatVaultStorage As Label
        Private _dashHasApproved As Boolean = False
        Private _dashHasReleased As Boolean = False
        Private cmbDashSection As ComboBox
        Private cmbDashCategory As ComboBox
        Private cmbDashStatus As ComboBox
        Private chkDashOnlyMine As CheckBox
        Private btnDashResetFilters As Button
        Private btnDashNewDoc As Button
        Private btnRouteSelected As Button
        Private dgvDashRecent As DataGridView
        Private lblDashWatermark As Label

        ' Registry Controls
        Private txtTitle As TextBox
        Private cmbDocType As ComboBox
        Private cmbSubcategory As ComboBox
        Private lblRegistryAccessNotice As Label
        Private cmbFlowDirection As ComboBox
        Private cmbDeadlinePreset As ComboBox
        Private dtpDeadline As DateTimePicker
        Private lblDeadlineHint As Label
        Private cmbOrigin As ComboBox
        Private cmbDest As ComboBox
        Private cmbCabinet As ComboBox
        Private cmbShelf As ComboBox
        Private cmbBox As ComboBox
        Private txtGDrive As TextBox
        Private btnAttachScan As Button
        Private cmbAssignedStaff As ComboBox
        Private btnRegister As Button
        Private dgvRegistry As DataGridView
        Private lblRegistryWatermark As Label
        Private btnViewRegistryDetail As Button
        Private btnRouteRegistrySelected As Button

        ' Directives Controls
        Private cmbDirDocs As ComboBox
        Private cmbDirective As ComboBox
        Private cmbDirAssign As ComboBox
        Private txtDirNotes As TextBox
        Private btnApplyDirective As Button
        Private dgvDirectives As DataGridView
        Private lblDirectivesWatermark As Label

        ' Search Controls
        Private txtSearchKey As TextBox
        Private btnSearch As Button
        Private btnClearSearch As Button
        Private dgvSearch As DataGridView
        Private lblSearchWatermark As Label
        Private btnViewSearchDetail As Button
        Private btnSearchRoute As Button
        Private btnOpenPDF As Button

        ' User Admin Controls
        Private dgvUsers As DataGridView
        Private lblUsersWatermark As Label
        Private txtNewUserName As TextBox
        Private cmbNewUserRole As ComboBox
        Private lblSectionNotice As Label
        Private txtNewUserUID As TextBox
        Private btnAddUser As Button
        Private btnUnlockUser As Button

        ' Audit Controls
        Private txtAuditSearch As TextBox
        Private btnAuditFilter As Button
        Private btnAuditReset As Button
        Private btnAuditVerify As Button
        Private dgvAudit As DataGridView
        Private lblAuditWatermark As Label

        ' Workstation Sync Status (Admin tab)
        Private dgvSeats As DataGridView
        Private lblSeatsWatermark As Label

        ' One draw per process: the whole point is that simultaneous morning boots do not
        ' land on the same tick, so a fresh Random per instance is enough.
        Private ReadOnly _sqlSyncJitterMs As Integer = New Random().Next(0, 3000)

        Public Sub New()
            EmbeddedDB.Initialize()
            InitializeUI()
            PopulateStaffDropdowns()

            ' Data-layer failures must reach the operator's banner, not just the Trace log
            ' of a WinExe: SQL fallbacks, replay errors, and cache save failures.
            Program.OperatorWarningSink = AddressOf ShowOperatorWarningThreadSafe
            AddHandler EmbeddedDB.PersistenceFailed, AddressOf OnCacheSaveFailed
            SetStyle(ControlStyles.OptimizedDoubleBuffer Or ControlStyles.AllPaintingInWmPaint, True)
            UpdateStyles()

            ' Sync only when the startup probe found the host live; the offline re-probe belongs
            ' to the sync timer tick, not to a 5s stall in front of the login dialog. The grid
            ' refresh runs here so the dashboard balances against the real client size.
            AddHandler Me.Shown, Async Sub()
                                     If Program.IsDatabaseConnected Then Await RunSqlSyncAsync()
                                     RefreshActiveTabGrid()
                                     CheckForUpdatesOnStartupAsync()
                                     If AppSettings.Instance.PortalSettings.PortalEnabled Then OnPortalPollTick()
                                     ShowRFIDLoginDialog()

                                     ' After the modal login: AuthenticateUser rewrites the status
                                     ' line on success, so a warning set before the dialog is lost.
                                     ' A dropped settings layer (unreadable DPAPI blob, malformed
                                     ' JSON) fail-opens to the shipped defaults, and the operator
                                     ' must be told or the seat silently points at the wrong server.
                                     If AppSettings.Instance.IgnoredConfigLayers.Count > 0 Then
                                         ShowOperatorWarning("Warning: " & AppSettings.Instance.IgnoredConfigLayers(0) & ". Saved settings were ignored; check Station Setup.")
                                     End If
                                     ' The cache warning outranks the settings warning: it names
                                     ' where the unreadable file was kept.
                                     If EmbeddedDB.LastLoadError.Length > 0 Then
                                         ShowOperatorWarning("WARNING: " & EmbeddedDB.LastLoadError)
                                     End If
                                 End Sub
        End Sub

        Private Sub InitializeUI()
            AppAssets.ApplyFormIcon(Me)
            Me.Text = "Bangsamoro Transition Authority Parliament | OPSEC Document Status Tracking & Monitoring System"
            Me.Size = New Size(1380, 850)
            Me.MinimumSize = New Size(1100, 720)
            Me.StartPosition = FormStartPosition.CenterScreen
            Me.Font = CivicCalmTheme.FontBody
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.KeyPreview = True
            AddHandler Me.KeyPress, AddressOf OnMainKeyPress
            ApplySavedWindowBounds()

            epValidation = New ErrorProvider With {
                .BlinkStyle = ErrorBlinkStyle.NeverBlink
            }

            SetupFooterStatusStrip()
            SetupSidebar()
            SetupHeader()

            pnlContent = New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(16)
            }
            Me.Controls.Add(pnlContent)
            pnlContent.BringToFront()

            SetupDashboardView()
            SetupAnalyticsView()
            SetupRegistryView()
            SetupDirectivesView()
            SetupSearchView()
            SetupAdminView()
            SetupAuditView()
            SetupPortalIntakeView()
            SetupLockedView()
            ApplySavedDashboardUiState()

            ' Buffer every container once so maximize/restore repaints atomically instead of
            ' flashing through half-painted panels and borders.
            UiBuffering.EnableDeep(Me)

            UpdateAuthChrome()

            If AppSettings.Instance.PortalSettings.PortalEnabled Then
                If PortalServerManager.IsLoopbackBaseUrl(AppSettings.Instance.PortalSettings.BaseUrl) Then
                    _portalStartupTask = Task.Run(Async Function()
                                                      Return Await PortalServerManager.EnsureRunningAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(False)
                                                  End Function)
                End If
                AddHandler Me.Shown, Sub() OnPortalPollTick()
            End If
        End Sub

        Private Sub OnPortalPollTick()
            If Me.IsDisposed OrElse Not Me.IsHandleCreated Then Return
            If AppStartup.PortalBridgeClient Is Nothing OrElse Not AppSettings.Instance.PortalSettings.PortalEnabled Then Return
            If System.Threading.Interlocked.CompareExchange(_portalPollInFlight, 1, 0) <> 0 Then Return
            Dim startupTask = _portalStartupTask
            Task.Run(Async Function()
                         Try
                             If startupTask IsNot Nothing AndAlso Not startupTask.IsCompleted Then
                                 Await startupTask.ConfigureAwait(False)
                             End If
                             If Program.Coordinator IsNot Nothing AndAlso Not Program.IsDatabaseConnected Then
                                 Await Program.Coordinator.PushPortalStatusOutboxAsync().ConfigureAwait(False)
                             End If
                             Dim items = Await AppStartup.PortalBridgeClient.FetchExternalQueueAsync().ConfigureAwait(False)
                             If Me.IsDisposed OrElse Not Me.IsHandleCreated Then Return
                             Dim bridge = TryCast(AppStartup.PortalBridgeClient, PortalBridge)
                             If bridge IsNot Nothing AndAlso Not bridge.LastQueueFetchSucceeded Then
                                 Me.BeginInvoke(Sub()
                                                    If Not Me.IsDisposed AndAlso Me.IsHandleCreated Then
                                                        ApplyPortalFetchFailure(bridge.LastQueueError)
                                                    End If
                                                End Sub)
                                 Return
                             End If
                             items = Await ReconcilePortalQueueAsync(items).ConfigureAwait(False)
                             Me.BeginInvoke(Sub()
                                                If Not Me.IsDisposed AndAlso Me.IsHandleCreated Then
                                                    UpdatePortalIntakeBadgeAndQueue(items)
                                                End If
                                            End Sub)
                         Catch ex As Exception
                             System.Diagnostics.Trace.WriteLine("Portal polling exception: " & ex.Message)
                             ' The badge would otherwise go stale with no on-screen hint, so
                             ' surface the failure the same way RefreshPortalQueue does.
                             If Me.IsDisposed OrElse Not Me.IsHandleCreated Then Return
                             Me.BeginInvoke(Sub()
                                                If Not Me.IsDisposed AndAlso Me.IsHandleCreated Then
                                                    ApplyPortalFetchFailure(ex.Message)
                                                    ShowOperatorWarning("Portal polling failed: " & ex.Message)
                                                End If
                                            End Sub)
                         Finally
                             System.Threading.Interlocked.Exchange(_portalPollInFlight, 0)
                         End Try
                     End Function)
        End Sub

        ''' <summary>
        ''' Pulls SQL Server into the cache on a background thread, then applies the snapshot
        ''' on the UI thread (Await resumes here) so bound grids refresh on one layout pass.
        ''' A disconnected or unreachable host costs one pointer flip and nothing else.
        ''' The tick also runs while the probe reports offline: BuildSqlSnapshot's connect
        ''' attempt is the re-probe that lets a workstation recover after a startup blip.
        ''' </summary>
        Private Async Function RunSqlSyncAsync() As Task
            If Me.IsDisposed OrElse Not Me.IsHandleCreated Then Return
            If Program.Coordinator Is Nothing Then Return
            If System.Threading.Interlocked.CompareExchange(_sqlSyncInFlight, 1, 0) <> 0 Then Return
            Try
                Await Task.Run(Async Function()
                                   Program.Coordinator.SyncOfflineOutbox()
                                   Await Program.Coordinator.PushPortalStatusOutboxAsync().ConfigureAwait(False)
                               End Function)
                Dim snapshot = Await Task.Run(Function() Program.Coordinator.BuildSqlSnapshot())
                If snapshot Is Nothing OrElse Me.IsDisposed Then Return
                ApplySqlMirror(snapshot)
            Catch ex As Exception
                ' Trace alone reaches nobody in a WinExe: route the failure through the
                ' operator banner sink so a silently-stale seat is at least announced.
                Program.ReportOperatorWarning("SQL mirror sync failed: " & ex.Message)
            Finally
                System.Threading.Interlocked.Exchange(_sqlSyncInFlight, 0)
            End Try
        End Function

        Private Async Sub OnSqlSyncTick()
            Await RunSqlSyncAsync()
        End Sub

        Private Sub ApplySqlMirror(snapshot As Dictionary(Of String, DataTable))
            Dim changedTables = EmbeddedDB.ApplySnapshots(snapshot, persist:=False)
            RebindCurrentUser()
            ' The workstation heartbeat changes on every pull by design, so it can never
            ' count as a change; otherwise every sync tick would pay for a full refresh.
            ' A heartbeat-only tick may still matter to the Admin tab, whose seat grid
            ' recomputes staleness at bind time.
            changedTables.Remove("Heartbeat")
            NotifyNewDocumentsForMe()
            If changedTables.Count = 0 Then
                If activeNavIndex = 5 Then
                    Dim dtBeat = EmbeddedDB.DataSet.Tables("Heartbeat")
                    Dim beatSig = CurrentHeartbeatSignature(dtBeat)
                    If beatSig <> _lastHeartbeatSig Then RefreshActiveTabGrid()
                End If
                Return
            End If
            If changedTables.Contains("Users") AndAlso snapshot.ContainsKey("Users") Then
                PopulateStaffDropdowns()
            End If
            RefreshActiveTabGrid()
        End Sub

        ''' <summary>
        ''' Diff the "documents assigned to me" set against the previous sync tick. New ids
        ''' this seat did not create itself raise the Document Registry nav badge, one
        ''' chime, and a status line; opening the Dashboard or Registry clears the badge.
        ''' </summary>
        Private Sub NotifyNewDocumentsForMe()
            If CurrentUser Is Nothing OrElse Me.IsDisposed Then
                _lastMyDocIds = Nothing
                Return
            End If
            Dim myName = CurrentUser("FullName").ToString()
            Dim currentIds As New HashSet(Of Integer)()
            SyncLock EmbeddedDB.SyncRoot
                Dim dt = EmbeddedDB.DataSet.Tables("Documents")
                If dt Is Nothing OrElse Not dt.Columns.Contains("AssignedStaff") Then Return
                For Each row As DataRow In dt.Rows
                    If Not IsDBNull(row("AssignedStaff")) AndAlso
                       String.Equals(row("AssignedStaff").ToString(), myName, StringComparison.OrdinalIgnoreCase) Then
                        currentIds.Add(Convert.ToInt32(row("DocumentID")))
                    End If
                Next
            End SyncLock

            If _lastMyDocIds IsNot Nothing Then
                Dim freshCount As Integer = 0
                For Each id In currentIds
                    If Not _lastMyDocIds.Contains(id) AndAlso Not _ownDocIds.Contains(id) Then freshCount += 1
                Next
                If freshCount > 0 Then
                    _pendingNewForMe += freshCount
                    UpdateRegistryNavBadge()
                    ReportStatus(String.Format("{0} new document(s) routed to you. Open the Document Registry to see them.", freshCount))
                    System.Media.SystemSounds.Asterisk.Play()
                End If
            End If
            _lastMyDocIds = currentIds
        End Sub

        Private Sub UpdateRegistryNavBadge()
            If navButtons Is Nothing OrElse navButtons.Count <= 2 Then Return
            Dim btn = navButtons(2)
            Dim nextText = If(_sidebarCollapsed, "", If(_pendingNewForMe > 0, String.Format("Registry ({0} new)", _pendingNewForMe), "Document Registry"))
            Dim nextTip = If(_pendingNewForMe > 0, String.Format("Document Registry ({0} new document(s) routed to you)", _pendingNewForMe), If(_sidebarCollapsed, "Document Registry", Nothing))
            If btn.Text <> nextText Then btn.Text = nextText
            If Not String.Equals(tipNav.GetToolTip(btn), If(nextTip, ""), StringComparison.Ordinal) Then
                tipNav.SetToolTip(btn, nextTip)
            End If
        End Sub

        Private Sub MarkDocumentAsOwn(docCode As String)
            If String.IsNullOrWhiteSpace(docCode) Then Return
            SyncLock EmbeddedDB.SyncRoot
                Dim rows = EmbeddedDB.DataSet.Tables("Documents").Select(String.Format("DocCode = '{0}'", docCode.Replace("'", "''")))
                If rows.Length > 0 Then _ownDocIds.Add(Convert.ToInt32(rows(0)("DocumentID")))
            End SyncLock
        End Sub

        Private Sub ShowOperatorWarningThreadSafe(message As String)
            If Me.IsDisposed OrElse Not Me.IsHandleCreated Then Return
            If Me.InvokeRequired Then
                Me.BeginInvoke(Sub() ShowOperatorWarning(message))
            Else
                ShowOperatorWarning(message)
            End If
        End Sub

        Private Sub ShowOperatorWarning(message As String)
            lblStatusMessage.Text = message
            lblStatusMessage.ForeColor = CivicCalmTheme.ColorWarning
        End Sub

        ''' <summary>
        ''' DESIGN 6.1 transient confirmations: any neutral-colored status text that sits
        ''' unchanged for a while returns to the ready line. The write sites stay untouched
        ''' (the clock compares the label text each tick); warnings and access refusals
        ''' carry warning/danger colors and are exempt, because they name live problems.
        ''' </summary>
        Private Sub ExpireTransientStatus()
            If lblStatusMessage Is Nothing OrElse Me.IsDisposed Then Return
            Dim text = lblStatusMessage.Text
            If text <> _lastStatusText Then
                _lastStatusText = text
                _statusShownAtUtc = DateTime.UtcNow
                Return
            End If
            If text.Length = 0 OrElse text = _readyStatusText Then Return
            If lblStatusMessage.ForeColor <> CivicCalmTheme.ColorInk Then Return
            If (DateTime.UtcNow - _statusShownAtUtc).TotalSeconds < 8 Then Return
            lblStatusMessage.Text = _readyStatusText
            _lastStatusText = _readyStatusText
        End Sub

        Private Sub OnCacheSaveFailed(message As String)
            ShowOperatorWarningThreadSafe("WARNING: local offline cache could not be saved (" & message & "). Recent offline work is at risk until this is resolved.")
        End Sub

        Protected Overrides Sub OnFormClosing(e As FormClosingEventArgs)
            If CurrentUser IsNot Nothing Then
                RecordSessionLogout("LOGOUT", "User logged out (application closed).")
                CurrentUser = Nothing
            End If
            SaveWindowBounds()
            SaveDashboardUiState()
            ' Flush deferred embedded-store writes (mutations batch via EmbeddedDB.MarkDirty).
            EmbeddedDB.Save()
            If tmrPortalPoll IsNot Nothing Then
                tmrPortalPoll.Stop()
                tmrPortalPoll.Dispose()
                tmrPortalPoll = Nothing
            End If
            If tmrSqlSync IsNot Nothing Then
                tmrSqlSync.Stop()
                tmrSqlSync.Dispose()
                tmrSqlSync = Nothing
            End If
            If tmrResizeRefresh IsNot Nothing Then
                tmrResizeRefresh.Stop()
                tmrResizeRefresh.Dispose()
                tmrResizeRefresh = Nothing
            End If
            If tmrClock IsNot Nothing Then
                tmrClock.Stop()
                tmrClock.Dispose()
                tmrClock = Nothing
            End If
            MyBase.OnFormClosing(e)
        End Sub

        ''' <summary>
        ''' Neutral status confirmations: ink-colored (they expire back to the ready line
        ''' via ExpireTransientStatus) and the expiry clock restarts even when the text is
        ''' unchanged, so a repeated message never dies on its predecessor's clock.
        ''' </summary>
        Public Sub ReportStatus(message As String)
            lblStatusMessage.Text = message
            lblStatusMessage.ForeColor = CivicCalmTheme.ColorInk
            _lastStatusText = message
            _statusShownAtUtc = DateTime.UtcNow
        End Sub

        ''' <summary>
        ''' Access refusals and validation rejections: danger-colored and never
        ''' auto-expired, per the transient-status contract (warnings and refusals keep
        ''' their color until the next writer replaces them).
        ''' </summary>
        Public Sub ReportRefusal(message As String)
            lblStatusMessage.Text = message
            lblStatusMessage.ForeColor = CivicCalmTheme.ColorDanger
            _lastStatusText = message
            _statusShownAtUtc = DateTime.UtcNow
        End Sub

        ''' <summary>
        ''' Portal status strings arrive from background tasks; marshal the label write onto
        ''' the UI thread. The Nothing guard covers callbacks that fire before the intake
        ''' view exists.
        ''' </summary>
        Private Sub SetPortalStatusThreadSafe(message As String)
            ' InvokeRequired returns False before the handle exists, which would let the
            ' earliest startup callback write the label from its worker thread; drop that
            ' one transient message instead (the label carries its own state until the
            ' intake view refreshes it).
            If Not Me.IsHandleCreated Then Return
            If Me.InvokeRequired Then
                Me.Invoke(Sub()
                              If lblPortalStatus IsNot Nothing Then lblPortalStatus.Text = message
                          End Sub)
            Else
                If lblPortalStatus IsNot Nothing Then lblPortalStatus.Text = message
            End If
        End Sub

        Private Sub TryRetryActiveView()
            If activeViewRetry Is Nothing Then Return
            lblStatusMessage.Text = "Retrying the failed load..."
            activeViewRetry()
        End Sub

        Private Function Dpi(v As Single) As Single
            Return v * DeviceDpi / 96.0F
        End Function

        Public Sub OpenSelectedDocumentDetail(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.Cells("DocumentID").Value Is Nothing OrElse IsDBNull(dgv.CurrentRow.Cells("DocumentID").Value) Then
                ReportStatus("Please select a document row from the grid first.")
                Return
            End If

            Dim docId = CInt(dgv.CurrentRow.Cells("DocumentID").Value)
            ' The row can vanish between grid paint and click when a sync deletes or
            ' re-filters it; the dialog constructor would dispose itself and ShowDialog
            ' would throw on a dead object.
            If EmbeddedDB.GetDocumentByID(docId) Is Nothing Then
                ReportStatus("This document is no longer available. Refresh the grid and try again.")
                Return
            End If
            Using dlg As New FormDocumentDetail(docId, Me)
                dlg.ShowDialog(Me)
            End Using
            RefreshActiveTabGrid()
        End Sub

        Public Sub PrintSelectedDocumentRoutingSlip(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.Cells("DocumentID").Value Is Nothing OrElse IsDBNull(dgv.CurrentRow.Cells("DocumentID").Value) Then
                ReportStatus("Please select a document row from the grid first to print routing slip.")
                Return
            End If

            Dim docId = CInt(dgv.CurrentRow.Cells("DocumentID").Value)
            Dim docObj = EmbeddedDB.GetDocumentByID(docId)
            If docObj Is Nothing Then Return

            Dim logs = EmbeddedDB.GetRoutingLogsForDocument(docId)
            Dim directives = EmbeddedDB.GetDirectivesForDocument(docId)

            RoutingSlipPrintService.ShowPreview(docObj, logs, directives, Me)
        End Sub

        Public Sub RefreshActiveTabGrid()
            If Me.WindowState = FormWindowState.Minimized OrElse Me.ClientRectangle.Width <= 0 OrElse Me.ClientRectangle.Height <= 0 Then
                Return
            End If

            Dim selSec As String = If(cmbDashSection IsNot Nothing AndAlso cmbDashSection.SelectedItem IsNot Nothing, cmbDashSection.SelectedItem.ToString(), "")
            Dim selCat As String = If(cmbDashCategory IsNot Nothing AndAlso cmbDashCategory.SelectedItem IsNot Nothing, cmbDashCategory.SelectedItem.ToString(), "")
            Dim selStatusCode As String = SelectedDashboardStatusCode()
            Dim mineOnly As Boolean = chkDashOnlyMine IsNot Nothing AndAlso chkDashOnlyMine.Checked AndAlso CurrentUser IsNot Nothing
            ' Reuse one view across sync ticks: the mirror merge updates the underlying table
            ' in place, so a bound view stays current without a rebuild. Recreate only when
            ' the session or the dashboard filters change.
            Dim sessionKey As String = "(out)"
            If CurrentUser IsNot Nothing Then
                Dim office = If(CurrentUser.Table.Columns.Contains("Office") AndAlso Not IsDBNull(CurrentUser("Office")), CurrentUser("Office").ToString(), "")
                sessionKey = CurrentUser("FullName").ToString() & "|" & CurrentUser("Role").ToString() & "|" & office
            End If
            Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
            Dim sgMode As String = If(isSecGen, If(_sgAwaitingDecisionOnly, "SG_AWAIT", If(_sgOverdueOnly, "SG_OVERDUE", "SG_ALL")), "STD")
            Dim viewKey = sessionKey & "|" & sgMode & "|" & selSec & "|" & selCat & "|" & selStatusCode & "|" & mineOnly.ToString()
            If _activeDocsView Is Nothing OrElse viewKey <> _activeDocsViewKey Then
                If isSecGen AndAlso _sgAwaitingDecisionOnly Then
                    Dim dv As New DataView(EmbeddedDB.DataSet.Tables("Documents"))
                    dv.RowFilter = "CurrentStatus = 'FOR_REVIEW' AND (AssignedSection = 'Office of the Parliament Secretary' OR AssignedSection = 'Office of the Secretary-General' OR AssignedSection = 'Secretary-General')"
                    dv.Sort = "DocumentID DESC"
                    _activeDocsView = dv
                ElseIf isSecGen AndAlso _sgOverdueOnly Then
                    Dim dv As New DataView(EmbeddedDB.DataSet.Tables("Documents"))
                    Dim nowStamp = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                    dv.RowFilter = "TargetDeadlineUTC <> '' AND TargetDeadlineUTC < '" & nowStamp & "' AND CurrentStatus NOT IN ('RELEASED','FILED','ARCHIVED','COMPLETED','REJECTED','CANCELLED')"
                    dv.Sort = "DocumentID DESC"
                    _activeDocsView = dv
                Else
                    _activeDocsView = EmbeddedDB.GetVisibleDocuments(CurrentUser, selSec, selCat, If(mineOnly, CurrentUser("FullName").ToString(), ""), selStatusCode)
                End If
                _activeDocsViewKey = viewKey
            End If
            If _unfilteredDocsView Is Nothing OrElse sessionKey <> _unfilteredDocsViewKey Then
                _unfilteredDocsView = EmbeddedDB.GetVisibleDocuments(CurrentUser)
                _unfilteredDocsViewKey = sessionKey
            End If
            Dim dashboardDocs = _activeDocsView
            Dim visibleDocs = _unfilteredDocsView

            Select Case activeNavIndex
                Case 0 : RefreshDashboardGrid(dashboardDocs)
                Case 1 : RefreshAnalyticsView()
                Case 2 : RefreshRegistryGrid(visibleDocs)
                Case 3 : RefreshDirectivesGrid(visibleDocs)
                Case 4 : RefreshSearchGrid(visibleDocs)
                Case 5 : RefreshAdminGrid()
                Case 6 : RefreshAuditGrid()
                Case 7 : RefreshPortalQueue()
            End Select

            Dim nowClock = DateTime.Now.ToString("yyyy-MM-dd HH:mm")
            If lblStatusClock.Text <> nowClock Then lblStatusClock.Text = nowClock
        End Sub

        Private Shared Function FormatCountLabel(count As Integer, pluralNoun As String, Optional singularNoun As String = Nothing) As String
            If String.IsNullOrEmpty(pluralNoun) Then Return ""
            Dim noun = If(count = 1 AndAlso Not String.IsNullOrEmpty(singularNoun), singularNoun, pluralNoun)
            Return count.ToString() & " " & noun
        End Function

        ''' <summary>
        ''' Binds a grid, applies its column formatter, switches the empty/populated watermark,
        ''' and (when a noun is given) mirrors the row count into the footer count badge.
        ''' Re-runs the formatter whenever the grid transitions from empty to populated so
        ''' column widths measured on an empty table are recomputed once rows arrive.
        ''' </summary>
        Private Shared Sub SetLabelTextIfChanged(lbl As ToolStripStatusLabel, nextText As String)
            If lbl IsNot Nothing AndAlso lbl.Text <> nextText Then lbl.Text = nextText
        End Sub

        Private Shared Sub SetLabelTextIfChanged(lbl As Label, nextText As String)
            If lbl IsNot Nothing AndAlso lbl.Text <> nextText Then lbl.Text = nextText
        End Sub

        Private Shared Function CurrentHeartbeatSignature(dtHeartbeat As DataTable) As String
            If dtHeartbeat Is Nothing OrElse dtHeartbeat.Rows.Count = 0 Then Return "0"
            Dim sb As New Text.StringBuilder()
            sb.Append(dtHeartbeat.Rows.Count)
            For Each r As DataRow In dtHeartbeat.Rows
                sb.Append("|"c).Append(r("MachineName")).Append(":"c).Append(r("LastSyncUTC")).Append(":"c).Append(r("PendingOutbox"))
            Next
            Return sb.ToString()
        End Function

        Private Sub BindGridWithState(dgv As DataGridView, watermark As Label, dataSource As Object, formatter As Action(Of DataGridView), countNoun As String, Optional emptyMessage As String = Nothing, Optional forceBind As Boolean = False, Optional singularNoun As String = Nothing)
            Dim prevRows As Integer = -1
            _lastBoundRowCounts.TryGetValue(dgv, prevRows)
            Dim rebound As Boolean = forceBind OrElse Not Object.ReferenceEquals(dgv.DataSource, dataSource)
            If rebound OrElse (prevRows = 0 AndAlso dgv.Rows.Count > 0) Then
                dgv.SuspendLayout()
                Try
                    If rebound Then
                        dgv.DataSource = dataSource
                    End If
                    formatter(dgv)
                Finally
                    dgv.ResumeLayout()
                End Try
            End If
            _lastBoundRowCounts(dgv) = dgv.Rows.Count

            If dgv.Rows.Count = 0 Then
                DataGridStyler.SetEmptyState(dgv, watermark, emptyMessage)
            Else
                DataGridStyler.SetPopulatedState(dgv, watermark)
            End If
            If countNoun <> "" Then
                SetLabelTextIfChanged(lblStatusCount, FormatCountLabel(dgv.Rows.Count, countNoun, singularNoun))
            End If
        End Sub

        Private Sub RefreshDashboardGrid(visibleDocs As DataView)
            ' The stat cards are office-wide numbers (the labels say so), while the grid below
            ' honors the section and category filters. The row walk runs under the store lock:
            ' the replay worker mutates these same rows on sync ticks.
            Dim allDocs = EmbeddedDB.DataSet.Tables("Documents")
            Dim forReviewCount As Integer = 0
            Dim forRevisionCount As Integer = 0
            Dim approvedReleasedCount As Integer = 0
            Dim hasApproved As Boolean = False
            Dim hasReleased As Boolean = False
            SyncLock EmbeddedDB.SyncRoot
                For Each row As DataRow In allDocs.Rows
                    Dim st = row("CurrentStatus").ToString()
                    If st.IndexOf("REVIEW", StringComparison.OrdinalIgnoreCase) >= 0 Then forReviewCount += 1
                    If st.IndexOf("REVISION", StringComparison.OrdinalIgnoreCase) >= 0 Then forRevisionCount += 1
                    If st.Equals("APPROVED", StringComparison.OrdinalIgnoreCase) Then
                        approvedReleasedCount += 1
                        hasApproved = True
                    ElseIf st.Equals("RELEASED", StringComparison.OrdinalIgnoreCase) Then
                        approvedReleasedCount += 1
                        hasReleased = True
                    End If
                Next
            End SyncLock

            _dashHasApproved = hasApproved
            _dashHasReleased = hasReleased

            SetLabelTextIfChanged(lblStatTotalDocs, allDocs.Rows.Count.ToString())
            SetLabelTextIfChanged(lblStatForReview, forReviewCount.ToString())
            SetLabelTextIfChanged(lblStatForRevision, forRevisionCount.ToString())
            SetLabelTextIfChanged(lblStatVaultStorage, approvedReleasedCount.ToString())
            Dim emptyMsg = If(allDocs.Rows.Count = 0,
                "No documents registered yet. Click 'New Document' above or open Document Registry to log the first record.",
                If(CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId()) AndAlso _sgAwaitingDecisionOnly,
                   "No documents are currently awaiting Secretary-General decision. Click 'All Sections Live' to view all section records.",
                   "No documents match the current filter criteria. Press Alt+C to clear filters."))
            BindGridWithState(dgvDashRecent, lblDashWatermark, visibleDocs, AddressOf DataGridStyler.FormatDocumentColumns, "Documents", emptyMessage:=emptyMsg, singularNoun:="Document")
            If CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId()) Then
                RefreshSgExecutiveCharts()
            End If
        End Sub

        Private Sub RefreshRegistryGrid(visibleDocs As DataView)
            BindGridWithState(dgvRegistry, lblRegistryWatermark, visibleDocs, Sub(g) DataGridStyler.FormatDocumentColumns(g, compact:=True), "Documents",
                              "No documents registered yet. Fill out the form on the left and press Register OPSEC Document.", singularNoun:="Document")
            LoadRegistrySuggestions()
        End Sub

        Private Sub RefreshDirectivesGrid(visibleDocs As DataView)
            Dim previousDocId As Integer = 0
            If cmbDirDocs.SelectedItem IsNot Nothing Then
                previousDocId = DocumentIdFromComboItem(cmbDirDocs.SelectedItem.ToString())
            End If

            cmbDirDocs.BeginUpdate()
            Try
                cmbDirDocs.Items.Clear()
                Dim restoreIdx As Integer = -1
                Dim currentIdx As Integer = 0
                For Each drv As DataRowView In visibleDocs
                    Dim docId = Convert.ToInt32(drv("DocumentID"))
                    cmbDirDocs.Items.Add(String.Format("ID {0}: [{1}] {2}", docId, drv("DocCode"), drv("Title")))
                    If docId = previousDocId Then restoreIdx = currentIdx
                    currentIdx += 1
                Next
                If restoreIdx >= 0 Then
                    cmbDirDocs.SelectedIndex = restoreIdx
                ElseIf cmbDirDocs.Items.Count > 0 Then
                    cmbDirDocs.SelectedIndex = 0
                End If
            Finally
                cmbDirDocs.EndUpdate()
            End Try
            Dim dtDirectives = EmbeddedDB.DataSet.Tables("Directives")
            BindGridWithState(dgvDirectives, lblDirectivesWatermark, dtDirectives, AddressOf DataGridStyler.FormatDirectiveColumns, "Directives", "No active action directives found. Select a document above and click 'Log Action Directive' to issue an executive directive.", singularNoun:="Directive")
            UpdateDirectivesAccessState()
        End Sub

        Private Sub RefreshSearchGrid(visibleDocs As DataView)
            ' When a search query is active, re-run the query against the live store so sync ticks stay current.
            If txtSearchKey IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(txtSearchKey.Text) Then
                OnSearch(Nothing, EventArgs.Empty)
                Return
            End If
            BindGridWithState(dgvSearch, lblSearchWatermark, visibleDocs, Sub(g) DataGridStyler.FormatDocumentColumns(g, showStorage:=True), "Documents",
                              "No documents available to search.", singularNoun:="Document")
        End Sub

        Private Sub RefreshAdminGrid()
            RefreshAdminRoleOptions()
            Dim dtUsers = EmbeddedDB.DataSet.Tables("Users")
            BindGridWithState(dgvUsers, lblUsersWatermark, dtUsers, AddressOf DataGridStyler.FormatUserColumns, "Users", "No users registered.", singularNoun:="User")
            If dgvSeats IsNot Nothing Then
                Dim dtHeartbeat = EmbeddedDB.DataSet.Tables("Heartbeat")
                Dim beatSig = CurrentHeartbeatSignature(dtHeartbeat)
                Dim seatsChanged = (beatSig <> _lastHeartbeatSig) OrElse Not Object.ReferenceEquals(dgvSeats.DataSource, dtHeartbeat)
                If seatsChanged Then
                    _lastHeartbeatSig = beatSig
                    BindGridWithState(dgvSeats, lblSeatsWatermark, dtHeartbeat, AddressOf DataGridStyler.FormatSeatColumns, "",
                                      "No workstation has reported a sync yet. Seats appear here after their first sync; Stale means the seat has been silent past three intervals (offline by design).",
                                      forceBind:=True)
                End If
                SetLabelTextIfChanged(lblStatusCount, FormatCountLabel(dtUsers.Rows.Count, "Users", "User") & " | " & FormatCountLabel(dtHeartbeat.Rows.Count, "Seats", "Seat"))
            End If
        End Sub

        Private Sub RefreshAuditGrid()
            ' While a filter query is active the grid is owned by OnFilterAudit; a sync tick
            ' must not reset what the operator is looking at.
            If txtAuditSearch Is Nothing OrElse String.IsNullOrWhiteSpace(txtAuditSearch.Text) Then
                ' One sorted view for the life of the form: the DataView maintains its sort
                ' index incrementally as the mirror appends rows, so new events surface at
                ' the top without rebuilding an index over the whole trail on every tick.
                If _auditView Is Nothing Then
                    _auditView = New DataView(EmbeddedDB.DataSet.Tables("AuditTrail")) With {.Sort = "AuditID DESC"}
                End If
                BindGridWithState(dgvAudit, lblAuditWatermark, _auditView, AddressOf DataGridStyler.FormatAuditColumns, "Audit Events", "No audit trail events recorded.", singularNoun:="Audit Event")
            End If
        End Sub

        Protected Overrides Sub OnResize(e As EventArgs)
            MyBase.OnResize(e)
            If Me.WindowState <> FormWindowState.Minimized AndAlso Me.IsHandleCreated AndAlso Not Me.IsDisposed Then
                ScheduleResizeRefresh()
            End If
        End Sub

        ' Resize raises one message per pixel of a drag; refreshing per message made large
        ' grids stutter. One deferred refresh after the drag settles is visually identical.
        Private Sub ScheduleResizeRefresh()
            If tmrResizeRefresh Is Nothing Then
                tmrResizeRefresh = New Timer With {.Interval = 200}
                AddHandler tmrResizeRefresh.Tick,
                    Sub()
                        tmrResizeRefresh.Stop()
                        If Not Me.IsDisposed AndAlso Me.IsHandleCreated Then RefreshActiveTabGrid()
                    End Sub
            End If
            tmrResizeRefresh.Stop()
            tmrResizeRefresh.Start()
        End Sub

        Protected Overrides Function ProcessCmdKey(ByRef msg As Message, keyData As Keys) As Boolean
            ' Ctrl+1..8 jumps straight to the sidebar views in their visual order. Gated
            ' views stay out (the switch itself re-checks privilege), and feature-gated
            ' buttons only respond while they are visible.
            If (keyData And Keys.Control) = Keys.Control AndAlso keyData >= (Keys.Control Or Keys.D1) AndAlso keyData <= (Keys.Control Or Keys.D8) Then
                Dim navIndex = CInt(keyData And Keys.KeyCode) - CInt(Keys.D1)
                If navIndex >= 0 AndAlso navIndex < navButtons.Count AndAlso navButtons(navIndex).Visible Then
                    SwitchNavView(navIndex)
                    Return True
                End If
            End If
            If keyData = (Keys.Alt Or Keys.C) Then
                ' Only claim Alt+C while the active view actually has filters: command keys
                ' resolve before mnemonics, so an unconditional claim deadens &Clear Form on
                ' Registry.
                Select Case activeNavIndex
                    Case 0, 1, 4, 6
                        ClearActiveViewFilters()
                        Return True
                End Select
            End If
            If keyData = (Keys.Alt Or Keys.R) AndAlso activeViewRetry IsNot Nothing Then
                ' Only claim Alt+R while a view actually has a retry to run: command keys
                ' resolve before mnemonics, so an unconditional claim deadens every &R
                ' control on every view (the Registry's own Register button among them).
                TryRetryActiveView()
                Return True
            End If
            Return MyBase.ProcessCmdKey(msg, keyData)
        End Function

        Private Sub ClearActiveViewFilters()
            Select Case activeNavIndex
                Case 0
                    btnDashResetFilters.PerformClick()
                Case 1
                    _suppressAnalyticsRefresh = True
                    Try
                        If cmbAnalyticsTimeframe IsNot Nothing Then cmbAnalyticsTimeframe.SelectedIndex = 2
                        If cmbAnalyticsSection IsNot Nothing Then cmbAnalyticsSection.SelectedIndex = 0
                    Finally
                        _suppressAnalyticsRefresh = False
                    End Try
                    RefreshAnalyticsView()
                Case 4
                    btnClearSearch.PerformClick()
                Case 6
                    btnAuditReset.PerformClick()
                Case Else
                    lblStatusMessage.Text = "This view has no filters to clear."
                    Return
            End Select
            lblStatusMessage.Text = "Filters cleared for the current view."
        End Sub

        ''' <summary>
        ''' Resolves the dashboard status combo back to its canonical status code, "" for
        ''' the all-statuses entry. Display names map through DocumentStatus, never a
        ''' second code list.
        ''' </summary>
        Private Function SelectedDashboardStatusCode() As String
            If cmbDashStatus Is Nothing OrElse cmbDashStatus.SelectedItem Is Nothing Then Return ""
            Dim selectedName = cmbDashStatus.SelectedItem.ToString()
            For Each code In DocumentStatus.FilterableStatusCodes
                If DocumentStatus.DisplayName(code).Equals(selectedName, StringComparison.OrdinalIgnoreCase) Then Return code
            Next
            Return ""
        End Function

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                If tmrClock IsNot Nothing Then
                    tmrClock.Stop()
                    tmrClock.Dispose()
                    tmrClock = Nothing
                End If
                If tmrResizeRefresh IsNot Nothing Then
                    tmrResizeRefresh.Stop()
                    tmrResizeRefresh.Dispose()
                    tmrResizeRefresh = Nothing
                End If
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class
End Namespace
