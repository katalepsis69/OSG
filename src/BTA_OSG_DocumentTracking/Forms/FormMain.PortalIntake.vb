Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Threading.Tasks
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Private Sub SetupPortalIntakeView()
            viewPortalIntake = New Panel With {.Dock = DockStyle.Fill, .BackColor = CivicCalmTheme.ColorCanvas}

            Dim tblPortal As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(0)
            }
            tblPortal.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblPortal.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblPortal.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim pnlPortalActionCard As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Margin = New Padding(0, 0, 0, 12),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            ApplyCardBorder(pnlPortalActionCard)

            Dim flwPortalActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            btnOpenPortal = CivicCalmTheme.CreateIconButton("&Open OSG Portal", "globe", margin:=New Padding(0, 6, 8, 0))
            AddHandler btnOpenPortal.Click, AddressOf OnOpenPortalClicked

            btnStartTunnel = CivicCalmTheme.CreateIconButton("&Cloudflare Tunnel", "cloud", margin:=New Padding(0, 6, 8, 0))
            AddHandler btnStartTunnel.Click, AddressOf OnStartTunnelClicked

            btnPortalRefresh = CivicCalmTheme.CreateIconButton("&Refresh Queue", "arrow-clockwise", margin:=New Padding(0, 6, 8, 0))
            AddHandler btnPortalRefresh.Click, Sub() RefreshPortalQueue()

            btnPortalImportSelected = CivicCalmTheme.CreateIconButton("&Import Selected Submission", "plus", backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 6, 16, 0))
            btnPortalImportSelected.Enabled = False
            AddHandler btnPortalImportSelected.Click, AddressOf OnImportPortalSubmission

            prgPortalBusy = New ProgressBar With {
                .Style = ProgressBarStyle.Marquee,
                .MarqueeAnimationSpeed = 30,
                .Size = New Size(110, 14),
                .Visible = False,
                .Margin = New Padding(0, 14, 10, 0)
            }

            lblPortalStatus = New Label With {
                .Text = "OSG Portal Bridge: Standby",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .AutoEllipsis = True,
                .MaximumSize = New Size(520, 0),
                .Margin = New Padding(0, 12, 0, 0)
            }

            flwPortalActions.Controls.AddRange(New Control() {btnOpenPortal, btnStartTunnel, btnPortalRefresh, btnPortalImportSelected, prgPortalBusy, lblPortalStatus})
            pnlPortalActionCard.Controls.Add(flwPortalActions)

            Dim pnlGridCard As New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            ApplyCardBorder(pnlGridCard)

            dgvPortalQueue = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvPortalQueue)
            dgvPortalQueue.BorderStyle = BorderStyle.None
            Dim mnuPortal As New ContextMenuStrip()
            mnuPortal.Items.Add("Import Selected Submission", Nothing, AddressOf OnImportPortalSubmission)
            mnuPortal.Items.Add("Refresh Queue", Nothing, Sub() RefreshPortalQueue())
            AddHandler mnuPortal.Opening, Sub(s, e)
                                              mnuPortal.Items(0).Enabled = (_portalSubmissions IsNot Nothing AndAlso _portalSubmissions.Count > 0 AndAlso dgvPortalQueue.CurrentRow IsNot Nothing)
                                          End Sub
            dgvPortalQueue.ContextMenuStrip = mnuPortal
            AddHandler dgvPortalQueue.CellMouseDown, Sub(s, e)
                                                         If e.Button = MouseButtons.Right AndAlso e.RowIndex >= 0 Then
                                                             If Not dgvPortalQueue.Rows(e.RowIndex).Selected Then
                                                                 dgvPortalQueue.ClearSelection()
                                                                 dgvPortalQueue.Rows(e.RowIndex).Selected = True
                                                             End If
                                                             dgvPortalQueue.CurrentCell = dgvPortalQueue.Rows(e.RowIndex).Cells(Math.Max(0, e.ColumnIndex))
                                                         End If
                                                     End Sub
            AddHandler dgvPortalQueue.CellDoubleClick, Sub(s, e)
                                                           If e.RowIndex >= 0 Then OnImportPortalSubmission(s, EventArgs.Empty)
                                                       End Sub
            AddHandler dgvPortalQueue.KeyDown, Sub(s, e)
                                                   If e.KeyCode = Keys.Enter Then
                                                       e.Handled = True
                                                       OnImportPortalSubmission(s, EventArgs.Empty)
                                                   End If
                                               End Sub

            lblPortalWatermark = CreateGridWatermark(pnlGridCard)

            pnlGridCard.Controls.Add(dgvPortalQueue)

            tblPortal.Controls.Add(pnlPortalActionCard, 0, 0)
            tblPortal.Controls.Add(pnlGridCard, 0, 1)

            viewPortalIntake.Controls.Add(tblPortal)
        End Sub

        Private Sub UpdatePortalNavBadge()
            If navButtons Is Nothing OrElse navButtons.Count <= 7 Then Return
            Dim btnPortal = navButtons(7)
            Dim count = If(_portalSubmissions IsNot Nothing, _portalSubmissions.Count, 0)
            Dim nextText = If(_sidebarCollapsed, "", If(count > 0, $"Portal ({count})", "Portal Intake"))
            Dim nextTip = If(count > 0, $"Portal Intake ({count} pending submission(s))", If(_sidebarCollapsed, "Portal Intake", Nothing))
            If btnPortal.Text <> nextText Then btnPortal.Text = nextText
            If Not String.Equals(tipNav.GetToolTip(btnPortal), If(nextTip, ""), StringComparison.Ordinal) Then
                tipNav.SetToolTip(btnPortal, nextTip)
            End If
        End Sub

        Public Sub UpdatePortalIntakeBadgeAndQueue(items As List(Of PortalSubmission))
            If Me.IsDisposed Then Return
            _portalSubmissions = If(items, New List(Of PortalSubmission)())

            UpdatePortalNavBadge()

            ' If Portal Intake view is currently open, update its grid and status
            If activeNavIndex = 7 AndAlso dgvPortalQueue IsNot Nothing Then
                activeViewRetry = Nothing
                UiBuffering.BeginUpdate(dgvPortalQueue)
                dgvPortalQueue.SuspendLayout()
                Try
                    dgvPortalQueue.DataSource = Nothing
                    dgvPortalQueue.DataSource = _portalSubmissions
                    DataGridStyler.FormatPortalQueueColumns(dgvPortalQueue)
                Finally
                    dgvPortalQueue.ResumeLayout(False)
                    UiBuffering.EndUpdate(dgvPortalQueue)
                End Try

                If btnPortalImportSelected IsNot Nothing Then
                    btnPortalImportSelected.Enabled = (_portalSubmissions.Count > 0)
                End If

                If Not _isTunnelConnecting Then
                    If _portalSubmissions.Count = 0 Then
                        lblPortalStatus.Text = "Portal Bridge: Connected (0 pending)"
                    Else
                        lblPortalStatus.Text = $"Portal Bridge: Connected ({_portalSubmissions.Count} pending)"
                    End If
                End If
                If _portalSubmissions.Count = 0 Then
                    DataGridStyler.SetEmptyState(dgvPortalQueue, lblPortalWatermark, "No unimported public submissions pending in external queue.")
                Else
                    DataGridStyler.SetPopulatedState(dgvPortalQueue, lblPortalWatermark)
                End If

                lblStatusCount.Text = $"{_portalSubmissions.Count} Pending"
            End If
        End Sub

        Private Sub ApplyPortalFetchFailure(errorDetail As String)
            If lblPortalStatus IsNot Nothing AndAlso Not _isTunnelConnecting Then
                lblPortalStatus.Text = If(String.IsNullOrWhiteSpace(errorDetail),
                    "Portal Bridge: Offline / Unreachable",
                    "Portal Bridge: Offline / Unreachable (" & errorDetail & ")")
            End If
            If activeNavIndex = 7 AndAlso dgvPortalQueue IsNot Nothing Then
                DataGridStyler.SetErrorState(dgvPortalQueue, lblPortalWatermark, "Unable to retrieve the external portal queue.")
                activeViewRetry = AddressOf RefreshPortalQueue
            End If
        End Sub

        Public Sub RefreshPortalQueue()
            If AppStartup.PortalBridgeClient Is Nothing OrElse Not AppSettings.Instance.PortalSettings.PortalEnabled Then
                If Not _isTunnelConnecting Then lblPortalStatus.Text = "Portal Bridge: Disabled"
                DataGridStyler.SetEmptyState(dgvPortalQueue, lblPortalWatermark, "Public Portal Bridge is disabled in settings.")
                Return
            End If

            If Not _isTunnelConnecting Then lblPortalStatus.Text = "Portal Bridge: Connecting"
            DataGridStyler.SetLoadingState(dgvPortalQueue, lblPortalWatermark)

            Task.Run(Async Function()
                         Try
                             Dim items = Await AppStartup.PortalBridgeClient.FetchExternalQueueAsync().ConfigureAwait(False)
                             Dim bridge = TryCast(AppStartup.PortalBridgeClient, PortalBridge)
                             If bridge IsNot Nothing AndAlso Not bridge.LastQueueFetchSucceeded AndAlso
                                PortalServerManager.IsLoopbackBaseUrl(AppSettings.Instance.PortalSettings.BaseUrl) Then
                                 Await PortalServerManager.EnsureRunningAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(False)
                                 items = Await AppStartup.PortalBridgeClient.FetchExternalQueueAsync().ConfigureAwait(False)
                             End If
                             If Me.IsDisposed Then Return

                             If bridge IsNot Nothing AndAlso Not bridge.LastQueueFetchSucceeded Then
                                 Me.Invoke(Sub()
                                               ApplyPortalFetchFailure(bridge.LastQueueError)
                                               lblStatusMessage.Text = "External portal bridge query failed: " & bridge.LastQueueError
                                           End Sub)
                                 Return
                             End If

                             Me.Invoke(Sub()
                                           activeViewRetry = Nothing
                                           UpdatePortalIntakeBadgeAndQueue(items)
                                           lblStatusMessage.Text = $"Portal queue refreshed: {items.Count} pending external submission(s)."
                                       End Sub)
                         Catch ex As Exception
                             If Me.IsDisposed Then Return
                             Me.Invoke(Sub()
                                           ApplyPortalFetchFailure(ex.Message)
                                           lblStatusMessage.Text = "External portal bridge query failed."
                                       End Sub)
                         End Try
                     End Function)
        End Sub

        Private Async Sub OnImportPortalSubmission(sender As Object, e As EventArgs)
            ' The import awaits SQL and HTTP work; a second click (or grid double-click or
            ' Enter) inside that window would import the same submission twice, so the
            ' button is held disabled across the whole flow.
            If Not btnPortalImportSelected.Enabled Then Return
            btnPortalImportSelected.Enabled = False
            Try
                Dim submissions As New List(Of PortalSubmission)()
                If Not CollectSelectedPortalSubmissions(submissions) Then Return
                If submissions.Count = 1 Then
                    If Not ConfirmSubmissionImport(submissions(0)) Then Return
                    Await ExecuteSubmissionImportAsync(submissions(0))
                Else
                    If Not ConfirmBulkSubmissionImport(submissions) Then Return
                    ' Report outcomes, not attempts: each import answers whether it
                    ' registered a new document; per-item dialogs cover the exceptions.
                    Dim imported As Integer = 0
                    For Each submission In submissions
                        If Await ExecuteSubmissionImportAsync(submission) Then imported += 1
                    Next
                    If imported = submissions.Count Then
                        lblStatusMessage.Text = String.Format("Imported {0} external submission(s).", imported)
                    Else
                        lblStatusMessage.Text = String.Format("Imported {0} of {1} external submission(s); the rest were already in the registry.", imported, submissions.Count)
                    End If
                End If
            Finally
                btnPortalImportSelected.Enabled = (_portalSubmissions IsNot Nothing AndAlso _portalSubmissions.Count > 0)
            End Try
        End Sub

        ''' <summary>
        ''' Validates the role gate once, then collects every selected queue row. With
        ''' MultiSelect the operator can import a whole day's submissions in one pass;
        ''' the single-row case keeps the exact previous flow.
        ''' </summary>
        Private Function CollectSelectedPortalSubmissions(ByRef submissions As List(Of PortalSubmission)) As Boolean
            submissions = New List(Of PortalSubmission)()
            If dgvPortalQueue.SelectedRows.Count = 0 AndAlso dgvPortalQueue.CurrentRow Is Nothing Then
                MessageBox.Show("Please select an external submission from the queue to import.", "Select Submission", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return False
            End If

            ' Role security check: RECORDS, SG, SYSADMIN, OSG CHIEF. The mirror Role column
            ' carries either the seeded role codes (SG, RECORDS, SYSADMIN...) or the display
            ' names ("Records Section", "Secretary-General"...), so both vocabularies are
            ' matched explicitly. A bare Contains("ADMIN") would also admit "Administrative
            ' Staff", which is an over-grant.
            If CurrentUser Is Nothing Then
                MessageBox.Show("RFID Badge Authentication is required before importing documents into the official registry.", "Authentication Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return False
            End If

            Dim role = CurrentUser("Role").ToString().ToUpperInvariant()
            Dim office = If(CurrentUser.Table.Columns.Contains("Office") AndAlso Not IsDBNull(CurrentUser("Office")), CurrentUser("Office").ToString().ToUpperInvariant(), "")
            Dim isAuthorized =
                role.Contains("RECORDS") OrElse office.Contains("RECORDS") OrElse
                role.Contains("SECRETARY-GENERAL") OrElse role = "SG" OrElse
                role.Contains("SYSTEM ADMINISTRATOR") OrElse role = "SYSADMIN" OrElse
                role.Contains("OSG CHIEF") OrElse role = "OSG_CHIEF"
            If Not isAuthorized Then
                MessageBox.Show("Access Denied: Only Records Section, Secretary-General, or System Administrator staff may import external submissions.", "Unauthorized", MessageBoxButtons.OK, MessageBoxIcon.Stop)
                Return False
            End If

            For Each row As DataGridViewRow In dgvPortalQueue.SelectedRows
                Dim submission = TryCast(row.DataBoundItem, PortalSubmission)
                If submission IsNot Nothing Then submissions.Add(submission)
            Next
            ' Fallback: a focused row without an explicit multi-selection (keyboard focus
            ' move) must still import, exactly like the pre-multiselect flow did.
            If submissions.Count = 0 AndAlso dgvPortalQueue.CurrentRow IsNot Nothing Then
                Dim submission = TryCast(dgvPortalQueue.CurrentRow.DataBoundItem, PortalSubmission)
                If submission IsNot Nothing Then submissions.Add(submission)
            End If
            If submissions.Count = 0 Then
                MessageBox.Show("Please select an external submission from the queue to import.", "Select Submission", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return False
            End If
            Return True
        End Function

        Private Function ConfirmBulkSubmissionImport(submissions As List(Of PortalSubmission)) As Boolean
            Dim shown As New List(Of String)()
            For Each submission In submissions
                If shown.Count >= 6 Then Exit For
                shown.Add(submission.ControlNumber & " : " & submission.DocumentTitle)
            Next
            If submissions.Count > 6 Then shown.Add(String.Format("...and {0} more.", submissions.Count - 6))
            Dim confirm = MessageBox.Show(
                String.Format("Import {0} external submissions into OSG Registry?" & vbCrLf & vbCrLf & "{1}", submissions.Count, String.Join(vbCrLf, shown)),
                "Confirm Bulk External Import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question)
            Return confirm = DialogResult.Yes
        End Function

        Private Function ConfirmSubmissionImport(submission As PortalSubmission) As Boolean
            Dim confirm = MessageBox.Show(
                $"Import external submission into OSG Registry?" & vbCrLf & vbCrLf &
                $"Control Number: {submission.ControlNumber}" & vbCrLf &
                $"Title: {submission.DocumentTitle}" & vbCrLf &
                $"Submitter: {submission.RequesterName}" & vbCrLf &
                $"Category: {submission.Category}",
                "Confirm External Import",
                MessageBoxButtons.YesNo,
                MessageBoxIcon.Question)

            Return confirm = DialogResult.Yes
        End Function

        ' Retrying a dead SQL host costs a connect timeout on every repository call inside
        ' RegisterImportedExternalDocument, so the app-level probe result acts as the circuit
        ' breaker: once SQL is known offline, imports register locally without paying stacked
        ' connect timeouts, and the one retry per app run executes off the UI thread.
        ' Returns True when this call registered a NEW document; False when the submission
        ' was already in the registry (so the bulk summary reports outcomes, not attempts).
        Private Async Function ExecuteSubmissionImportAsync(submission As PortalSubmission) As Task(Of Boolean)
            Dim alreadyRegistered As DataRow()
            SyncLock EmbeddedDB.SyncRoot
                alreadyRegistered = EmbeddedDB.DataSet.Tables("Documents").Select("ExternalControlNumber = '" & submission.ControlNumber.Replace("'", "''") & "'")
            End SyncLock
            If alreadyRegistered.Length > 0 Then
                Dim existingDocId = Convert.ToInt32(alreadyRegistered(0)("DocumentID"))
                Dim openAns = MessageBox.Show(
                    $"Submission {submission.ControlNumber} is already in the registry as {alreadyRegistered(0)("DocCode")}. Open its details now?",
                    "Already Imported", MessageBoxButtons.YesNo, MessageBoxIcon.Information)
                RefreshPortalQueue()
                If openAns = DialogResult.Yes Then
                    Using dlg As New FormDocumentDetail(existingDocId, Me)
                        dlg.ShowDialog(Me)
                    End Using
                    RefreshActiveTabGrid()
                End If
                Return False
            End If

            ' The session can end (timeout tick) while the SQL registration below awaits,
            ' so capture the staff identity once, null-checked, before any yield point.
            Dim staffName As String = "Records Staff"
            If CurrentUser IsNot Nothing Then
                staffName = CurrentUser("FullName").ToString()
            End If

            Dim userId As Integer = CurrentStaffUserId()
            Dim docCode = EmbeddedDB.GenerateDocCode(submission.Category)
            Dim origin = submission.RequesterName & " (" & submission.RequesterEmail & ")"
            Dim dest = SectionNames.SGOffice
            Dim assignedSection = DocumentService.GetDefaultSectionForCategory(submission.Category)
            Dim lastAction = "Imported from Public Portal and routed to " & assignedSection

            Dim sqlImported As Boolean = False
            If Program.IsDatabaseConnected Then
                Try
                    Dim importedDoc = Await Task.Run(Function() AppStartup.DocService.RegisterImportedExternalDocument(submission, userId))
                    docCode = importedDoc.DocCode
                    origin = importedDoc.OriginOffice
                    dest = importedDoc.DestinationOffice
                    assignedSection = importedDoc.AssignedSection
                    lastAction = importedDoc.LastActionTaken
                    sqlImported = True
                Catch ex As Microsoft.Data.SqlClient.SqlException
                    ' Fall back to local embedded database cache when SQL Server is unreachable.
                    Program.IsDatabaseConnected = False
                    lblStatusMessage.Text = "SQL Server unreachable, registering locally: " & ex.Message
                Catch ex As Exception
                    ' Other failures (mapping, logic) must not disable the SQL path for later imports.
                    lblStatusMessage.Text = "SQL registration failed, registering locally: " & ex.GetType().Name
                End Try
            End If

            If sqlImported Then
                ' Connected import already committed the document, routing log, movement,
                ' and audit event in SQL Server; pull the authoritative server rows rather
                ' than inventing a disconnected local DocumentID or PendingSync audit row.
                If Program.Coordinator IsNot Nothing Then
                    Program.Coordinator.RefreshFromServer("Documents", "RoutingLogs", "Movements", "AuditTrail")
                End If
            Else
                EmbeddedDB.AddDocument(
                    code:=docCode,
                    docType:=submission.Category,
                    title:=submission.DocumentTitle,
                    origin:=origin,
                    dest:=dest,
                    cab:="UNFILED", shelf:="", box:="",
                    url:="",
                    status:="RECEIVED",
                    assigned:=staffName,
                    flowDirection:="INCOMING",
                    assignedSection:=assignedSection,
                    lastAction:=lastAction,
                    externalControlNumber:=submission.ControlNumber,
                    isOffline:=True,
                    createdByUserId:=userId,
                    requesterGender:=submission.RequesterGender)

                EmbeddedDB.LogAudit(staffName, $"Imported External Portal Submission [{submission.ControlNumber}] as {docCode} (Routed to {assignedSection})", isOffline:=True, userId:=userId, actionType:="PORTAL_IMPORTED")
            End If

            ' Acknowledged here rather than trusted from DocumentService's fire-and-forget so the
            ' result can be reported truthfully. The portal's ack is idempotent, so the extra call
            ' the SQL path makes is harmless.
            ' This seat performed the import: its own sync echo must not ring the
            ' "routed to you" chime back at the importing desk.
            MarkDocumentAsOwn(docCode)
            Dim portalNotified As Boolean = False
            If AppStartup.PortalBridgeClient IsNot Nothing Then
                Try
                    portalNotified = Await AppStartup.PortalBridgeClient.AcknowledgeImportAsync(submission.ControlNumber)
                Catch ackEx As Exception
                    lblStatusMessage.Text = "External portal acknowledgement failed: " & ackEx.Message
                End Try
            End If

            If portalNotified Then
                lblStatusMessage.Text = $"Imported {submission.ControlNumber} as {docCode}, routed to {assignedSection}."
            Else
                MessageBox.Show(
                    $"Document imported into the local registry, but the external portal did NOT acknowledge." & vbCrLf & vbCrLf &
                    $"Internal Doc Code: {docCode}" & vbCrLf &
                    $"External Control No: {submission.ControlNumber}" & vbCrLf & vbCrLf &
                    "Refresh the portal queue and import again if it still lists this submission.",
                    "Imported, Portal Not Notified",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning)
            End If

            ' RefreshPortalQueue already fetches the external queue; a second fetch via
            ' OnPortalPollTick would duplicate the HTTP round trip.
            RefreshActiveTabGrid()
            RefreshPortalQueue()
            Return True
        End Function

        Private Async Sub OnOpenPortalClicked(sender As Object, e As EventArgs)
            Try
                If btnOpenPortal IsNot Nothing Then btnOpenPortal.Enabled = False
                If lblPortalStatus IsNot Nothing Then lblPortalStatus.Text = "OSG Portal: Launching..."

                Await PortalServerManager.EnsureRunningAndOpenAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(True)
            Catch ex As Exception
                MessageBox.Show("Could not launch OSG Portal: " & ex.Message, "OSG Portal", MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Finally
                If btnOpenPortal IsNot Nothing Then btnOpenPortal.Enabled = True
                RefreshPortalQueue()
            End Try
        End Sub

        Private Sub SetTunnelConnectingUiState(connecting As Boolean, Optional statusText As String = Nothing)
            _isTunnelConnecting = connecting
            If btnStartTunnel IsNot Nothing Then
                btnStartTunnel.Enabled = Not connecting
                If connecting Then btnStartTunnel.Text = "Connecting..."
            End If
            If prgPortalBusy IsNot Nothing Then
                prgPortalBusy.Visible = connecting
            End If
            If statusText IsNot Nothing AndAlso lblPortalStatus IsNot Nothing Then
                lblPortalStatus.Text = statusText
            End If
        End Sub

        Private Async Sub OnStartTunnelClicked(sender As Object, e As EventArgs)
            Try
                If PortalServerManager.IsTunnelRunning AndAlso Not String.IsNullOrEmpty(PortalServerManager.ActiveTunnelUrl) Then
                    Dim activeUrl = PortalServerManager.ActiveTunnelUrl
                    Try
                        Clipboard.SetText(activeUrl)
                    Catch
                    End Try

                    ' The QR dialog replaces the old Yes/No MessageBox: Stop Tunnel maps to
                    ' DialogResult.Yes, Keep Running (also Escape) to No, so a stray key
                    ' never kills a live tunnel.
                    Dim ans As DialogResult
                    Using dlg As New FormTunnelStatus(activeUrl, FormTunnelStatus.TunnelContext.AlreadyRunning)
                        ans = dlg.ShowDialog(Me)
                    End Using

                    If ans = DialogResult.Yes Then
                        PortalServerManager.StopTunnel()
                        If btnStartTunnel IsNot Nothing Then btnStartTunnel.Text = "&Cloudflare Tunnel"
                        If lblPortalStatus IsNot Nothing Then lblPortalStatus.Text = "Cloudflare: Stopped"
                    End If
                    Return
                End If

                SetTunnelConnectingUiState(True, "Cloudflare: Launching headless tunnel...")
                If lblStatusMessage IsNot Nothing Then lblStatusMessage.Text = "Starting Cloudflare Quick Tunnel..."

                Dim tunnelUrl = Await PortalServerManager.StartCloudflareTunnelHeadlessAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(True)

                If Not String.IsNullOrEmpty(tunnelUrl) Then
                    Try
                        Clipboard.SetText(tunnelUrl)
                    Catch
                    End Try

                    SetTunnelConnectingUiState(False, $"Cloudflare: {tunnelUrl}")
                    If btnStartTunnel IsNot Nothing Then
                        btnStartTunnel.Text = "Tunnel Online (Copy Link)"
                    End If
                    If lblStatusMessage IsNot Nothing Then lblStatusMessage.Text = $"Cloudflare Tunnel online: {tunnelUrl}"

                    Using dlg As New FormTunnelStatus(tunnelUrl, FormTunnelStatus.TunnelContext.JustStarted)
                        dlg.ShowDialog(Me)
                    End Using
                Else
                    Dim errDetail = PortalServerManager.LastTunnelError
                    SetTunnelConnectingUiState(False, If(String.IsNullOrWhiteSpace(errDetail), "Cloudflare: Tunnel unavailable", "Cloudflare: " & errDetail))
                    If btnStartTunnel IsNot Nothing Then
                        btnStartTunnel.Text = "&Cloudflare Tunnel"
                    End If
                    If lblStatusMessage IsNot Nothing Then lblStatusMessage.Text = lblPortalStatus.Text
                    MessageBox.Show(PortalServerManager.BuildTunnelFailureMessage(errDetail), "Cloudflare Tunnel", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                End If
            Catch ex As Exception
                SetTunnelConnectingUiState(False, "Cloudflare: " & ex.Message)
                MessageBox.Show("Error starting Cloudflare Tunnel: " & ex.Message, "Cloudflare Tunnel", MessageBoxButtons.OK, MessageBoxIcon.Error)
                If btnStartTunnel IsNot Nothing Then
                    btnStartTunnel.Text = "&Cloudflare Tunnel"
                End If
            Finally
                If _isTunnelConnecting Then
                    SetTunnelConnectingUiState(False)
                End If
            End Try
        End Sub
    End Class
End Namespace
