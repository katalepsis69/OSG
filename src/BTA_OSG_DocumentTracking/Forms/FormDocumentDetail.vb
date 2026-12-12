Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormDocumentDetail
        Inherits Form

        Private DocID As Integer
        Private MainFrm As FormMain
        Private DocRow As DataRow

        Private pnlHeader As Panel
        Private lblCode As Label
        Private lblTitle As Label
        Private lblHeaderPill As Label
        Private lblRestrictedPill As Label
        Private lblStatusBadge As Label

        Private btnRoutingSlip As Button
        Private pnlWorkflowRibbon As Panel
        Private lblStationBadge As Label
        Private lblNextStationBadge As Label
        Private lblProgressBadge As Label
        Private dgvSteps As DataGridView

        Private pnlPunchlistBanner As Panel
        Private lblPunchlistContent As Label

        Private btnVoid As Button
        Private btnRequestRevision As Button
        Private btnResubmit As Button
        Private btnApprove As Button
        Private btnReject As Button
        Private btnStartProcessing As Button
        Private btnRelease As Button
        Private btnArchive As Button
        Private btnReopen As Button
        Private btnRoute As Button
        Private btnVerify As Button
        Private btnEditDetails As Button
        Private btnMove As Button
        Private btnAttachLink As Button
        Private btnLaunchPdf As Button
        Private btnPreviewOpenExt As Button
        Private lblPreviewUrlInfo As Label
        Private btnClose As Button
        Private btnIssueDirective As Button
        Private btnAckDirective As Button
        Private flwDirActions As FlowLayoutPanel

        Private tabDetail As TabControl
        Private tabOverview As TabPage
        Private tabDirectives As TabPage
        Private tabRouting As TabPage
        Private tabMovements As TabPage
        Private tabPreview As TabPage

        Private dgvDirectives As DataGridView
        Private dgvRouting As DataGridView
        Private dgvMovements As DataGridView
        Private wvPreview As Microsoft.Web.WebView2.WinForms.WebView2
        Private wvEnvironment As Microsoft.Web.WebView2.Core.CoreWebView2Environment
        Private lblPreviewPlaceholder As Label
        Private lblDirectivesWatermark As Label
        Private lblRoutingWatermark As Label
        Private lblMovementsWatermark As Label
        Private lblStepsWatermark As Label

        Private pnlOverviewTable As TableLayoutPanel

        ' Tracks the URL the embedded preview last navigated to so repeat visits to the preview
        ' tab do not reload the page.
        Private previewNavigatedUrl As String = Nothing

        ' Compositing is toggled per tab instead of being permanently off: on by default so
        ' minimize/maximize/restore repaint as one atomic frame (a non-composited child tree
        ' ghosts the relaid-out header and action buttons), off only while the preview tab
        ' hosts WebView2. A composited tree re-presents through one surface, and the embedded
        ' Chromium control paints into that same window, so header and ribbon siblings would
        ' re-present on every web frame and read as blinking. The Selected handler flips it.
        Protected Overrides Sub OnHandleCreated(e As EventArgs)
            MyBase.OnHandleCreated(e)
            UiBuffering.SetComposited(Me, True)
        End Sub
        Public Sub New(id As Integer, parentForm As FormMain)
            DocID = id
            MainFrm = parentForm
            InitializeForm()
        End Sub

        Private Sub InitializeForm()
            If Not LoadDocData() Then Return
            AppAssets.ApplyFormIcon(Me)

            Me.Text = String.Format("Document Details & Specifications : [{0}] {1}", DocRow("DocCode"), DocRow("Title"))
            Me.Size = New Size(1180, 820)
            Me.MinimumSize = New Size(980, 680)
            Me.MinimizeBox = False
            Me.StartPosition = FormStartPosition.CenterParent
            Me.Font = CivicCalmTheme.FontBody
            Me.BackColor = CivicCalmTheme.ColorCanvas

            SetupHeaderPanel()
            SetupWorkflowRibbon()
            SetupPunchlistBanner()
            SetupTabControl()
            AddHandler tabDetail.Selected, Sub(s As Object, e As TabControlEventArgs)
                                               If e.TabPage Is tabPreview Then
                                                   ' The tab selection alone decides the style: compositing off
                                                   ' here so WebView2 frames cannot blink the siblings, back on
                                                   ' everywhere else for ghost-free minimize/maximize/restore.
                                                   UiBuffering.SetComposited(Me, False)
                                                   LoadPreviewTab()
                                               Else
                                                   UiBuffering.SetComposited(Me, True)
                                               End If
                                           End Sub

            Me.Controls.Add(tabDetail)
            Me.Controls.Add(pnlPunchlistBanner)
            Me.Controls.Add(pnlWorkflowRibbon)
            Me.Controls.Add(pnlHeader)

            ' Buffer every container so maximize/restore repaints atomically (same treatment as
            ' the main window).
            UiBuffering.EnableDeep(Me)

            RefreshGrids()

            ' RefreshGrids balanced the grids before this form was laid out, so first open shows
            ' widths measured against pre-layout bounds; re-balance once the client size is real.
            ' dgvSteps is included: it is filled in PopulateStepsGrid during the pre-layout pass
            ' and needs the same post-layout measurement (first-click render bug class).
            AddHandler Me.Shown, Sub()
                                     DataGridStyler.FormatDirectiveColumns(dgvDirectives)
                                     DataGridStyler.FormatRoutingColumns(dgvRouting)
                                     DataGridStyler.FormatMovementColumns(dgvMovements)
                                     dgvSteps.AutoResizeRows(DataGridViewAutoSizeRowsMode.AllCells)
                                 End Sub
        End Sub

        Private Function LoadDocData() As Boolean
            Dim rows As DataRow()
            ' The replay writer mutates these tables on the sync thread; read under the
            ' store lock like every other cross-thread select.
            SyncLock EmbeddedDB.SyncRoot
                rows = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & DocID)
            End SyncLock
            If rows.Length = 0 Then
                MessageBox.Show("Document record not found.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                Me.Close()
                Return False
            End If
            DocRow = rows(0)
            Return True
        End Function

        Private Sub RefreshGrids()
            If Not LoadDocData() Then Return

            lblCode.Text = String.Format("DOC CODE: {0}   |   TYPE: {1}   |   FLOW: {2}", DocRow("DocCode"), DocRow("DocType").ToString().ToUpperInvariant(), DocRow("FlowDirection"))
            lblTitle.Text = DocRow("Title").ToString()
            Dim curStatus = DocRow("CurrentStatus").ToString()
            If lblHeaderPill IsNot Nothing Then
                lblHeaderPill.Text = DocumentStatus.DisplayName(curStatus)
                ApplyHeaderPillColors(curStatus)
                If lblRestrictedPill IsNot Nothing Then lblRestrictedPill.Visible = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            End If
            Dim badgeSection = DocRow("AssignedSection").ToString().Trim()
            If String.IsNullOrEmpty(badgeSection) Then badgeSection = DocumentService.GetDefaultSectionForCategory(DocRow("DocType").ToString())
            lblStatusBadge.Text = String.Format("Section: {0}   •   Staff: {1}", badgeSection, DocRow("AssignedStaff"))

            Dim punchlist = DocRow("RevisionPunchlist").ToString().Trim()
            If curStatus = "FOR_REVISION" AndAlso Not String.IsNullOrEmpty(punchlist) Then
                lblPunchlistContent.Text = punchlist
                ' Size the banner to the wrapped text so a long punchlist is not clipped by
                ' the original fixed 70px height; 44 covers the title row, padding, border.
                pnlPunchlistBanner.Height = Math.Max(70,
                    TextRenderer.MeasureText(punchlist, CivicCalmTheme.FontBody,
                        New Size(Math.Max(400, Me.ClientSize.Width - 72), 0),
                        TextFormatFlags.WordBreak).Height + 44)
                pnlPunchlistBanner.Visible = True
            Else
                pnlPunchlistBanner.Visible = False
            End If

            UpdateActionButtons()
            SetupOverviewTab()
            RefreshPreviewHeaderState()

            ' Preview navigation is deferred until the operator actually opens the preview tab;
            ' a refresh after an action only re-renders it when that tab is already on screen.
            If tabDetail.SelectedTab Is tabPreview Then LoadPreviewTab()

            BindChildGrid(dgvDirectives, lblDirectivesWatermark, "Directives", "DirectiveID", "DocumentID",
                          AddressOf DataGridStyler.FormatDirectiveColumns, "No SG directives have been issued for this document.")
            UpdateAcknowledgeButtonState()
            BindChildGrid(dgvRouting, lblRoutingWatermark, "RoutingLogs", "RoutingID", "DocumentID",
                          AddressOf DataGridStyler.FormatRoutingColumns, "No transmittal logs yet. Route the document to begin its custody trail.")
            BindChildGrid(dgvMovements, lblMovementsWatermark, "Movements", "MovementID", "DocumentID",
                          AddressOf DataGridStyler.FormatMovementColumns, "The storage landmark has not moved since registration.")

            ' Calculate Step-by-Step Pipeline
            Dim currentDoc = GetCurrentDocumentObject()
            Dim currentLogs = GetCurrentRoutingLogsList()
            Dim steps = RoutingStepService.GetStepsForDocument(currentDoc, currentLogs)

            Dim curStation = RoutingStepService.GetCurrentStation(steps)
            Dim nxtStation = RoutingStepService.GetNextStation(steps)
            Dim pct = RoutingStepService.GetProgressPercentage(steps)

            If pct = 100 Then
                lblStationBadge.Text = "CURRENT STATION: Completed / Filed"
            ElseIf curStatus = "REJECTED" OrElse curStatus = "CANCELLED" Then
                lblStationBadge.Text = "WORKFLOW CLOSED: " & DocumentStatus.DisplayName(curStatus)
            ElseIf curStation IsNot Nothing Then
                lblStationBadge.Text = String.Format("CURRENT STATION: {0} ({1})", curStation.ResponsibleOffice, curStation.StageName)
            Else
                lblStationBadge.Text = "CURRENT STATION: Completed"
            End If

            lblNextStationBadge.Text = WorkflowActionHint(currentDoc, curStatus)

            lblProgressBadge.Text = String.Format("{0}% Complete", pct)
            PopulateStepsGrid(steps)
        End Sub

        ''' <summary>
        ''' Binds one child grid (directives, routing logs, movements) to this document's
        ''' rows, formats it, and swaps in the watermark when the grid is empty.
        ''' </summary>
        Private Sub BindChildGrid(dgv As DataGridView, watermark As Label, tableName As String, sortColumn As String, idColumn As String, formatter As Action(Of DataGridView), emptyMessage As String)
            Dim dv As New DataView(EmbeddedDB.DataSet.Tables(tableName))
            ' Chronological-sort guarantee shared by all three child grids: mirror merges and
            ' offline replay can land rows out of sequence, and the stamp is written as
            ' "yyyy-MM-dd HH:mm:ss", so a string sort is a chronological sort.
            dv.RowFilter = idColumn & " = " & DocID
            dv.Sort = "Timestamp ASC, " & sortColumn & " ASC"
            dgv.SuspendLayout()
            Try
                dgv.DataSource = dv
                formatter(dgv)
            Finally
                dgv.ResumeLayout()
            End Try
            ShowGridState(dgv, watermark, emptyMessage)
        End Sub

        ' The embedded browser pays its navigation cost only when the operator actually opens
        ' the preview tab; re-entry with the same URL keeps the page that is already rendered.
        ' WebView2 (Edge) replaces the retired IE-based WebBrowser control, whose engine
        ' cannot run Google Drive's preview.
        Private Async Sub LoadPreviewTab()
            ' Deny-by-default: a dropped session or a NULL flag must not expose the preview.
            Dim canSoftCopyUser As Boolean = False
            If MainFrm.CurrentUser IsNot Nothing AndAlso MainFrm.CurrentUser.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanSoftCopy")) Then
                canSoftCopyUser = Convert.ToBoolean(MainFrm.CurrentUser("CanSoftCopy"))
            End If

            If Not canSoftCopyUser Then
                lblPreviewPlaceholder.Text = "Access Denied: Account policy does not permit soft-copy document preview."
                lblPreviewPlaceholder.Visible = True
                wvPreview.Visible = False
                Return
            End If

            Dim url = DocRow("GDriveURL").ToString().Trim()
            ' The preview is a soft-copy surface like Launch, so it validates against the
            ' same allowlist: a mirrored row or an "All Files" attachment must not render
            ' here what Launch would refuse.
            Dim validationError As String = ""
            If String.IsNullOrEmpty(url) OrElse Not EmbeddedDB.ValidateGDriveURL(url, validationError) Then
                wvPreview.Visible = False
                lblPreviewPlaceholder.Visible = True
                lblPreviewPlaceholder.Text = If(String.IsNullOrEmpty(url),
                    "No soft-copy attachment is linked to this document.",
                    "Soft-copy preview refused: " & validationError)
                previewNavigatedUrl = Nothing
                Return
            End If

            Dim navUrl = url
            If navUrl.Contains("drive.google.com/file/d/") Then
                If navUrl.EndsWith("/view", StringComparison.OrdinalIgnoreCase) Then
                    navUrl = navUrl.Substring(0, navUrl.Length - 5) & "/preview"
                ElseIf navUrl.Contains("/view?") Then
                    navUrl = navUrl.Replace("/view?", "/preview?")
                End If
            End If

            If String.Equals(previewNavigatedUrl, navUrl, StringComparison.OrdinalIgnoreCase) Then
                lblPreviewPlaceholder.Visible = False
                wvPreview.Visible = True
                Return
            End If

            lblPreviewPlaceholder.Visible = False
            wvPreview.Visible = True
            Try
                If wvEnvironment Is Nothing Then
                    ' The profile cache lives in AppData because a Program Files install
                    ' folder is read-only and WebView2 refuses the executable directory.
                    Dim profileDir = System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "BTA_OSG_DocumentTracking", "WebView2")
                    wvEnvironment = Await Microsoft.Web.WebView2.Core.CoreWebView2Environment.CreateAsync(Nothing, profileDir)
                End If
                Await wvPreview.EnsureCoreWebView2Async(wvEnvironment)
                wvPreview.CoreWebView2.Navigate(New Uri(navUrl).AbsoluteUri)
                previewNavigatedUrl = navUrl
            Catch ex As Exception
                ' Missing Evergreen Runtime (possible on Server 2022) or a failed browser
                ' process must not look like a frozen tab: name the cause and the escape hatch.
                wvPreview.Visible = False
                lblPreviewPlaceholder.Text = "Embedded preview is unavailable: " & ex.Message & " Install the Microsoft WebView2 Runtime, or use Open in External Browser."
                lblPreviewPlaceholder.Visible = True
                previewNavigatedUrl = Nothing
            End Try
        End Sub
    End Class
End Namespace
