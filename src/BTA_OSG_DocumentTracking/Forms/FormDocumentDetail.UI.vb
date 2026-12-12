Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormDocumentDetail
        Private Sub SetupHeaderPanel()
            pnlHeader = New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20, 12, 20, 10)
            }

            Dim pnlBorderBottom As New Panel With {
                .Dock = DockStyle.Bottom,
                .Height = 1,
                .BackColor = CivicCalmTheme.ColorBorder
            }
            pnlHeader.Controls.Add(pnlBorderBottom)

            Dim tblHeader As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tblHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblHeader.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblHeader.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            Dim pnlTitles As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 0, 0, 8)
            }

            lblCode = New Label With {
                .Text = String.Format("DOC CODE: {0}   |   TYPE: {1}   |   FLOW: {2}", DocRow("DocCode"), DocRow("DocType").ToString().ToUpperInvariant(), DocRow("FlowDirection")),
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 4)
            }

            lblTitle = New Label With {
                .Text = DocRow("Title").ToString(),
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .MaximumSize = New Size(Math.Max(400, Me.ClientSize.Width - 60), 0),
                .Margin = New Padding(0, 0, 0, 6)
            }
            AddHandler Me.Resize, Sub()
                                      If lblTitle IsNot Nothing AndAlso Not Me.IsDisposed Then
                                          lblTitle.MaximumSize = New Size(Math.Max(400, Me.ClientSize.Width - 60), 0)
                                      End If
                                  End Sub

            Dim flwMeta As New FlowLayoutPanel With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }

            lblHeaderPill = New Label With {
                .Text = DocumentStatus.DisplayName(DocRow("CurrentStatus").ToString()),
                .Font = CivicCalmTheme.FontFieldLabel,
                .AutoSize = True,
                .Padding = New Padding(10, 3, 10, 3),
                .Margin = New Padding(0, 0, 10, 0),
                .TextAlign = ContentAlignment.MiddleCenter
            }
            ApplyHeaderPillColors(DocRow("CurrentStatus").ToString())

            Dim isDocRestricted As Boolean = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            lblRestrictedPill = New Label With {
                .Text = "RESTRICTED / PROHIBITED",
                .Font = CivicCalmTheme.FontFieldLabel,
                .BackColor = CivicCalmTheme.ColorDanger,
                .ForeColor = CivicCalmTheme.ColorBadgeText,
                .AutoSize = True,
                .Padding = New Padding(10, 3, 10, 3),
                .Margin = New Padding(0, 0, 10, 0),
                .TextAlign = ContentAlignment.MiddleCenter,
                .Visible = isDocRestricted
            }

            lblStatusBadge = New Label With {
                .Text = String.Format("Section: {0}   •   Staff: {1}", DocRow("AssignedSection"), DocRow("AssignedStaff")),
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 3, 0, 0)
            }
            flwMeta.Controls.AddRange(New Control() {lblHeaderPill, lblRestrictedPill, lblStatusBadge})
            pnlTitles.Controls.AddRange(New Control() {lblCode, lblTitle, flwMeta})

            Dim pnlActions = CreateActionsPanel()

            tblHeader.Controls.Add(pnlTitles, 0, 0)
            tblHeader.Controls.Add(pnlActions, 0, 1)
            pnlHeader.Controls.Add(tblHeader)
        End Sub

        Private Sub ApplyHeaderPillColors(statusCode As String)
            If lblHeaderPill Is Nothing Then Return
            Dim bg As Color = Nothing
            Dim fg As Color = Nothing
            If DataGridStyler.BoldStatusColors(statusCode, bg, fg) Then
                lblHeaderPill.BackColor = bg
                lblHeaderPill.ForeColor = fg
            Else
                lblHeaderPill.BackColor = CivicCalmTheme.ColorBadgePendingBg
                lblHeaderPill.ForeColor = CivicCalmTheme.ColorBadgeText
            End If
        End Sub

        Private Function CreateActionsPanel() As FlowLayoutPanel
            Dim pnlActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }

            btnRequestRevision = CivicCalmTheme.CreateIconButton("Re&vise", "arrow-clockwise", 14, backColor:=CivicCalmTheme.ColorBadgeRevisionBg, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnRequestRevision.Click, AddressOf OnRequestRevision

            btnApprove = CivicCalmTheme.CreateIconButton("&Approve", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnApprove.Click, AddressOf OnApprove

            btnReject = CivicCalmTheme.CreateIconButton("Re&ject", "x", 14, backColor:=CivicCalmTheme.ColorBadgeRevisionBg, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnReject.Click, AddressOf OnReject

            btnResubmit = CivicCalmTheme.CreateIconButton("Re&submit", "arrow-clockwise", 14, backColor:=CivicCalmTheme.ColorInfo, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnResubmit.Click, AddressOf OnResubmit

            btnStartProcessing = CivicCalmTheme.CreateIconButton("&Start Dispatch", "arrows-split", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=34, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnStartProcessing.Click, AddressOf OnStartProcessing

            btnRelease = CivicCalmTheme.CreateIconButton("Con&firm Dispatch", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=34, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnRelease.Click, AddressOf OnRelease

            btnArchive = CivicCalmTheme.CreateIconButton("Ma&rk Filed", "archive", 14, backColor:=CivicCalmTheme.ColorBadgeApprovedBg, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnArchive.Click, AddressOf OnArchive

            btnReopen = CivicCalmTheme.CreateIconButton("Reope&n", "arrow-clockwise", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnReopen.Click, AddressOf OnReopenReview

            btnRoute = CivicCalmTheme.CreateIconButton("&Route", "arrows-split", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnRoute.Click, AddressOf OnRouteDocument

            btnVerify = CivicCalmTheme.CreateIconButton("Valida&te && Verify", "shield-check", 14, backColor:=CivicCalmTheme.ColorBadgeApprovedBg, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            btnVerify.Name = "btnVerify"
            AddHandler btnVerify.Click, AddressOf OnVerifyDocument
            btnEditDetails = CivicCalmTheme.CreateIconButton("&Edit Details", "file-text", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnEditDetails.Click, AddressOf OnEditDetails

            btnMove = CivicCalmTheme.CreateIconButton("&Move Storage", "archive", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnMove.Click, AddressOf OnMoveStorage

            btnAttachLink = CivicCalmTheme.CreateIconButton("Attach Lin&k", "file-text", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnAttachLink.Click, AddressOf OnAttachLink

            btnLaunchPdf = CivicCalmTheme.CreateIconButton("&Open Link", "folder-open", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnLaunchPdf.Click, AddressOf OnLaunchPDF

            btnRoutingSlip = CivicCalmTheme.CreateIconButton("&Print Slip", "printer", 14, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnRoutingSlip.Click, AddressOf OnPrintRoutingSlip

            btnVoid = CivicCalmTheme.CreateIconButton("Voi&d", "x", 14, backColor:=CivicCalmTheme.ColorBadgeRevisionBg, minHeight:=30, margin:=New Padding(0, 2, 4, 2))
            AddHandler btnVoid.Click, AddressOf OnVoidDocument

            btnClose = CivicCalmTheme.CreateIconButton("&Close", "x", 14, minHeight:=30, margin:=New Padding(0, 2, 0, 2))
            AddHandler btnClose.Click, Sub() Me.Close()

            Me.CancelButton = btnClose

            Dim barButtons = New Button() {btnRequestRevision, btnApprove, btnReject, btnResubmit, btnStartProcessing, btnRelease, btnArchive, btnReopen, btnVerify, btnRoute, btnEditDetails, btnMove, btnAttachLink, btnLaunchPdf, btnRoutingSlip, btnVoid, btnClose}
            For index = 0 To barButtons.Length - 1
                Dim b = barButtons(index)
                b.Padding = New Padding(6, 0, 8, 0)
                b.MinimumSize = New Size(b.MinimumSize.Width, 34)
                b.TabIndex = index
            Next
            Dim tipAttach As New ToolTip()
            tipAttach.SetToolTip(btnAttachLink, "Attach or update soft-copy PDF/Drive link (available once document status is Released).")
            AddHandler Me.FormClosed, Sub() tipAttach.Dispose()
            pnlActions.Controls.AddRange(barButtons)
            Return pnlActions
        End Function

        Private Sub SetupPunchlistBanner()
            pnlPunchlistBanner = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 70,
                .BackColor = CivicCalmTheme.ColorStatusRevisionBg,
                .Padding = New Padding(16, 8, 16, 8),
                .Visible = False
            }

            Dim pnlPunchBorder As New Panel With {
                .Dock = DockStyle.Bottom,
                .Height = 1,
                .BackColor = CivicCalmTheme.ColorPunchlistBorder
            }
            pnlPunchlistBanner.Controls.Add(pnlPunchBorder)

            Dim lblPunchTitle As New Label With {
                .Text = "ACTION REQUIRED: SECRETARY-GENERAL REVISION PUNCHLIST",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorStatusRevisionFg,
                .Dock = DockStyle.Top,
                .Height = 20
            }

            lblPunchlistContent = New Label With {
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorPunchlistContentFg,
                .Dock = DockStyle.Fill,
                .AutoEllipsis = False
            }
            pnlPunchlistBanner.Controls.AddRange(New Control() {lblPunchlistContent, lblPunchTitle})
        End Sub

        Private Sub SetupTabControl()
            tabDetail = New TabControl With {
                .Dock = DockStyle.Fill,
                .Font = CivicCalmTheme.FontFieldLabel,
                .Padding = New Point(12, 6)
            }

            tabOverview = New TabPage(" Document Overview & Specifications ")
            tabDirectives = New TabPage(" SG Directives Timeline ")
            tabRouting = New TabPage(" Step-by-Step Route & Transmittal Logs ")
            tabMovements = New TabPage(" Storage & Custody Movement History ")
            tabPreview = New TabPage(" Digital Soft-Copy Preview ")

            tabOverview.BackColor = CivicCalmTheme.ColorSurface
            tabDirectives.BackColor = CivicCalmTheme.ColorSurface
            tabRouting.BackColor = CivicCalmTheme.ColorSurface
            tabMovements.BackColor = CivicCalmTheme.ColorSurface
            tabPreview.BackColor = CivicCalmTheme.ColorSurface

            SetupOverviewTab()
            SetupPreviewTab()

            dgvDirectives = CreateDetailGrid()
            dgvMovements = CreateDetailGrid()

            ' The acknowledge strip sits under the directives grid: the assignee confirms
            ' they have seen the directive and the confirmation lands in the audit trail.
            flwDirActions = New FlowLayoutPanel With {
                .Dock = DockStyle.Bottom,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12, 6, 12, 6)
            }
            btnIssueDirective = CivicCalmTheme.CreateIconButton("+ &Issue Directive", "sparkle", 15, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=32, margin:=New Padding(0, 0, 8, 0))
            btnIssueDirective.Name = "btnIssueDirective"
            btnIssueDirective.Visible = False
            AddHandler btnIssueDirective.Click, AddressOf OnIssueDirective
            btnAckDirective = CivicCalmTheme.CreateIconButton("Ackno&wledge Directive", "check", 16, minHeight:=32)
            btnAckDirective.Visible = False
            AddHandler btnAckDirective.Click, AddressOf OnAcknowledgeDirective
            AddHandler dgvDirectives.SelectionChanged, Sub() UpdateAcknowledgeButtonState()
            flwDirActions.Controls.Add(btnIssueDirective)
            flwDirActions.Controls.Add(btnAckDirective)

            tabDirectives.Controls.Add(dgvDirectives)
            tabDirectives.Controls.Add(flwDirActions)
            lblDirectivesWatermark = CreateWatermarkLabel()
            tabDirectives.Controls.Add(lblDirectivesWatermark)
            SetupRoutingTab()
            tabMovements.Controls.Add(dgvMovements)
            lblMovementsWatermark = CreateWatermarkLabel()
            tabMovements.Controls.Add(lblMovementsWatermark)

            tabDetail.TabPages.AddRange(New TabPage() {tabOverview, tabDirectives, tabRouting, tabMovements, tabPreview})
        End Sub

        Private Sub SetupWorkflowRibbon()
            pnlWorkflowRibbon = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 44,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(20, 6, 20, 6)
            }

            Dim pnlBorderBottom As New Panel With {
                .Dock = DockStyle.Bottom,
                .Height = 1,
                .BackColor = CivicCalmTheme.ColorBorder
            }
            pnlWorkflowRibbon.Controls.Add(pnlBorderBottom)

            Dim tblRibbon As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 3,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            tblRibbon.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 45.0F))
            tblRibbon.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40.0F))
            tblRibbon.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 15.0F))

            lblStationBadge = New Label With {
                .Text = "CURRENT STATION: Loading",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .UseMnemonic = False
            }

            lblNextStationBadge = New Label With {
                .Text = "Next Step: Loading",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .UseMnemonic = False
            }

            lblProgressBadge = New Label With {
                .Text = "0% Complete",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleRight,
                .UseMnemonic = False
            }

            tblRibbon.Controls.Add(lblStationBadge, 0, 0)
            tblRibbon.Controls.Add(lblNextStationBadge, 1, 0)
            tblRibbon.Controls.Add(lblProgressBadge, 2, 0)
            pnlWorkflowRibbon.Controls.Add(tblRibbon)
        End Sub

        Private Sub SetupRoutingTab()
            tabRouting.Controls.Clear()

            Dim splitRouting As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 4,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            splitRouting.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            splitRouting.RowStyles.Add(New RowStyle(SizeType.Absolute, 28.0F))
            splitRouting.RowStyles.Add(New RowStyle(SizeType.Percent, 55.0F))
            splitRouting.RowStyles.Add(New RowStyle(SizeType.Absolute, 32.0F))
            splitRouting.RowStyles.Add(New RowStyle(SizeType.Percent, 45.0F))

            Dim lblStepsHdr As New Label With {
                .Text = "Official Step-by-Step Custody & Routing Roadmap",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .UseMnemonic = False
            }

            dgvSteps = CreateDetailGrid()

            Dim lblLogsHdr As New Label With {
                .Text = "Chronological Inter-Office Transit Logs",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.BottomLeft,
                .UseMnemonic = False
            }

            dgvRouting = CreateDetailGrid()

            splitRouting.Controls.Add(lblStepsHdr, 0, 0)
            splitRouting.Controls.Add(dgvSteps, 0, 1)
            lblStepsWatermark = CreateWatermarkLabel()
            splitRouting.Controls.Add(lblStepsWatermark, 0, 1)
            splitRouting.Controls.Add(lblLogsHdr, 0, 2)
            splitRouting.Controls.Add(dgvRouting, 0, 3)
            lblRoutingWatermark = CreateWatermarkLabel()
            splitRouting.Controls.Add(lblRoutingWatermark, 0, 3)

            tabRouting.Controls.Add(splitRouting)
        End Sub

        Private Sub SetupOverviewTab()
            tabOverview.SuspendLayout()
            tabOverview.Controls.Clear()

            Dim pnlScroll As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoScroll = True,
                .Padding = New Padding(20),
                .BackColor = CivicCalmTheme.ColorSurface
            }
            pnlScroll.SuspendLayout()

            Dim overviewWidth = Math.Max(420, Math.Max(tabOverview.ClientSize.Width, Me.ClientSize.Width - 60) - pnlScroll.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth - 8)
            pnlOverviewTable = New TableLayoutPanel With {
                .Dock = DockStyle.None,
                .Location = New Point(0, 0),
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .MinimumSize = New Size(overviewWidth, 0),
                .MaximumSize = New Size(overviewWidth, 0),
                .ColumnCount = 2,
                .CellBorderStyle = TableLayoutPanelCellBorderStyle.Single,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(10)
            }
            AddHandler pnlScroll.SizeChanged, Sub()
                                                  If pnlOverviewTable Is Nothing OrElse pnlOverviewTable.IsDisposed Then Return
                                                  Dim targetWidth = Math.Max(420, pnlScroll.Width - pnlScroll.Padding.Horizontal - SystemInformation.VerticalScrollBarWidth - 8)
                                                  If Math.Abs(pnlOverviewTable.MaximumSize.Width - targetWidth) > 2 Then
                                                      pnlOverviewTable.MinimumSize = New Size(targetWidth, 0)
                                                      pnlOverviewTable.MaximumSize = New Size(targetWidth, 0)
                                                  End If
                                              End Sub

            pnlOverviewTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 28.0F))
            pnlOverviewTable.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 72.0F))
            pnlOverviewTable.SuspendLayout()

            AddOverviewRow("Document System ID:", "#" & DocRow("DocumentID").ToString())
            AddOverviewRow("Document Code:", DocRow("DocCode").ToString())
            If DocRow.Table.Columns.Contains("ExternalControlNumber") AndAlso Not String.IsNullOrWhiteSpace(DocRow("ExternalControlNumber").ToString()) Then
                AddOverviewRow("External Control Number:", DocRow("ExternalControlNumber").ToString())
            End If
            AddOverviewRow("Classification Category:", DocRow("DocType").ToString())
            If DocRow.Table.Columns.Contains("Subcategory") AndAlso Not String.IsNullOrWhiteSpace(DocRow("Subcategory").ToString()) Then
                AddOverviewRow("Subcategory:", DocRow("Subcategory").ToString())
            End If
            AddOverviewRow("Flow Direction:", DocRow("FlowDirection").ToString())
            Dim assignedSecText = DocRow("AssignedSection").ToString().Trim()
            If String.IsNullOrEmpty(assignedSecText) Then assignedSecText = DocumentService.GetDefaultSectionForCategory(DocRow("DocType").ToString())
            AddOverviewRow("Assigned Section Desk:", assignedSecText)
            AddOverviewRow("Official Document Title:", DocRow("Title").ToString())
            AddOverviewRow("Originating Office:", DocRow("OriginatingOffice").ToString())
            AddOverviewRow("Destination Office:", DocRow("DestinationOffice").ToString())
            AddOverviewRow("Date Received / Registered:", FormatStoredDate(DocRow("DateReceived").ToString()))
            Dim rawDue = DocRow("TargetDeadlineUTC").ToString()
            Dim dueBg As Color = Nothing
            Dim dueFg As Color = Nothing
            If DataGridStyler.DeadlineTint(rawDue, DocRow("CurrentStatus").ToString(), dueBg, dueFg) Then
                Dim dueBadgeBg = If(dueFg = CivicCalmTheme.ColorDanger, CivicCalmTheme.ColorBadgeRevisionBg, CivicCalmTheme.ColorBadgeReceivedBg)
                AddOverviewRow("Target Deadline:", FormatStoredDate(rawDue), badgeBg:=dueBadgeBg, badgeFg:=CivicCalmTheme.ColorBadgeText)
            Else
                AddOverviewRow("Target Deadline:", FormatStoredDate(rawDue))
            End If
            Dim stBg As Color = Nothing
            Dim stFg As Color = Nothing
            Dim stCode = DocRow("CurrentStatus").ToString()
            If DataGridStyler.BoldStatusColors(stCode, stBg, stFg) Then
                AddOverviewRow("Current Processing Status:", DocumentStatus.DisplayName(stCode), badgeBg:=stBg, badgeFg:=stFg)
            Else
                AddOverviewRow("Current Processing Status:", DocumentStatus.DisplayName(stCode))
            End If
            AddOverviewRow("Assigned OPSEC Staff Member:", DocRow("AssignedStaff").ToString())
            Dim verifiedBy = If(DocRow.Table.Columns.Contains("VerifiedByName") AndAlso Not IsDBNull(DocRow("VerifiedByName")), DocRow("VerifiedByName").ToString().Trim(), "")
            Dim verifiedAt = If(DocRow.Table.Columns.Contains("VerifiedAtUTC") AndAlso Not IsDBNull(DocRow("VerifiedAtUTC")), DocRow("VerifiedAtUTC").ToString().Trim(), "")
            Dim verifyNotes = If(DocRow.Table.Columns.Contains("VerificationNotes") AndAlso Not IsDBNull(DocRow("VerificationNotes")), DocRow("VerificationNotes").ToString().Trim(), "")
            If Not String.IsNullOrEmpty(verifiedBy) OrElse Not String.IsNullOrEmpty(verifiedAt) Then
                Dim verifySummary = "Verified by " & If(verifiedBy.Length > 0, verifiedBy, "OPSEC Staff")
                If verifiedAt.Length > 0 Then verifySummary &= " (" & FormatStoredDate(verifiedAt) & ")"
                If verifyNotes.Length > 0 Then verifySummary &= " : " & verifyNotes
                AddOverviewRow("Staff Validation & Verification:", verifySummary, badgeBg:=CivicCalmTheme.ColorBadgeApprovedBg, badgeFg:=CivicCalmTheme.ColorBadgeText)
            Else
                AddOverviewRow("Staff Validation & Verification:", "Pending staff validation and verification", badgeBg:=CivicCalmTheme.ColorBadgePendingBg, badgeFg:=CivicCalmTheme.ColorBadgeText)
            End If
            Dim isRestricted = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            Dim restrictReason = If(DocRow.Table.Columns.Contains("RestrictionReason") AndAlso Not IsDBNull(DocRow("RestrictionReason")), DocRow("RestrictionReason").ToString().Trim(), "")
            If isRestricted Then
                AddOverviewRow("Release Restriction:", "RESTRICTED / PROHIBITED" & If(restrictReason.Length > 0, " : " & restrictReason, ""), badgeBg:=CivicCalmTheme.ColorBadgeRevisionBg, badgeFg:=CivicCalmTheme.ColorBadgeText)
            Else
                AddOverviewRow("Release Restriction:", "Standard (eligible for release after approval)")
            End If
            AddOverviewRow("Last Action Taken:", DocRow("LastActionTaken").ToString())
            AddOverviewRow("Revision Punchlist Notes:", DocRow("RevisionPunchlist").ToString())
            AddOverviewRow("Cabinet Landmark ID:", DocRow("CabinetID").ToString())
            AddOverviewRow("Shelf Landmark No:", DocRow("ShelfNo").ToString())
            AddOverviewRow("Box Landmark Code:", DocRow("BoxCode").ToString())
            Dim storageParts As New List(Of String)()
            If Not String.IsNullOrWhiteSpace(DocRow("CabinetID").ToString()) Then storageParts.Add("Cabinet " & DocRow("CabinetID").ToString())
            If Not String.IsNullOrWhiteSpace(DocRow("ShelfNo").ToString()) Then storageParts.Add("Shelf " & DocRow("ShelfNo").ToString())
            If Not String.IsNullOrWhiteSpace(DocRow("BoxCode").ToString()) Then storageParts.Add("Box " & DocRow("BoxCode").ToString())
            AddOverviewRow("Full Storage String:", String.Join(" / ", storageParts))
            AddOverviewRow("Soft Copy Reference URL:", WrapSoftCopyLink(DocRow("GDriveURL").ToString()))
            pnlOverviewTable.ResumeLayout(False)

            pnlScroll.Controls.Add(pnlOverviewTable)
            tabOverview.Controls.Add(pnlScroll)
            pnlScroll.ResumeLayout(False)
            tabOverview.ResumeLayout(True)

            ' This tab is rebuilt from scratch on every refresh, after the constructor's
            ' EnableDeep pass, so the recreated panels would be the only unbuffered ones in
            ' the window: maximize/restore tears, ghosts, and leaves border debris here and
            ' nowhere else. Re-buffer the fresh subtree every rebuild.
            UiBuffering.EnableDeep(pnlScroll)
        End Sub

        Private Sub SetupPreviewTab()
            tabPreview.Controls.Clear()

            Dim pnlPreviewContainer As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(12)
            }

            Dim pnlTopBar As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .Padding = New Padding(8, 6, 8, 6)
            }

            ' Deny-by-default so the external-browser escape hatch obeys the same gate as
            ' the preview tab and refuses invalid or non-HTTPS/PDF URLs up front.
            Dim canSoftCopyUser As Boolean = HasSoftCopyPermission()
            Dim rawSoftCopyUrl As String = If(IsDBNull(DocRow("GDriveURL")), "", DocRow("GDriveURL").ToString().Trim())
            Dim urlCheckError As String = ""
            Dim hasValidSoftCopyUrl As Boolean = Not String.IsNullOrEmpty(rawSoftCopyUrl) AndAlso EmbeddedDB.ValidateGDriveURL(rawSoftCopyUrl, urlCheckError)

            btnPreviewOpenExt = CivicCalmTheme.CreateIconButton("Open in E&xternal Browser", "folder-open", 14, minHeight:=30)
            btnPreviewOpenExt.Margin = New Padding(0)
            btnPreviewOpenExt.Enabled = canSoftCopyUser AndAlso hasValidSoftCopyUrl
            AddHandler btnPreviewOpenExt.Click, AddressOf OnLaunchPDF

            lblPreviewUrlInfo = New Label With {
                .Text = "Source: " & WrapSoftCopyLink(rawSoftCopyUrl),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(12, 7, 0, 0)
            }
            pnlTopBar.Controls.AddRange(New Control() {btnPreviewOpenExt, lblPreviewUrlInfo})

            wvPreview = New Microsoft.Web.WebView2.WinForms.WebView2 With {
                .Dock = DockStyle.Fill,
                .DefaultBackgroundColor = CivicCalmTheme.ColorSurface
            }

            lblPreviewPlaceholder = New Label With {
                .Text = "No digital soft copy attached or URL unavailable for this document.",
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .TextAlign = ContentAlignment.MiddleCenter,
                .Dock = DockStyle.Fill,
                .Visible = False
            }

            pnlPreviewContainer.Controls.Add(wvPreview)
            pnlPreviewContainer.Controls.Add(lblPreviewPlaceholder)
            pnlPreviewContainer.Controls.Add(pnlTopBar)

            tabPreview.Controls.Add(pnlPreviewContainer)
        End Sub

        Private Sub AddOverviewRow(label As String, value As String, Optional badgeBg As Color = Nothing, Optional badgeFg As Color = Nothing)
            Dim rowIndex = pnlOverviewTable.RowCount
            Dim rowSurface = If(rowIndex Mod 2 = 0, CivicCalmTheme.ColorSurface, CivicCalmTheme.ColorCanvas)

            Dim lblField As New Label With {
                .Text = label,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .BackColor = rowSurface,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .Padding = New Padding(8),
                .AutoSize = True
            }

            Dim hasBadge = (badgeBg <> Color.Empty AndAlso badgeFg <> Color.Empty)
            Dim lblVal As New Label With {
                .Text = If(String.IsNullOrWhiteSpace(value), "(None Specified)", value),
                .Font = If(hasBadge, CivicCalmTheme.FontFieldLabel, CivicCalmTheme.FontBody),
                .ForeColor = If(hasBadge, badgeFg, CivicCalmTheme.ColorInk),
                .BackColor = If(hasBadge, badgeBg, rowSurface),
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft,
                .Padding = New Padding(8),
                .AutoSize = True
            }

            pnlOverviewTable.RowCount += 1
            pnlOverviewTable.Controls.Add(lblField, 0, rowIndex)
            pnlOverviewTable.Controls.Add(lblVal, 1, rowIndex)
        End Sub

        ' Dates are stored as free-form strings from the registration picker; render them in
        ' the system's tabular stamp format when they parse, verbatim when they do not.
        Private Shared Function FormatStoredDate(raw As String) As String
            Dim parsed As DateTime
            If DateTime.TryParse(raw, parsed) Then Return parsed.ToString("yyyy-MM-dd HH:mm")
            Return raw
        End Function

        ' A Label cannot break an unbroken URL token, so insert soft breaks at path separators
        ' instead of letting a long link clip mid-string.
        Public Shared Function WrapSoftCopyLink(url As String) As String
            If String.IsNullOrWhiteSpace(url) Then Return ""

            Const segmentLimit As Integer = 48
            Dim sb As New System.Text.StringBuilder(url.Length + 8)
            Dim segmentLength As Integer = 0
            For Each ch As Char In url
                sb.Append(ch)
                segmentLength += 1
                If ch = "/"c OrElse ch = "?"c OrElse ch = "&"c OrElse ch = "="c OrElse segmentLength >= segmentLimit Then
                    sb.Append(Environment.NewLine)
                    segmentLength = 0
                End If
            Next
            Return sb.ToString().TrimEnd()
        End Function

        Private Function CreateDetailGrid() As DataGridView
            Dim dgv As New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgv)
            Return dgv
        End Function

        Private Function CreateWatermarkLabel() As Label
            Return New Label With {
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleCenter,
                .Visible = False,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface
            }
        End Function

        Private Sub ShowGridState(dgv As DataGridView, watermark As Label, emptyMessage As String)
            If dgv.Rows.Count = 0 Then
                DataGridStyler.SetEmptyState(dgv, watermark, emptyMessage)
            Else
                DataGridStyler.SetPopulatedState(dgv, watermark)
            End If
        End Sub

        Private Sub PopulateStepsGrid(steps As List(Of RoutingStep))
            Dim dt As New DataTable()
            dt.Columns.Add("StepNo", GetType(Integer))
            dt.Columns.Add("Stage", GetType(String))
            dt.Columns.Add("ResponsibleOffice", GetType(String))
            dt.Columns.Add("ActionRequired", GetType(String))
            dt.Columns.Add("Status", GetType(String))
            dt.Columns.Add("CompletedAt", GetType(String))
            dt.Columns.Add("Remarks", GetType(String))

            For Each s In steps
                Dim statusText = s.StepStatus
                If s.StepStatus = "CURRENT" Then
                    statusText = ">>> CURRENT STATION <<<"
                End If
                Dim completedStr = If(s.CompletedAtUTC.HasValue, s.CompletedAtUTC.Value.ToString("yyyy-MM-dd HH:mm"), "")
                dt.Rows.Add(s.StepNumber, s.StageName, s.ResponsibleOffice, s.ActionRequired, statusText, completedStr, s.Remarks)
            Next

            dgvSteps.DataSource = dt
            ShowGridState(dgvSteps, lblStepsWatermark, "Pipeline steps appear here once the document is registered.")
            DataGridStyler.FormatStepsColumns(dgvSteps)
            ' Step status pills are painted dynamically in DataGridStyler.FormatStepStatusCell via
            ' CellFormatting so unselected TabPages never drop styling before rows materialize.
            dgvSteps.ClearSelection()
            If dgvSteps.RowCount > 0 Then dgvSteps.AutoResizeRows(DataGridViewAutoSizeRowsMode.AllCells)
        End Sub
    End Class
End Namespace
