Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Private tblDashboard As TableLayoutPanel

        Private Sub SetupDashboardView()
            viewDashboard = New Panel With {.Dock = DockStyle.Fill, .BackColor = CivicCalmTheme.ColorCanvas}

            tblDashboard = New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(0)
            }
            tblDashboard.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblDashboard.RowStyles.Add(New RowStyle(SizeType.Absolute, Dpi(96.0F)))
            tblDashboard.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim pnlCards As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 12),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' The four cards are office-wide counts; clicking a card filters the grid below to that slice.
            lblStatTotalDocs = CreateStatCard(pnlCards, 0, "TOTAL OPSEC DOCUMENTS (ALL)", "0", CivicCalmTheme.ColorPrimary, Sub() FilterDashboardByStatus(""))
            lblStatForReview = CreateStatCard(pnlCards, 1, "PENDING REVIEW (ALL)", "0", CivicCalmTheme.ColorInfo, Sub() FilterDashboardByStatus("For Review"))
            lblStatForRevision = CreateStatCard(pnlCards, 2, "ACTION REQD (REVISION, ALL)", "0", CivicCalmTheme.ColorDanger, Sub() FilterDashboardByStatus("For Revision"))
            lblStatVaultStorage = CreateStatCard(pnlCards, 3, "APPROVED / RELEASED (ALL)", "0", CivicCalmTheme.ColorAccentSG, Sub() FilterDashboardByStatus(If(Not _dashHasApproved AndAlso _dashHasReleased, "Released", "Approved")))

            Dim pnlGridCard As New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16, 12, 16, 12)
            }
            ApplyCardBorder(pnlGridCard)

            lblDashGridHeader = New Label With {
                .Text = "OPSEC DOCUMENT STATUS & MONITORING DESK",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 28
            }

            Dim pnlFilterBar As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(0, 2, 0, 4)
            }

            Dim lblSecFilter As New Label With {
                .Text = "Section Desk:",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 6, 4, 0)
            }
            cmbDashSection = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Width = CInt(Dpi(180.0F)),
                .Height = 28,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk
            }
            cmbDashSection.Items.AddRange(New Object() {SectionNames.All})
            cmbDashSection.Items.AddRange(SectionNames.DeskNames)
            cmbDashSection.SelectedIndex = 0
            AddHandler cmbDashSection.SelectedIndexChanged, Sub()
                                                              If Not _suppressSgFilterReset Then
                                                                  _sgAwaitingDecisionOnly = False
                                                                  _sgOverdueOnly = False
                                                                  UpdateSgQueueSwitchChrome()
                                                              End If
                                                              RefreshActiveTabGrid()
                                                          End Sub

            Dim lblCatFilter As New Label With {
                .Text = "Data Bank:",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(16, 6, 4, 0)
            }
            cmbDashCategory = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Width = CInt(Dpi(180.0F)),
                .Height = 28,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk
            }
            cmbDashCategory.Items.AddRange(New Object() {"All Categories", "Regular Communication", "Legislative", "Finance"})
            cmbDashCategory.SelectedIndex = 0
            AddHandler cmbDashCategory.SelectedIndexChanged, Sub()
                                                               If Not _suppressSgFilterReset Then
                                                                   _sgAwaitingDecisionOnly = False
                                                                   _sgOverdueOnly = False
                                                                   UpdateSgQueueSwitchChrome()
                                                               End If
                                                               RefreshActiveTabGrid()
                                                           End Sub

            Dim lblStatusFilter As New Label With {
                .Text = "Status:",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(16, 6, 4, 0)
            }
            cmbDashStatus = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Width = CInt(Dpi(150.0F)),
                .Height = 28,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk
            }
            ' Codes come from DocumentStatus (single source of truth); the grid filter
            ' maps the chosen display name back through the same module.
            cmbDashStatus.Items.Add("All Statuses")
            For Each code In DocumentStatus.FilterableStatusCodes
                cmbDashStatus.Items.Add(DocumentStatus.DisplayName(code))
            Next
            cmbDashStatus.SelectedIndex = 0
            AddHandler cmbDashStatus.SelectedIndexChanged, Sub()
                                                             If Not _suppressSgFilterReset Then
                                                                 _sgAwaitingDecisionOnly = False
                                                                 _sgOverdueOnly = False
                                                                 UpdateSgQueueSwitchChrome()
                                                             End If
                                                             RefreshActiveTabGrid()
                                                         End Sub

            chkDashOnlyMine = New CheckBox With {
                .Text = "Assigned to &Me",
                .AutoSize = True,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(16, 7, 0, 0)
            }
            AddHandler chkDashOnlyMine.CheckedChanged, Sub()
                                                           If Not _suppressSgFilterReset Then
                                                               _sgAwaitingDecisionOnly = False
                                                               _sgOverdueOnly = False
                                                               UpdateSgQueueSwitchChrome()
                                                           End If
                                                           RefreshActiveTabGrid()
                                                       End Sub

            btnDashResetFilters = CivicCalmTheme.CreateIconButton("&Clear Filters", "arrow-clockwise", 14, minHeight:=28, margin:=New Padding(16, 1, 0, 0))
            AddHandler btnDashResetFilters.Click, Sub() ResetDashboardFilters()

            btnDashNewDoc = CivicCalmTheme.CreateIconButton("&New Document", "plus", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=28, margin:=New Padding(8, 1, 0, 0))
            AddHandler btnDashNewDoc.Click, Sub()
                                                SwitchNavView(2)
                                                txtTitle?.Focus()
                                            End Sub

            btnRouteSelected = CivicCalmTheme.CreateIconButton("Route &Selection", "arrows-split", 14, minHeight:=28, margin:=New Padding(8, 1, 0, 0))
            AddHandler btnRouteSelected.Click, Sub() RouteSelectedDocuments(dgvDashRecent)

            pnlFilterBar.Controls.AddRange(New Control() {CreateSgQueueSwitch(), lblSecFilter, cmbDashSection, lblCatFilter, cmbDashCategory, lblStatusFilter, cmbDashStatus, chkDashOnlyMine, btnDashResetFilters, btnDashNewDoc, btnRouteSelected})

            dgvDashRecent = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvDashRecent)
            AttachDocumentGridContextMenu(dgvDashRecent)
            AddHandler dgvDashRecent.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then OpenSelectedDocumentDetail(dgvDashRecent)
            AddHandler dgvDashRecent.KeyDown, Sub(s, e) HandleDocumentGridKeys(dgvDashRecent, e)

            lblDashWatermark = CreateGridWatermark(pnlGridCard)

            pnlApprovalBanner = New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorStatusApprovedBg,
                .Padding = New Padding(12, 8, 12, 8),
                .Margin = New Padding(0, 0, 0, 8),
                .Visible = False
            }
            Dim tblAlert As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorStatusApprovedBg
            }
            tblAlert.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblAlert.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            tblAlert.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            lblApprovalBannerText = New Label With {
                .Text = "",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorStatusApprovedFg,
                .AutoSize = True,
                .Anchor = AnchorStyles.Left,
                .Margin = New Padding(0, 6, 12, 0)
            }
            Dim flwAlertBtns As New FlowLayoutPanel With {
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorStatusApprovedBg,
                .Margin = New Padding(0)
            }
            btnViewApprovedAlerts = CivicCalmTheme.CreateIconButton("&View Approved", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=30, margin:=New Padding(0, 0, 6, 0))
            AddHandler btnViewApprovedAlerts.Click, Sub() OpenApprovedSectionAlerts()
            btnDismissApprovedAlerts = CivicCalmTheme.CreateIconButton("&Dismiss", "x", 14, minHeight:=30, margin:=New Padding(0))
            AddHandler btnDismissApprovedAlerts.Click, Sub() DismissSectionApprovalAlerts()
            flwAlertBtns.Controls.AddRange(New Control() {btnViewApprovedAlerts, btnDismissApprovedAlerts})
            tblAlert.Controls.Add(lblApprovalBannerText, 0, 0)
            tblAlert.Controls.Add(flwAlertBtns, 1, 0)
            pnlApprovalBanner.Controls.Add(tblAlert)

            pnlGridCard.Controls.Add(dgvDashRecent)
            pnlGridCard.Controls.Add(pnlFilterBar)
            pnlGridCard.Controls.Add(pnlApprovalBanner)
            pnlGridCard.Controls.Add(lblDashGridHeader)
            pnlGridCard.Controls.Add(CreateSgChartsRow())

            tblDashboard.Controls.Add(pnlCards, 0, 0)
            tblDashboard.Controls.Add(pnlGridCard, 0, 1)

            viewDashboard.Controls.Add(tblDashboard)
        End Sub

        Private Sub ResetDashboardFilters()
            _sgAwaitingDecisionOnly = False
            _sgOverdueOnly = False
            _suppressSgFilterReset = True
            Try
                If cmbDashSection IsNot Nothing AndAlso cmbDashSection.Enabled Then cmbDashSection.SelectedIndex = 0
                If cmbDashCategory IsNot Nothing Then cmbDashCategory.SelectedIndex = 0
                If cmbDashStatus IsNot Nothing Then cmbDashStatus.SelectedIndex = 0
                If chkDashOnlyMine IsNot Nothing Then chkDashOnlyMine.Checked = False
            Finally
                _suppressSgFilterReset = False
            End Try
            UpdateSgQueueSwitchChrome()
            RefreshActiveTabGrid()
        End Sub

        Private Sub FilterDashboardByStatus(displayStatus As String)
            If cmbDashStatus Is Nothing Then Return
            _sgAwaitingDecisionOnly = False
            _sgOverdueOnly = False
            UpdateSgQueueSwitchChrome()
            If String.IsNullOrEmpty(displayStatus) Then
                If cmbDashStatus.SelectedIndex <> 0 Then
                    cmbDashStatus.SelectedIndex = 0
                Else
                    RefreshActiveTabGrid()
                End If
                Return
            End If
            Dim idx = cmbDashStatus.Items.IndexOf(displayStatus)
            If idx >= 0 Then
                If cmbDashStatus.SelectedIndex <> idx Then
                    cmbDashStatus.SelectedIndex = idx
                Else
                    RefreshActiveTabGrid()
                End If
            End If
        End Sub

        Private Function CreateStatCard(parent As TableLayoutPanel, colIndex As Integer, title As String, initVal As String, accentBg As Color, Optional onClick As Action = Nothing) As Label
            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(If(colIndex = 0, 0, 4), 0, If(colIndex = 3, 0, 4), 0)
            }
            ApplyCardBorder(pnlCard)

            Dim pnlBar As New Panel With {
                .Dock = DockStyle.Top,
                .Height = 4,
                .BackColor = accentBg
            }
            Dim lblT As New Label With {
                .Text = title,
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 22,
                .Padding = New Padding(12, 6, 0, 0)
            }
            Dim lblV As New Label With {
                .Text = initVal,
                .UseMnemonic = False,
                .Font = New Font("Segoe UI", 16.0F, FontStyle.Bold),
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Fill,
                .Padding = New Padding(12, 0, 0, 4),
                .TextAlign = ContentAlignment.MiddleLeft
            }

            If onClick IsNot Nothing Then
                For Each c As Control In New Control() {pnlCard, pnlBar, lblT, lblV}
                    c.Cursor = Cursors.Hand
                    AddHandler c.Click, Sub() onClick()
                    tipNav?.SetToolTip(c, "Filter document list by " & title.ToLowerInvariant())
                Next
            End If

            pnlCard.Controls.Add(lblV)
            pnlCard.Controls.Add(lblT)
            pnlCard.Controls.Add(pnlBar)
            parent.Controls.Add(pnlCard, colIndex, 0)
            Return lblV
        End Function
    End Class
End Namespace
