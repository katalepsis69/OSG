Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Globalization
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        ' Analytics View Controls
        Private cmbAnalyticsTimeframe As ComboBox
        Private cmbAnalyticsSection As ComboBox
        Private btnAnalyticsRefresh As Button
        Private lblAnalyticsPeriodNotice As Label

        Private lblAnalyticsStatTotal As Label
        Private lblAnalyticsStatApproved As Label
        Private lblAnalyticsStatPending As Label
        Private lblAnalyticsStatVelocity As Label

        Private dgvMostRequested As DataGridView
        Private lblMostRequestedWatermark As Label
        Private pnlMostReqChart As Panel

        Private dgvSectionBreakdown As DataGridView
        Private lblSectionWatermark As Label
        Private pnlSectionChart As Panel

        Private pnlGadDemographics As Panel
        Private lblGadTotalSubmissions As Label
        Private lblGadFemaleCount As Label
        Private lblGadMaleCount As Label
        Private lblGadUndisclosedCount As Label
        Private pnlGadRatioBar As Panel

        Private _gadFemaleRatio As Single = 0.0F
        Private _gadMaleRatio As Single = 0.0F
        Private _gadOtherRatio As Single = 0.0F

        Private _categoryChartItems As New List(Of CategoryChartItem)()
        Private _sectionChartItems As New List(Of SectionDeskStats)()
        Private _suppressAnalyticsRefresh As Boolean = False
        Private _lastPeriodHasApproved As Boolean = False
        Private _lastPeriodHasReleased As Boolean = False

        Private Sub SetupAnalyticsView()
            viewAnalytics = New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .AutoScroll = True,
                .AutoScrollMinSize = New Size(CInt(Dpi(920.0F)), CInt(Dpi(620.0F)))
            }

            Dim tblMain As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(0),
                .MinimumSize = New Size(CInt(Dpi(920.0F)), CInt(Dpi(620.0F)))
            }
            tblMain.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblMain.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblMain.RowStyles.Add(New RowStyle(SizeType.Absolute, 96.0F))
            tblMain.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' 1. Filter & Controls Card
            Dim pnlFilterCard As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Margin = New Padding(0, 0, 0, 10),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            ApplyCardBorder(pnlFilterCard)

            Dim flwFilter As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            Dim lblTf As New Label With {
                .Text = "Reporting Period:",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 7, 4, 0)
            }
            cmbAnalyticsTimeframe = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Width = CInt(Dpi(160.0F)),
                .Height = 28,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 3, 16, 0)
            }
            cmbAnalyticsTimeframe.Items.AddRange(New Object() {"Today (Day)", "This Week (7 Days)", "This Month (30 Days)", "This Year (Year)", "All Time"})
            cmbAnalyticsTimeframe.SelectedIndex = 2 ' Default: This Month
            AddHandler cmbAnalyticsTimeframe.SelectedIndexChanged, Sub() If Not _suppressAnalyticsRefresh Then RefreshAnalyticsView()

            Dim lblSec As New Label With {
                .Text = "Section Desk:",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 7, 4, 0)
            }
            cmbAnalyticsSection = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Width = CInt(Dpi(180.0F)),
                .Height = 28,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 3, 16, 0)
            }
            cmbAnalyticsSection.Items.AddRange(New Object() {SectionNames.All})
            cmbAnalyticsSection.Items.AddRange(SectionNames.DeskNames)
            cmbAnalyticsSection.SelectedIndex = 0
            AddHandler cmbAnalyticsSection.SelectedIndexChanged, Sub() If Not _suppressAnalyticsRefresh Then RefreshAnalyticsView()

            btnAnalyticsRefresh = CivicCalmTheme.CreateIconButton("&Refresh Analytics", "arrow-clockwise", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=28, margin:=New Padding(0, 2, 8, 0))
            AddHandler btnAnalyticsRefresh.Click, Sub() RefreshAnalyticsView()

            Dim btnAnalyticsClear = CivicCalmTheme.CreateIconButton("&Clear Filters", "x", 14, minHeight:=28, margin:=New Padding(0, 2, 14, 0))
            AddHandler btnAnalyticsClear.Click, Sub() ClearActiveViewFilters()

            lblAnalyticsPeriodNotice = New Label With {
                .Text = "Analytics Period: Current Month",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 8, 0, 0)
            }

            flwFilter.Controls.AddRange(New Control() {lblTf, cmbAnalyticsTimeframe, lblSec, cmbAnalyticsSection, btnAnalyticsRefresh, btnAnalyticsClear, lblAnalyticsPeriodNotice})
            pnlFilterCard.Controls.Add(flwFilter)

            ' 2. KPI Cards Row
            Dim pnlCards As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 10),
                .ColumnCount = 4,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 25.0F))
            pnlCards.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            lblAnalyticsStatTotal = CreateStatCard(pnlCards, 0, "TOTAL INGESTED (PERIOD)", "0", CivicCalmTheme.ColorBadgeReviewBg, Sub() DrillDownToDashboard(sectionName:=SelectedAnalyticsSection()))
            lblAnalyticsStatApproved = CreateStatCard(pnlCards, 1, "APPROVED / RELEASED", "0", CivicCalmTheme.ColorBadgeApprovedBg, Sub() DrillDownToDashboard(sectionName:=SelectedAnalyticsSection(), statusDisplay:=If(Not _lastPeriodHasApproved AndAlso _lastPeriodHasReleased, "Released", "Approved")))
            lblAnalyticsStatPending = CreateStatCard(pnlCards, 2, "ACTION REQD / REVISION", "0", CivicCalmTheme.ColorBadgeRevisionBg, Sub() DrillDownToDashboard(sectionName:=SelectedAnalyticsSection(), statusDisplay:="For Revision"))
            lblAnalyticsStatVelocity = CreateStatCard(pnlCards, 3, "AVG AGE OF DOCUMENTS", "0.0 Days", CivicCalmTheme.ColorBadgePendingBg)

            ' 3. Lower Split Area: Tables (62%) and GAD Demographics (38%)
            Dim tblLower As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            tblLower.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 62.0F))
            tblLower.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 38.0F))
            tblLower.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' Left Container: Stack of Most Requested & Section Performance
            Dim tblTables As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Margin = New Padding(0, 0, 10, 0),
                .MinimumSize = New Size(CInt(Dpi(500.0F)), CInt(Dpi(390.0F)))
            }
            tblTables.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblTables.RowStyles.Add(New RowStyle(SizeType.Percent, 46.0F))
            tblTables.RowStyles.Add(New RowStyle(SizeType.Percent, 54.0F))

            ' Table 1: Most Requested Documents Card
            Dim pnlMostReqCard As New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 8),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12),
                .MinimumSize = New Size(CInt(Dpi(460.0F)), CInt(Dpi(175.0F)))
            }
            ApplyCardBorder(pnlMostReqCard)

            Dim lblMostReqTitle As New Label With {
                .Text = "MOST REQUESTED DOCUMENTS (VOLUME & CLASSIFICATION RANKING)",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 24
            }

            dgvMostRequested = New DataGridView With {
                .Dock = DockStyle.Top,
                .Height = CInt(Dpi(126.0F)),
                .ReadOnly = True,
                .AllowUserToAddRows = False,
                .ScrollBars = ScrollBars.Vertical
            }
            DataGridStyler.ApplyCivicStyle(dgvMostRequested)
            dgvMostRequested.BorderStyle = BorderStyle.None
            tipNav?.SetToolTip(dgvMostRequested, "Double-click or press Enter on a category to filter the Dashboard.")
            AddHandler dgvMostRequested.DataBindingComplete, Sub() dgvMostRequested.ClearSelection()
            AddHandler dgvMostRequested.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then DrillDownFromCategoryRow()
            AddHandler dgvMostRequested.KeyDown, Sub(s, e)
                                                     If e.KeyCode = Keys.Enter Then
                                                         e.Handled = True
                                                         e.SuppressKeyPress = True
                                                         DrillDownFromCategoryRow()
                                                     End If
                                                 End Sub
            lblMostRequestedWatermark = CreateGridWatermark(pnlMostReqCard)

            pnlMostReqChart = New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(0, 6, 0, 0)
            }
            AddHandler pnlMostReqChart.Paint, AddressOf OnPaintCategoryChart
            AddHandler pnlMostReqChart.Resize, Sub() pnlMostReqChart.Invalidate()

            pnlMostReqCard.Controls.Add(pnlMostReqChart)
            pnlMostReqCard.Controls.Add(dgvMostRequested)
            pnlMostReqCard.Controls.Add(lblMostReqTitle)
            tblTables.Controls.Add(pnlMostReqCard, 0, 0)

            ' Table 2: Section Desk Performance Card
            Dim pnlSecCard As New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12),
                .MinimumSize = New Size(CInt(Dpi(460.0F)), CInt(Dpi(205.0F)))
            }
            ApplyCardBorder(pnlSecCard)

            Dim lblSecTitle As New Label With {
                .Text = "SECTION DESK ROUTING & OPERATIONAL PERFORMANCE",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 24
            }

            dgvSectionBreakdown = New DataGridView With {
                .Dock = DockStyle.Top,
                .Height = CInt(Dpi(152.0F)),
                .ReadOnly = True,
                .AllowUserToAddRows = False,
                .ScrollBars = ScrollBars.Vertical
            }
            DataGridStyler.ApplyCivicStyle(dgvSectionBreakdown)
            dgvSectionBreakdown.BorderStyle = BorderStyle.None
            tipNav?.SetToolTip(dgvSectionBreakdown, "Double-click or press Enter on a section desk to filter the Dashboard.")
            AddHandler dgvSectionBreakdown.DataBindingComplete, Sub() dgvSectionBreakdown.ClearSelection()
            AddHandler dgvSectionBreakdown.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then DrillDownFromSectionRow()
            AddHandler dgvSectionBreakdown.KeyDown, Sub(s, e)
                                                        If e.KeyCode = Keys.Enter Then
                                                            e.Handled = True
                                                            e.SuppressKeyPress = True
                                                            DrillDownFromSectionRow()
                                                        End If
                                                    End Sub
            lblSectionWatermark = CreateGridWatermark(pnlSecCard)

            pnlSectionChart = New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(0, 6, 0, 0)
            }
            AddHandler pnlSectionChart.Paint, AddressOf OnPaintSectionChart
            AddHandler pnlSectionChart.Resize, Sub() pnlSectionChart.Invalidate()

            pnlSecCard.Controls.Add(pnlSectionChart)
            pnlSecCard.Controls.Add(dgvSectionBreakdown)
            pnlSecCard.Controls.Add(lblSecTitle)
            tblTables.Controls.Add(pnlSecCard, 0, 1)

            ' Right Container: GAD Demographics + Deadline SLA Compliance Stack
            Dim tblRightCards As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .Margin = New Padding(0),
                .Padding = New Padding(0)
            }
            tblRightCards.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblRightCards.RowStyles.Add(New RowStyle(SizeType.Percent, 54.0F))
            tblRightCards.RowStyles.Add(New RowStyle(SizeType.Percent, 46.0F))

            pnlGadDemographics = New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0, 0, 0, 8),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(14),
                .MinimumSize = New Size(CInt(Dpi(280.0F)), CInt(Dpi(250.0F)))
            }
            ApplyCardBorder(pnlGadDemographics)

            Dim pnlGadTopBar As New Panel With {
                .Dock = DockStyle.Top,
                .Height = 4,
                .BackColor = CivicCalmTheme.ColorPrimary
            }

            Dim lblGadHeader As New Label With {
                .Text = "GENDER & DEVELOPMENT (GAD) DEMOGRAPHICS",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 26,
                .Padding = New Padding(0, 6, 0, 0)
            }

            Dim lblGadSub As New Label With {
                .Text = "Philippine Magna Carta of Women (RA 9710) Disaggregated Statistics",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 20
            }

            lblGadTotalSubmissions = New Label With {
                .Text = "Total Requesters Analyzed: 0",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 26,
                .Padding = New Padding(0, 6, 0, 0)
            }

            ' Ratio bar container
            pnlGadRatioBar = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 28,
                .Margin = New Padding(0, 12, 0, 12),
                .BackColor = CivicCalmTheme.ColorWell
            }
            AddHandler pnlGadRatioBar.Paint, AddressOf OnPaintGadRatioBar
            AddHandler pnlGadRatioBar.Resize, Sub() pnlGadRatioBar.Invalidate()

            lblGadFemaleCount = New Label With {
                .Text = "Female: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgeReviewBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblGadFemaleCount, CivicCalmTheme.ColorBadgeReviewBg)

            lblGadMaleCount = New Label With {
                .Text = "Male: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgeApprovedBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblGadMaleCount, CivicCalmTheme.ColorBadgeApprovedBg)

            lblGadUndisclosedCount = New Label With {
                .Text = "Prefer not to say: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgePendingBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblGadUndisclosedCount, CivicCalmTheme.ColorBadgePendingBg)

            Dim lblGadNotice As New Label With {
                .Text = "Data is automatically synchronized from external portal submissions and internal transmittals to track gender inclusivity under BTA GAD institutional indicators.",
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 52,
                .Padding = New Padding(0, 6, 0, 0)
            }

            pnlGadDemographics.Controls.AddRange(New Control() {
                lblGadNotice,
                lblGadUndisclosedCount,
                lblGadMaleCount,
                lblGadFemaleCount,
                pnlGadRatioBar,
                lblGadTotalSubmissions,
                lblGadSub,
                lblGadHeader,
                pnlGadTopBar
            })

            ' Right Lower Card: Deadline & SLA Compliance (built in FormMain.Analytics.SLA.vb)
            BuildSlaHealthCard(tblRightCards)

            tblRightCards.Controls.Add(pnlGadDemographics, 0, 0)

            tblLower.Controls.Add(tblTables, 0, 0)
            tblLower.Controls.Add(tblRightCards, 1, 0)

            tblMain.Controls.Add(pnlFilterCard, 0, 0)
            tblMain.Controls.Add(pnlCards, 0, 1)
            tblMain.Controls.Add(tblLower, 0, 2)

            viewAnalytics.Controls.Add(tblMain)
            UiBuffering.EnableDeep(viewAnalytics)
        End Sub

        Private Function GetCategoryColor(cat As String) As Color
            If cat.IndexOf("COMM", StringComparison.OrdinalIgnoreCase) >= 0 OrElse cat.IndexOf("Communication", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Return ColorTranslator.FromHtml("#146A3D") ' Primary Green
            ElseIf cat.IndexOf("LEG", StringComparison.OrdinalIgnoreCase) >= 0 OrElse cat.IndexOf("Legislative", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Return ColorTranslator.FromHtml("#0C4A6E") ' Civic Blue
            ElseIf cat.IndexOf("FIN", StringComparison.OrdinalIgnoreCase) >= 0 OrElse cat.IndexOf("Finance", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Return ColorTranslator.FromHtml("#6B4E0E") ' SG Gold / Amber
            ElseIf cat.IndexOf("TO", StringComparison.OrdinalIgnoreCase) >= 0 OrElse cat.IndexOf("Travel", StringComparison.OrdinalIgnoreCase) >= 0 Then
                Return CivicCalmTheme.ColorInk ' Navy
            Else
                Return ColorTranslator.FromHtml("#55606A") ' Slate
            End If
        End Function

        Private Sub OnPaintCategoryChart(sender As Object, e As PaintEventArgs)
            Dim rect = pnlMostReqChart.ClientRectangle
            If rect.Width < 60 OrElse rect.Height < 40 Then Return

            Dim g = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit

            Dim titleRect As New Rectangle(4, 2, rect.Width - 8, 16)
            TextRenderer.DrawText(g, "VOLUME DISTRIBUTION (GRAPHICAL VIEW)", CivicCalmTheme.FontMicrocopy, titleRect, CivicCalmTheme.ColorInkMuted, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter)

            If _categoryChartItems.Count = 0 Then
                Dim emptyRect As New Rectangle(0, 18, rect.Width, rect.Height - 18)
                TextRenderer.DrawText(g, "No volume data to chart.", CivicCalmTheme.FontMicrocopy, emptyRect, CivicCalmTheme.ColorInkMuted, TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
                Return
            End If

            Dim topOffset = 20
            Dim availableHeight = rect.Height - topOffset - 4
            If availableHeight < 16 Then Return

            Dim itemCount = Math.Min(_categoryChartItems.Count, 5)
            If itemCount = 0 Then Return
            Dim rowHeight = Math.Max(14, Math.Min(22, availableHeight \ itemCount))

            Dim maxVal = 1
            For Each item In _categoryChartItems
                If item.Count > maxVal Then maxVal = item.Count
            Next

            Dim labelWidth = Math.Min(CInt(Dpi(150.0F)), Math.Max(70, rect.Width \ 3))
            Dim valueWidth = Math.Min(CInt(Dpi(90.0F)), Math.Max(50, rect.Width \ 4))
            Dim chartWidth = Math.Max(20, rect.Width - labelWidth - valueWidth - 16)

            For i As Integer = 0 To itemCount - 1
                Dim item = _categoryChartItems(i)
                Dim y = topOffset + (i * rowHeight)
                If y + rowHeight > rect.Height Then Exit For
                Dim barH = Math.Max(6, rowHeight - 6)
                Dim barY = y + (rowHeight - barH) \ 2

                ' Category label
                Dim lblRect As New Rectangle(4, y, labelWidth - 8, rowHeight)
                Dim truncatedName = item.Category
                If truncatedName.Length > 22 Then truncatedName = truncatedName.Substring(0, 20) & "..."
                TextRenderer.DrawText(g, truncatedName, CivicCalmTheme.FontBody, lblRect, CivicCalmTheme.ColorInk, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)

                ' Background track
                Dim trackRect As New Rectangle(labelWidth, barY, chartWidth, barH)
                Using bTrack As New SolidBrush(CivicCalmTheme.ColorWell)
                    g.FillRectangle(bTrack, trackRect)
                End Using

                ' Filled bar
                Dim barW = CInt((CDbl(item.Count) / CDbl(maxVal)) * chartWidth)
                If barW > 0 Then
                    Using bBar As New SolidBrush(item.Color)
                        g.FillRectangle(bBar, New Rectangle(labelWidth, barY, barW, barH))
                    End Using
                End If

                ' Border on track
                Using pTrack As New Pen(CivicCalmTheme.ColorBorder)
                    g.DrawRectangle(pTrack, trackRect)
                End Using

                ' Value label
                Dim valRect As New Rectangle(labelWidth + chartWidth + 8, y, valueWidth, rowHeight)
                Dim valStr = $"{item.Count} ({item.Percentage:F1}%)"
                TextRenderer.DrawText(g, valStr, CivicCalmTheme.FontTabular, valRect, CivicCalmTheme.ColorInk, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter)
            Next
        End Sub

        Private Sub OnPaintSectionChart(sender As Object, e As PaintEventArgs)
            Dim rect = pnlSectionChart.ClientRectangle
            If rect.Width < 60 OrElse rect.Height < 40 Then Return

            Dim g = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit

            ' Header
            Dim titleRect As New Rectangle(4, 2, CInt(Dpi(220.0F)), 16)
            TextRenderer.DrawText(g, "SECTION WORKLOAD COMPARISON", CivicCalmTheme.FontMicrocopy, titleRect, CivicCalmTheme.ColorInkMuted, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter)

            ' Legend
            Dim legendX = rect.Width - CInt(Dpi(252.0F))
            If legendX > CInt(Dpi(215.0F)) Then
                Dim legY = 3
                ' Released / Filed
                Using bRel As New SolidBrush(CivicCalmTheme.ColorBadgeApprovedBg)
                    g.FillRectangle(bRel, legendX, legY + 2, 8, 8)
                End Using
                TextRenderer.DrawText(g, "Released", CivicCalmTheme.FontMicrocopy, New Point(legendX + 11, legY), CivicCalmTheme.ColorInkMuted)

                ' In Review
                Using bRev As New SolidBrush(CivicCalmTheme.ColorBadgeReviewBg)
                    g.FillRectangle(bRev, legendX + 68, legY + 2, 8, 8)
                End Using
                TextRenderer.DrawText(g, "Review", CivicCalmTheme.FontMicrocopy, New Point(legendX + 79, legY), CivicCalmTheme.ColorInkMuted)

                ' Revision
                Using bAct As New SolidBrush(CivicCalmTheme.ColorBadgeRevisionBg)
                    g.FillRectangle(bAct, legendX + 130, legY + 2, 8, 8)
                End Using
                TextRenderer.DrawText(g, "Revision", CivicCalmTheme.FontMicrocopy, New Point(legendX + 141, legY), CivicCalmTheme.ColorInkMuted)

                ' Active (Received / Routed / In Progress)
                Using bActive As New SolidBrush(CivicCalmTheme.ColorBadgeReceivedBg)
                    g.FillRectangle(bActive, legendX + 194, legY + 2, 8, 8)
                End Using
                TextRenderer.DrawText(g, "Active", CivicCalmTheme.FontMicrocopy, New Point(legendX + 205, legY), CivicCalmTheme.ColorInkMuted)
            End If

            If _sectionChartItems.Count = 0 Then
                Dim emptyRect As New Rectangle(0, 18, rect.Width, rect.Height - 18)
                TextRenderer.DrawText(g, "No section workload data to chart.", CivicCalmTheme.FontMicrocopy, emptyRect, CivicCalmTheme.ColorInkMuted, TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
                Return
            End If

            Dim topOffset = 20
            Dim availableHeight = rect.Height - topOffset - 4
            If availableHeight < 16 Then Return

            Dim itemCount = Math.Min(_sectionChartItems.Count, 5)
            If itemCount = 0 Then Return
            Dim rowHeight = Math.Max(14, Math.Min(22, availableHeight \ itemCount))

            Dim maxTotal = 1
            For Each item In _sectionChartItems
                If item.TotalAssigned > maxTotal Then maxTotal = item.TotalAssigned
            Next

            Dim labelWidth = Math.Min(CInt(Dpi(130.0F)), Math.Max(70, rect.Width \ 3))
            Dim valueWidth = Math.Min(CInt(Dpi(75.0F)), Math.Max(50, rect.Width \ 4))
            Dim chartWidth = Math.Max(20, rect.Width - labelWidth - valueWidth - 16)

            For i As Integer = 0 To itemCount - 1
                Dim item = _sectionChartItems(i)
                Dim y = topOffset + (i * rowHeight)
                If y + rowHeight > rect.Height Then Exit For
                Dim barH = Math.Max(6, rowHeight - 6)
                Dim barY = y + (rowHeight - barH) \ 2

                ' Section name
                Dim lblRect As New Rectangle(4, y, labelWidth - 8, rowHeight)
                Dim shortName = item.SectionName.Replace(" Section", "")
                TextRenderer.DrawText(g, shortName, CivicCalmTheme.FontBody, lblRect, CivicCalmTheme.ColorInk, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)

                ' Background track
                Dim trackRect As New Rectangle(labelWidth, barY, chartWidth, barH)
                Using bTrack As New SolidBrush(CivicCalmTheme.ColorWell)
                    g.FillRectangle(bTrack, trackRect)
                End Using

                ' Stacked Bar: Released, InReview, ForRevision, Active
                If item.TotalAssigned > 0 Then
                    Dim totalRatio = CDbl(item.TotalAssigned) / CDbl(maxTotal)
                    Dim totalBarW = Math.Max(4, CInt(totalRatio * chartWidth))

                    Dim wRel = CInt((CDbl(item.ApprovedReleased) / CDbl(item.TotalAssigned)) * totalBarW)
                    Dim wRev = CInt((CDbl(item.InReview) / CDbl(item.TotalAssigned)) * totalBarW)
                    Dim wAct = CInt((CDbl(item.ForRevision) / CDbl(item.TotalAssigned)) * totalBarW)
                    Dim wOther = Math.Max(0, totalBarW - wRel - wRev - wAct)

                    Dim curX = labelWidth
                    If wRel > 0 Then
                        Using bRel As New SolidBrush(CivicCalmTheme.ColorBadgeApprovedBg)
                            g.FillRectangle(bRel, New Rectangle(curX, barY, wRel, barH))
                        End Using
                        curX += wRel
                    End If
                    If wRev > 0 Then
                        Using bRev As New SolidBrush(CivicCalmTheme.ColorBadgeReviewBg)
                            g.FillRectangle(bRev, New Rectangle(curX, barY, wRev, barH))
                        End Using
                        curX += wRev
                    End If
                    If wAct > 0 Then
                        Using bAct As New SolidBrush(CivicCalmTheme.ColorBadgeRevisionBg)
                            g.FillRectangle(bAct, New Rectangle(curX, barY, wAct, barH))
                        End Using
                        curX += wAct
                    End If
                    If wOther > 0 Then
                        Using bOther As New SolidBrush(CivicCalmTheme.ColorBadgeReceivedBg)
                            g.FillRectangle(bOther, New Rectangle(curX, barY, wOther, barH))
                        End Using
                    End If
                End If

                Using pTrack As New Pen(CivicCalmTheme.ColorBorder)
                    g.DrawRectangle(pTrack, trackRect)
                End Using

                ' Value label
                Dim valRect As New Rectangle(labelWidth + chartWidth + 8, y, valueWidth, rowHeight)
                TextRenderer.DrawText(g, FormatCountLabel(item.TotalAssigned, "docs", "doc"), CivicCalmTheme.FontTabular, valRect, CivicCalmTheme.ColorInk, TextFormatFlags.Left Or TextFormatFlags.VerticalCenter)
            Next
        End Sub

        Private Shared Sub AttachLegendSwatch(lbl As Label, swatchColor As Color)
            lbl.Padding = New Padding(16, 0, 0, 0)
            AddHandler lbl.Paint, Sub(s, e)
                                      Dim y = Math.Max(0, (lbl.Height - 10) \ 2)
                                      Using br As New SolidBrush(swatchColor)
                                          e.Graphics.FillRectangle(br, 0, y, 10, 10)
                                      End Using
                                  End Sub
        End Sub

        Private Sub OnPaintGadRatioBar(sender As Object, e As PaintEventArgs)
            PaintRatioBar(e.Graphics, pnlGadRatioBar.ClientRectangle,
                          _gadFemaleRatio, CivicCalmTheme.ColorBadgeReviewBg,
                          _gadMaleRatio, CivicCalmTheme.ColorBadgeApprovedBg,
                          _gadOtherRatio, CivicCalmTheme.ColorBadgePendingBg)
        End Sub

        Private Shared Sub PaintRatioBar(g As Graphics, rect As Rectangle,
                                         ratio1 As Single, color1 As Color,
                                         ratio2 As Single, color2 As Color,
                                         ratio3 As Single, color3 As Color)
            If rect.Width <= 10 OrElse rect.Height <= 4 Then Return

            g.SmoothingMode = SmoothingMode.AntiAlias

            Using bBg As New SolidBrush(CivicCalmTheme.ColorWell)
                g.FillRectangle(bBg, rect)
            End Using

            Dim w1 As Integer = CInt(rect.Width * ratio1)
            Dim w2 As Integer = CInt(rect.Width * ratio2)
            Dim w3 As Integer = If(ratio3 > 0.0F, Math.Max(0, rect.Width - w1 - w2), 0)

            Dim curX As Integer = 0
            If w1 > 0 Then
                Using b1 As New SolidBrush(color1)
                    g.FillRectangle(b1, New Rectangle(curX, 0, w1, rect.Height))
                End Using
                curX += w1
            End If

            If w2 > 0 Then
                Using b2 As New SolidBrush(color2)
                    g.FillRectangle(b2, New Rectangle(curX, 0, w2, rect.Height))
                End Using
                curX += w2
            End If

            If w3 > 0 Then
                Using b3 As New SolidBrush(color3)
                    g.FillRectangle(b3, New Rectangle(curX, 0, w3, rect.Height))
                End Using
            End If

            Using pBorder As New Pen(CivicCalmTheme.ColorBorder)
                g.DrawRectangle(pBorder, 0, 0, rect.Width - 1, rect.Height - 1)
            End Using
        End Sub

        Public Sub RefreshAnalyticsView()
            If viewAnalytics Is Nothing OrElse Me.IsDisposed OrElse Me.WindowState = FormWindowState.Minimized Then Return

            Dim dtDocs = EmbeddedDB.DataSet.Tables("Documents")
            If dtDocs Is Nothing Then Return

            Dim thresholdDate = ResolveReportingPeriod()
            Dim results = CollectAnalytics(dtDocs, thresholdDate)
            _lastPeriodHasApproved = results.HasApproved
            _lastPeriodHasReleased = results.HasReleased

            Dim freezeRedraw = viewAnalytics.Visible AndAlso viewAnalytics.IsHandleCreated
            If freezeRedraw Then UiBuffering.BeginUpdate(viewAnalytics)
            Try
                UpdateAnalyticsKpiCards(results)
                PopulateMostRequestedTable(results)
                PopulateSectionBreakdownTable(results)
                UpdateGadDemographics(results)
                UpdateSlaCompliance(results)
            Finally
                If freezeRedraw Then UiBuffering.EndUpdate(viewAnalytics)
            End Try

            lblStatusCount.Text = FormatCountLabel(results.MatchedRows.Count, "Analyzed Records", "Analyzed Record")
        End Sub

        Private Function SelectedAnalyticsSection() As String
            If cmbAnalyticsSection Is Nothing OrElse cmbAnalyticsSection.SelectedItem Is Nothing Then Return ""
            Dim sec = cmbAnalyticsSection.SelectedItem.ToString()
            Return If(sec.Equals(SectionNames.All, StringComparison.OrdinalIgnoreCase), "", sec)
        End Function

        Private Sub DrillDownFromCategoryRow()
            If dgvMostRequested Is Nothing OrElse dgvMostRequested.CurrentRow Is Nothing Then Return
            Dim cat = Convert.ToString(dgvMostRequested.CurrentRow.Cells("Category").Value)
            If String.IsNullOrWhiteSpace(cat) Then Return
            Dim sec = If(cmbAnalyticsSection IsNot Nothing AndAlso cmbAnalyticsSection.SelectedItem IsNot Nothing, cmbAnalyticsSection.SelectedItem.ToString(), "")
            DrillDownToDashboard(sectionName:=sec, categoryName:=cat)
        End Sub

        Private Sub DrillDownFromSectionRow()
            If dgvSectionBreakdown Is Nothing OrElse dgvSectionBreakdown.CurrentRow Is Nothing Then Return
            Dim sec = Convert.ToString(dgvSectionBreakdown.CurrentRow.Cells("SectionName").Value)
            If String.IsNullOrWhiteSpace(sec) Then Return
            DrillDownToDashboard(sectionName:=sec)
        End Sub

        Private Sub DrillDownToDashboard(Optional sectionName As String = "", Optional categoryName As String = "", Optional statusDisplay As String = "")
            If cmbDashSection IsNot Nothing AndAlso cmbDashSection.Enabled Then
                If String.IsNullOrWhiteSpace(sectionName) Then
                    cmbDashSection.SelectedIndex = 0
                Else
                    Dim secIdx = cmbDashSection.Items.IndexOf(sectionName)
                    If secIdx >= 0 Then cmbDashSection.SelectedIndex = secIdx
                End If
            End If
            If cmbDashCategory IsNot Nothing Then
                If String.IsNullOrWhiteSpace(categoryName) Then
                    cmbDashCategory.SelectedIndex = 0
                Else
                    Dim catIdx = cmbDashCategory.Items.IndexOf(categoryName)
                    If catIdx >= 0 Then cmbDashCategory.SelectedIndex = catIdx
                End If
            End If
            FilterDashboardByStatus(statusDisplay)
            SwitchNavView(0)
        End Sub

        ''' <summary>
        ''' Reads the timeframe combo into the start of the reporting window and mirrors the
        ''' human-readable period into the notice label beside it.
        ''' </summary>
        Private Function ResolveReportingPeriod() As DateTime
            Dim tfText = If(cmbAnalyticsTimeframe.SelectedItem, "This Month (30 Days)").ToString()
            Dim thresholdDate As DateTime = DateTime.MinValue
            Select Case tfText
                Case "Today (Day)"
                    thresholdDate = DateTime.Today
                    lblAnalyticsPeriodNotice.Text = "Analytics Period: Today (" & DateTime.Today.ToString("MMM dd, yyyy") & ")"
                Case "This Week (7 Days)"
                    thresholdDate = DateTime.Today.AddDays(-7)
                    lblAnalyticsPeriodNotice.Text = "Analytics Period: Past 7 Days (" & thresholdDate.ToString("MMM dd") & " to " & DateTime.Today.ToString("MMM dd, yyyy") & ")"
                Case "This Month (30 Days)"
                    thresholdDate = New DateTime(DateTime.Today.Year, DateTime.Today.Month, 1)
                    lblAnalyticsPeriodNotice.Text = "Analytics Period: This Month (" & DateTime.Today.ToString("MMMM yyyy") & ")"
                Case "This Year (Year)"
                    thresholdDate = New DateTime(DateTime.Today.Year, 1, 1)
                    lblAnalyticsPeriodNotice.Text = "Analytics Period: Year " & DateTime.Today.Year.ToString()
                Case Else
                    thresholdDate = DateTime.MinValue
                    lblAnalyticsPeriodNotice.Text = "Analytics Period: All Time Archive"
            End Select
            Return thresholdDate
        End Function

        Friend Function CollectAnalytics(dtDocs As DataTable, thresholdDate As DateTime) As AnalyticsSummary
            Dim selSection = If(cmbAnalyticsSection.SelectedItem, SectionNames.All).ToString()
            Dim results As New AnalyticsSummary()

            Dim knownSections = SectionNames.DeskNames
            For Each sec In knownSections
                results.SectionStats(sec) = New SectionDeskStats With {.SectionName = sec}
            Next

            Dim totalVelocityDays As Double = 0.0
            Dim velocityCount As Integer = 0
            Dim hasDeadlineCol = dtDocs.Columns.Contains("TargetDeadlineUTC")
            Dim nowLocal = DateTime.Now

            ' The row walk runs under the store lock: the replay worker mutates the same
            ' Documents table on sync ticks, and an unlocked enumeration throws mid-loop.
            ' In-memory only, so holding the lock costs nothing network-wise.
            SyncLock EmbeddedDB.SyncRoot
                For Each row As DataRow In dtDocs.Rows
                Dim recDate = ParseRecordedDate(row("DateReceived").ToString())

                If thresholdDate <> DateTime.MinValue AndAlso recDate < thresholdDate Then
                    Continue For
                End If

                Dim sec = RowAssignedSection(row)
                If Not selSection.Equals(SectionNames.All, StringComparison.OrdinalIgnoreCase) AndAlso Not sec.Equals(selSection, StringComparison.OrdinalIgnoreCase) Then
                    Continue For
                End If

                results.MatchedRows.Add(row)

                Dim st = row("CurrentStatus").ToString().ToUpperInvariant()
                Dim isDoneStatus = st.Contains("APPROVED") OrElse st.Contains("RELEASED") OrElse st = "FILED" OrElse st = "COMPLETED" OrElse st = "ARCHIVED"
                If isDoneStatus Then
                    results.TotalApproved += 1
                    If st.Contains("APPROVED") Then results.HasApproved = True
                    If st.Contains("RELEASED") OrElse st = "FILED" OrElse st = "COMPLETED" OrElse st = "ARCHIVED" Then results.HasReleased = True
                ElseIf st.Contains("REVISION") OrElse st.Contains("REJECT") Then
                    results.TotalPending += 1
                End If

                ' Document age (days between received and now) is capped at 90 so one ancient
                ' mirrored row cannot dominate the average; the card is labeled "AVG AGE OF
                ' DOCUMENTS" because that is exactly what this measures.
                Dim elapsed = (nowLocal - recDate).TotalDays
                If elapsed >= 0 Then
                    totalVelocityDays += Math.Min(elapsed, 90.0)
                    velocityCount += 1
                End If

                Dim docType = row("DocType").ToString()
                If String.IsNullOrWhiteSpace(docType) Then docType = "General Communication"
                If Not results.CategoryCounts.ContainsKey(docType) Then
                    results.CategoryCounts(docType) = 0
                    results.CategoryLatest(docType) = recDate
                End If
                results.CategoryCounts(docType) += 1
                If recDate > results.CategoryLatest(docType) Then results.CategoryLatest(docType) = recDate

                If Not results.SectionStats.ContainsKey(sec) Then
                    results.SectionStats(sec) = New SectionDeskStats With {.SectionName = sec}
                End If
                Dim statObj = results.SectionStats(sec)
                statObj.TotalAssigned += 1
                If st.Contains("REVIEW") Then statObj.InReview += 1
                If st.Contains("REVISION") Then statObj.ForRevision += 1
                If isDoneStatus Then statObj.ApprovedReleased += 1

                Dim gnd = InferRequesterGender(row)
                If gnd.Equals("Female", StringComparison.OrdinalIgnoreCase) Then
                    results.FemaleCount += 1
                ElseIf gnd.Equals("Male", StringComparison.OrdinalIgnoreCase) Then
                    results.MaleCount += 1
                Else
                    results.OtherCount += 1
                End If

                Dim rawDeadline As String = If(hasDeadlineCol AndAlso Not IsDBNull(row("TargetDeadlineUTC")),
                                               row("TargetDeadlineUTC").ToString(),
                                               String.Empty)
                Dim slaBg As Color
                Dim slaFg As Color
                If DataGridStyler.DeadlineTint(rawDeadline, row("CurrentStatus").ToString(), slaBg, slaFg) Then
                    If slaFg = CivicCalmTheme.ColorDanger Then
                        results.SlaOverdueCount += 1
                    Else
                        results.SlaDueSoonCount += 1
                    End If
                Else
                    results.SlaOnTrackCount += 1
                End If
                Next
            End SyncLock

            results.AvgVelocityDays = If(velocityCount > 0, totalVelocityDays / velocityCount, 0.0)
            Return results
        End Function

        ' DateReceived is a free-form string: SQL mirrors write "yyyy-MM-dd HH:mm:ss" (parse
        ' invariant first), the embedded cache may hold any culture format, and unparseable
        ' rows count as received today.
        Private Shared Function ParseRecordedDate(dateStr As String) As DateTime
            Dim recDate As DateTime
            If DateTime.TryParse(dateStr, CultureInfo.InvariantCulture, DateTimeStyles.None, recDate) Then Return recDate
            If DateTime.TryParse(dateStr, recDate) Then Return recDate
            Return DateTime.UtcNow
        End Function

        Private Shared Function RowAssignedSection(row As DataRow) As String
            Dim sec = If(row.Table.Columns.Contains("AssignedSection") AndAlso Not IsDBNull(row("AssignedSection")), row("AssignedSection").ToString(), SectionNames.Records)
            If String.IsNullOrWhiteSpace(sec) Then sec = SectionNames.Records
            Return sec
        End Function

        ''' <summary>
        ''' The recorded gender, falling back to the "Gender: ..." tag some portal imports
        ''' carry in their remarks. Unrecorded gender counts under "prefer not to say".
        ''' </summary>
        Private Shared Function InferRequesterGender(row As DataRow) As String
            Dim gnd = ""
            If row.Table.Columns.Contains("RequesterGender") AndAlso Not IsDBNull(row("RequesterGender")) Then
                gnd = row("RequesterGender").ToString().Trim()
            End If
            If String.IsNullOrEmpty(gnd) Then
                Dim rm = If(row.Table.Columns.Contains("Remarks") AndAlso Not IsDBNull(row("Remarks")), row("Remarks").ToString(), "")
                If rm.IndexOf("Gender: Female", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    gnd = "Female"
                ElseIf rm.IndexOf("Gender: Male", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    gnd = "Male"
                End If
            End If
            Return gnd
        End Function

        Private Sub UpdateAnalyticsKpiCards(results As AnalyticsSummary)
            lblAnalyticsStatTotal.Text = results.MatchedRows.Count.ToString("N0")
            lblAnalyticsStatApproved.Text = results.TotalApproved.ToString("N0")
            lblAnalyticsStatPending.Text = results.TotalPending.ToString("N0")
            lblAnalyticsStatVelocity.Text = results.AvgVelocityDays.ToString("F1") & " Days"
        End Sub

        Private Sub PopulateMostRequestedTable(results As AnalyticsSummary)
            Dim dtMostReq As New DataTable()
            dtMostReq.Columns.Add("Rank", GetType(Integer))
            dtMostReq.Columns.Add("Category", GetType(String))
            dtMostReq.Columns.Add("RequestCount", GetType(Integer))
            dtMostReq.Columns.Add("SharePercent", GetType(String))
            dtMostReq.Columns.Add("LatestRequest", GetType(String))

            Dim sortedCats = New List(Of KeyValuePair(Of String, Integer))(results.CategoryCounts)
            sortedCats.Sort(Function(a, b) b.Value.CompareTo(a.Value))

            Dim rank As Integer = 1
            Dim totalVolume As Integer = results.MatchedRows.Count
            _categoryChartItems.Clear()

            For Each kvp In sortedCats
                Dim pct = If(totalVolume > 0, (kvp.Value / CDbl(totalVolume)) * 100.0, 0.0)
                Dim lat = If(results.CategoryLatest.ContainsKey(kvp.Key), results.CategoryLatest(kvp.Key).ToString("yyyy-MM-dd"), "-")
                dtMostReq.Rows.Add(rank, kvp.Key, kvp.Value, pct.ToString("F1") & "%", lat)

                _categoryChartItems.Add(New CategoryChartItem With {
                    .Category = kvp.Key,
                    .Count = kvp.Value,
                    .Percentage = pct,
                    .Color = GetCategoryColor(kvp.Key)
                })
                rank += 1
            Next

            dgvMostRequested.DataSource = dtMostReq
            FormatMostRequestedGrid(dgvMostRequested)
            If dtMostReq.Rows.Count = 0 Then
                DataGridStyler.SetEmptyState(dgvMostRequested, lblMostRequestedWatermark, "No document requests recorded in this reporting period.")
            Else
                DataGridStyler.SetPopulatedState(dgvMostRequested, lblMostRequestedWatermark)
                dgvMostRequested.ClearSelection()
            End If

            If pnlMostReqChart IsNot Nothing Then pnlMostReqChart.Invalidate()
        End Sub

        Private Sub PopulateSectionBreakdownTable(results As AnalyticsSummary)
            Dim dtSec As New DataTable()
            dtSec.Columns.Add("SectionName", GetType(String))
            dtSec.Columns.Add("TotalAssigned", GetType(Integer))
            dtSec.Columns.Add("InReview", GetType(Integer))
            dtSec.Columns.Add("ForRevision", GetType(Integer))
            dtSec.Columns.Add("ApprovedReleased", GetType(Integer))

            _sectionChartItems.Clear()
            ' Put stations with active workload at the top so dynamic desks (e.g. Secretary-General,
            ' Archived / Released) are never pushed past row 5 and hidden from the grid or bar chart.
            For Each s In results.SectionStats.Values.OrderByDescending(Function(item) item.TotalAssigned)
                dtSec.Rows.Add(s.SectionName, s.TotalAssigned, s.InReview, s.ForRevision, s.ApprovedReleased)
                _sectionChartItems.Add(s)
            Next

            dgvSectionBreakdown.DataSource = dtSec
            FormatSectionBreakdownGrid(dgvSectionBreakdown)
            If dtSec.Rows.Count = 0 Then
                DataGridStyler.SetEmptyState(dgvSectionBreakdown, lblSectionWatermark, "No section desk activity in this reporting period.")
            Else
                DataGridStyler.SetPopulatedState(dgvSectionBreakdown, lblSectionWatermark)
                dgvSectionBreakdown.ClearSelection()
            End If

            If pnlSectionChart IsNot Nothing Then pnlSectionChart.Invalidate()
        End Sub

        Private Sub UpdateGadDemographics(results As AnalyticsSummary)
            Dim gadTotal = results.FemaleCount + results.MaleCount + results.OtherCount
            lblGadTotalSubmissions.Text = "Total Requesters Analyzed: " & gadTotal.ToString("N0")
            If gadTotal > 0 Then
                Dim fPct = (results.FemaleCount / CDbl(gadTotal)) * 100.0
                Dim mPct = (results.MaleCount / CDbl(gadTotal)) * 100.0
                Dim oPct = (results.OtherCount / CDbl(gadTotal)) * 100.0

                lblGadFemaleCount.Text = $"Female: {results.FemaleCount} ({fPct:F1}%)"
                lblGadMaleCount.Text = $"Male: {results.MaleCount} ({mPct:F1}%)"
                lblGadUndisclosedCount.Text = $"Prefer not to say: {results.OtherCount} ({oPct:F1}%)"

                _gadFemaleRatio = CSng(results.FemaleCount / CDbl(gadTotal))
                _gadMaleRatio = CSng(results.MaleCount / CDbl(gadTotal))
                _gadOtherRatio = CSng(results.OtherCount / CDbl(gadTotal))
            Else
                lblGadFemaleCount.Text = "Female: 0 (0.0%)"
                lblGadMaleCount.Text = "Male: 0 (0.0%)"
                lblGadUndisclosedCount.Text = "Prefer not to say: 0 (0.0%)"
                _gadFemaleRatio = 0.0F
                _gadMaleRatio = 0.0F
                _gadOtherRatio = 0.0F
            End If
            pnlGadRatioBar.Invalidate()
        End Sub

        Private Sub FormatMostRequestedGrid(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return
            Try
                dgv.SuspendLayout()
                dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                dgv.ColumnHeadersHeight = CInt(Dpi(28.0F))
                dgv.RowTemplate.Height = CInt(Dpi(24.0F))
                dgv.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False
                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "Rank"
                            col.HeaderText = "#"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                            col.MinimumWidth = 35
                            col.FillWeight = 35
                        Case "Category"
                            col.HeaderText = "Category"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleLeft
                            col.MinimumWidth = 130
                            col.FillWeight = 200
                        Case "RequestCount"
                            col.HeaderText = "Requests"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 70
                            col.FillWeight = 75
                        Case "SharePercent"
                            col.HeaderText = "Share"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 60
                            col.FillWeight = 65
                        Case "LatestRequest"
                            col.HeaderText = "Latest Ingest"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleCenter
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                            col.MinimumWidth = 85
                            col.FillWeight = 90
                    End Select
                    col.DefaultCellStyle.Padding = New Padding(4, 2, 4, 2)
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                Next
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Private Sub FormatSectionBreakdownGrid(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return
            Try
                dgv.SuspendLayout()
                dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing
                dgv.ColumnHeadersHeight = CInt(Dpi(28.0F))
                dgv.RowTemplate.Height = CInt(Dpi(24.0F))
                dgv.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.False
                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "SectionName"
                            col.HeaderText = "Section Desk"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleLeft
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleLeft
                            col.MinimumWidth = 120
                            col.FillWeight = 180
                        Case "TotalAssigned"
                            col.HeaderText = "Assigned"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 65
                            col.FillWeight = 70
                        Case "InReview"
                            col.HeaderText = "In Review"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 70
                            col.FillWeight = 75
                        Case "ForRevision"
                            col.HeaderText = "Revision"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 65
                            col.FillWeight = 70
                        Case "ApprovedReleased"
                            col.HeaderText = "Released"
                            col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight
                            col.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
                            col.MinimumWidth = 65
                            col.FillWeight = 70
                    End Select
                    col.DefaultCellStyle.Padding = New Padding(4, 2, 4, 2)
                    col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                Next
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Private Class CategoryChartItem
            Public Property Category As String = ""
            Public Property Count As Integer = 0
            Public Property Percentage As Double = 0.0
            Public Property Color As Color = CivicCalmTheme.ColorPrimary
        End Class

        Friend Class SectionDeskStats
            Public Property SectionName As String = ""
            Public Property TotalAssigned As Integer = 0
            Public Property InReview As Integer = 0
            Public Property ForRevision As Integer = 0
            Public Property ApprovedReleased As Integer = 0
        End Class

        ''' <summary>
        ''' One pass over the Documents table: every tally the analytics cards, charts, and
        ''' the GAD panel render. Produced by CollectAnalytics, consumed by the render methods.
        ''' </summary>
        Friend Class AnalyticsSummary
            Public ReadOnly MatchedRows As New List(Of DataRow)()
            Public Property TotalApproved As Integer = 0
            Public Property HasApproved As Boolean = False
            Public Property HasReleased As Boolean = False
            Public Property TotalPending As Integer = 0
            Public Property AvgVelocityDays As Double = 0.0
            Public ReadOnly CategoryCounts As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            Public ReadOnly CategoryLatest As New Dictionary(Of String, DateTime)(StringComparer.OrdinalIgnoreCase)
            Public ReadOnly SectionStats As New Dictionary(Of String, SectionDeskStats)(StringComparer.OrdinalIgnoreCase)
            Public Property FemaleCount As Integer = 0
            Public Property MaleCount As Integer = 0
            Public Property OtherCount As Integer = 0
            Public Property SlaOnTrackCount As Integer = 0
            Public Property SlaDueSoonCount As Integer = 0
            Public Property SlaOverdueCount As Integer = 0
        End Class
    End Class
End Namespace
