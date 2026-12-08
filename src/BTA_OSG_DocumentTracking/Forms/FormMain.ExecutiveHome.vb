Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Windows.Forms

Namespace BTA_OSG
    ' Secretary-General Executive Home: operational bar charts (section workload,
    ' pipeline status & SLA, category breakdown) plus the Awaiting SG Decision vs All
    ' Sections queue switch inside viewDashboard. Kept isolated from Analytics so
    ' production deployments keep executive graphs even when AnalyticsEnabled is False.
    Partial Public Class FormMain
        Private pnlSgChartsRow As TableLayoutPanel
        Private pnlSgChartSection As Panel
        Private pnlSgChartStatus As Panel
        Private pnlSgChartCategory As Panel
        Private lblDashGridHeader As Label
        Private pnlSgQueueSwitch As FlowLayoutPanel
        Private btnSgQueueAwaiting As Button
        Private btnSgQueueAll As Button

        Private _sgAwaitingDecisionOnly As Boolean = False
        Private _sgOverdueOnly As Boolean = False
        Private _suppressSgFilterReset As Boolean = False
        Private _lastSgChartSig As String = Nothing

        Private _sgSectionBars As New List(Of ExecutiveBarItem)()
        Private _sgStatusBars As New List(Of ExecutiveBarItem)()
        Private _sgCategoryBars As New List(Of ExecutiveBarItem)()

        Private NotInheritable Class ExecutiveBarItem
            Public Property Label As String = ""
            Public Property Count As Integer
            Public Property FillColor As Color
            Public Property FilterAction As Action
            Public Property HitRect As Rectangle = Rectangle.Empty
        End Class

        Private Function CreateSgChartsRow() As TableLayoutPanel
            pnlSgChartsRow = New TableLayoutPanel With {
                .Name = "pnlSgChartsRow",
                .Dock = DockStyle.Top,
                .Height = CInt(Dpi(172.0F)),
                .Margin = New Padding(0),
                .Padding = New Padding(0, 0, 0, 12),
                .ColumnCount = 3,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Visible = False
            }
            pnlSgChartsRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.3333F))
            pnlSgChartsRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.3333F))
            pnlSgChartsRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 33.3334F))
            pnlSgChartsRow.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            pnlSgChartSection = CreateExecutiveChartPanel("pnlSgChartSection", "WORKLOAD BY SECTION", New Padding(0, 0, 6, 0), Function() _sgSectionBars)
            pnlSgChartStatus = CreateExecutiveChartPanel("pnlSgChartStatus", "PIPELINE STATUS & DEADLINES", New Padding(3, 0, 3, 0), Function() _sgStatusBars)
            pnlSgChartCategory = CreateExecutiveChartPanel("pnlSgChartCategory", "BY CATEGORY", New Padding(6, 0, 0, 0), Function() _sgCategoryBars)

            pnlSgChartsRow.Controls.Add(pnlSgChartSection, 0, 0)
            pnlSgChartsRow.Controls.Add(pnlSgChartStatus, 1, 0)
            pnlSgChartsRow.Controls.Add(pnlSgChartCategory, 2, 0)
            Return pnlSgChartsRow
        End Function

        Private Function CreateExecutiveChartPanel(panelName As String, chartTitle As String, cardMargin As Padding, barsProvider As Func(Of List(Of ExecutiveBarItem))) As Panel
            Dim card As New Panel With {
                .Name = panelName,
                .Dock = DockStyle.Fill,
                .Margin = cardMargin,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(10, 8, 10, 8)
            }
            ApplyCardBorder(card)
            tipNav?.SetToolTip(card, "Click any bar to filter the queue below.")

            AddHandler card.Paint, Sub(s, e) DrawExecutiveBarChart(e.Graphics, card.ClientRectangle, chartTitle, barsProvider())
            AddHandler card.Resize, Sub() card.Invalidate()
            AddHandler card.MouseMove, Sub(s, e)
                                           Dim hit = FindHitBar(barsProvider(), e.Location)
                                           card.Cursor = If(hit IsNot Nothing AndAlso hit.FilterAction IsNot Nothing, Cursors.Hand, Cursors.Default)
                                       End Sub
            AddHandler card.MouseClick, Sub(s, e)
                                            Dim hit = FindHitBar(barsProvider(), e.Location)
                                            If hit IsNot Nothing AndAlso hit.FilterAction IsNot Nothing Then
                                                hit.FilterAction.Invoke()
                                            End If
                                        End Sub
            Return card
        End Function

        Private Shared Function FindHitBar(bars As List(Of ExecutiveBarItem), pt As Point) As ExecutiveBarItem
            If bars Is Nothing Then Return Nothing
            For Each item In bars
                If item.HitRect.Contains(pt) Then Return item
            Next
            Return Nothing
        End Function

        Private Sub DrawExecutiveBarChart(g As Graphics, bounds As Rectangle, title As String, bars As List(Of ExecutiveBarItem))
            If bounds.Width < 120 OrElse bounds.Height < 60 Then Return

            g.SmoothingMode = SmoothingMode.AntiAlias
            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.ClearTypeGridFit

            Dim padX = CInt(Dpi(12.0F))
            Dim headerY = CInt(Dpi(8.0F))
            Dim headerH = CInt(Dpi(18.0F))
            TextRenderer.DrawText(g, title, CivicCalmTheme.FontMicrocopy,
                                  New Rectangle(padX, headerY, Math.Max(40, bounds.Width - (padX * 2)), headerH),
                                  CivicCalmTheme.ColorInkMuted,
                                  TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)

            If bars Is Nothing OrElse bars.Count = 0 Then
                TextRenderer.DrawText(g, "No documents recorded yet.", CivicCalmTheme.FontMicrocopy,
                                      New Rectangle(padX, headerY + headerH, Math.Max(40, bounds.Width - (padX * 2)), bounds.Height - headerY - headerH - 8),
                                      CivicCalmTheme.ColorInkMuted,
                                      TextFormatFlags.HorizontalCenter Or TextFormatFlags.VerticalCenter)
                Return
            End If

            Dim maxVal As Integer = 1
            For Each item In bars
                If item.Count > maxVal Then maxVal = item.Count
            Next

            Dim topOffset = headerY + headerH + CInt(Dpi(4.0F))
            Dim availH = Math.Max(20, bounds.Height - topOffset - CInt(Dpi(8.0F)))
            Dim rowHeight = Math.Max(CInt(Dpi(18.0F)), Math.Min(CInt(Dpi(26.0F)), availH \ bars.Count))
            Dim labelW = Math.Min(CInt(Dpi(128.0F)), Math.Max(CInt(Dpi(76.0F)), CInt(bounds.Width * 0.42F)))
            Dim countW = CInt(Dpi(34.0F))
            Dim trackX = padX + labelW + CInt(Dpi(6.0F))
            Dim trackW = Math.Max(CInt(Dpi(24.0F)), bounds.Width - trackX - countW - padX)

            For i As Integer = 0 To bars.Count - 1
                Dim item = bars(i)
                Dim rowY = topOffset + (i * rowHeight)
                If rowY + rowHeight > bounds.Height - 4 Then
                    item.HitRect = Rectangle.Empty
                    Continue For
                End If

                item.HitRect = New Rectangle(padX, rowY, Math.Max(10, bounds.Width - (padX * 2)), rowHeight)
                TextRenderer.DrawText(g, item.Label, CivicCalmTheme.FontMicrocopy,
                                      New Rectangle(padX, rowY, labelW, rowHeight),
                                      CivicCalmTheme.ColorInk,
                                      TextFormatFlags.Left Or TextFormatFlags.VerticalCenter Or TextFormatFlags.EndEllipsis)

                Dim barH = Math.Max(CInt(Dpi(8.0F)), rowHeight - CInt(Dpi(8.0F)))
                Dim barY = rowY + (rowHeight - barH) \ 2
                Dim trackRect As New Rectangle(trackX, barY, trackW, barH)
                Using bTrack As New SolidBrush(CivicCalmTheme.ColorWell)
                    g.FillRectangle(bTrack, trackRect)
                End Using

                Dim fillW = If(item.Count > 0, Math.Max(CInt(Dpi(4.0F)), CInt((CDbl(item.Count) / CDbl(maxVal)) * trackW)), 0)
                If fillW > 0 Then
                    Using bFill As New SolidBrush(item.FillColor)
                        g.FillRectangle(bFill, New Rectangle(trackX, barY, fillW, barH))
                    End Using
                End If

                Using pTrack As New Pen(CivicCalmTheme.ColorBorder)
                    g.DrawRectangle(pTrack, trackRect)
                End Using

                TextRenderer.DrawText(g, item.Count.ToString("N0"), CivicCalmTheme.FontTabular,
                                      New Rectangle(trackX + trackW + CInt(Dpi(6.0F)), rowY, countW, rowHeight),
                                      CivicCalmTheme.ColorInk,
                                      TextFormatFlags.Right Or TextFormatFlags.VerticalCenter)
            Next
        End Sub

        Private Function CreateSgQueueSwitch() As FlowLayoutPanel
            pnlSgQueueSwitch = New FlowLayoutPanel With {
                .Name = "pnlSgQueueSwitch",
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 0, 12, 0),
                .Visible = False
            }

            btnSgQueueAwaiting = CivicCalmTheme.CreateIconButton("Awaiting &SG Decision", "clock", 14, minHeight:=28, margin:=New Padding(0, 1, 6, 0))
            btnSgQueueAll = CivicCalmTheme.CreateIconButton("A&ll Sections Live", "squares-four", 14, minHeight:=28, margin:=New Padding(0, 1, 0, 0))

            AddHandler btnSgQueueAwaiting.Click, Sub() SetSgQueueMode(awaitingOnly:=True, refreshNow:=True)
            AddHandler btnSgQueueAll.Click, Sub() SetSgQueueMode(awaitingOnly:=False, refreshNow:=True)

            pnlSgQueueSwitch.Controls.AddRange(New Control() {btnSgQueueAwaiting, btnSgQueueAll})
            Return pnlSgQueueSwitch
        End Function

        Private Sub SetSgQueueMode(awaitingOnly As Boolean, refreshNow As Boolean)
            _sgAwaitingDecisionOnly = awaitingOnly
            _sgOverdueOnly = False
            If awaitingOnly Then
                _suppressSgFilterReset = True
                Try
                    If cmbDashSection IsNot Nothing AndAlso cmbDashSection.Enabled Then cmbDashSection.SelectedIndex = 0
                    If cmbDashCategory IsNot Nothing Then cmbDashCategory.SelectedIndex = 0
                    If cmbDashStatus IsNot Nothing Then cmbDashStatus.SelectedIndex = 0
                    If chkDashOnlyMine IsNot Nothing Then chkDashOnlyMine.Checked = False
                Finally
                    _suppressSgFilterReset = False
                End Try
            End If
            UpdateSgQueueSwitchChrome()
            If refreshNow Then RefreshActiveTabGrid()
        End Sub

        Private Sub ApplySgSectionFilter(sectionName As String)
            _sgAwaitingDecisionOnly = False
            _sgOverdueOnly = False
            _suppressSgFilterReset = True
            Try
                If cmbDashCategory IsNot Nothing Then cmbDashCategory.SelectedIndex = 0
                If cmbDashStatus IsNot Nothing Then cmbDashStatus.SelectedIndex = 0
                If chkDashOnlyMine IsNot Nothing Then chkDashOnlyMine.Checked = False
                If cmbDashSection IsNot Nothing AndAlso cmbDashSection.Enabled Then
                    Dim idx = cmbDashSection.Items.IndexOf(sectionName)
                    cmbDashSection.SelectedIndex = If(idx >= 0, idx, 0)
                End If
            Finally
                _suppressSgFilterReset = False
            End Try
            UpdateSgQueueSwitchChrome()
            RefreshActiveTabGrid()
        End Sub

        Private Sub ApplySgCategoryFilter(categoryName As String)
            _sgAwaitingDecisionOnly = False
            _sgOverdueOnly = False
            _suppressSgFilterReset = True
            Try
                If cmbDashSection IsNot Nothing AndAlso cmbDashSection.Enabled Then cmbDashSection.SelectedIndex = 0
                If cmbDashStatus IsNot Nothing Then cmbDashStatus.SelectedIndex = 0
                If chkDashOnlyMine IsNot Nothing Then chkDashOnlyMine.Checked = False
                If cmbDashCategory IsNot Nothing Then
                    Dim idx = cmbDashCategory.Items.IndexOf(categoryName)
                    cmbDashCategory.SelectedIndex = If(idx >= 0, idx, 0)
                End If
            Finally
                _suppressSgFilterReset = False
            End Try
            UpdateSgQueueSwitchChrome()
            RefreshActiveTabGrid()
        End Sub

        Private Sub FilterSgOverdueQueue()
            _sgAwaitingDecisionOnly = False
            _sgOverdueOnly = True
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

        Private Sub ApplyExecutiveHomeVisibility(isSecGen As Boolean)
            If pnlSgChartsRow IsNot Nothing Then pnlSgChartsRow.Visible = isSecGen
            If pnlSgQueueSwitch IsNot Nothing Then pnlSgQueueSwitch.Visible = isSecGen
            UpdateSgQueueSwitchChrome()
            If isSecGen Then RefreshSgExecutiveCharts()
        End Sub

        Private Sub UpdateSgQueueSwitchChrome()
            Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
            If lblDashGridHeader IsNot Nothing Then
                If Not isSecGen Then
                    lblDashGridHeader.Text = "OPSEC DOCUMENT STATUS & MONITORING DESK"
                ElseIf _sgAwaitingDecisionOnly Then
                    lblDashGridHeader.Text = "AWAITING SECRETARY-GENERAL DECISION"
                ElseIf _sgOverdueOnly Then
                    lblDashGridHeader.Text = "OPSEC EXECUTIVE OVERVIEW : OVERDUE DOCUMENTS"
                Else
                    lblDashGridHeader.Text = "OPSEC EXECUTIVE OVERVIEW : ALL SECTIONS LIVE"
                End If
            End If
            StyleToggleButton(btnSgQueueAwaiting, _sgAwaitingDecisionOnly, "clock")
            StyleToggleButton(btnSgQueueAll, Not _sgAwaitingDecisionOnly AndAlso Not _sgOverdueOnly, "squares-four")
        End Sub

        Private Shared Sub StyleToggleButton(btn As Button, isActive As Boolean, iconName As String)
            If btn Is Nothing Then Return
            If TypeOf btn.Tag Is Boolean AndAlso DirectCast(btn.Tag, Boolean) = isActive Then Return
            btn.Tag = isActive
            btn.BackColor = If(isActive, CivicCalmTheme.ColorPrimary, CivicCalmTheme.ColorSurface)
            btn.ForeColor = If(isActive, CivicCalmTheme.ColorBadgeText, CivicCalmTheme.ColorInk)
            btn.FlatAppearance.BorderColor = If(isActive, CivicCalmTheme.ColorPrimary, CivicCalmTheme.ColorBorder)
            btn.FlatAppearance.MouseOverBackColor = If(isActive, CivicCalmTheme.ColorPrimary, CivicCalmTheme.ColorWell)
            btn.Image = AppAssets.GetIcon(iconName, 14, If(isActive, CivicCalmTheme.ColorBadgeText, CivicCalmTheme.ColorInkMuted))
        End Sub

        Private Sub RefreshSgExecutiveCharts()
            Dim dtDocs = EmbeddedDB.DataSet.Tables("Documents")
            Dim secCounts As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase)
            For Each secName In SectionNames.DeskNames
                secCounts(secName) = 0
            Next

            Dim catCounts As New Dictionary(Of String, Integer)(StringComparer.OrdinalIgnoreCase) From {
                {"Regular Communication", 0},
                {"Legislative", 0},
                {"Finance", 0}
            }

            Dim sgReviewCount As Integer = 0
            Dim inProgressCount As Integer = 0
            Dim forRevisionCount As Integer = 0
            Dim releasedFiledCount As Integer = 0
            Dim overdueCount As Integer = 0
            Dim hasDeadlineCol = dtDocs IsNot Nothing AndAlso dtDocs.Columns.Contains("TargetDeadlineUTC")

            If dtDocs IsNot Nothing Then
                SyncLock EmbeddedDB.SyncRoot
                    For Each row As DataRow In dtDocs.Rows
                        Dim rawSec = RowAssignedSection(row)
                        Dim normSec = RoutingStepService.NormalizeOffice(rawSec)
                        If secCounts.ContainsKey(normSec) Then
                            secCounts(normSec) += 1
                        End If

                        Dim catDisplay = DocumentService.CategoryDisplayName(row("DocType").ToString())
                        If Not catCounts.ContainsKey(catDisplay) Then catDisplay = "Regular Communication"
                        catCounts(catDisplay) += 1

                        Dim st = row("CurrentStatus").ToString().Trim().ToUpperInvariant()
                        If st = "FOR_REVIEW" AndAlso (normSec.Equals(SectionNames.SGOffice, StringComparison.OrdinalIgnoreCase) OrElse rawSec.Equals("Office of the Secretary-General", StringComparison.OrdinalIgnoreCase) OrElse rawSec.Equals("Secretary-General", StringComparison.OrdinalIgnoreCase)) Then
                            sgReviewCount += 1
                        End If
                        If st = "IN_PROGRESS" OrElse st = "ROUTED" Then inProgressCount += 1
                        If st = "FOR_REVISION" Then forRevisionCount += 1
                        If st = "RELEASED" OrElse st = "FILED" OrElse st = "ARCHIVED" OrElse st = "COMPLETED" Then releasedFiledCount += 1

                        Dim rawDeadline = If(hasDeadlineCol AndAlso Not IsDBNull(row("TargetDeadlineUTC")), row("TargetDeadlineUTC").ToString(), "")
                        Dim slaBg As Color
                        Dim slaFg As Color
                        If DataGridStyler.DeadlineTint(rawDeadline, st, slaBg, slaFg) AndAlso slaFg = CivicCalmTheme.ColorDanger Then
                            overdueCount += 1
                        End If
                    Next
                End SyncLock
            End If

            Dim sig = String.Join("|",
                                  sgReviewCount.ToString(),
                                  inProgressCount.ToString(),
                                  forRevisionCount.ToString(),
                                  releasedFiledCount.ToString(),
                                  overdueCount.ToString(),
                                  String.Join(",", secCounts.Values),
                                  String.Join(",", catCounts.Values))
            If sig = _lastSgChartSig Then Return
            _lastSgChartSig = sig

            Dim sectionColors = {
                CivicCalmTheme.ColorPrimary,
                CivicCalmTheme.ColorInfo,
                CivicCalmTheme.ColorAccentSG,
                ColorTranslator.FromHtml("#0C4A6E")
            }
            _sgSectionBars.Clear()
            For i As Integer = 0 To SectionNames.DeskNames.Length - 1
                Dim targetSec = SectionNames.DeskNames(i)
                _sgSectionBars.Add(New ExecutiveBarItem With {
                    .Label = targetSec.Replace(" Section", ""),
                    .Count = secCounts(targetSec),
                    .FillColor = sectionColors(i Mod sectionColors.Length),
                    .FilterAction = Sub() ApplySgSectionFilter(targetSec)
                })
            Next

            _sgStatusBars.Clear()
            _sgStatusBars.Add(New ExecutiveBarItem With {.Label = "For Review (SG)", .Count = sgReviewCount, .FillColor = CivicCalmTheme.ColorInfo, .FilterAction = Sub() SetSgQueueMode(awaitingOnly:=True, refreshNow:=True)})
            _sgStatusBars.Add(New ExecutiveBarItem With {.Label = "In Progress", .Count = inProgressCount, .FillColor = CivicCalmTheme.ColorPrimary, .FilterAction = Sub() FilterDashboardByStatus(DocumentStatus.DisplayName("IN_PROGRESS"))})
            _sgStatusBars.Add(New ExecutiveBarItem With {.Label = "For Revision", .Count = forRevisionCount, .FillColor = CivicCalmTheme.ColorBadgeRevisionBg, .FilterAction = Sub() FilterDashboardByStatus(DocumentStatus.DisplayName("FOR_REVISION"))})
            _sgStatusBars.Add(New ExecutiveBarItem With {.Label = "Released / Filed", .Count = releasedFiledCount, .FillColor = CivicCalmTheme.ColorBadgeApprovedBg, .FilterAction = Sub() FilterDashboardByStatus(DocumentStatus.DisplayName("RELEASED"))})
            _sgStatusBars.Add(New ExecutiveBarItem With {.Label = "Overdue (SLA)", .Count = overdueCount, .FillColor = CivicCalmTheme.ColorDanger, .FilterAction = AddressOf FilterSgOverdueQueue})

            _sgCategoryBars.Clear()
            For Each catKey In New String() {"Regular Communication", "Legislative", "Finance"}
                Dim catTarget = catKey
                _sgCategoryBars.Add(New ExecutiveBarItem With {
                    .Label = catTarget,
                    .Count = catCounts(catTarget),
                    .FillColor = GetCategoryColor(catTarget),
                    .FilterAction = Sub() ApplySgCategoryFilter(catTarget)
                })
            Next

            pnlSgChartSection?.Invalidate()
            pnlSgChartStatus?.Invalidate()
            pnlSgChartCategory?.Invalidate()
        End Sub
    End Class
End Namespace
