Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG

    ' The shell chrome: footer status strip, sidebar navigation, header brand bar,
    ' staff dropdowns, and the grid watermark. Stateless control construction only;
    ' state and workflow stay in FormMain.vb and the other partials.
    Partial Public Class FormMain

        Private Sub SetupFooterStatusStrip()
            stsFooter = New StatusStrip With {
                .Dock = DockStyle.Bottom,
                .BackColor = CivicCalmTheme.ColorWell,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Font = CivicCalmTheme.FontMicrocopy,
                .SizingGrip = False,
                .ShowItemToolTips = True
            }

            Dim dbBadge = If(Program.IsDatabaseConnected, "[ DB: SQL Server Connected ]", "[ DB: Offline Embedded Cache ]")
            lblStatusMessage = New ToolStripStatusLabel With {
                .Text = "Ready",
                .Spring = True,
                .TextAlign = ContentAlignment.MiddleLeft,
                .ForeColor = CivicCalmTheme.ColorInk
            }

            lblStatusCount = New ToolStripStatusLabel With {
                .Text = "0 Documents",
                .BorderSides = ToolStripStatusLabelBorderSides.Left,
                .BorderStyle = Border3DStyle.Etched,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Padding = New Padding(8, 0, 8, 0)
            }

            lblStatusClock = New ToolStripStatusLabel With {
                .Text = DateTime.Now.ToString("yyyy-MM-dd HH:mm"),
                .BorderSides = ToolStripStatusLabelBorderSides.Left,
                .BorderStyle = Border3DStyle.Etched,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Padding = New Padding(8, 0, 8, 0)
            }

            ' The DB badge lives in its own slot so the clock tick can restate it when the
            ' sync poller flips the connection mid-session, without clobbering operator
            ' warnings that use the message slot.
            lblDbState = New ToolStripStatusLabel With {
                .Text = dbBadge,
                .ToolTipText = CurrentDbToolTip(),
                .BorderSides = ToolStripStatusLabelBorderSides.Left,
                .BorderStyle = Border3DStyle.Etched,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Padding = New Padding(8, 0, 8, 0)
            }

            Dim currentVer = System.Reflection.Assembly.GetExecutingAssembly().GetName().Version
            Dim verText = If(currentVer IsNot Nothing, $"v{AppUpdateService.FormatVersion(currentVer)}", "v?")
            Dim lblVersion = New ToolStripStatusLabel With {
                .Text = verText,
                .BorderSides = ToolStripStatusLabelBorderSides.Left,
                .BorderStyle = Border3DStyle.Etched,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Padding = New Padding(8, 0, 8, 0)
            }

            stsFooter.Items.AddRange(New ToolStripItem() {lblStatusMessage, lblStatusCount, lblDbState, lblVersion, lblStatusClock})
            Me.Controls.Add(stsFooter)
            _readyStatusText = "Ready"

            tmrClock = New Timer With {
                .Interval = 1000,
                .Enabled = True
            }
            AddHandler tmrClock.Tick, Sub()
                                          If Me.IsDisposed Then Return
                                          If lblStatusClock IsNot Nothing Then
                                              Dim nowText = DateTime.Now.ToString("yyyy-MM-dd HH:mm")
                                              If lblStatusClock.Text <> nowText Then lblStatusClock.Text = nowText
                                          End If
                                          If lblDbState IsNot Nothing Then
                                              Dim dbText = If(Program.IsDatabaseConnected, "[ DB: SQL Server Connected ]", "[ DB: Offline Embedded Cache ]")
                                              Dim dbTip = CurrentDbToolTip()
                                              If lblDbState.Text <> dbText Then lblDbState.Text = dbText
                                              If lblDbState.ToolTipText <> dbTip Then lblDbState.ToolTipText = dbTip
                                          End If
                                          ExpireTransientStatus()
                                          EnforceSessionTimeout()
                                      End Sub

            ' Multi-workstation sync polling: the configured interval (floor 5s) plus a
            ' one-time jitter so seats booted at the same time do not poll in one wave.
            tmrSqlSync = New Timer With {
                .Interval = AppSettings.Instance.DatabaseSettings.EffectiveSyncIntervalSeconds() * 1000 + _sqlSyncJitterMs,
                .Enabled = True
            }
            AddHandler tmrSqlSync.Tick, Sub() OnSqlSyncTick()

            If AppSettings.Instance.PortalSettings.PortalEnabled Then
                Dim pollSec = Math.Max(10, AppSettings.Instance.PortalSettings.PollIntervalSeconds)
                tmrPortalPoll = New Timer With {
                    .Interval = pollSec * 1000,
                    .Enabled = True
                }
                AddHandler tmrPortalPoll.Tick, Sub() OnPortalPollTick()
            End If
        End Sub

        Private Shared Function CurrentDbToolTip() As String
            If Program.IsDatabaseConnected Then
                If String.IsNullOrWhiteSpace(Program.LastDatabaseError) Then Return "Connected to shared SQL Server."
                Return "Connected, but " & Program.LastDatabaseError
            End If
            If String.IsNullOrWhiteSpace(Program.LastDatabaseError) Then Return "Offline Embedded Cache."
            Return "Offline: " & Program.LastDatabaseError
        End Function

        Private Sub SetupSidebar()
            pnlSidebar = New Panel With {
                .Name = "pnlSidebar",
                .Dock = DockStyle.Left,
                .Width = 196,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(10)
            }
            AddHandler pnlSidebar.Paint, Sub(s, e)
                                             Using borderPen As New Pen(CivicCalmTheme.ColorBorder, 1)
                                                 e.Graphics.DrawLine(borderPen, pnlSidebar.Width - 1, 0, pnlSidebar.Width - 1, pnlSidebar.Height)
                                             End Using
                                         End Sub

            pnlBrand = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 76,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 0, 0, 8),
                .Padding = New Padding(2, 4, 2, 4)
            }

            Dim pnlBrandText As New Panel With {
                .Dock = DockStyle.Fill,
                .Padding = New Padding(0, 2, 0, 0),
                .BackColor = CivicCalmTheme.ColorSurface
            }
            lblBrand = New Label With {
                .Text = "BTA PARLIAMENT" & vbCrLf & "OPSEC",
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Top,
                .Height = 44,
                .AutoEllipsis = True,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            lblBrandSub = New Label With {
                .Text = "DOCUMENT TRACKING SYSTEM",
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 20,
                .AutoEllipsis = True,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            pnlBrandText.Controls.AddRange(New Control() {lblBrandSub, lblBrand})
            pnlBrand.Controls.Add(pnlBrandText)

            Dim pnlNavStack As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            tipNav = New ToolTip()

            btnNavToggle = New Button With {
                .Name = "btnNav_Toggle",
                .Text = "<< Collapse",
                .AccessibleName = "Collapse navigation sidebar",
                .Size = New Size(172, 30),
                .Margin = New Padding(0, 0, 0, 8),
                .FlatStyle = FlatStyle.Flat,
                .Font = CivicCalmTheme.FontMicrocopy,
                .TextAlign = ContentAlignment.MiddleLeft,
                .Cursor = Cursors.Hand,
                .UseMnemonic = False,
                .ForeColor = CivicCalmTheme.ColorInk,
                .BackColor = CivicCalmTheme.ColorWell,
                .Padding = New Padding(8, 0, 0, 0)
            }
            btnNavToggle.FlatAppearance.BorderSize = 1
            btnNavToggle.FlatAppearance.BorderColor = CivicCalmTheme.ColorBorder
            btnNavToggle.FlatAppearance.MouseOverBackColor = CivicCalmTheme.ColorBorder
            AddHandler btnNavToggle.Click, Sub() ToggleSidebarCollapsed()
            tipNav.SetToolTip(btnNavToggle, "Collapse or expand the navigation rail")
            pnlNavStack.Controls.Add(btnNavToggle)

            Dim navItems As New List(Of String) From {"Dashboard", "Data Analytics", "Document Registry", "SG Directives", "Search & Storage", "User & RFID Admin", "Audit Trail", "Portal Intake"}
            Dim navIcons As New List(Of String) From {"squares-four", "chart-bar", "file-text", "arrows-split", "magnifying-glass", "user-gear", "shield-check", "globe"}

            For i As Integer = 0 To navItems.Count - 1
                Dim idx As Integer = i
                navNames.Add(navItems(i))
                navIconNames.Add(navIcons(i))
                Dim btn As New Button With {
                    .Name = "btnNav_" & navItems(i).Replace(" "c, "_"c),
                    .Text = navItems(i),
                    .AccessibleName = navItems(i),
                    .Size = New Size(172, 38),
                    .Margin = New Padding(0, 0, 0, 4),
                    .FlatStyle = FlatStyle.Flat,
                    .Font = CivicCalmTheme.FontBody,
                    .TextAlign = ContentAlignment.MiddleLeft,
                    .AutoEllipsis = True,
                    .Cursor = Cursors.Hand,
                    .UseMnemonic = False,
                    .ForeColor = CivicCalmTheme.ColorInk,
                    .BackColor = CivicCalmTheme.ColorSurface,
                    .Image = AppAssets.GetIcon(navIcons(i), 18, CivicCalmTheme.ColorInkMuted),
                    .ImageAlign = ContentAlignment.MiddleLeft,
                    .TextImageRelation = TextImageRelation.ImageBeforeText,
                    .Padding = New Padding(8, 0, 4, 0)
                }
                btn.FlatAppearance.BorderSize = 1
                btn.FlatAppearance.BorderColor = CivicCalmTheme.ColorBorder
                btn.FlatAppearance.MouseOverBackColor = CivicCalmTheme.ColorWell

                ' Feature-gated destinations drop out of the nav when switched off in the
                ' connect dialog's options. Visible toggling keeps every button's index
                ' stable, so the view switcher's fixed cases never shift.
                If navItems(i) = "Data Analytics" AndAlso Not AppSettings.Instance.AnalyticsEnabled Then btn.Visible = False
                If navItems(i) = "SG Directives" Then btn.Visible = False
                If navItems(i) = "Portal Intake" AndAlso Not AppSettings.Instance.PortalSettings.PortalEnabled Then btn.Visible = False

                AddHandler btn.Click, Sub() SwitchNavView(idx)
                navButtons.Add(btn)
                pnlNavStack.Controls.Add(btn)
            Next

            Dim pnlSidebarFooter As New Panel With {
                .Name = "pnlSidebarFooter",
                .Dock = DockStyle.Bottom,
                .Height = 44,
                .Padding = New Padding(0, 6, 4, 0),
                .BackColor = CivicCalmTheme.ColorSurface
            }

            btnCheckUpdate = New Button With {
                .Name = "btnNav_WhatsNew",
                .Dock = DockStyle.Fill,
                .FlatStyle = FlatStyle.Flat,
                .AutoEllipsis = True,
                .UseMnemonic = False,
                .TextAlign = ContentAlignment.MiddleLeft,
                .Cursor = Cursors.Hand
            }
            btnCheckUpdate.FlatAppearance.BorderSize = 1
            RefreshWhatsNewButtonState()
            AddHandler btnCheckUpdate.Click, Async Sub()
                btnCheckUpdate.Enabled = False
                If Not _sidebarCollapsed Then btnCheckUpdate.Text = "Checking..."
                tipNav.SetToolTip(btnCheckUpdate, "Checking for updates...")
                Try
                    Await AppUpdateService.CheckAndApplyUpdateAsync(Me,
                        onChecked:=Sub()
                                       btnCheckUpdate.Enabled = True
                                       RefreshWhatsNewButtonState()
                                   End Sub,
                        onUpdateResult:=Sub(info)
                                            If info IsNot Nothing AndAlso info.Success Then
                                                ApplyUpdateAvailableIndicator(info.HasUpdate, info.LatestVersion)
                                            End If
                                        End Sub)
                Finally
                    btnCheckUpdate.Enabled = True
                    RefreshWhatsNewButtonState()
                End Try
            End Sub
            pnlSidebarFooter.Controls.Add(btnCheckUpdate)

            pnlSidebar.Controls.Add(pnlNavStack)
            pnlSidebar.Controls.Add(pnlSidebarFooter)
            pnlSidebar.Controls.Add(pnlBrand)
            pnlNavStack.BringToFront()
            Me.Controls.Add(pnlSidebar)
        End Sub

        Private Sub ToggleSidebarCollapsed()
            _sidebarCollapsed = Not _sidebarCollapsed
            UiBuffering.BeginUpdate(pnlSidebar)
            pnlSidebar.SuspendLayout()
            Try
                pnlSidebar.Width = If(_sidebarCollapsed, 56, 196)
                pnlSidebar.Padding = If(_sidebarCollapsed, New Padding(6, 10, 6, 10), New Padding(10))
                If lblBrand IsNot Nothing Then
                    lblBrand.Text = If(_sidebarCollapsed, "BTA" & vbCrLf & "OPSEC", "BTA PARLIAMENT" & vbCrLf & "OPSEC")
                    lblBrand.Font = If(_sidebarCollapsed, CivicCalmTheme.FontFieldLabel, CivicCalmTheme.FontFormTitle)
                    lblBrand.TextAlign = If(_sidebarCollapsed, ContentAlignment.MiddleCenter, ContentAlignment.MiddleLeft)
                End If
                If lblBrandSub IsNot Nothing Then lblBrandSub.Visible = Not _sidebarCollapsed
                If pnlBrand IsNot Nothing Then pnlBrand.Height = If(_sidebarCollapsed, 44, 76)
                If btnNavToggle IsNot Nothing Then
                    btnNavToggle.Width = If(_sidebarCollapsed, 44, 172)
                    btnNavToggle.Text = If(_sidebarCollapsed, ">>", "<< Collapse")
                    btnNavToggle.AccessibleName = If(_sidebarCollapsed, "Expand navigation sidebar", "Collapse navigation sidebar")
                    btnNavToggle.TextAlign = If(_sidebarCollapsed, ContentAlignment.MiddleCenter, ContentAlignment.MiddleLeft)
                    btnNavToggle.Padding = If(_sidebarCollapsed, New Padding(0), New Padding(8, 0, 0, 0))
                End If
                Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
                For i As Integer = 0 To navButtons.Count - 1
                    Dim btn = navButtons(i)
                    btn.Width = If(_sidebarCollapsed, 44, 172)
                    btn.Padding = If(_sidebarCollapsed, New Padding(0), New Padding(8, 0, 4, 0))
                    btn.ImageAlign = If(_sidebarCollapsed, ContentAlignment.MiddleCenter, ContentAlignment.MiddleLeft)
                    btn.TextImageRelation = If(_sidebarCollapsed, TextImageRelation.Overlay, TextImageRelation.ImageBeforeText)
                    If _sidebarCollapsed Then
                        btn.Text = ""
                    ElseIf i = 0 Then
                        btn.Text = If(isSecGen, "Executive Home", navNames(0))
                    ElseIf i = 2 OrElse i = 7 Then
                        ' Registry (2) and Portal Intake (7) labels and tooltips are kept in sync below.
                    Else
                        btn.Text = navNames(i)
                    End If
                Next
                If btnCheckUpdate IsNot Nothing Then
                    If btnCheckUpdate.Parent IsNot Nothing Then
                        btnCheckUpdate.Parent.Padding = If(_sidebarCollapsed, New Padding(0, 6, 0, 0), New Padding(0, 6, 4, 0))
                    End If
                    RefreshWhatsNewButtonState()
                End If
                UpdateRegistryNavBadge()
                UpdatePortalNavBadge()
                UpdateNavAccessState()
            Finally
                pnlSidebar.ResumeLayout(True)
                UiBuffering.EndUpdate(pnlSidebar)
            End Try
        End Sub

        Private Function IsPrivilegedForNav(navName As String) As Boolean
            If CurrentUser Is Nothing Then Return False
            If navName = "SG Directives" Then Return False
            Dim role = If(CurrentUser.Table.Columns.Contains("Role") AndAlso Not IsDBNull(CurrentUser("Role")), CurrentUser("Role").ToString(), "")
            If navName = "User & RFID Admin" Then
                Return RbacPolicy.IsAdminRole(role)
            End If
            If navName = "Audit Trail" Then
                Return RbacPolicy.IsAdminRole(role) OrElse role = "OSG Chief" OrElse role = RbacPolicy.ROLE_OSG_CHIEF
            End If
            Return True
        End Function

        Private Sub UpdateNavAccessState()
            If navButtons Is Nothing Then Return
            Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
            pnlSidebar?.SuspendLayout()
            Try
                For i As Integer = 0 To navButtons.Count - 1
                    Dim btn = navButtons(i)
                    Dim navName = navNames(i)
                    Dim allowed = IsPrivilegedForNav(navName)
                    If i = 0 AndAlso Not _sidebarCollapsed Then
                        Dim dashText = If(isSecGen, "Executive Home", navNames(0))
                        If btn.Text <> dashText Then btn.Text = dashText
                    ElseIf i = 2 Then
                        btn.Visible = Not isSecGen
                    ElseIf i = 3 Then
                        btn.Visible = False
                    ElseIf i = 5 OrElse i = 6 Then
                        btn.Visible = allowed
                    ElseIf i = 7 Then
                        btn.Visible = (Not isSecGen) AndAlso AppSettings.Instance.PortalSettings.PortalEnabled
                    End If
                    Dim nextBg As Color
                    Dim nextHover As Color
                    Dim nextFg As Color
                    Dim nextFont As Font
                    Dim nextBorder As Color
                    Dim nextCursor As Cursor
                    Dim iconColor As Color
                    Dim nextTip As String = Nothing
                    Dim updateTip As Boolean = False

                    If i = activeNavIndex AndAlso allowed Then
                        nextBg = CivicCalmTheme.ColorPrimary
                        nextHover = CivicCalmTheme.ColorPrimary
                        nextFg = CivicCalmTheme.ColorBadgeText
                        nextFont = CivicCalmTheme.FontFieldLabel
                        nextBorder = CivicCalmTheme.ColorPrimary
                        nextCursor = Cursors.Hand
                        iconColor = CivicCalmTheme.ColorBadgeText
                    ElseIf Not allowed Then
                        nextBg = CivicCalmTheme.ColorWell
                        nextHover = CivicCalmTheme.ColorWell
                        nextFg = CivicCalmTheme.ColorInkMuted
                        nextFont = CivicCalmTheme.FontBody
                        nextBorder = CivicCalmTheme.ColorBorder
                        nextCursor = Cursors.Default
                        iconColor = CivicCalmTheme.ColorInkMuted
                        nextTip = If(CurrentUser Is Nothing,
                            navName & " (Locked: sign in with your RFID badge)",
                            navName & " (Restricted: requires executive or administrator badge)")
                        updateTip = True
                    Else
                        nextBg = CivicCalmTheme.ColorSurface
                        nextHover = CivicCalmTheme.ColorWell
                        nextFg = CivicCalmTheme.ColorInk
                        nextFont = CivicCalmTheme.FontBody
                        nextBorder = CivicCalmTheme.ColorBorder
                        nextCursor = Cursors.Hand
                        iconColor = CivicCalmTheme.ColorInkMuted
                        If i <> 2 AndAlso i <> 7 Then
                            nextTip = If(_sidebarCollapsed, navName, Nothing)
                            updateTip = True
                        End If
                    End If

                    If btn.BackColor <> nextBg Then btn.BackColor = nextBg
                    If btn.FlatAppearance.MouseOverBackColor <> nextHover Then btn.FlatAppearance.MouseOverBackColor = nextHover
                    If btn.ForeColor <> nextFg Then btn.ForeColor = nextFg
                    If Not Object.ReferenceEquals(btn.Font, nextFont) Then btn.Font = nextFont
                    If btn.FlatAppearance.BorderColor <> nextBorder Then btn.FlatAppearance.BorderColor = nextBorder
                    If btn.Cursor <> nextCursor Then btn.Cursor = nextCursor
                    If i < navIconNames.Count Then
                        Dim nextImg = AppAssets.GetIcon(navIconNames(i), 18, iconColor)
                        If Not Object.ReferenceEquals(btn.Image, nextImg) Then btn.Image = nextImg
                    End If
                    If updateTip Then
                        Dim wantTip = If(nextTip, "")
                        If Not String.Equals(tipNav.GetToolTip(btn), wantTip, StringComparison.Ordinal) Then
                            tipNav.SetToolTip(btn, nextTip)
                        End If
                    End If
                Next
            Finally
                pnlSidebar?.ResumeLayout(False)
            End Try
        End Sub

        Private Sub SyncFeatureNavVisibility()
            If navButtons Is Nothing OrElse navButtons.Count < 8 Then Return
            Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
            navButtons(1).Visible = AppSettings.Instance.AnalyticsEnabled
            navButtons(2).Visible = Not isSecGen
            navButtons(3).Visible = False
            navButtons(7).Visible = (Not isSecGen) AndAlso AppSettings.Instance.PortalSettings.PortalEnabled
            If tmrSqlSync IsNot Nothing Then
                tmrSqlSync.Interval = AppSettings.Instance.DatabaseSettings.EffectiveSyncIntervalSeconds() * 1000 + _sqlSyncJitterMs
            End If
            If AppSettings.Instance.PortalSettings.PortalEnabled Then
                Dim pollMs = Math.Max(10, AppSettings.Instance.PortalSettings.PollIntervalSeconds) * 1000
                If tmrPortalPoll Is Nothing Then
                    tmrPortalPoll = New Timer With {.Interval = pollMs, .Enabled = True}
                    AddHandler tmrPortalPoll.Tick, Sub() OnPortalPollTick()
                Else
                    tmrPortalPoll.Interval = pollMs
                    tmrPortalPoll.Enabled = True
                End If
            ElseIf tmrPortalPoll IsNot Nothing Then
                tmrPortalPoll.Enabled = False
            End If
            If (activeNavIndex = 1 AndAlso Not navButtons(1).Visible) OrElse (activeNavIndex = 7 AndAlso Not navButtons(7).Visible) Then
                SwitchNavView(0)
            End If
        End Sub

        Private Sub SwitchNavView(index As Integer)
            If CurrentUser Is Nothing Then
                ShowLockedWorkspace()
                ReportRefusal("Sign in with a badge before opening this screen.")
                Return
            End If
            If index = 3 Then
                ReportRefusal("Directives are managed directly inside Document Details.")
                Return
            End If
            ' Admin and Audit expose every user's record (badge UIDs included) and every
            ' audit event. Evaluated per click so a logout re-gates without rebuilding the
            ' sidebar; the write actions stay gated separately at their own sites.
            Dim navName = navNames(index)
            If Not IsPrivilegedForNav(navName) Then
                ReportRefusal("Access Denied: this screen is limited to the System Administrator and the Secretary-General.")
                Return
            End If
            activeNavIndex = index
            ' The operator is now looking at the documents the badge was pointing at.
            If index = 0 OrElse index = 2 Then
                _pendingNewForMe = 0
                UpdateRegistryNavBadge()
            End If
            UpdateNavAccessState()

            ' Freeze child WM_PAINT across both layout swap and grid formatting so switching
            ' tabs paints once cleanly at final column widths instead of flashing mid-layout.
            UiBuffering.BeginUpdate(pnlContent)
            Try
                pnlContent.SuspendLayout()
                Try
                    While pnlContent.Controls.Count > 0
                        pnlContent.Controls.RemoveAt(0)
                    End While
                    Select Case index
                        Case 0 : pnlContent.Controls.Add(viewDashboard)
                        Case 1 : If viewAnalytics IsNot Nothing Then pnlContent.Controls.Add(viewAnalytics)
                        Case 2 : pnlContent.Controls.Add(viewRegistry)
                        Case 3 : pnlContent.Controls.Add(viewDirectives)
                        Case 4 : pnlContent.Controls.Add(viewSearch)
                        Case 5 : pnlContent.Controls.Add(viewAdmin)
                        Case 6 : pnlContent.Controls.Add(viewAudit)
                        Case 7 : If viewPortalIntake IsNot Nothing Then pnlContent.Controls.Add(viewPortalIntake)
                    End Select
                Finally
                    pnlContent.ResumeLayout(True)
                End Try

                ' The grid balance must measure after layout resumes: inside the suspended pass it
                ' read pre-layout bounds and cached wrong column widths until the next visit.
                RefreshActiveTabGrid()
            Finally
                UiBuffering.EndUpdate(pnlContent)
            End Try
        End Sub

        Private Sub SetupHeader()
            pnlHeader = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 86,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20, 8, 20, 8)
            }

            Dim pnlBorderBottom As New Panel With {
                .Dock = DockStyle.Bottom,
                .Height = 1,
                .BackColor = CivicCalmTheme.ColorBorder
            }
            pnlHeader.Controls.Add(pnlBorderBottom)

            Dim tblHeader As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tblHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 60.0F))
            tblHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 40.0F))
            tblHeader.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim pnlHeaderBrand As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            pnlHeaderBrand.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 74.0F))
            pnlHeaderBrand.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            pnlHeaderBrand.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim picHeaderLogo = AppAssets.CreateLogoPictureBox(64)
            picHeaderLogo.Anchor = AnchorStyles.Left
            picHeaderLogo.Margin = New Padding(0, 0, 10, 0)

            Dim pnlTitles As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .Margin = New Padding(0),
                .Padding = New Padding(0, 8, 0, 0),
                .BackColor = CivicCalmTheme.ColorSurface
            }

            lblTitle = New Label With {
                .Text = "OFFICE OF THE PARLIAMENT SECRETARY (OPSEC) : DOCUMENT TRACKING DESK",
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .AutoEllipsis = True,
                .Margin = New Padding(0, 0, 0, 4)
            }

            lblUserBadge = New Label With {
                .Text = "[ RFID Logged Out: Access Restricted ]",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorDanger,
                .AutoSize = True,
                .AutoEllipsis = True,
                .Margin = New Padding(0)
            }

            pnlTitles.Controls.AddRange(New Control() {lblTitle, lblUserBadge})
            pnlHeaderBrand.Controls.Add(picHeaderLogo, 0, 0)
            pnlHeaderBrand.Controls.Add(pnlTitles, 1, 0)

            Dim pnlAuthActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            btnLogout = CivicCalmTheme.CreateIconButton("&Logout", "sign-out", margin:=New Padding(8, 14, 0, 0))
            AddHandler btnLogout.Click, Sub() AuthenticateUser("")

            btnScanRFID = CivicCalmTheme.CreateIconButton("&Sign In", "identification-card", 18, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 14, 0, 0))
            AddHandler btnScanRFID.Click, Sub() ShowRFIDLoginDialog()

            pnlAuthActions.Controls.AddRange(New Control() {btnLogout, btnScanRFID})

            tblHeader.Controls.Add(pnlHeaderBrand, 0, 0)
            tblHeader.Controls.Add(pnlAuthActions, 1, 0)
            pnlHeader.Controls.Add(tblHeader)
            tblHeader.BringToFront()
            Me.Controls.Add(pnlHeader)
            UpdateAuthChrome()
        End Sub

        Private Sub UpdateAuthChrome()
            Dim signedIn = (CurrentUser IsNot Nothing)
            If btnLogout IsNot Nothing Then btnLogout.Visible = signedIn
            If btnScanRFID IsNot Nothing Then
                If signedIn Then
                    btnScanRFID.Text = "Switch &Badge"
                    btnScanRFID.BackColor = CivicCalmTheme.ColorWell
                    btnScanRFID.ForeColor = CivicCalmTheme.ColorInk
                    btnScanRFID.FlatAppearance.BorderSize = 1
                    btnScanRFID.FlatAppearance.BorderColor = CivicCalmTheme.ColorBorder
                    btnScanRFID.Image = AppAssets.GetIcon("identification-card", 18, CivicCalmTheme.ColorInk)
                Else
                    btnScanRFID.Text = "&Sign In"
                    btnScanRFID.BackColor = CivicCalmTheme.ColorPrimary
                    btnScanRFID.ForeColor = Color.White
                    btnScanRFID.FlatAppearance.BorderSize = 0
                    btnScanRFID.Image = AppAssets.GetIcon("identification-card", 18, Color.White)
                End If
            End If
            If pnlSidebar IsNot Nothing Then pnlSidebar.Visible = signedIn
            UpdateWorkflowActionChrome(signedIn)
            UpdateNavAccessState()
            If Not signedIn Then
                ShowLockedWorkspace()
            ElseIf pnlContent IsNot Nothing AndAlso (pnlContent.Controls.Count = 0 OrElse pnlContent.Controls.Contains(viewLocked)) Then
                SwitchNavView(0)
            End If
        End Sub

        Private Sub UpdateWorkflowActionChrome(signedIn As Boolean)
            Dim canCreate = signedIn AndAlso SessionManager.SignedInActorHasPermission(CurrentStaffUserId(), RbacPolicy.DOC_CREATE)
            Dim canRoute = signedIn AndAlso SessionManager.SignedInActorHasPermission(CurrentStaffUserId(), RbacPolicy.DOC_ROUTE)
            Dim isSecGen = signedIn AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())

            If btnDashNewDoc IsNot Nothing Then btnDashNewDoc.Visible = canCreate
            If btnRouteSelected IsNot Nothing Then btnRouteSelected.Visible = canRoute
            If btnRouteRegistrySelected IsNot Nothing Then btnRouteRegistrySelected.Visible = canRoute
            If btnSearchRoute IsNot Nothing Then btnSearchRoute.Visible = canRoute

            If btnRegister IsNot Nothing Then btnRegister.Enabled = canCreate
            If lblRegistryAccessNotice IsNot Nothing Then
                lblRegistryAccessNotice.Visible = isSecGen
                lblRegistryAccessNotice.Text = If(isSecGen, "Secretary-General oversees and approves documents; section staff handle registration.", "")
            End If
            If btnPortalImportSelected IsNot Nothing Then
                btnPortalImportSelected.Enabled = (_portalSubmissions IsNot Nothing AndAlso _portalSubmissions.Count > 0) AndAlso CanCurrentUserImportPortal()
            End If
        End Sub

        Public Sub PopulateStaffDropdowns()
            ' The replay worker mutates the Users table under the store lock; snapshot the
            ' names under the same lock so the UI enumeration cannot race a row insertion.
            Dim staffNames As New List(Of String)()
            SyncLock EmbeddedDB.SyncRoot
                For Each row As DataRow In EmbeddedDB.DataSet.Tables("Users").Rows
                    staffNames.Add(row("FullName").ToString())
                Next
            End SyncLock

            Dim currentName = If(CurrentUser IsNot Nothing, CurrentUser("FullName").ToString(), Nothing)
            SyncComboStaffItems(cmbAssignedStaff, staffNames, currentName)
            SyncComboStaffItems(cmbDirAssign, staffNames, Nothing)
        End Sub

        Private Shared Sub SyncComboStaffItems(cmb As ComboBox, items As List(Of String), fallbackSelection As String)
            If cmb Is Nothing Then Return
            Dim same As Boolean = (cmb.Items.Count = items.Count)
            If same Then
                For i As Integer = 0 To items.Count - 1
                    If Not String.Equals(cmb.Items(i).ToString(), items(i), StringComparison.Ordinal) Then
                        same = False
                        Exit For
                    End If
                Next
            End If

            Dim prev = If(cmb.SelectedItem, "").ToString()
            If Not same Then
                cmb.BeginUpdate()
                Try
                    cmb.Items.Clear()
                    For Each name As String In items
                        cmb.Items.Add(name)
                    Next
                Finally
                    cmb.EndUpdate()
                End Try
            End If

            Dim idx = If(Not String.IsNullOrEmpty(prev), cmb.Items.IndexOf(prev), -1)
            If idx < 0 AndAlso Not String.IsNullOrEmpty(fallbackSelection) Then
                idx = cmb.Items.IndexOf(fallbackSelection)
            End If
            If idx >= 0 Then
                If cmb.SelectedIndex <> idx Then cmb.SelectedIndex = idx
            ElseIf cmb.Items.Count > 0 AndAlso cmb.SelectedIndex <> 0 Then
                cmb.SelectedIndex = 0
            End If
        End Sub

        Private Sub ApplyCardBorder(pnl As Panel)
            AddHandler pnl.Resize, Sub(s As Object, e As EventArgs) pnl.Invalidate()
            AddHandler pnl.Paint, Sub(s As Object, pe As PaintEventArgs)
                                      ControlPaint.DrawBorder(pe.Graphics, pnl.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                  End Sub
        End Sub

        Private Function CreateGridWatermark(parent As Control) As Label
            Dim lbl As New Label With {
                .Text = "No documents match the current filter criteria. Press Alt+C to clear filters.",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .TextAlign = ContentAlignment.MiddleCenter,
                .Dock = DockStyle.Fill,
                .Visible = False,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            ' While the label doubles as the DESIGN 4.3 error banner, clicking it reruns the
            ' registered retry action when a load failed.
            AddHandler lbl.Click, Sub()
                                      If activeViewRetry IsNot Nothing Then
                                          TryRetryActiveView()
                                      End If
                                  End Sub
            parent.Controls.Add(lbl)
            Return lbl
        End Function

        Friend Sub ApplyUpdateAvailableIndicator(hasUpdate As Boolean, Optional latestVersion As String = "")
            _hasAvailableUpdate = hasUpdate
            _availableUpdateVersion = If(hasUpdate, If(latestVersion, "").Trim(), "")
            RefreshWhatsNewButtonState()
        End Sub

        Private Sub RefreshWhatsNewButtonState()
            If btnCheckUpdate Is Nothing OrElse btnCheckUpdate.IsDisposed Then Return

            Dim tagLabel = AppUpdateService.FormatTagLabel(_availableUpdateVersion)
            If _hasAvailableUpdate Then
                btnCheckUpdate.BackColor = CivicCalmTheme.ColorBadgeReceivedBg
                btnCheckUpdate.ForeColor = CivicCalmTheme.ColorBadgeText
                btnCheckUpdate.Font = CivicCalmTheme.FontFieldLabel
                btnCheckUpdate.FlatAppearance.BorderColor = CivicCalmTheme.ColorBadgeReceivedBg
                btnCheckUpdate.FlatAppearance.MouseOverBackColor = CivicCalmTheme.ColorWarning
                btnCheckUpdate.Image = AppAssets.GetIcon("sparkle", 18, CivicCalmTheme.ColorBadgeText)
                btnCheckUpdate.Text = If(_sidebarCollapsed, "", If(String.IsNullOrWhiteSpace(tagLabel), "Update Ready", $"Update {tagLabel}"))
                btnCheckUpdate.AccessibleName = If(String.IsNullOrWhiteSpace(tagLabel), "What's New - Update Available", $"What's New - Update Available ({tagLabel})")
                tipNav.SetToolTip(btnCheckUpdate, If(String.IsNullOrWhiteSpace(tagLabel), "Update available. Click to review and install.", $"Update available ({tagLabel}). Click to review and install."))
            Else
                btnCheckUpdate.BackColor = CivicCalmTheme.ColorSurface
                btnCheckUpdate.ForeColor = CivicCalmTheme.ColorInk
                btnCheckUpdate.Font = CivicCalmTheme.FontBody
                btnCheckUpdate.FlatAppearance.BorderColor = CivicCalmTheme.ColorBorder
                btnCheckUpdate.FlatAppearance.MouseOverBackColor = CivicCalmTheme.ColorWell
                btnCheckUpdate.Image = AppAssets.GetIcon("sparkle", 18, CivicCalmTheme.ColorInkMuted)
                btnCheckUpdate.Text = If(_sidebarCollapsed, "", "What's New")
                btnCheckUpdate.AccessibleName = "What's New and Updates"
                tipNav.SetToolTip(btnCheckUpdate, If(_sidebarCollapsed, "What's New & Updates", Nothing))
            End If

            btnCheckUpdate.ImageAlign = If(_sidebarCollapsed, ContentAlignment.MiddleCenter, ContentAlignment.MiddleLeft)
            btnCheckUpdate.TextImageRelation = If(_sidebarCollapsed, TextImageRelation.Overlay, TextImageRelation.ImageBeforeText)
            btnCheckUpdate.Padding = If(_sidebarCollapsed, New Padding(0), New Padding(8, 0, 4, 0))
        End Sub

        Private Async Sub CheckForUpdatesOnStartupAsync()
            Try
                Dim info = Await AppUpdateService.CheckUpdateInfoAsync()
                If info Is Nothing OrElse Not info.Success OrElse Me.IsDisposed Then Return
                Dim apply As Action = Sub()
                                          If Not Me.IsDisposed Then
                                              ApplyUpdateAvailableIndicator(info.HasUpdate, info.LatestVersion)
                                          End If
                                      End Sub
                If Me.InvokeRequired Then
                    Me.Invoke(apply)
                Else
                    apply()
                End If
            Catch
                ' Startup update check is best-effort and stays silent when offline.
            End Try
        End Sub

        Private Sub SetupLockedView()
            viewLocked = New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(24)
            }

            Dim centerGrid As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 3,
                .RowCount = 3,
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            centerGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            centerGrid.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            centerGrid.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 50.0F))
            centerGrid.RowStyles.Add(New RowStyle(SizeType.Percent, 45.0F))
            centerGrid.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            centerGrid.RowStyles.Add(New RowStyle(SizeType.Percent, 55.0F))

            Dim pnlCard As New Panel With {
                .Width = CInt(Dpi(480.0F)),
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .MinimumSize = New Size(CInt(Dpi(480.0F)), 0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            ApplyCardBorder(pnlCard)

            Dim accentStrip As New Panel With {
                .Dock = DockStyle.Top,
                .Height = 4,
                .BackColor = CivicCalmTheme.ColorPrimary
            }

            Dim cardLayout As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .RowCount = 3,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(28, 24, 28, 26),
                .Margin = New Padding(0)
            }
            cardLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            cardLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            cardLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            cardLayout.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            Dim hdrRow As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 0, 0, 12)
            }
            hdrRow.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            hdrRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            hdrRow.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            Dim picSeal = AppAssets.CreateLogoPictureBox(42)
            picSeal.Anchor = AnchorStyles.Left Or AnchorStyles.Top
            picSeal.Margin = New Padding(0, 2, 14, 0)

            Dim hdrText As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            Dim lblEyebrow As New Label With {
                .Text = "OFFICE OF THE PARLIAMENT SECRETARY (OPSEC)",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 2)
            }
            Dim lblHeading As New Label With {
                .Text = "RFID Authentication Required",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Margin = New Padding(0)
            }
            hdrText.Controls.AddRange(New Control() {lblEyebrow, lblHeading})
            hdrRow.Controls.Add(picSeal, 0, 0)
            hdrRow.Controls.Add(hdrText, 1, 0)

            Dim lblBody As New Label With {
                .Text = "Tap your assigned RFID smart card badge on the reader or choose Sign In below to open your authorized workspace.",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(CInt(Dpi(420.0F)), 0),
                .Margin = New Padding(0, 0, 0, 18)
            }
            Dim btnSignInCard = CivicCalmTheme.CreateIconButton("&Sign In with RFID Badge", "identification-card", 18, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0), tabIndex:=0)
            AddHandler btnSignInCard.Click, Sub() ShowRFIDLoginDialog()

            cardLayout.Controls.Add(hdrRow, 0, 0)
            cardLayout.Controls.Add(lblBody, 0, 1)
            cardLayout.Controls.Add(btnSignInCard, 0, 2)
            pnlCard.Controls.Add(cardLayout)
            pnlCard.Controls.Add(accentStrip)
            cardLayout.BringToFront()
            centerGrid.Controls.Add(pnlCard, 1, 1)
            viewLocked.Controls.Add(centerGrid)
        End Sub

        Private Sub ShowLockedWorkspace()
            If pnlContent Is Nothing OrElse viewLocked Is Nothing Then Return
            activeNavIndex = 0
            If pnlContent.Controls.Count = 1 AndAlso Object.ReferenceEquals(pnlContent.Controls(0), viewLocked) Then Return
            UiBuffering.BeginUpdate(pnlContent)
            Try
                pnlContent.SuspendLayout()
                Try
                    While pnlContent.Controls.Count > 0
                        pnlContent.Controls.RemoveAt(0)
                    End While
                    pnlContent.Controls.Add(viewLocked)
                Finally
                    pnlContent.ResumeLayout(True)
                End Try
            Finally
                UiBuffering.EndUpdate(pnlContent)
            End Try
        End Sub
    End Class
End Namespace
