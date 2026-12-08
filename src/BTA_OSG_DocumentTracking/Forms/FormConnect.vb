Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports Microsoft.Data.SqlClient

Namespace BTA_OSG
    ''' <summary>
    ''' The one setup surface, connect-first: a seat types the shared password and the
    ''' scan finds the server. "Set up this server" exists only where a local SQL Server
    ''' answered but rejected the login, because provisioning can only run on the
    ''' machine that hosts the instance.
    ''' </summary>
    Public Class FormConnect
        Inherits Form

        ' The login every workgroup seat shares; the password typed here is the only
        ' secret an operator ever needs. SQL-auth only: workgroup seats cannot carry
        ' Windows credentials to the server.
        Friend Const AppLoginName As String = "bta_app"
        ' The catalog name's one literal lives in DatabaseProvisioner.AppDatabaseName.

        ' The published demo key is refused so a repo reader cannot reach the intake
        ' queue; an empty one would leave the portal API open too.
        Private Const PublishedDemoBridgeKey As String = "4e5a9b71f92e482db591c890a82b9a714e5a9b71f92e482db591c890a82b9a71"

        ' The built-in portal server answers on one fixed local port; the desktop never
        ' points anywhere else, so the URL is a constant, not a field.
        Friend Const LocalPortalBaseUrl As String = "http://localhost:8085"

        Private _busy As Boolean = False
        Private _advancedVisible As Boolean = False
        Private _probeServer As String = ""
        Private _justPrepared As Boolean = False
        Private _switchingFromDemo As Boolean = False
        Private _startedPortal As Boolean = False
        Private _startedAnalytics As Boolean = True
        Private _startedSyncInterval As Integer = 0

        Private Const TargetClientWidth As Integer = 680

        Private pnlRoot As TableLayoutPanel
        Private pnlFooter As FlowLayoutPanel
        Private lblStatus As Label
        Private txtPassword As TextBox
        Private btnConnect As Button
        Private btnPrepare As Button
        Private lnkOptions As LinkLabel
        Private lnkDemo As LinkLabel
        Private pnlAdvanced As Panel
        Private txtServer As TextBox
        Private txtPort As TextBox
        Private txtScansFolder As TextBox
        Private btnBrowseScans As Button
        Private txtBrevoApiKey As TextBox
        Private txtBrevoSenderEmail As TextBox
        Private txtBrevoSenderName As TextBox
        Private chkPortal As CheckBox
        Private chkAnalytics As CheckBox
        Private btnClose As Button

        Public Sub New()
            InitializeForm()
            LoadCurrentSettings()
        End Sub

        ''' <summary>
        ''' FormConnect rewrites the SQL connection string and the portal switch, so once a
        ''' workstation is configured it must not open without a System Administrator badge.
        ''' First-run (unconfigured) stays open so a fresh install can be set up at all.
        ''' </summary>
        Public Shared Function AuthorizeConfiguredChange() As Boolean
            If Not AppSettings.Instance.IsConfigured Then Return True
            Using dlg As New FormLogin()
                If dlg.ShowDialog() <> DialogResult.OK OrElse String.IsNullOrWhiteSpace(dlg.ScannedUID) Then Return False
                Dim auth = AuthorizeSetupBadge(dlg.ScannedUID)
                If Not auth.Authorized Then
                    MessageBox.Show(auth.Message, auth.Title, MessageBoxButtons.OK, auth.Icon)
                    Return False
                End If
                Return True
            End Using
        End Function

        Friend Shared Function AuthorizeSetupBadge(rawUid As String) As (Authorized As Boolean, Title As String, Message As String, Icon As MessageBoxIcon)
            Dim cleanUid = EmbeddedDB.SanitizeCardUid(rawUid)
            If cleanUid.Length = 0 Then
                Return (False, "Access Denied", "Please tap a physical RFID card.", MessageBoxIcon.Warning)
            End If
            If EmbeddedDB.IsTerminalLockedOut() Then
                Return (False, "Security Lockout", "Terminal is temporarily locked out due to repeated failed RFID reads.", MessageBoxIcon.Error)
            End If

            Dim maskedUid = EmbeddedDB.MaskUid(cleanUid)
            Dim user = EmbeddedDB.AuthenticateRFID(cleanUid)
            If user Is Nothing AndAlso Program.IsDatabaseConnected AndAlso AppStartup.UserRepo IsNot Nothing Then
                Try
                    Dim serverUser = AppStartup.UserRepo.GetByCardPublicID(cleanUid)
                    If serverUser IsNot Nothing Then
                        If Program.Coordinator IsNot Nothing Then Program.Coordinator.RefreshFromServer("Users")
                        user = EmbeddedDB.AuthenticateRFID(cleanUid)
                    Else
                        Dim ownerId = AppStartup.UserRepo.GetCardOwnerUserId(cleanUid)
                        AppStartup.UserRepo.RecordFailedAttempt(maskedUid, ownerId, "Station setup unrecognized badge", AppSettings.Instance.RfidSettings.LockoutThreshold)
                    End If
                Catch
                End Try
            End If

            If user Is Nothing Then
                Return (False, "Access Denied", "Unrecognized card. Station setup requires a System Administrator badge.", MessageBoxIcon.Warning)
            End If

            Dim userId As Integer = If(user.Table.Columns.Contains("UserID") AndAlso Not IsDBNull(user("UserID")), Convert.ToInt32(user("UserID")), 0)
            If user.Table.Columns.Contains("IsLocked") AndAlso Not IsDBNull(user("IsLocked")) AndAlso Convert.ToBoolean(user("IsLocked")) Then
                If Program.IsDatabaseConnected AndAlso AppStartup.UserRepo IsNot Nothing AndAlso userId > 0 Then
                    Try
                        AppStartup.UserRepo.RecordFailedAttempt(maskedUid, userId, "Station setup locked badge", AppSettings.Instance.RfidSettings.LockoutThreshold)
                    Catch
                    End Try
                End If
                EmbeddedDB.LogAudit(user("FullName").ToString(), "Denied station setup change (account locked) [Card: " & maskedUid & "]", userId:=userId, actionType:="LOGIN_LOCKED")
                Return (False, "Access Denied", "This account is locked after repeated failed badge reads. Ask a System Administrator to unlock it.", MessageBoxIcon.Warning)
            End If

            Dim role = user("Role").ToString()
            If Not RbacPolicy.IsAdminRole(role) Then
                If Program.IsDatabaseConnected AndAlso AppStartup.UserRepo IsNot Nothing AndAlso userId > 0 Then
                    Try
                        AppStartup.UserRepo.RecordFailedAttempt(maskedUid, userId, "Station setup non-admin role", AppSettings.Instance.RfidSettings.LockoutThreshold)
                    Catch
                    End Try
                End If
                EmbeddedDB.LogAudit(user("FullName").ToString(), "Denied station setup change (role: " & role & ")", userId:=userId, actionType:="SETUP_DENIED")
                Return (False, "Access Denied", "Only the Secretary-General (or System Administrator) may change station configuration.", MessageBoxIcon.Warning)
            End If

            EmbeddedDB.LogAudit(user("FullName").ToString(), "Authorized station setup change", userId:=userId, actionType:="SETUP_AUTHORIZED")
            Return (True, "Authorized", "", MessageBoxIcon.Information)
        End Function

        Private Function Dpi(v As Single) As Single
            Return v * DeviceDpi / 96.0F
        End Function

        Private Sub SyncFormSize()
            If pnlRoot Is Nothing OrElse pnlFooter Is Nothing Then Return
            Dim targetW = CInt(Dpi(TargetClientWidth))
            Me.ClientSize = New Size(targetW, CInt(Dpi(350.0F)))
            pnlRoot.PerformLayout()
            Dim pref = pnlRoot.GetPreferredSize(New Size(targetW, 0))
            Dim footerH = pnlFooter.GetPreferredSize(New Size(targetW, 0)).Height
            Me.ClientSize = New Size(targetW, Math.Max(CInt(Dpi(340.0F)), pref.Height + footerH + 8))
        End Sub

        Private Sub InitializeForm()
            AppAssets.ApplyFormIcon(Me)
            Me.Text = "BTA OPSEC Document Tracking : Connect"
            Me.StartPosition = FormStartPosition.CenterScreen
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody
            Me.ClientSize = New Size(CInt(Dpi(TargetClientWidth)), CInt(Dpi(350.0F)))

            pnlRoot = New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .Padding = New Padding(20, 18, 20, 8)
            }
            For i As Integer = 0 To 5
                pnlRoot.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            Next
            ' The filler row absorbs the slack between the content and the bottom-docked
            ' footer, so neither height can clip a row.
            pnlRoot.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            ' Section 1: Header
            Dim pnlHeader As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .ColumnCount = 2
            }
            pnlHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, Dpi(58.0F)))
            pnlHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            Dim picLogo = AppAssets.CreateLogoPictureBox(48)
            picLogo.Anchor = AnchorStyles.Left
            picLogo.Margin = New Padding(0, 0, 10, 0)
            Dim pnlHeaderText As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .Padding = New Padding(0, 4, 0, 0)
            }
            Dim lblTitle As New Label With {
                .Text = "Connect to the OPSEC Database",
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Top,
                .AutoSize = True
            }
            Dim lblSubtitle As New Label With {
                .Text = "One shared password. The scan finds the office server for you.",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .AutoSize = True
            }
            pnlHeaderText.Controls.AddRange(New Control() {lblSubtitle, lblTitle})
            pnlHeader.Controls.Add(picLogo, 0, 0)
            pnlHeader.Controls.Add(pnlHeaderText, 1, 0)

            ' Section 2: Status line. Every state message names the cause and the next
            ' action; the minimum height reserves two wrapped lines so the dialog does
            ' not jump when a longer message arrives.
            lblStatus = New Label With {
                .Text = "",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = False,
                .Dock = DockStyle.Fill,
                .Height = CInt(Dpi(44.0F)),
                .Margin = New Padding(0, 10, 0, 0)
            }

            ' Section 3: The password is the only always-visible input. Username and
            ' database are constants of the product, not decisions for the operator.
            Dim pnlPassword As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .ColumnCount = 2,
                .Padding = New Padding(0, 8, 0, 0)
            }
            pnlPassword.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, Dpi(198.0F)))
            pnlPassword.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            Dim lblPassword As New Label With {
                .Text = "Shared password:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Anchor = AnchorStyles.Left,
                .Margin = New Padding(0, 2, 8, 2)
            }
            txtPassword = New TextBox With {
                .Dock = DockStyle.Fill,
                .UseSystemPasswordChar = True,
                .Margin = New Padding(0, 2, 0, 2),
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .BorderStyle = BorderStyle.FixedSingle,
                .TabIndex = 0
            }
            pnlPassword.Controls.Add(lblPassword, 0, 0)
            pnlPassword.Controls.Add(txtPassword, 1, 0)

            ' Section 4: Actions. Connect both tests and saves; there is no second step.
            Dim pnlActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .Padding = New Padding(0, 10, 0, 0)
            }
            btnConnect = CivicCalmTheme.CreateIconButton("&Connect", "check", backColor:=CivicCalmTheme.ColorPrimary, tabIndex:=1)
            AddHandler btnConnect.Click, AddressOf OnConnect

            ' Hidden until a probe fails against this machine's own SQL Server: on a
            ' seat the button never appears, so nobody is asked to administer a server.
            btnPrepare = CivicCalmTheme.CreateIconButton("Set &up this server", "gear", margin:=New Padding(10, 0, 0, 0), tabIndex:=2, visible:=False)
            AddHandler btnPrepare.Click, AddressOf OnPrepareServer
            pnlActions.Controls.Add(btnConnect)
            pnlActions.Controls.Add(btnPrepare)

            ' Section 5: The two escapes. Options covers a scan that cannot find the
            ' server; demo covers an office with no server yet at all.
            Dim pnlLinks As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .Padding = New Padding(0, 8, 0, 0)
            }
            lnkOptions = New LinkLabel With {
                .Text = "Server address and other settings",
                .AutoSize = True,
                .LinkColor = CivicCalmTheme.ColorInfo,
                .ActiveLinkColor = CivicCalmTheme.ColorPrimary,
                .VisitedLinkColor = CivicCalmTheme.ColorInfo,
                .Cursor = Cursors.Hand,
                .Margin = New Padding(0, 3, 18, 0),
                .TabIndex = 3
            }
            AddHandler lnkOptions.LinkClicked, Sub() ToggleAdvanced()
            lnkDemo = New LinkLabel With {
                .Text = "Run without a server (demo mode)",
                .AutoSize = True,
                .LinkColor = CivicCalmTheme.ColorInfo,
                .ActiveLinkColor = CivicCalmTheme.ColorPrimary,
                .VisitedLinkColor = CivicCalmTheme.ColorInfo,
                .Cursor = Cursors.Hand,
                .Margin = New Padding(0, 3, 0, 0),
                .TabIndex = 4
            }
            AddHandler lnkDemo.LinkClicked, AddressOf OnDemoLink
            pnlLinks.Controls.Add(lnkOptions)
            pnlLinks.Controls.Add(lnkDemo)

            ' Section 6: Collapsed options. The rare paths live here: a typed address,
            ' the scans sync folder, and the portal intake settings.
            pnlAdvanced = New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Visible = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(14),
                .Margin = New Padding(0, 12, 0, 0)
            }
            AddHandler pnlAdvanced.Resize, Sub() pnlAdvanced.Invalidate()
            AddHandler pnlAdvanced.Paint, Sub(s, e)
                                              ControlPaint.DrawBorder(e.Graphics, pnlAdvanced.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                          End Sub
            BuildAdvancedFields()

            ' Section 7: Footer, docked to the bottom of the form rather than living in
            ' the content table, so it stays put at both heights.
            pnlFooter = New FlowLayoutPanel With {
                .Dock = DockStyle.Bottom,
                .AutoSize = True,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .Padding = New Padding(20, 8, 20, 12)
            }
            btnClose = CivicCalmTheme.CreateIconButton("C&lose", "x", 14, tabIndex:=30)
            AddHandler btnClose.Click, Sub()
                                           Me.DialogResult = DialogResult.Cancel
                                           Me.Close()
                                       End Sub
            pnlFooter.Controls.Add(btnClose)

            pnlRoot.Controls.Add(pnlHeader, 0, 0)
            pnlRoot.Controls.Add(lblStatus, 0, 1)
            pnlRoot.Controls.Add(pnlPassword, 0, 2)
            pnlRoot.Controls.Add(pnlActions, 0, 3)
            pnlRoot.Controls.Add(pnlLinks, 0, 4)
            pnlRoot.Controls.Add(pnlAdvanced, 0, 5)

            ' Fill added before the bottom-docked footer: the docking engine processes
            ' the last control first, so the footer claims its strip and the root fills
            ' the rest.
            Me.Controls.Add(pnlRoot)
            Me.Controls.Add(pnlFooter)
            Me.AcceptButton = btnConnect
            Me.CancelButton = btnClose
            Me.ActiveControl = txtPassword
            SyncFormSize()
        End Sub

        Private Sub BuildAdvancedFields()
            ' Field rows live in a table with AutoSize labels and a consistent label column
            ' so captions never clip at 100%, 125%, or 150% DPI scaling.
            Dim tbl As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ColumnCount = 4
            }
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, Dpi(190.0F)))
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 62.0F))
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 38.0F))

            Dim FieldLabel = Function(text As String, font As Font, color As Color) As Label
                                 Return New Label With {
                                     .Text = text,
                                     .Font = font,
                                     .ForeColor = color,
                                     .AutoSize = True,
                                     .Anchor = AnchorStyles.Left,
                                     .Margin = New Padding(0, 4, 10, 4)
                                 }
                             End Function

            Dim NewInput = Function(text As String, tabIndex As Integer) As TextBox
                               Return New TextBox With {
                                   .Text = text,
                                   .TabIndex = tabIndex,
                                   .Dock = DockStyle.Fill,
                                   .Margin = New Padding(0, 3, 0, 3),
                                   .BackColor = CivicCalmTheme.ColorSurface,
                                   .ForeColor = CivicCalmTheme.ColorInk,
                                   .BorderStyle = BorderStyle.FixedSingle
                               }
                           End Function

            Dim r As Integer = 0

            Dim lblAdvancedTitle As New Label With {
                .Text = "SERVER ADDRESS && OTHER SETTINGS",
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 8)
            }
            tbl.Controls.Add(lblAdvancedTitle, 0, r)
            tbl.SetColumnSpan(lblAdvancedTitle, 4)
            r += 1

            txtServer = NewInput("", 10)
            txtServer.Margin = New Padding(0, 3, 12, 3)
            txtPort = NewInput("1433", 11)
            tbl.Controls.Add(FieldLabel("Server Address:", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 0, r)
            tbl.Controls.Add(txtServer, 1, r)
            tbl.Controls.Add(FieldLabel("Port:", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 2, r)
            tbl.Controls.Add(txtPort, 3, r)
            r += 1

            ' One optional-features row: the portal checkbox is the whole portal surface
            ' (the local server always answers on the same port and the bridge key
            ' generates itself), and analytics hides its own nav entry when unchecked.
            Dim pnlFeatures As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Margin = New Padding(0, 6, 0, 6),
                .BackColor = Color.Transparent
            }
            chkPortal = New CheckBox With {
                .Text = "Enable Citizen Web Portal Intake",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Margin = New Padding(0, 4, 20, 0),
                .TabIndex = 14
            }
            chkAnalytics = New CheckBox With {
                .Text = "Show Data Analytics",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Checked = True,
                .Margin = New Padding(0, 4, 0, 0),
                .TabIndex = 15
            }
            pnlFeatures.Controls.Add(chkPortal)
            pnlFeatures.Controls.Add(chkAnalytics)
            tbl.Controls.Add(pnlFeatures, 0, r)
            tbl.SetColumnSpan(pnlFeatures, 4)
            r += 1

            ' Where this PC's Google Drive keeps office scans: an attached scan is copied
            ' here so Drive for Desktop uploads it and every synced desk previews the same
            ' path. Empty keeps attachments as plain picked paths.
            Dim pnlScansPicker As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 2,
                .Margin = New Padding(0)
            }
            pnlScansPicker.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            pnlScansPicker.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            txtScansFolder = NewInput("", 16)
            txtScansFolder.PlaceholderText = "e.g. G:\My Drive\OPSEC Scans"
            txtScansFolder.Margin = New Padding(0, 3, 6, 3)
            btnBrowseScans = CivicCalmTheme.CreateIconButton("&Browse...", "folder-open", 14, minHeight:=26, margin:=New Padding(0, 2, 0, 2), tabIndex:=17)
            btnBrowseScans.Padding = New Padding(6, 0, 8, 0)
            AddHandler btnBrowseScans.Click, AddressOf OnBrowseScansFolder
            pnlScansPicker.Controls.Add(txtScansFolder, 0, 0)
            pnlScansPicker.Controls.Add(btnBrowseScans, 1, 0)

            tbl.Controls.Add(FieldLabel("Scans folder (Google Drive):", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 0, r)
            tbl.Controls.Add(pnlScansPicker, 1, r)
            tbl.SetColumnSpan(pnlScansPicker, 3)
            r += 1

            Dim lblScansHint As New Label With {
                .Text = "Copies picked PDFs to this local Google Drive sync folder (does not generate a drive.google.com link).",
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(CInt(Dpi(410.0F)), 0),
                .Margin = New Padding(0, 0, 0, 6)
            }
            tbl.Controls.Add(lblScansHint, 1, r)
            tbl.SetColumnSpan(lblScansHint, 3)
            r += 1

            txtBrevoApiKey = NewInput("", 18)
            txtBrevoApiKey.PlaceholderText = "xkeysib-..."
            tbl.Controls.Add(FieldLabel("Portal Brevo API key:", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 0, r)
            tbl.Controls.Add(txtBrevoApiKey, 1, r)
            tbl.SetColumnSpan(txtBrevoApiKey, 3)
            r += 1

            txtBrevoSenderEmail = NewInput("", 19)
            txtBrevoSenderEmail.PlaceholderText = "records@example.gov.ph"
            tbl.Controls.Add(FieldLabel("Portal sender email:", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 0, r)
            tbl.Controls.Add(txtBrevoSenderEmail, 1, r)
            tbl.SetColumnSpan(txtBrevoSenderEmail, 3)
            r += 1

            txtBrevoSenderName = NewInput("BTA OSG Records Section", 20)
            tbl.Controls.Add(FieldLabel("Portal sender name:", CivicCalmTheme.FontFieldLabel, CivicCalmTheme.ColorInk), 0, r)
            tbl.Controls.Add(txtBrevoSenderName, 1, r)
            tbl.SetColumnSpan(txtBrevoSenderName, 3)

            AddHandler chkPortal.CheckedChanged, Sub() UpdatePortalEmailFieldState()

            pnlAdvanced.Controls.Add(tbl)
        End Sub

        Private Sub OnBrowseScansFolder(sender As Object, e As EventArgs)
            Using fbd As New FolderBrowserDialog()
                fbd.Description = "Select local Google Drive for Desktop sync folder for scanned PDFs"
                fbd.UseDescriptionForTitle = True
                Dim current = txtScansFolder.Text.Trim()
                If Not String.IsNullOrWhiteSpace(current) AndAlso System.IO.Directory.Exists(current) Then
                    fbd.InitialDirectory = current
                End If
                If fbd.ShowDialog(Me) = DialogResult.OK AndAlso Not String.IsNullOrWhiteSpace(fbd.SelectedPath) Then
                    txtScansFolder.Text = fbd.SelectedPath
                End If
            End Using
        End Sub

        Private Sub LoadCurrentSettings()
            Dim s = AppSettings.Instance
            _startedPortal = s.PortalSettings.PortalEnabled
            _startedAnalytics = s.AnalyticsEnabled
            _startedSyncInterval = s.DatabaseSettings.EffectiveSyncIntervalSeconds()
            txtScansFolder.Text = s.PdfLinkSettings.ScansFolder

            ' The saved address is offered whether or not the station is currently using it:
            ' switching to demo mode keeps the connection string, and making an operator retype
            ' a server the station already knew is how a demo-to-office switch stalls.
            If s.IsConfigured Then
                Try
                    Dim b As New SqlConnectionStringBuilder(s.DatabaseSettings.ConnectionString)
                    Dim srv = b.DataSource
                    If srv.StartsWith("tcp:", StringComparison.OrdinalIgnoreCase) Then srv = srv.Substring(4)
                    Dim srvParts = srv.Split(","c)
                    txtServer.Text = srvParts(0)
                    ' A saved named instance carries no port and must not inherit the 1433
                    ' suggestion, which BuildDataSource would then append to it.
                    If srvParts.Length > 1 Then
                        txtPort.Text = srvParts(1)
                    ElseIf srvParts(0).Contains("\"c) Then
                        txtPort.Text = ""
                    Else
                        txtPort.Text = "1433"
                    End If
                Catch parseEx As Exception
                    ' A malformed saved string must not pose as the saved configuration:
                    ' the operator could save the defaults over the real settings without
                    ' noticing. Show the options panel so the fields are visibly empty.
                    txtServer.Text = ""
                    txtPort.Text = ""
                    SetStatus("The saved connection string could not be read (" & parseEx.GetType().Name & "). Enter the server address below.", CivicCalmTheme.ColorWarning)
                    ToggleAdvanced()
                End Try
            Else
                txtServer.Text = ""
                txtPort.Text = "1433"
            End If
            chkPortal.Checked = s.PortalSettings.PortalEnabled
            chkAnalytics.Checked = s.AnalyticsEnabled

            Dim localSecrets = PortalServerManager.LoadLocalSecrets()
            txtBrevoApiKey.Text = ResolveFieldOrSecret(s.PortalSettings.BrevoApiKey, "BREVO_API_KEY", localSecrets, "")
            txtBrevoSenderEmail.Text = ResolveFieldOrSecret(s.PortalSettings.BrevoSenderEmail, "BREVO_SENDER_EMAIL", localSecrets, "")
            txtBrevoSenderName.Text = ResolveFieldOrSecret(s.PortalSettings.BrevoSenderName, "BREVO_SENDER_NAME", localSecrets, "BTA OSG Records Section")
            UpdatePortalEmailFieldState()

            If Not s.IsConfigured Then
                SetStatus("Type the shared office password, then press Connect. The scan searches the network and remembers the server it finds.", CivicCalmTheme.ColorInkMuted)
            ElseIf s.DatabaseSettings.UseSqlServer Then
                SetStatus("This station was connected to " & If(txtServer.Text.Length > 0, txtServer.Text, "a saved server") & ". Leave the password blank to keep the saved sign-in.", CivicCalmTheme.ColorInkMuted)
            Else
                _switchingFromDemo = True
                If lnkDemo IsNot Nothing Then lnkDemo.Text = "Save settings in demo mode"
                SetStatus("This station is running in demo mode. Type the shared office password and press Connect to switch it to the office server.", CivicCalmTheme.ColorInkMuted)
            End If
        End Sub

        Private Sub UpdatePortalEmailFieldState()
            Dim enabled = chkPortal.Checked
            If txtBrevoApiKey IsNot Nothing Then txtBrevoApiKey.Enabled = enabled
            If txtBrevoSenderEmail IsNot Nothing Then txtBrevoSenderEmail.Enabled = enabled
            If txtBrevoSenderName IsNot Nothing Then txtBrevoSenderName.Enabled = enabled
        End Sub

        Private Shared Function ResolveFieldOrSecret(settingVal As String, secretKey As String, secrets As Dictionary(Of String, String), fallback As String) As String
            If Not String.IsNullOrWhiteSpace(settingVal) Then Return settingVal.Trim()
            Dim fileVal As String = Nothing
            If secrets IsNot Nothing AndAlso secrets.TryGetValue(secretKey, fileVal) AndAlso Not String.IsNullOrWhiteSpace(fileVal) Then
                Return fileVal
            End If
            Return fallback
        End Function

        Private Sub ToggleAdvanced()
            _advancedVisible = Not _advancedVisible
            pnlAdvanced.Visible = _advancedVisible
            lnkOptions.Text = If(_advancedVisible, "Hide server address and other settings", "Server address and other settings")
            If _advancedVisible AndAlso IsLocalServerAddress(txtServer.Text) AndAlso SqlInstanceDiscovery.HasLocalSqlServer() Then
                btnPrepare.Visible = True
            End If
            SyncFormSize()
        End Sub

        ''' <summary>
        ''' The data source for a typed host: a port appends as host,port, while a named
        ''' instance resolves its own port through the SQL Browser service and must never
        ''' get one appended.
        ''' </summary>
        Friend Shared Function BuildDataSource(server As String, port As String) As String
            Dim host = server.Trim()
            Dim portText = If(port, "").Trim()
            If portText.Length = 0 OrElse host.Contains("\"c) Then Return host
            Return host & "," & portText
        End Function

        Friend Shared Function BuildConnectionString(server As String, port As String, user As String, password As String) As String
            Dim b As New SqlConnectionStringBuilder() With {
                .DataSource = BuildDataSource(server, port),
                .InitialCatalog = DatabaseProvisioner.AppDatabaseName,
                .Encrypt = True,
                .TrustServerCertificate = True,
                .ConnectTimeout = 4,
                .MaxPoolSize = 100,
                .IntegratedSecurity = False,
                .UserID = user,
                .Password = password
            }
            Return b.ConnectionString
        End Function

        ''' <summary>
        ''' The same host, but Windows-authenticated against master: on the server
        ''' console of a fresh Express install the current user is sysadmin. Local
        ''' connections answer over shared memory, so this works even before the TCP
        ''' settings and the firewall are in place.
        ''' </summary>
        Friend Shared Function BuildAdminConnectionString(server As String, port As String) As String
            Dim b As New SqlConnectionStringBuilder() With {
                .DataSource = BuildDataSource(server, port),
                .InitialCatalog = "master",
                .Encrypt = True,
                .TrustServerCertificate = True,
                .ConnectTimeout = 15,
                .IntegratedSecurity = True
            }
            Return b.ConnectionString
        End Function

        Private Async Sub OnConnect(sender As Object, e As EventArgs)
            If _busy Then Return
            Await RunConnectAsync()
        End Sub

        Private Async Function RunConnectAsync() As Task
            Dim credentials = EffectiveCredentials()
            If credentials.Password.Length = 0 Then
                SetStatus("Type the shared office password to connect.", CivicCalmTheme.ColorWarning)
                txtPassword.Focus()
                Return
            End If

            SetBusy(True)
            Dim typedServer = txtServer.Text.Trim()
            SetStatus("Searching the network for the OPSEC server...", CivicCalmTheme.ColorInfo)

            Dim result As ConnectResult
            Try
                result = Await Task.Run(Function() ProbeTargets(typedServer, txtPort.Text, credentials.User, credentials.Password))
                If Me.IsDisposed OrElse Me.Disposing Then Return
            Catch ex As Exception
                If Me.IsDisposed OrElse Me.Disposing Then Return
                SetStatus("The search did not finish (" & ex.GetType().Name & "). Enter the server address below and try again.", CivicCalmTheme.ColorDanger)
                Return
            Finally
                ' Without this the dialog keeps every control but Close disabled and reads as
                ' frozen, which is what an operator meets if the scan throws.
                If Not Me.IsDisposed AndAlso Not Me.Disposing Then SetBusy(False)
            End Try

            Select Case result.Outcome
                Case ConnectOutcome.Connected
                    Dim others = If(result.OtherServers.Count > 0,
                                    " Also found a database on: " & String.Join(", ", result.OtherServers.ToArray()) & ".",
                                    "")
                    SetStatus("Connected. Found the OPSEC database on " & result.Server & "." & others, CivicCalmTheme.ColorPrimary)
                    SaveSqlServerSettings(result.Server, result.Port, credentials.User, credentials.Password)
                Case ConnectOutcome.SchemaIncomplete
                    OfferPrepare(result, "The server at " & result.Server & " answered, but its database is missing parts of the schema.")
                Case ConnectOutcome.Rejected
                    OfferPrepare(result, "The server at " & result.Server & " rejected this password. On a seat, confirm it with whoever set up the server.")
                Case ConnectOutcome.MissingDatabase
                    OfferPrepare(result, "The server at " & result.Server & " answered but has no OPSEC database yet.")
                Case Else
                    ' No host answered, so the password was never tested. Saying so is the
                    ' difference between a stalled station and a wrong credential.
                    Dim notChecked = " so this password could not be checked, and this station keeps the mode it already had."
                    If _advancedVisible Then
                        SetStatus("No server answered at " & If(typedServer.Length > 0, typedServer, "the typed address") & ":" & txtPort.Text.Trim() & "," & notChecked & " Check the address and port.", CivicCalmTheme.ColorWarning)
                    Else
                        SetStatus("Nothing on the network is running the office server," & notChecked & " Enter the server address below." & If(_switchingFromDemo, " To stay in demo mode, close this window.", ""), CivicCalmTheme.ColorWarning)
                        ToggleAdvanced()
                    End If
            End Select
        End Function

        Private Enum ConnectOutcome
            Connected
            SchemaIncomplete
            Rejected
            MissingDatabase
            Unreachable
        End Enum

        Private Class ConnectResult
            Public Property Outcome As ConnectOutcome
            Public Property Server As String = ""
            Public Property Port As Integer? = Nothing
            Public Property OtherServers As New List(Of String)()
        End Class

        ''' <summary>
        ''' One probe round. A typed address is probed alone because the operator said
        ''' where to look; an empty one runs the network scan. The first candidate that
        ''' hosts a complete BTA_OSG_DB wins, and every failure class an operator meets
        ''' gets its own outcome so the dialog can answer with the right next action.
        ''' </summary>
        Private Shared Function ProbeTargets(typedServer As String, typedPort As String, user As String, pass As String) As ConnectResult
            Dim results As New List(Of SqlInstanceDiscovery.ScanResult)()
            If typedServer.Length > 0 Then
                Dim portValue As Integer? = Nothing
                If Not typedServer.Contains("\"c) Then
                    Dim parsed As Integer
                    If Integer.TryParse(typedPort.Trim(), parsed) Then portValue = parsed
                End If
                results.Add(New SqlInstanceDiscovery.ScanResult With {
                            .Server = typedServer,
                            .Port = portValue,
                            .Result = SqlInstanceDiscovery.Probe(typedServer, portValue, user, pass)})
            Else
                results = SqlInstanceDiscovery.Discover(user, pass)
            End If

            Dim found = results.FindAll(Function(x) x.Result = SqlInstanceDiscovery.ProbeResult.FoundDatabase)
            Dim rejected = results.FindAll(Function(x) x.Result = SqlInstanceDiscovery.ProbeResult.LoginRejected)
            Dim missingDb = results.FindAll(Function(x) x.Result = SqlInstanceDiscovery.ProbeResult.NoDatabase)

            If found.Count > 0 Then
                Dim best = found(0)
                Dim others As New List(Of String)()
                For i As Integer = 1 To found.Count - 1
                    others.Add(found(i).Server)
                Next
                Dim portText = If(best.Port.HasValue, best.Port.Value.ToString(), "")
                Dim complete As Boolean = SchemaLadderComplete(BuildConnectionString(best.Server, portText, user, pass))
                Return New ConnectResult With {
                    .Outcome = If(complete, ConnectOutcome.Connected, ConnectOutcome.SchemaIncomplete),
                    .Server = best.Server,
                    .Port = best.Port,
                    .OtherServers = others
                }
            End If
            If rejected.Count > 0 Then
                Return New ConnectResult With {.Outcome = ConnectOutcome.Rejected, .Server = rejected(0).Server, .Port = rejected(0).Port}
            End If
            If missingDb.Count > 0 Then
                Return New ConnectResult With {.Outcome = ConnectOutcome.MissingDatabase, .Server = missingDb(0).Server, .Port = missingDb(0).Port}
            End If
            Return New ConnectResult With {.Outcome = ConnectOutcome.Unreachable}
        End Function

        ''' <summary>
        ''' The exact schema gate for a usable seat. It must cover every column the
        ''' document mirror reads: a database that stops mid-ladder must read as
        ''' incomplete so Set up this server is offered instead of a broken seat.
        ''' </summary>
        Friend Shared ReadOnly SchemaReadinessQuery As String =
            "SELECT CASE WHEN COL_LENGTH('dbo.tbl_Documents', 'FlowDirection') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'ExternalControlNumber') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'RequesterGender') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'RequesterName') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'RequesterEmail') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'RequesterPhone') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'SubmitterType') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'OrganizationName') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'Subcategory') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Documents', 'Description') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_ActionDirectives', 'AssignedTo') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_Users', 'CanRoute') IS NOT NULL " &
            "AND COL_LENGTH('dbo.tbl_AuditTrail', 'RowHash') IS NOT NULL " &
            "AND COLUMNPROPERTY(OBJECT_ID('dbo.tbl_RoutingLogs'), 'ToStatusID', 'AllowsNull') = 1 THEN 1 ELSE 0 END"

        Private Shared Function SchemaLadderComplete(connectionString As String) As Boolean
            Try
                Using conn As New SqlConnection(connectionString)
                    conn.Open()
                    Using cmd As New SqlCommand(SchemaReadinessQuery, conn)
                        Return Convert.ToInt32(cmd.ExecuteScalar()) = 1
                    End Using
                End Using
            Catch ex As Exception
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Blank password on a configured station reuses the saved sign-in: the
        ''' SYSADMIN gate already ran to open this dialog, and re-typing an unchanged
        ''' password is friction. A malformed saved string falls through to the
        ''' typed-password rule.
        ''' </summary>
        Private Function EffectiveCredentials() As (User As String, Password As String)
            If txtPassword.Text.Length > 0 Then Return (AppLoginName, txtPassword.Text)
            If AppSettings.Instance.IsConfigured AndAlso AppSettings.Instance.DatabaseSettings.UseSqlServer Then
                Try
                    Dim saved As New SqlConnectionStringBuilder(AppSettings.Instance.DatabaseSettings.ConnectionString)
                    If saved.Password.Length > 0 Then
                        Return (If(saved.UserID.Length > 0, saved.UserID, AppLoginName), saved.Password)
                    End If
                Catch ex As Exception
                End Try
            End If
            Return (AppLoginName, "")
        End Function

        Friend Shared Function IsLocalServerAddress(server As String) As Boolean
            If String.IsNullOrWhiteSpace(server) Then Return True
            Dim s = server.Trim()
            Return s.Equals(Environment.MachineName, StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith(Environment.MachineName & "\", StringComparison.OrdinalIgnoreCase) OrElse
                   s.Equals("localhost", StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith("localhost\", StringComparison.OrdinalIgnoreCase) OrElse
                   s.Equals("127.0.0.1", StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith("127.0.0.1\", StringComparison.OrdinalIgnoreCase) OrElse
                   s.Equals(".", StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith(".\", StringComparison.OrdinalIgnoreCase) OrElse
                   s.Equals("(local)", StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith("(local)\", StringComparison.OrdinalIgnoreCase) OrElse
                   s.StartsWith("(localdb)\", StringComparison.OrdinalIgnoreCase)
        End Function

        Private Sub OfferPrepare(result As ConnectResult, message As String)
            _probeServer = result.Server
            Dim isLocal = IsLocalServerAddress(_probeServer)
            If isLocal Then
                btnPrepare.Visible = True
                SetStatus(message & " You can set up this server below.", CivicCalmTheme.ColorWarning)
            Else
                btnPrepare.Visible = False
                SetStatus(message, CivicCalmTheme.ColorWarning)
            End If
        End Sub

        Private Sub SaveSqlServerSettings(server As String, port As Integer?, user As String, pass As String)
            Dim s = AppSettings.Instance
            s.DatabaseSettings.UseSqlServer = True
            s.DatabaseSettings.ConnectionString = BuildConnectionString(server, If(port.HasValue, port.Value.ToString(), Nothing), user, pass)
            ApplyPortalFormFieldsAndSave(s, chkPortal.Checked)
            ShowSavedMessage(server)
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub

        Private Sub ApplyPortalFormFieldsAndSave(s As AppSettings, portalEnabled As Boolean)
            s.AnalyticsEnabled = chkAnalytics.Checked
            s.PdfLinkSettings.ScansFolder = txtScansFolder.Text.Trim()
            s.PortalSettings.PortalEnabled = portalEnabled
            s.PortalSettings.BrevoApiKey = If(txtBrevoApiKey IsNot Nothing, txtBrevoApiKey.Text.Trim(), "")
            s.PortalSettings.BrevoSenderEmail = If(txtBrevoSenderEmail IsNot Nothing, txtBrevoSenderEmail.Text.Trim(), "")
            Dim senderName = If(txtBrevoSenderName IsNot Nothing, txtBrevoSenderName.Text.Trim(), "")
            s.PortalSettings.BrevoSenderName = If(senderName.Length > 0, senderName, "BTA OSG Records Section")
            If portalEnabled Then
                If String.IsNullOrWhiteSpace(s.PortalSettings.BaseUrl) OrElse
                   s.PortalSettings.BaseUrl.Equals("https://portal.bta-osg.gov.ph", StringComparison.OrdinalIgnoreCase) Then
                    s.PortalSettings.BaseUrl = LocalPortalBaseUrl
                End If
                EnsurePortalBridgeKey(s)
            End If
            AppSettings.Save(s)
            If portalEnabled Then
                PortalServerManager.SyncSecretsToLocalFile(s.PortalSettings)
                ' Restart any managed PHP child so updated bridge/mail credentials take effect immediately.
                PortalServerManager.StopServer()
            End If
        End Sub

        ''' <summary>
        ''' An empty (or the published demo default) key would leave the intake API open to
        ''' whoever reads the repo, so adopt an existing workstation secrets.local key when
        ''' present or generate a fresh 32-byte value so desktop and portal stay in sync.
        ''' </summary>
        Private Shared Sub EnsurePortalBridgeKey(settings As AppSettings)
            If String.IsNullOrWhiteSpace(settings.PortalSettings.BridgeKey) OrElse String.Equals(settings.PortalSettings.BridgeKey, PublishedDemoBridgeKey, StringComparison.OrdinalIgnoreCase) Then
                Dim localSecrets = PortalServerManager.LoadLocalSecrets()
                Dim existingKey As String = Nothing
                If localSecrets.TryGetValue("BRIDGE_SECRET_KEY", existingKey) AndAlso
                   Not String.IsNullOrWhiteSpace(existingKey) AndAlso
                   Not String.Equals(existingKey, PublishedDemoBridgeKey, StringComparison.OrdinalIgnoreCase) Then
                    settings.PortalSettings.BridgeKey = existingKey
                Else
                    settings.PortalSettings.BridgeKey = Convert.ToHexString(System.Security.Cryptography.RandomNumberGenerator.GetBytes(32)).ToLowerInvariant()
                End If
            End If
        End Sub

        ''' <summary>
        ''' One confirmation per saved change, because the caller cannot tell which of its own
        ''' settings moved. The mode applies to the running session as soon as the caller
        ''' reloads; the portal and Data Analytics switches are read while the main form builds
        ''' its navigation and pollers, so those name the next launch instead of lying about it.
        ''' </summary>
        Private Sub ShowSavedMessage(server As String)
            Dim s = AppSettings.Instance
            Dim restart = ""
            Dim syncIntervalChanged = s.DatabaseSettings.EffectiveSyncIntervalSeconds() <> _startedSyncInterval
            If s.PortalSettings.PortalEnabled <> _startedPortal OrElse s.AnalyticsEnabled <> _startedAnalytics OrElse syncIntervalChanged Then
                restart = vbCrLf & vbCrLf & "Restart the application to apply the sync interval, portal, and Data Analytics changes."
            End If

            Dim headline As String
            If _justPrepared Then
                headline = "Server ready. The next screen names the System Administrator and enrols that badge; no other card can sign in."
            ElseIf Not s.DatabaseSettings.UseSqlServer Then
                headline = "This station is now in demo mode. It works from its local cache and does not touch the office server."
            ElseIf _switchingFromDemo Then
                headline = "Connected to " & server & ". This station is now in office mode and reads and writes the office database."
            Else
                headline = "Workstation configuration saved."
            End If
            _justPrepared = False
            _switchingFromDemo = False
            MessageBox.Show(headline & restart, "Station Setup", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End Sub

        Private Sub OnDemoLink(sender As Object, e As LinkLabelLinkClickedEventArgs)
            Dim s = AppSettings.Instance
            Dim wasConfigured = s.IsConfigured
            Dim alreadyDemo = wasConfigured AndAlso Not s.DatabaseSettings.UseSqlServer
            If wasConfigured AndAlso Not alreadyDemo Then
                If MessageBox.Show("Switch this station to demo mode? It will stop using the office server until you connect again.",
                                   "Run Demo Mode", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) <> DialogResult.Yes Then Return
            End If
            s.DatabaseSettings.UseSqlServer = False
            ApplyPortalFormFieldsAndSave(s, If(wasConfigured OrElse _advancedVisible, chkPortal.Checked, True))
            ShowSavedMessage("")
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub

        Friend Shared Function ResolvePrepareTargetServer(probeServer As String, typedServer As String) As String
            If Not String.IsNullOrWhiteSpace(probeServer) Then Return probeServer.Trim()
            If Not String.IsNullOrWhiteSpace(typedServer) Then Return typedServer.Trim()
            Dim names = SqlInstanceDiscovery.LocalInstanceNames()
            If names.Count > 0 Then
                For Each n In names
                    If n.Equals("MSSQLSERVER", StringComparison.OrdinalIgnoreCase) Then Return Environment.MachineName
                Next
                Return Environment.MachineName & "\" & names(0)
            End If
            Return Environment.MachineName
        End Function

        Friend Shared Function CreatePrepareConfirmationForm(targetServer As String) As Form
            Dim dlg As New Form With {
                .Text = "Set up this server",
                .FormBorderStyle = FormBorderStyle.FixedDialog,
                .StartPosition = FormStartPosition.CenterParent,
                .MaximizeBox = False,
                .MinimizeBox = False,
                .ShowInTaskbar = False,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Font = CivicCalmTheme.FontBody
            }
            AppAssets.ApplyFormIcon(dlg)

            Dim root As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .Padding = New Padding(20, 18, 20, 16),
                .BackColor = CivicCalmTheme.ColorCanvas
            }
            root.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

            Dim header As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .ColumnCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Margin = New Padding(0, 0, 0, 12)
            }
            header.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 52.0F))
            header.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

            Dim pic = AppAssets.CreateLogoPictureBox(42)
            pic.Anchor = AnchorStyles.Left Or AnchorStyles.Top
            pic.Margin = New Padding(0, 2, 10, 0)

            Dim headerText As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .Margin = New Padding(0)
            }
            headerText.Controls.Add(New Label With {
                .Text = "Set up this computer as the office server?",
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .MaximumSize = New Size(430, 0),
                .Margin = New Padding(0, 0, 0, 2)
            })
            headerText.Controls.Add(New Label With {
                .Text = "Target SQL Server instance: " & targetServer,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(430, 0)
            })
            header.Controls.Add(pic, 0, 0)
            header.Controls.Add(headerText, 1, 0)
            root.Controls.Add(header, 0, 0)

            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16, 14, 16, 14),
                .Margin = New Padding(0, 0, 0, 12)
            }
            AddHandler pnlCard.Paint, Sub(s, ev)
                                          ControlPaint.DrawBorder(ev.Graphics, pnlCard.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                      End Sub

            Dim stepsFlow As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            stepsFlow.Controls.Add(New Label With {
                .Text = "Using your current Windows account, server setup will:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .MaximumSize = New Size(460, 0),
                .Margin = New Padding(0, 0, 0, 8)
            })

            Dim stepsText As String() = {
                "1. Create the BTA_OSG_DB database and required tables (existing data is never dropped).",
                "2. Create the shared workstation login (bta_app), or update its password to the one you typed.",
                "3. Enable network connections on SQL Server for other office seats.",
                "4. Restart the SQL Server service and open the required Windows Firewall ports.",
                "5. Re-test the connection and connect this workstation."
            }
            For Each line In stepsText
                stepsFlow.Controls.Add(New Label With {
                    .Text = line,
                    .Font = CivicCalmTheme.FontBody,
                    .ForeColor = CivicCalmTheme.ColorInk,
                    .AutoSize = True,
                    .MaximumSize = New Size(460, 0),
                    .Margin = New Padding(6, 0, 0, 6)
                })
            Next

            stepsFlow.Controls.Add(New Label With {
                .Text = "Step 4 requires Windows administrator approval; Windows will ask once.",
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(460, 0),
                .Margin = New Padding(0, 6, 0, 0)
            })
            pnlCard.Controls.Add(stepsFlow)
            root.Controls.Add(pnlCard, 0, 1)

            Dim flwActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .Margin = New Padding(0)
            }
            Dim btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", margin:=New Padding(0), tabIndex:=1)
            AddHandler btnCancel.Click, Sub()
                                            dlg.DialogResult = DialogResult.Cancel
                                            dlg.Close()
                                        End Sub
            Dim btnContinue = CivicCalmTheme.CreateIconButton("C&ontinue Setup", "check", backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(8, 0, 0, 0), tabIndex:=0)
            AddHandler btnContinue.Click, Sub()
                                              dlg.DialogResult = DialogResult.OK
                                              dlg.Close()
                                          End Sub
            flwActions.Controls.Add(btnCancel)
            flwActions.Controls.Add(btnContinue)
            root.Controls.Add(flwActions, 0, 2)

            dlg.Controls.Add(root)
            dlg.CancelButton = btnCancel
            dlg.AcceptButton = btnContinue
            dlg.ActiveControl = btnCancel

            Const dialogWidth As Integer = 540
            Dim pref = root.GetPreferredSize(New Size(dialogWidth, 0))
            dlg.ClientSize = New Size(dialogWidth, Math.Max(310, pref.Height + 6))
            dlg.MinimumSize = dlg.Size
            Return dlg
        End Function

        Private Async Sub OnPrepareServer(sender As Object, e As EventArgs)
            Dim credentials = EffectiveCredentials()
            If credentials.Password.Length = 0 Then
                SetStatus("Type the shared office password first; server setup creates the login with it.", CivicCalmTheme.ColorWarning)
                txtPassword.Focus()
                Return
            End If
            Dim targetServer = ResolvePrepareTargetServer(_probeServer, txtServer.Text)
            Using confirmDlg = CreatePrepareConfirmationForm(targetServer)
                If confirmDlg.ShowDialog(Me) <> DialogResult.OK Then Return
            End Using

            SetBusy(True)
            SetStatus("Setting up the server (" & targetServer & "): database, schema, login, and network settings...", CivicCalmTheme.ColorInfo)
            Dim adminConnStr = BuildAdminConnectionString(targetServer, txtPort.Text.Trim())
            Dim prepError As String = ""
            Await Task.Run(Sub()
                               Try
                                   DatabaseProvisioner.Provision(adminConnStr)
                                   DatabaseProvisioner.EnsureBtaAppLogin(adminConnStr, AppLoginName, credentials.Password)
                                   DatabaseProvisioner.EnsureTcpEnabled(adminConnStr)
                               Catch ex As Exception
                                   prepError = ex.Message
                               End Try
                           End Sub)
            If Me.IsDisposed OrElse Me.Disposing Then Return
            If prepError.Length > 0 Then
                SetBusy(False)
                SetStatus("Setup failed: " & prepError & " Run this on the server PC as a Windows administrator.", CivicCalmTheme.ColorDanger)
                Return
            End If

            SetStatus("Restarting SQL Server and opening the firewall; Windows will ask for permission once...", CivicCalmTheme.ColorInfo)
            Dim netCode As Integer = 1
            Dim netError As String = ""
            Try
                netCode = Await Task.Run(Function() NetworkPrep.RunElevated())
            Catch ex As Exception
                netError = ex.Message
            End Try
            If Me.IsDisposed OrElse Me.Disposing Then Return
            If netCode <> 0 Then
                SetBusy(False)
                SetStatus("The database is ready, but the network steps did not finish" & If(netError.Length > 0, " (" & netError & ")", "") & ". See the deployment guide for the firewall and service steps, then connect again.", CivicCalmTheme.ColorWarning)
                Return
            End If

            ' The SQL service has restarted; give the TCP listener a moment before the
            ' re-probe, whose 2s connect timeout is shorter than a cold service start.
            Await Task.Delay(3000)
            If Me.IsDisposed OrElse Me.Disposing Then Return
            SetStatus("Setup finished. Re-testing the connection...", CivicCalmTheme.ColorInfo)
            _justPrepared = True
            Await RunConnectAsync()
        End Sub

        Private Sub SetStatus(text As String, color As Color)
            lblStatus.Text = text
            lblStatus.ForeColor = color
        End Sub

        Private Sub SetBusy(busy As Boolean)
            _busy = busy
            btnConnect.Enabled = Not busy
            btnPrepare.Enabled = Not busy
            txtPassword.Enabled = Not busy
            lnkDemo.Enabled = Not busy
            lnkOptions.Enabled = Not busy
            If pnlAdvanced IsNot Nothing Then pnlAdvanced.Enabled = Not busy
        End Sub
    End Class
End Namespace
