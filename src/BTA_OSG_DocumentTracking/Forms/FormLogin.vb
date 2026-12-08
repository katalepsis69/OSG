Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Linq
Imports System.Text
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class FormLogin
        Inherits Form

        Private NotInheritable Class DemoAccountOption
            Public ReadOnly DisplayText As String
            Public ReadOnly CardUid As String

            Public Sub New(displayText As String, cardUid As String)
                Me.DisplayText = displayText
                Me.CardUid = cardUid
            End Sub

            Public Overrides Function ToString() As String
                Return DisplayText
            End Function
        End Class

        <System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)>
        Public Property ScannedUID As String = ""

        <System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)>
        Public Property PickedOnScreen As Boolean = False

        <System.ComponentModel.DesignerSerializationVisibility(System.ComponentModel.DesignerSerializationVisibility.Hidden)>
        Public Property SettingsUpdated As Boolean = False

        Private lblScanStatus As Label
        Private lblDemoAccount As Label
        Private cmbDemoAccount As ComboBox
        Private tblCardText As TableLayoutPanel
        Private lnkSetup As LinkLabel
        Private btnSignIn As Button
        Private btnCancel As Button
        Private pnlOuter As TableLayoutPanel
        Private ReadOnly _wedgeBuffer As New StringBuilder()
        Private _awaitingSetupBadge As Boolean = False
        Private _allowDemoPicker As Boolean = False
        Private _idleStatusText As String = ""

        Public Sub New()
            _allowDemoPicker = Not AppSettings.Instance.DatabaseSettings.UseSqlServer
            InitializeForm()
        End Sub

        Protected Overrides Sub OnShown(e As EventArgs)
            MyBase.OnShown(e)
            If Me.Owner IsNot Nothing Then Me.CenterToParent()
        End Sub

        Private Sub InitializeForm()
            AppAssets.ApplyFormIcon(Me)
            Me.Text = "OPSEC RFID Smart Card Authentication Tap Scanner"
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody
            ' The reader is a keyboard wedge, so KeyPreview captures card reads regardless of focused control.
            Me.KeyPreview = True
            AddHandler Me.KeyPress, AddressOf OnFormKeyPress

            pnlOuter = New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 3,
                .Padding = New Padding(20)
            }
            pnlOuter.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            pnlOuter.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            pnlOuter.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            pnlOuter.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            ' Top Card: Scanner instructions, status, and optional demo account selector
            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16),
                .Margin = New Padding(0)
            }
            AddHandler pnlCard.Paint, Sub(s, e)
                                          ControlPaint.DrawBorder(e.Graphics, pnlCard.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                      End Sub

            Dim tblCardContent As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 2,
                .RowCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tblCardContent.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 76.0F))
            tblCardContent.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblCardContent.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            Dim picLoginLogo = AppAssets.CreateLogoPictureBox(64)
            picLoginLogo.Anchor = AnchorStyles.Left Or AnchorStyles.Top
            picLoginLogo.Margin = New Padding(0, 2, 12, 0)

            tblCardText = New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            tblCardText.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

            Dim rowIdx As Integer = 0
            Dim lblIcon As New Label With {
                .Text = "RFID BADGE SCANNER : ACTIVE",
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .Font = CivicCalmTheme.FontSectionHeader,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 6)
            }
            tblCardText.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblCardText.Controls.Add(lblIcon, 0, rowIdx)
            rowIdx += 1

            _idleStatusText = GetIdleStatusText(_allowDemoPicker)

            lblScanStatus = New Label With {
                .Text = _idleStatusText,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Font = CivicCalmTheme.FontBody,
                .AutoSize = True,
                .MaximumSize = New Size(370, 0),
                .Margin = New Padding(0, 0, 0, 4)
            }
            tblCardText.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblCardText.Controls.Add(lblScanStatus, 0, rowIdx)
            rowIdx += 1

            ' Office SQL mode enforces physical RFID taps only; demo mode enables both card scanning and on-screen selection.
            If _allowDemoPicker Then
                AddDemoPickerControls()
            End If

            tblCardContent.Controls.Add(picLoginLogo, 0, 0)
            tblCardContent.Controls.Add(tblCardText, 1, 0)
            pnlCard.Controls.Add(tblCardContent)

            Dim flwActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .Padding = New Padding(0, 14, 0, 4),
                .Margin = New Padding(0)
            }
            btnSignIn = CivicCalmTheme.CreateIconButton("&Sign in", "identification-card", backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0), tabIndex:=1)
            AddHandler btnSignIn.Click, Sub() OnSignIn()

            btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", 14, margin:=New Padding(0, 0, 10, 0), tabIndex:=2)
            AddHandler btnCancel.Click, Sub()
                                            Me.DialogResult = DialogResult.Cancel
                                            Me.Close()
                                        End Sub
            flwActions.Controls.AddRange(New Control() {btnSignIn, btnCancel})

            Me.AcceptButton = btnSignIn
            Me.CancelButton = btnCancel

            pnlOuter.Controls.Add(pnlCard, 0, 0)
            pnlOuter.Controls.Add(flwActions, 0, 1)

            lnkSetup = New LinkLabel With {
                .Text = GetSetupLinkText(),
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .LinkColor = CivicCalmTheme.ColorPrimary,
                .ActiveLinkColor = CivicCalmTheme.ColorInfo,
                .VisitedLinkColor = CivicCalmTheme.ColorPrimary,
                .Dock = DockStyle.Top,
                .Height = 26,
                .TextAlign = ContentAlignment.MiddleCenter,
                .Cursor = Cursors.Hand,
                .Margin = New Padding(0, 6, 0, 0),
                .TabIndex = 3,
                .TabStop = True
            }
            AddHandler lnkSetup.LinkClicked, Sub()
                If Not AppSettings.Instance.IsConfigured Then
                    OpenStationSetup()
                    Return
                End If
                _awaitingSetupBadge = True
                _wedgeBuffer.Clear()
                btnSignIn.Focus()
                lblScanStatus.Text = If(_allowDemoPicker,
                    "Tap a System Administrator badge or select an administrator above and press Sign in.",
                    "Tap your System Administrator badge to open Station Setup.")
            End Sub

            pnlOuter.Controls.Add(lnkSetup, 0, 2)
            Me.Controls.Add(pnlOuter)

            ' Size ClientSize to the preferred content height so buttons and footer never clip across DPI scales.
            SyncFormSize()
            Me.ActiveControl = btnSignIn
        End Sub

        Private Shared Function GetIdleStatusText(allowDemoPicker As Boolean) As String
            Return If(allowDemoPicker,
                "Demo mode: scan your RFID badge on the reader or choose a staff account below.",
                "Ready to sign in. Please tap your physical RFID smart card badge on the reader.")
        End Function

        Private Shared Function GetSetupLinkText() As String
            Return If(AppSettings.Instance.IsConfigured AndAlso Not AppSettings.Instance.DatabaseSettings.UseSqlServer,
                "Connect to the Office Server (Station Setup)",
                "Station Setup & Connection Settings")
        End Function

        Private Sub SyncFormSize()
            If pnlOuter Is Nothing Then Return
            Const targetClientWidth As Integer = 520
            Dim preferred = pnlOuter.GetPreferredSize(New Size(targetClientWidth, 0))
            Dim targetClientHeight = Math.Max(If(_allowDemoPicker, 290, 232), preferred.Height + 6)
            Me.MinimumSize = Size.Empty
            Me.ClientSize = New Size(targetClientWidth, targetClientHeight)
            Me.MinimumSize = Me.Size
        End Sub

        Private Sub AddDemoPickerControls()
            If tblCardText Is Nothing OrElse cmbDemoAccount IsNot Nothing Then Return
            lblDemoAccount = New Label With {
                .Text = "Demo account (tap or click to select):",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Margin = New Padding(0, 10, 0, 4)
            }
            Dim rowLabel = tblCardText.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblCardText.Controls.Add(lblDemoAccount, 0, rowLabel)

            cmbDemoAccount = New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Dock = DockStyle.Top,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 0, 0, 2),
                .TabIndex = 0
            }
            PopulateDemoAccounts()
            AddHandler cmbDemoAccount.DropDownClosed, Sub() btnSignIn?.Focus()
            Dim rowCombo = tblCardText.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblCardText.Controls.Add(cmbDemoAccount, 0, rowCombo)
        End Sub

        Private Sub RemoveDemoPickerControls()
            If tblCardText Is Nothing Then Return
            If cmbDemoAccount IsNot Nothing Then
                tblCardText.Controls.Remove(cmbDemoAccount)
                cmbDemoAccount.Dispose()
                cmbDemoAccount = Nothing
            End If
            If lblDemoAccount IsNot Nothing Then
                tblCardText.Controls.Remove(lblDemoAccount)
                lblDemoAccount.Dispose()
                lblDemoAccount = Nothing
            End If
        End Sub

        Friend Sub SyncDemoPickerState(allowDemoPicker As Boolean)
            _allowDemoPicker = allowDemoPicker
            _idleStatusText = GetIdleStatusText(_allowDemoPicker)
            If _allowDemoPicker Then
                AddDemoPickerControls()
                PopulateDemoAccounts()
            Else
                RemoveDemoPickerControls()
            End If
            If lnkSetup IsNot Nothing Then lnkSetup.Text = GetSetupLinkText()
            SyncFormSize()
        End Sub

        Private Sub PopulateDemoAccounts()
            If cmbDemoAccount Is Nothing Then Return
            cmbDemoAccount.Items.Clear()
            Dim usersTable = EmbeddedDB.DataSet.Tables("Users")
            If usersTable IsNot Nothing Then
                Dim activeRows = usersTable.Select("IsActive = True", "FullName ASC")
                For Each row In activeRows
                    Dim uid = If(row.Table.Columns.Contains("RFID_UID") AndAlso Not IsDBNull(row("RFID_UID")), row("RFID_UID").ToString(), "")
                    If String.IsNullOrWhiteSpace(uid) Then Continue For
                    Dim fullName = If(Not IsDBNull(row("FullName")), row("FullName").ToString(), "Staff")
                    Dim role = If(Not IsDBNull(row("Role")), row("Role").ToString(), "")
                    Dim label = $"{fullName} - {role} ({EmbeddedDB.MaskUid(uid)})"
                    cmbDemoAccount.Items.Add(New DemoAccountOption(label, uid))
                Next
            End If
            If cmbDemoAccount.Items.Count > 0 Then
                cmbDemoAccount.SelectedIndex = 0
                cmbDemoAccount.Enabled = True
            Else
                cmbDemoAccount.Items.Add(New DemoAccountOption("(No enrolled staff accounts yet)", ""))
                cmbDemoAccount.SelectedIndex = 0
                cmbDemoAccount.Enabled = False
            End If
        End Sub

        Private Sub OnSignIn()
            Dim tapped = _wedgeBuffer.ToString().Trim()
            _wedgeBuffer.Clear()

            Dim treatAsScan = tapped.Length > 0 AndAlso (Not _allowDemoPicker OrElse tapped.Length >= 4 OrElse cmbDemoAccount Is Nothing OrElse Not cmbDemoAccount.Focused)
            If treatAsScan Then
                SubmitUID(tapped, pickedOnScreen:=False)
                Return
            End If

            If _allowDemoPicker AndAlso cmbDemoAccount IsNot Nothing Then
                Dim chosen = TryCast(cmbDemoAccount.SelectedItem, DemoAccountOption)
                If chosen IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(chosen.CardUid) Then
                    SubmitUID(chosen.CardUid, pickedOnScreen:=True)
                    Return
                End If
                lblScanStatus.Text = "No enrolled demo account selected. Tap a physical RFID card or connect to the office server."
                Return
            End If

            lblScanStatus.Text = "Please tap your physical RFID card on the reader."
        End Sub

        Private Sub OnFormKeyPress(sender As Object, e As KeyPressEventArgs)
            ' Enter belongs to Sign in; everything the reader sends is card data.
            If Not Char.IsControl(e.KeyChar) Then _wedgeBuffer.Append(e.KeyChar)
        End Sub

        Private Sub SubmitUID(uid As String, Optional pickedOnScreen As Boolean = False)
            Dim cleanUid = EmbeddedDB.SanitizeCardUid(uid)
            If cleanUid.Length = 0 Then Return
            Me.PickedOnScreen = pickedOnScreen
            _wedgeBuffer.Clear()

            If _awaitingSetupBadge Then
                _awaitingSetupBadge = False
                Dim auth = FormConnect.AuthorizeSetupBadge(cleanUid)
                If auth.Authorized Then
                    OpenStationSetup()
                Else
                    MessageBox.Show(auth.Message, auth.Title, MessageBoxButtons.OK, auth.Icon)
                End If
                lblScanStatus.Text = _idleStatusText
                Return
            End If
            ScannedUID = cleanUid
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub

        Private Sub OpenStationSetup()
            Using connect As New FormConnect()
                If connect.ShowDialog(Me) = DialogResult.OK Then
                    Program.ApplyStationSetup()
                    SettingsUpdated = True
                    SyncDemoPickerState(Not AppSettings.Instance.DatabaseSettings.UseSqlServer)
                    lblScanStatus.Text = "Settings updated. Ready to sign in."
                    Return
                End If
            End Using
            lblScanStatus.Text = _idleStatusText
        End Sub
    End Class
End Namespace
