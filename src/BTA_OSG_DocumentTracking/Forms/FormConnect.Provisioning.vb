Option Explicit On
Option Strict On

Imports System
Imports System.Drawing
Imports System.Threading.Tasks
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormConnect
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
    End Class
End Namespace
