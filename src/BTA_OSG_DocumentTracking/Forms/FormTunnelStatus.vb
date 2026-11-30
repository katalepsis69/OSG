Option Explicit On
Option Strict On

Imports System
Imports System.Diagnostics
Imports System.Drawing
Imports System.Windows.Forms
Imports QRCoder

Namespace BTA_OSG
    ''' <summary>
    ''' Civic Calm dialog for the Cloudflare tunnel. Renders the public URL as a
    ''' scannable QR code beside the link text, so the operator's phone becomes the
    ''' reader instead of the keyboard. Replaces the plain MessageBox the tunnel
    ''' actions used to raise (AGENTS Rule 7: no decorative marks, keyboard and
    ''' DPI-safe layout via docking containers).
    ''' </summary>
    Public Class FormTunnelStatus
        Inherits Form

        ''' <summary>JustStarted: the tunnel came up during this click. AlreadyRunning:
        ''' an active tunnel was clicked again, so the operator can stop it here.</summary>
        Public Enum TunnelContext
            JustStarted
            AlreadyRunning
        End Enum

        Private ReadOnly _publicUrl As String
        Private ReadOnly _context As TunnelContext

        Private pctQr As PictureBox
        Private txtUrl As TextBox
        Private btnCopy As Button
        Private lblNote As Label
        Private flpFooter As FlowLayoutPanel
        Private btnPrimary As Button
        Private btnSecondary As Button

        Public Sub New(publicUrl As String, context As TunnelContext)
            If String.IsNullOrWhiteSpace(publicUrl) Then Throw New ArgumentException("Tunnel URL is required.", NameOf(publicUrl))
            _publicUrl = publicUrl
            _context = context
            InitializeComponent()
        End Sub

        Private Sub InitializeComponent()
            AppAssets.ApplyFormIcon(Me)
            Me.Text = If(_context = TunnelContext.AlreadyRunning,
                         "Cloudflare Tunnel Running - BTA OSG Document Tracking",
                         "Cloudflare Tunnel Online - BTA OSG Document Tracking")
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.ShowInTaskbar = False
            Me.StartPosition = FormStartPosition.CenterParent
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody
            Me.AutoSize = True
            Me.AutoSizeMode = AutoSizeMode.GrowAndShrink
            Me.MinimumSize = New Size(440, 0)

            ' Header banner: Tier 1 white strip with 1px bottom border
            Dim pnlHeader As New Panel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20, 14, 20, 12)
            }
            AddHandler pnlHeader.Paint, Sub(s, e)
                                            Using p As New Pen(CivicCalmTheme.ColorBorder, 1)
                                                e.Graphics.DrawLine(p, 0, pnlHeader.Height - 1, pnlHeader.Width, pnlHeader.Height - 1)
                                            End Using
                                        End Sub

            Dim tblHeader As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .ColumnCount = 1,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tblHeader.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            Dim lblHeaderTitle As New Label With {
                .Text = If(_context = TunnelContext.AlreadyRunning, "Public Portal Tunnel Active", "Scan to Open Public Portal"),
                .Font = CivicCalmTheme.FontFormTitle,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 2)
            }
            Dim lblHeaderSub As New Label With {
                .Text = "Scan the QR code with a phone camera or share the public link below.",
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0)
            }
            tblHeader.Controls.Add(lblHeaderTitle, 0, 0)
            tblHeader.Controls.Add(lblHeaderSub, 0, 1)
            pnlHeader.Controls.Add(tblHeader)

            ' Body on Tier 0 canvas: centered QR card, URL + Copy row, and status guidance
            Dim tblBody As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 1,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(20, 16, 20, 16)
            }
            tblBody.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

            Dim pnlQrCard As New Panel With {
                .Anchor = AnchorStyles.None,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12),
                .Margin = New Padding(0, 0, 0, 14)
            }
            AddHandler pnlQrCard.Paint, Sub(s, e)
                                            ControlPaint.DrawBorder(e.Graphics, pnlQrCard.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                        End Sub

            pctQr = New PictureBox With {
                .SizeMode = PictureBoxSizeMode.AutoSize,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            pnlQrCard.Controls.Add(pctQr)
            tblBody.Controls.Add(pnlQrCard, 0, 0)

            Dim lblUrlCaption As New Label With {
                .Text = "Public Portal &URL:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 4)
            }
            tblBody.Controls.Add(lblUrlCaption, 0, 1)

            Dim tblUrlRow As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Margin = New Padding(0, 0, 0, 8)
            }
            tblUrlRow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblUrlRow.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

            txtUrl = New TextBox With {
                .Text = _publicUrl,
                .ReadOnly = True,
                .Dock = DockStyle.Fill,
                .Font = CivicCalmTheme.FontIdentifier,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .BorderStyle = BorderStyle.FixedSingle,
                .Margin = New Padding(0, 3, 8, 2),
                .TabIndex = 0
            }
            btnCopy = CivicCalmTheme.CreateIconButton("&Copy Link", "file-text", 16, minHeight:=30, margin:=New Padding(0), tabIndex:=1)
            AddHandler btnCopy.Click, AddressOf CopyPublicUrl

            tblUrlRow.Controls.Add(txtUrl, 0, 0)
            tblUrlRow.Controls.Add(btnCopy, 1, 0)
            tblBody.Controls.Add(tblUrlRow, 0, 2)

            lblNote = New Label With {
                .Text = If(_context = TunnelContext.AlreadyRunning,
                           "Tunnel is active. Stop it only when external submissions are finished.",
                           "Link copied to clipboard. Keep the app open while citizens submit documents."),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(400, 0),
                .Margin = New Padding(0)
            }
            tblBody.Controls.Add(lblNote, 0, 3)

            ' Footer bar: Tier 1 white strip with 1px top border
            Dim pnlFooter As New Panel With {
                .Dock = DockStyle.Bottom,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20, 10, 20, 12)
            }
            AddHandler pnlFooter.Paint, Sub(s, e)
                                            Using p As New Pen(CivicCalmTheme.ColorBorder, 1)
                                                e.Graphics.DrawLine(p, 0, 0, pnlFooter.Width, 0)
                                            End Using
                                        End Sub

            flpFooter = New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            If _context = TunnelContext.AlreadyRunning Then
                btnSecondary = CivicCalmTheme.CreateIconButton("&Keep Running", "check", 16, margin:=New Padding(8, 0, 0, 0), tabIndex:=2)
                AddHandler btnSecondary.Click, Sub()
                                                   Me.DialogResult = DialogResult.No
                                                   Me.Close()
                                               End Sub
                flpFooter.Controls.Add(btnSecondary)

                ' The factory supplies the white foreground for a filled background, so the
                ' danger button keeps its contrast without a hand-built Color.White.
                btnPrimary = CivicCalmTheme.CreateIconButton("&Stop Tunnel", "x", 16, backColor:=CivicCalmTheme.ColorDanger, tabIndex:=3)
                AddHandler btnPrimary.Click, Sub()
                                                 Me.DialogResult = DialogResult.Yes
                                                 Me.Close()
                                             End Sub
                flpFooter.Controls.Add(btnPrimary)
                Me.AcceptButton = btnSecondary
                Me.CancelButton = btnSecondary
            Else
                btnSecondary = CivicCalmTheme.CreateIconButton("&Close", "x", 16, margin:=New Padding(8, 0, 0, 0), tabIndex:=3)
                AddHandler btnSecondary.Click, Sub()
                                                   Me.DialogResult = DialogResult.Cancel
                                                   Me.Close()
                                               End Sub
                flpFooter.Controls.Add(btnSecondary)

                btnPrimary = CivicCalmTheme.CreateIconButton("&Open in Browser", "globe", 16, backColor:=CivicCalmTheme.ColorPrimary, tabIndex:=2)
                AddHandler btnPrimary.Click, Sub() OpenPublicUrl()
                flpFooter.Controls.Add(btnPrimary)
                Me.AcceptButton = btnPrimary
                Me.CancelButton = btnSecondary
            End If

            pnlFooter.Controls.Add(flpFooter)

            ' Fill added first, then Top/Bottom docked edges claim their strips cleanly.
            Me.Controls.Add(tblBody)
            Me.Controls.Add(pnlHeader)
            Me.Controls.Add(pnlFooter)

            AddHandler Me.Shown, Sub()
                                     If txtUrl IsNot Nothing Then txtUrl.SelectionLength = 0
                                     If _context = TunnelContext.AlreadyRunning AndAlso btnSecondary IsNot Nothing Then
                                         btnSecondary.Focus()
                                     ElseIf btnPrimary IsNot Nothing Then
                                         btnPrimary.Focus()
                                     End If
                                 End Sub

            RenderQrCode()
        End Sub

        Private Sub CopyPublicUrl(sender As Object, e As EventArgs)
            Try
                Clipboard.SetText(_publicUrl)
                If lblNote IsNot Nothing Then
                    lblNote.Text = "Link copied to clipboard."
                    lblNote.ForeColor = CivicCalmTheme.ColorPrimary
                End If
            Catch ex As Exception
                If lblNote IsNot Nothing Then
                    lblNote.Text = "Could not copy automatically. Select the URL above and press Ctrl+C."
                    lblNote.ForeColor = CivicCalmTheme.ColorWarning
                End If
            End Try
        End Sub

        ''' <summary>Draws the QR at a fixed module scale; a failure must not take the
        ''' dialog down, the URL box above remains the fallback (C-4 resilience).</summary>
        Private Sub RenderQrCode()
            Try
                Using generator As New QRCodeGenerator()
                    Dim data = generator.CreateQrCode(_publicUrl, QRCodeGenerator.ECCLevel.M)
                    Using qr As New QRCode(data)
                        ' Dark modules carry the theme ink so a token change cannot silently
                        ' desync the QR; the white quiet zone stays literal (scanner contrast).
                        Dim inkHex = Drawing.ColorTranslator.ToHtml(CivicCalmTheme.ColorInk)
                        ' ~50-character URL lands at version 3-4; 5px per module plus the
                        ' quiet zone puts the bitmap near 200px, readable by any phone camera.
                        pctQr.Image = qr.GetGraphic(5, inkHex, "#FFFFFF")
                    End Using
                End Using
            Catch
                pctQr.Visible = False
                lblNote.Text = "(QR rendering unavailable; the link above is selectable and already copied.)"
            End Try
        End Sub

        Private Sub OpenPublicUrl()
            Try
                Process.Start(New ProcessStartInfo(_publicUrl) With {.UseShellExecute = True})
                Me.DialogResult = DialogResult.OK
                Me.Close()
            Catch ex As Exception
                MessageBox.Show("Could not open the browser: " & ex.Message, "Cloudflare Tunnel",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning)
            End Try
        End Sub
    End Class
End Namespace
