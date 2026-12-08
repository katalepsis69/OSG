Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Drawing
Imports System.IO
Imports System.Linq
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class FormAttachSoftCopy
        Inherits Form

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedSoftCopyValue As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property UploadSelectedPdfToPortal As Boolean = False

        Private ReadOnly _externalControlNumber As String
        Private ReadOnly _scanFiles As New List(Of String)()

        Private ReadOnly errPath As New ErrorProvider()

        Private cmbScans As ComboBox
        Private txtPathOrUrl As TextBox
        Private btnBrowse As Button
        Private chkUploadPortal As CheckBox
        Private lblFolderStatus As Label
        Private btnSave As Button
        Private btnCancel As Button

        Public Sub New(currentValue As String, externalControlNumber As String)
            _externalControlNumber = If(externalControlNumber, "").Trim()
            AppAssets.ApplyFormIcon(Me)

            Me.Text = "Attach / Update Soft-Copy Document"
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody
            Me.Padding = New Padding(12)

            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(18)
            }
            AddHandler pnlCard.Paint, Sub(s, e)
                                          ControlPaint.DrawBorder(e.Graphics, pnlCard.ClientRectangle, CivicCalmTheme.ColorBorder, ButtonBorderStyle.Solid)
                                      End Sub

            Dim tbl As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 6,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.Absolute, 36.0F))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.Absolute, 36.0F))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim scansFolder = If(AppSettings.Instance.PdfLinkSettings IsNot Nothing, AppSettings.Instance.PdfLinkSettings.ScansFolder, "")
            lblFolderStatus = New Label With {
                .Text = If(String.IsNullOrWhiteSpace(scansFolder),
                           "Drive Scans Folder (not configured in Connection Settings); select a local PDF or paste a Google Drive URL:",
                           "Pick from Drive Scans Folder (" & scansFolder & ") or browse a PDF:"),
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(520, 0),
                .Margin = New Padding(0, 0, 0, 4)
            }
            tbl.SetColumnSpan(lblFolderStatus, 2)

            cmbScans = New ComboBox With {
                .Dock = DockStyle.Fill,
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .TabIndex = 1
            }
            LoadScansFolderItems(scansFolder)
            AddHandler cmbScans.SelectedIndexChanged, Sub()
                                                          If cmbScans.SelectedIndex > 0 AndAlso cmbScans.SelectedIndex - 1 < _scanFiles.Count Then
                                                              txtPathOrUrl.Text = _scanFiles(cmbScans.SelectedIndex - 1)
                                                              SyncUploadCheckboxState()
                                                          End If
                                                      End Sub

            btnBrowse = CivicCalmTheme.CreateIconButton("&Browse PDF...", "folder-open", 14, minHeight:=30, margin:=New Padding(8, 0, 0, 0))
            btnBrowse.TabIndex = 2
            AddHandler btnBrowse.Click, AddressOf OnBrowsePdf

            Dim lblUrl As New Label With {
                .Text = "Selected Local PDF Path or Google Drive / Docs HTTPS Link:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 10, 0, 4)
            }
            tbl.SetColumnSpan(lblUrl, 2)

            txtPathOrUrl = New TextBox With {
                .Dock = DockStyle.Fill,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .BorderStyle = BorderStyle.FixedSingle,
                .Text = If(currentValue, "").Trim(),
                .PlaceholderText = "https://drive.google.com/... or C:\...\scan.pdf",
                .Margin = New Padding(0, 0, 20, 0),
                .TabIndex = 3
            }
            tbl.SetColumnSpan(txtPathOrUrl, 2)
            AddHandler txtPathOrUrl.TextChanged, Sub()
                                                     errPath.SetError(txtPathOrUrl, "")
                                                     SyncUploadCheckboxState()
                                                 End Sub

            Dim pnlOptions As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .Margin = New Padding(0, 10, 0, 4)
            }
            tbl.SetColumnSpan(pnlOptions, 2)

            chkUploadPortal = New CheckBox With {
                .Text = "&Upload selected local PDF to Public Portal (requester download)",
                .AutoSize = True,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .TabIndex = 4
            }

            Dim lblPortalNote As New Label With {
                .Text = If(String.IsNullOrWhiteSpace(_externalControlNumber),
                           "Internal document only (no External Control Number assigned).",
                           "Portal Control No: " & _externalControlNumber & " (requester sees the file once Approved or Ready for Release)."),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(500, 0),
                .Margin = New Padding(18, 4, 0, 0)
            }
            pnlOptions.Controls.AddRange(New Control() {chkUploadPortal, lblPortalNote})

            Dim flwButtons As New FlowLayoutPanel With {
                .Dock = DockStyle.Bottom,
                .Height = 42,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False
            }
            tbl.SetColumnSpan(flwButtons, 2)

            btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", 14, margin:=New Padding(8, 6, 0, 0))
            btnCancel.TabIndex = 6
            AddHandler btnCancel.Click, Sub()
                                            Me.DialogResult = DialogResult.Cancel
                                            Me.Close()
                                        End Sub

            btnSave = CivicCalmTheme.CreateIconButton("&Save Attachment", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 6, 0, 0))
            btnSave.TabIndex = 5
            AddHandler btnSave.Click, AddressOf OnSave

            flwButtons.Controls.AddRange(New Control() {btnCancel, btnSave})

            tbl.Controls.Add(lblFolderStatus, 0, 0)
            tbl.Controls.Add(cmbScans, 0, 1)
            tbl.Controls.Add(btnBrowse, 1, 1)
            tbl.Controls.Add(lblUrl, 0, 2)
            tbl.Controls.Add(txtPathOrUrl, 0, 3)
            tbl.Controls.Add(pnlOptions, 0, 4)
            tbl.Controls.Add(flwButtons, 0, 5)

            pnlCard.Controls.Add(tbl)
            Me.Controls.Add(pnlCard)
            UiBuffering.EnableDeep(Me)

            Const targetClientWidth As Integer = 580
            Me.ClientSize = New Size(targetClientWidth, 340)
            Dim preferredTbl = tbl.GetPreferredSize(New Size(targetClientWidth - 60, 0))
            Dim targetClientHeight = Math.Max(340, preferredTbl.Height + 64)
            Me.ClientSize = New Size(targetClientWidth, targetClientHeight)
            Me.MinimumSize = Me.Size

            Me.AcceptButton = btnSave
            Me.CancelButton = btnCancel
            errPath.ContainerControl = Me
            errPath.SetIconAlignment(txtPathOrUrl, ErrorIconAlignment.MiddleRight)
            SyncUploadCheckboxState()
        End Sub

        Private Sub LoadScansFolderItems(scansFolder As String)
            cmbScans.Items.Clear()
            _scanFiles.Clear()
            cmbScans.Items.Add("(Select existing scanned PDF from Drive folder...)")

            If Not String.IsNullOrWhiteSpace(scansFolder) AndAlso Directory.Exists(scansFolder.Trim()) Then
                Try
                    Dim files = New DirectoryInfo(scansFolder.Trim()).GetFiles("*.pdf").
                        OrderByDescending(Function(f) f.LastWriteTimeUtc).
                        Take(50)
                    For Each f In files
                        _scanFiles.Add(f.FullName)
                        cmbScans.Items.Add(f.Name & "  (" & f.LastWriteTime.ToString("yyyy-MM-dd HH:mm") & ")")
                    Next
                Catch
                    ' Keep manual browse/URL entry working even if folder enumeration fails
                End Try
            End If
            cmbScans.SelectedIndex = 0
        End Sub

        Private Sub OnBrowsePdf(sender As Object, e As EventArgs)
            Using ofd As New OpenFileDialog()
                ofd.Title = "Select Official Scanned PDF"
                ofd.Filter = "PDF Files (*.pdf)|*.pdf"
                If ofd.ShowDialog(Me) <> DialogResult.OK Then Return

                Dim staged As String = ofd.FileName
                Dim stageErr As String = ""
                If AppStartup.PdfService IsNot Nothing AndAlso AppStartup.PdfService.StageScan(ofd.FileName, staged, stageErr) Then
                    txtPathOrUrl.Text = staged
                    Dim scansFolder = If(AppSettings.Instance.PdfLinkSettings IsNot Nothing, AppSettings.Instance.PdfLinkSettings.ScansFolder, "")
                    If Not String.IsNullOrWhiteSpace(scansFolder) AndAlso Not String.Equals(staged, ofd.FileName, StringComparison.OrdinalIgnoreCase) Then
                        LoadScansFolderItems(scansFolder)
                    End If
                Else
                    txtPathOrUrl.Text = ofd.FileName
                    If Not String.IsNullOrEmpty(stageErr) Then
                        MessageBox.Show("Could not copy to Drive scans folder (" & stageErr & "). Using original path.", "Staging Notice", MessageBoxButtons.OK, MessageBoxIcon.Information)
                    End If
                End If
                SyncUploadCheckboxState()
            End Using
        End Sub

        Private Sub SyncUploadCheckboxState()
            Dim val = txtPathOrUrl.Text.Trim()
            Dim isLocalPdf = Not String.IsNullOrEmpty(val) AndAlso
                             Not val.StartsWith("https://", StringComparison.OrdinalIgnoreCase) AndAlso
                             File.Exists(val) AndAlso
                             String.Equals(Path.GetExtension(val), ".pdf", StringComparison.OrdinalIgnoreCase)
            Dim portalReady = Not String.IsNullOrWhiteSpace(_externalControlNumber) AndAlso
                              AppSettings.Instance.PortalSettings IsNot Nothing AndAlso
                              AppSettings.Instance.PortalSettings.PortalEnabled

            chkUploadPortal.Enabled = portalReady AndAlso isLocalPdf
            If chkUploadPortal.Enabled Then
                chkUploadPortal.Checked = True
            Else
                chkUploadPortal.Checked = False
            End If
        End Sub

        Private Sub OnSave(sender As Object, e As EventArgs)
            Dim candidate = txtPathOrUrl.Text.Trim()
            Dim errMsg As String = ""
            If Not String.IsNullOrEmpty(candidate) AndAlso Not EmbeddedDB.ValidateGDriveURL(candidate, errMsg) Then
                errPath.SetError(txtPathOrUrl, errMsg)
                txtPathOrUrl.Focus()
                Return
            End If
            errPath.SetError(txtPathOrUrl, "")

            SelectedSoftCopyValue = candidate
            UploadSelectedPdfToPortal = chkUploadPortal.Enabled AndAlso chkUploadPortal.Checked
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub
    End Class
End Namespace
