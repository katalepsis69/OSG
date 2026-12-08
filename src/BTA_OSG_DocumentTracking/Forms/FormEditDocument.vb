Option Explicit On
Option Strict On

Imports System
Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class FormEditDocument
        Inherits Form

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedTitle As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedSubcategory As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedOriginOffice As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedDestinationOffice As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedFlowDirection As String = "INCOMING"

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedGDriveUrl As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property EditedRemarks As String = ""

        Private ReadOnly _err As New ErrorProvider()
        Private txtTitle As TextBox
        Private cmbSubcategory As ComboBox
        Private txtOrigin As TextBox
        Private txtDestination As TextBox
        Private cmbFlowDirection As ComboBox
        Private txtGDrive As TextBox
        Private txtRemarks As TextBox
        Private btnSave As Button
        Private btnCancel As Button

        Public Sub New(doc As Document)
            AppAssets.ApplyFormIcon(Me)
            Me.Text = "Edit Document Details"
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
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))

            Dim r As Integer = 0
            Dim lblHeader As New Label With {
                .Text = String.Format("DOC CODE: {0}   |   CATEGORY: {1}", doc.DocCode, DocumentService.CategoryDisplayName(doc.DocTypeName)),
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 10)
            }
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.SetColumnSpan(lblHeader, 2)
            tbl.Controls.Add(lblHeader, 0, r) : r += 1

            txtTitle = New TextBox With {.Dock = DockStyle.Fill, .Text = If(doc.Title, ""), .TabIndex = 0, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(0, 2, 22, 6)}
            AddFieldRow(tbl, r, "Document &Title / Subject *:", txtTitle, spanTwo:=True)

            cmbSubcategory = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList, .TabIndex = 1, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .Margin = New Padding(0, 2, 22, 6)}
            Dim subItems = DocumentService.SubcategoriesForCategory(doc.DocTypeName)
            For Each subName In subItems
                cmbSubcategory.Items.Add(subName)
            Next
            Dim existingSub = If(doc.Subcategory, "").Trim()
            Dim subIdx = cmbSubcategory.Items.IndexOf(existingSub)
            If subIdx >= 0 Then
                cmbSubcategory.SelectedIndex = subIdx
            ElseIf Not String.IsNullOrWhiteSpace(existingSub) Then
                cmbSubcategory.Items.Insert(0, existingSub)
                cmbSubcategory.SelectedIndex = 0
            ElseIf cmbSubcategory.Items.Count > 0 Then
                cmbSubcategory.SelectedIndex = 0
            End If
            AddFieldRow(tbl, r, "S&ubcategory:", cmbSubcategory, spanTwo:=True)

            txtOrigin = New TextBox With {.Dock = DockStyle.Fill, .Text = If(doc.OriginOffice, ""), .TabIndex = 2, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(0, 2, 22, 6)}
            AddFieldRow(tbl, r, "&Originating Office / Agency:", txtOrigin, spanTwo:=True)

            txtDestination = New TextBox With {.Dock = DockStyle.Fill, .Text = If(doc.DestinationOffice, ""), .TabIndex = 3, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(0, 2, 22, 6)}
            AddFieldRow(tbl, r, "&Destination / Recipient:", txtDestination, spanTwo:=True)

            cmbFlowDirection = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList, .TabIndex = 4, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .Margin = New Padding(0, 2, 22, 6)}
            cmbFlowDirection.Items.AddRange(New Object() {"INCOMING", "OUTGOING"})
            Dim flowIdx = cmbFlowDirection.Items.IndexOf(If(String.IsNullOrWhiteSpace(doc.FlowDirection), "INCOMING", doc.FlowDirection.Trim().ToUpperInvariant()))
            cmbFlowDirection.SelectedIndex = If(flowIdx >= 0, flowIdx, 0)
            AddFieldRow(tbl, r, "&Flow Direction:", cmbFlowDirection, spanTwo:=True)

            Dim lblSoftCopy As New Label With {.Text = "&Soft-Copy Link / PDF:", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 4, 0, 2)}
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.SetColumnSpan(lblSoftCopy, 2)
            tbl.Controls.Add(lblSoftCopy, 0, r) : r += 1

            txtGDrive = New TextBox With {.Dock = DockStyle.Fill, .Text = If(doc.GoogleDriveUrl, ""), .PlaceholderText = "Paste Drive link or browse a PDF file", .TabIndex = 5, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(0, 2, 8, 6)}
            Dim btnBrowse = CivicCalmTheme.CreateIconButton("&Browse PDF...", "folder-open", 14, minHeight:=28, margin:=New Padding(0, 0, 22, 6), tabIndex:=6)
            AddHandler btnBrowse.Click, AddressOf OnBrowsePdf
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.Controls.Add(txtGDrive, 0, r)
            tbl.Controls.Add(btnBrowse, 1, r)
            r += 1

            txtRemarks = New TextBox With {.Dock = DockStyle.Fill, .Text = If(doc.Remarks, ""), .Multiline = True, .ScrollBars = ScrollBars.Vertical, .Height = CInt(Me.DeviceDpi / 96.0F * 68.0F), .TabIndex = 7, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle, .Margin = New Padding(0, 2, 22, 10)}
            AddFieldRow(tbl, r, "&Remarks / Notes:", txtRemarks, spanTwo:=True)

            Dim flwActions As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 4, 22, 0)
            }
            btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", 14, margin:=New Padding(8, 0, 0, 0), tabIndex:=9)
            AddHandler btnCancel.Click, Sub()
                                            Me.DialogResult = DialogResult.Cancel
                                            Me.Close()
                                        End Sub
            btnSave = CivicCalmTheme.CreateIconButton("S&ave Changes", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0), tabIndex:=8)
            AddHandler btnSave.Click, AddressOf OnSave
            flwActions.Controls.AddRange(New Control() {btnCancel, btnSave})

            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.SetColumnSpan(flwActions, 2)
            tbl.Controls.Add(flwActions, 0, r)

            pnlCard.Controls.Add(tbl)
            Me.Controls.Add(pnlCard)
            UiBuffering.EnableDeep(Me)

            Const targetWidth As Integer = 580
            Dim pref = tbl.GetPreferredSize(New Size(targetWidth - 60, 0))
            Me.ClientSize = New Size(targetWidth, Math.Max(420, pref.Height + 68))
            Me.MinimumSize = Me.Size
            Me.AcceptButton = btnSave
            Me.CancelButton = btnCancel

            _err.ContainerControl = Me
            _err.BlinkStyle = ErrorBlinkStyle.NeverBlink
            _err.SetIconAlignment(txtTitle, ErrorIconAlignment.MiddleRight)
            _err.SetIconAlignment(txtGDrive, ErrorIconAlignment.MiddleRight)
        End Sub

        Private Shared Sub AddFieldRow(tbl As TableLayoutPanel, ByRef rowIndex As Integer, caption As String, field As Control, spanTwo As Boolean)
            Dim lbl As New Label With {.Text = caption, .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 4, 0, 2)}
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            If spanTwo Then tbl.SetColumnSpan(lbl, 2)
            tbl.Controls.Add(lbl, 0, rowIndex)
            rowIndex += 1

            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            If spanTwo Then tbl.SetColumnSpan(field, 2)
            tbl.Controls.Add(field, 0, rowIndex)
            rowIndex += 1
        End Sub

        Private Sub OnBrowsePdf(sender As Object, e As EventArgs)
            Using ofd As New OpenFileDialog()
                ofd.Title = "Select PDF Attachment"
                ofd.Filter = "PDF Files (*.pdf)|*.pdf"
                If ofd.ShowDialog(Me) <> DialogResult.OK Then Return
                Dim staged As String = ofd.FileName
                Dim stageErr As String = ""
                If AppStartup.PdfService IsNot Nothing AndAlso AppStartup.PdfService.StageScan(ofd.FileName, staged, stageErr) Then
                    txtGDrive.Text = staged
                Else
                    txtGDrive.Text = ofd.FileName
                End If
            End Using
        End Sub

        Private Sub OnSave(sender As Object, e As EventArgs)
            _err.Clear()
            Dim cleanTitle = txtTitle.Text.Trim()
            If String.IsNullOrWhiteSpace(cleanTitle) Then
                _err.SetError(txtTitle, "Document title is required.")
                txtTitle.Focus()
                Return
            End If

            Dim cleanUrl = txtGDrive.Text.Trim()
            Dim urlErr As String = ""
            If Not String.IsNullOrEmpty(cleanUrl) AndAlso Not EmbeddedDB.ValidateGDriveURL(cleanUrl, urlErr) Then
                _err.SetError(txtGDrive, urlErr)
                txtGDrive.Focus()
                Return
            End If

            EditedTitle = cleanTitle
            EditedSubcategory = If(cmbSubcategory.SelectedItem IsNot Nothing, cmbSubcategory.SelectedItem.ToString(), "")
            EditedOriginOffice = txtOrigin.Text.Trim()
            EditedDestinationOffice = txtDestination.Text.Trim()
            EditedFlowDirection = If(cmbFlowDirection.SelectedItem IsNot Nothing, cmbFlowDirection.SelectedItem.ToString(), "INCOMING")
            EditedGDriveUrl = cleanUrl
            EditedRemarks = txtRemarks.Text.Trim()

            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub
    End Class
End Namespace
