Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    ''' <summary>
    ''' Compact modal dialog for issuing a non-terminal Secretary-General directive
    ''' directly from a document's SG Directives Timeline tab.
    ''' </summary>
    Public Class FormIssueDirective
        Inherits Form

        Private Const ALL_STAFF_OPTION As String = "(All / Section Queue)"

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedDirective As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property SelectedStaff As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property Remarks As String = ""

        Private cmbDirective As ComboBox
        Private cmbStaff As ComboBox
        Private txtRemarks As TextBox
        Private btnSubmit As Button
        Private btnCancel As Button

        Public Sub New(docId As Integer, docCode As String, docTitle As String, staffNames As IEnumerable(Of String))
            AppAssets.ApplyFormIcon(Me)
            Me.Text = String.Format("Issue Directive : [{0}]", docCode)
            Me.Size = New Size(540, 410)
            Me.MinimumSize = New Size(460, 340)
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.AutoScaleMode = AutoScaleMode.Font
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody

            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20)
            }

            Dim lblHeader As New Label With {
                .Text = "OPSEC Executive Action Directive",
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 28,
                .UseMnemonic = False
            }

            Dim lblDocDesc As New Label With {
                .Text = String.Format("Document #{0} [{1}] : {2}", docId, docCode, docTitle),
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 24,
                .AutoEllipsis = True,
                .UseMnemonic = False
            }

            Dim tblLayout As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 4,
                .Padding = New Padding(0, 8, 0, 0)
            }
            tblLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, 140.0F))
            tblLayout.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblLayout.RowStyles.Add(New RowStyle(SizeType.Absolute, 40.0F))
            tblLayout.RowStyles.Add(New RowStyle(SizeType.Absolute, 40.0F))
            tblLayout.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
            tblLayout.RowStyles.Add(New RowStyle(SizeType.Absolute, 48.0F))

            Dim lblType As New Label With {
                .Text = "Action &Directive:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            cmbDirective = New ComboBox With {
                .Name = "cmbIssueDirectiveType",
                .Dock = DockStyle.Fill,
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .TabIndex = 0
            }
            cmbDirective.Items.AddRange(DesktopDataCoordinator.NoteDirectiveDisplayNames)
            If cmbDirective.Items.Count > 0 Then cmbDirective.SelectedIndex = 0

            Dim lblStaff As New Label With {
                .Text = "Assign &Officer:",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.MiddleLeft
            }
            cmbStaff = New ComboBox With {
                .Name = "cmbIssueDirectiveStaff",
                .Dock = DockStyle.Fill,
                .DropDownStyle = ComboBoxStyle.DropDownList,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .TabIndex = 1
            }
            cmbStaff.Items.Add(ALL_STAFF_OPTION)
            If staffNames IsNot Nothing Then
                For Each n In staffNames
                    If Not String.IsNullOrWhiteSpace(n) Then cmbStaff.Items.Add(n.Trim())
                Next
            End If
            cmbStaff.SelectedIndex = 0

            Dim lblNotes As New Label With {
                .Text = "&Remarks / Notes:" & vbCrLf & "(Optional)",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Fill,
                .TextAlign = ContentAlignment.TopLeft,
                .Padding = New Padding(0, 6, 0, 0)
            }
            txtRemarks = New TextBox With {
                .Name = "txtIssueDirectiveRemarks",
                .Dock = DockStyle.Fill,
                .Multiline = True,
                .ScrollBars = ScrollBars.Vertical,
                .MaxLength = 500,
                .Font = CivicCalmTheme.FontBody,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk,
                .BorderStyle = BorderStyle.FixedSingle,
                .TabIndex = 2
            }

            Dim flwButtons As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False
            }

            btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", 14, margin:=New Padding(8, 6, 0, 0))
            btnCancel.TabIndex = 4
            AddHandler btnCancel.Click, Sub() Me.DialogResult = DialogResult.Cancel

            btnSubmit = CivicCalmTheme.CreateIconButton("&Issue Directive", "sparkle", backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 6, 0, 0))
            btnSubmit.TabIndex = 3
            AddHandler btnSubmit.Click, AddressOf OnSubmit

            flwButtons.Controls.AddRange(New Control() {btnCancel, btnSubmit})

            tblLayout.Controls.Add(lblType, 0, 0)
            tblLayout.Controls.Add(cmbDirective, 1, 0)
            tblLayout.Controls.Add(lblStaff, 0, 1)
            tblLayout.Controls.Add(cmbStaff, 1, 1)
            tblLayout.Controls.Add(lblNotes, 0, 2)
            tblLayout.Controls.Add(txtRemarks, 1, 2)
            tblLayout.Controls.Add(flwButtons, 1, 3)

            pnlCard.Controls.Add(tblLayout)
            pnlCard.Controls.Add(lblDocDesc)
            pnlCard.Controls.Add(lblHeader)
            Me.Controls.Add(pnlCard)

            Me.AcceptButton = btnSubmit
            Me.CancelButton = btnCancel
        End Sub

        Private Sub OnSubmit(sender As Object, e As EventArgs)
            If cmbDirective.SelectedItem Is Nothing Then Return
            SelectedDirective = cmbDirective.SelectedItem.ToString()
            Dim pickedStaff = If(cmbStaff.SelectedItem, "").ToString()
            SelectedStaff = If(String.Equals(pickedStaff, ALL_STAFF_OPTION, StringComparison.Ordinal), "", pickedStaff)
            Remarks = txtRemarks.Text.Trim()
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub
    End Class
End Namespace
