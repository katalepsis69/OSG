Option Explicit On
Option Strict On

Imports System
Imports System.ComponentModel
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class FormVerifyDocument
        Inherits Form

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property VerificationNotes As String = ""

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property MarkRestricted As Boolean = False

        <DesignerSerializationVisibility(DesignerSerializationVisibility.Hidden)>
        Public Property RestrictionReason As String = ""

        Private chkRequesterVerified As CheckBox
        Private chkDetailsValidated As CheckBox
        Private chkReleasabilityChecked As CheckBox
        Private chkMarkRestricted As CheckBox
        Private txtRestrictionReason As TextBox
        Private txtNotes As TextBox
        Private btnSave As Button
        Private btnCancel As Button
        Private epVerify As ErrorProvider

        Public Sub New(docCode As String, title As String, Optional isCurrentlyRestricted As Boolean = False, Optional currentRestrictionReason As String = "")
            AppAssets.ApplyFormIcon(Me)
            Me.Text = "Validate & Verify Document"
            Me.Size = New Size(560, 480)
            Me.MinimumSize = New Size(500, 440)
            Me.StartPosition = FormStartPosition.CenterParent
            Me.FormBorderStyle = FormBorderStyle.FixedDialog
            Me.MaximizeBox = False
            Me.MinimizeBox = False
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Font = CivicCalmTheme.FontBody

            epVerify = New ErrorProvider With {.BlinkStyle = ErrorBlinkStyle.NeverBlink}

            Dim pnlCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(20)
            }

            Dim tbl As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 9,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            tbl.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tbl.RowStyles.Add(New RowStyle(SizeType.Absolute, 64.0F))
            tbl.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
            tbl.RowStyles.Add(New RowStyle(SizeType.Absolute, 44.0F))

            Dim lblHeader As New Label With {
                .Text = String.Format("Verify [{0}] before Secretary-General approval", docCode),
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorPrimary,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 2)
            }

            Dim lblSub As New Label With {
                .Text = If(title, ""),
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .MaximumSize = New Size(500, 0),
                .Margin = New Padding(0, 0, 0, 10)
            }

            chkRequesterVerified = New CheckBox With {
                .Text = "&1. Requester identity, office, and contact details verified",
                .AutoSize = True,
                .TabIndex = 1,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 2, 0, 4)
            }

            chkDetailsValidated = New CheckBox With {
                .Text = "&2. Document category, title, and request requirements validated",
                .AutoSize = True,
                .TabIndex = 2,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 2, 0, 4)
            }

            chkReleasabilityChecked = New CheckBox With {
                .Text = "&3. Checked whether this document is releasable or prohibited",
                .AutoSize = True,
                .TabIndex = 3,
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(0, 2, 0, 8)
            }

            chkMarkRestricted = New CheckBox With {
                .Text = "&Mark as Restricted / Prohibited (blocks public portal release)",
                .AutoSize = True,
                .Checked = isCurrentlyRestricted,
                .TabIndex = 4,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorDanger,
                .Margin = New Padding(0, 4, 0, 4)
            }

            txtRestrictionReason = New TextBox With {
                .Dock = DockStyle.Fill,
                .Multiline = True,
                .ScrollBars = ScrollBars.Vertical,
                .TabIndex = 5,
                .Enabled = isCurrentlyRestricted,
                .Text = If(currentRestrictionReason, ""),
                .PlaceholderText = "Required when Restricted / Prohibited (e.g., closed executive session, confidential personnel record)",
                .BorderStyle = BorderStyle.FixedSingle,
                .Margin = New Padding(0, 0, 18, 8)
            }
            AddHandler chkMarkRestricted.CheckedChanged, Sub()
                                                             txtRestrictionReason.Enabled = chkMarkRestricted.Checked
                                                             If Not chkMarkRestricted.Checked Then epVerify.SetError(txtRestrictionReason, "")
                                                         End Sub

            Dim pnlNotes As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            pnlNotes.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            pnlNotes.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            pnlNotes.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))
            pnlNotes.Controls.Add(New Label With {
                .Text = "Verification &Notes (optional):",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 4)
            }, 0, 0)
            txtNotes = New TextBox With {
                .Dock = DockStyle.Fill,
                .Multiline = True,
                .ScrollBars = ScrollBars.Vertical,
                .TabIndex = 6,
                .BorderStyle = BorderStyle.FixedSingle,
                .Margin = New Padding(0, 0, 0, 8)
            }
            pnlNotes.Controls.Add(txtNotes, 0, 1)

            Dim flwButtons As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.RightToLeft,
                .WrapContents = False,
                .Padding = New Padding(0, 6, 0, 0)
            }

            btnCancel = CivicCalmTheme.CreateIconButton("&Cancel", "x", 14, minHeight:=34, margin:=New Padding(8, 0, 0, 0))
            btnCancel.TabIndex = 8
            AddHandler btnCancel.Click, Sub()
                                            Me.DialogResult = DialogResult.Cancel
                                            Me.Close()
                                        End Sub

            btnSave = CivicCalmTheme.CreateIconButton("&Record Verification", "check", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=34, margin:=New Padding(0))
            btnSave.TabIndex = 7
            AddHandler btnSave.Click, AddressOf OnSaveVerification

            flwButtons.Controls.AddRange(New Control() {btnCancel, btnSave})

            tbl.Controls.Add(lblHeader, 0, 0)
            tbl.Controls.Add(lblSub, 0, 1)
            tbl.Controls.Add(chkRequesterVerified, 0, 2)
            tbl.Controls.Add(chkDetailsValidated, 0, 3)
            tbl.Controls.Add(chkReleasabilityChecked, 0, 4)
            tbl.Controls.Add(chkMarkRestricted, 0, 5)
            tbl.Controls.Add(txtRestrictionReason, 0, 6)
            tbl.Controls.Add(pnlNotes, 0, 7)
            tbl.Controls.Add(flwButtons, 0, 8)

            pnlCard.Controls.Add(tbl)
            Me.Controls.Add(pnlCard)
            Me.AcceptButton = btnSave
            Me.CancelButton = btnCancel
        End Sub

        Private Sub OnSaveVerification(sender As Object, e As EventArgs)
            epVerify.Clear()
            Dim hasError As Boolean = False
            If Not chkRequesterVerified.Checked Then
                epVerify.SetError(chkRequesterVerified, "Confirm requester identity and details.")
                hasError = True
            End If
            If Not chkDetailsValidated.Checked Then
                epVerify.SetError(chkDetailsValidated, "Confirm category, title, and request requirements.")
                hasError = True
            End If
            If Not chkReleasabilityChecked.Checked Then
                epVerify.SetError(chkReleasabilityChecked, "Confirm releasability review.")
                hasError = True
            End If
            Dim reason = txtRestrictionReason.Text.Trim()
            If chkMarkRestricted.Checked AndAlso String.IsNullOrWhiteSpace(reason) Then
                epVerify.SetError(txtRestrictionReason, "Enter a restriction reason for prohibited documents.")
                hasError = True
            End If
            If hasError Then Return

            MarkRestricted = chkMarkRestricted.Checked
            RestrictionReason = If(MarkRestricted, reason, "")
            VerificationNotes = txtNotes.Text.Trim()
            Me.DialogResult = DialogResult.OK
            Me.Close()
        End Sub
    End Class
End Namespace
