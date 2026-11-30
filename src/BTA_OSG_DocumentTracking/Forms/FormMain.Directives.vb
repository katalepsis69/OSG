Option Explicit On
Option Strict On

Imports System
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Private Sub SetupDirectivesView()
            viewDirectives = New Panel With {.Dock = DockStyle.Fill, .BackColor = CivicCalmTheme.ColorCanvas}

            Dim tblDirectives As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 1,
                .RowCount = 2,
                .BackColor = CivicCalmTheme.ColorCanvas,
                .Padding = New Padding(0)
            }
            tblDirectives.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblDirectives.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblDirectives.RowStyles.Add(New RowStyle(SizeType.Percent, 100.0F))

            Dim pnlTopCard As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .Margin = New Padding(0, 0, 0, 12),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16)
            }
            ApplyCardBorder(pnlTopCard)

            Dim tblDir As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 5,
                .RowCount = 2
            }
            tblDir.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 28.0F))
            tblDir.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 26.0F))
            tblDir.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 22.0F))
            tblDir.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 24.0F))
            tblDir.ColumnStyles.Add(New ColumnStyle(SizeType.AutoSize))
            tblDir.RowStyles.Add(New RowStyle(SizeType.AutoSize))
            tblDir.RowStyles.Add(New RowStyle(SizeType.AutoSize))

            cmbDirDocs = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList, .DropDownWidth = 420, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbDirective = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbDirective.Items.AddRange(DesktopDataCoordinator.DirectiveDisplayNames)
            cmbDirective.SelectedIndex = 0

            cmbDirAssign = New ComboBox With {.Dock = DockStyle.Fill, .DropDownStyle = ComboBoxStyle.DropDownList, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            txtDirNotes = New TextBox With {.Name = "txtDirNotes", .Dock = DockStyle.Fill, .Text = "", .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            btnApplyDirective = CivicCalmTheme.CreateIconButton("Lo&g Action Directive", "sparkle", backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(8, 0, 0, 0))
            AddHandler btnApplyDirective.Click, AddressOf OnApplyDirective

            tblDir.Controls.Add(New Label With {.Text = "Select Document:", .UseMnemonic = False, .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .Dock = DockStyle.Fill}, 0, 0)
            tblDir.Controls.Add(New Label With {.Text = "SG Directive:", .UseMnemonic = False, .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .Dock = DockStyle.Fill}, 1, 0)
            tblDir.Controls.Add(New Label With {.Text = "Reassign Staff:", .UseMnemonic = False, .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .Dock = DockStyle.Fill}, 2, 0)
            tblDir.Controls.Add(New Label With {.Text = "Directive Notes / Remarks:", .UseMnemonic = False, .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .Dock = DockStyle.Fill}, 3, 0)
            tblDir.Controls.Add(New Label With {.Text = "", .Dock = DockStyle.Fill}, 4, 0)

            tblDir.Controls.Add(cmbDirDocs, 0, 1)
            tblDir.Controls.Add(cmbDirective, 1, 1)
            tblDir.Controls.Add(cmbDirAssign, 2, 1)
            tblDir.Controls.Add(txtDirNotes, 3, 1)
            tblDir.Controls.Add(btnApplyDirective, 4, 1)

            pnlTopCard.Controls.Add(tblDir)

            Dim pnlGridCard As New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            ApplyCardBorder(pnlGridCard)

            Dim flwDirToolbar As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(0, 0, 0, 8)
            }
            Dim btnViewDirDoc = CivicCalmTheme.CreateIconButton("&View Document", "eye", 14, minHeight:=28, margin:=New Padding(0, 0, 8, 0))
            AddHandler btnViewDirDoc.Click, Sub() OpenSelectedDocumentDetail(dgvDirectives)
            flwDirToolbar.Controls.Add(btnViewDirDoc)

            dgvDirectives = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvDirectives)
            AddHandler dgvDirectives.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then OpenSelectedDocumentDetail(dgvDirectives)
            AddHandler dgvDirectives.KeyDown, Sub(s, e) HandleDocumentGridKeys(dgvDirectives, e)

            lblDirectivesWatermark = CreateGridWatermark(pnlGridCard)

            pnlGridCard.Controls.Add(dgvDirectives)
            pnlGridCard.Controls.Add(flwDirToolbar)

            tblDirectives.Controls.Add(pnlTopCard, 0, 0)
            tblDirectives.Controls.Add(pnlGridCard, 0, 1)

            viewDirectives.Controls.Add(tblDirectives)
            UpdateDirectivesAccessState()
        End Sub

        Private Sub UpdateDirectivesAccessState()
            If cmbDirDocs Is Nothing OrElse btnApplyDirective Is Nothing Then Return
            Dim canIssue As Boolean = False
            If CurrentUser IsNot Nothing Then
                Dim role = CurrentUser("Role").ToString()
                canIssue = (role = "Secretary-General" OrElse role = "SG" OrElse
                            role = "System Administrator" OrElse role = "SYSADMIN" OrElse
                            role = "OSG Chief" OrElse role = "OSG_CHIEF")
            End If
            cmbDirDocs.Enabled = canIssue
            cmbDirective.Enabled = canIssue
            cmbDirAssign.Enabled = canIssue
            txtDirNotes.Enabled = canIssue
            btnApplyDirective.Enabled = canIssue
        End Sub

        Private Sub OnApplyDirective(sender As Object, e As EventArgs)
            If CurrentUser Is Nothing Then
                lblStatusMessage.Text = "Authentication Required to Issue Directives."
                MessageBox.Show("RFID Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            ' Directives are an executive action (some rewrite document state), so they are
            ' gated like approve/release: SG, System Administrator, or OSG Chief.
            Dim role = CurrentUser("Role").ToString()
            If role <> "Secretary-General" AndAlso role <> "System Administrator" AndAlso role <> "SYSADMIN" AndAlso role <> "OSG Chief" AndAlso role <> "OSG_CHIEF" Then
                ReportRefusal("Access Denied: Only the Secretary-General may issue action directives.")
                MessageBox.Show("Only the Secretary-General (or a System Administrator) may log action directives.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            If cmbDirDocs.SelectedItem Is Nothing Then
                ReportRefusal("Validation Error: Please select a document.")
                Return
            End If

            ' A queued second Click re-validates successfully because the selections persist,
            ' so the button is disabled until the write (and its UI refresh) has completed.
            If Not btnApplyDirective.Enabled Then Return
            btnApplyDirective.Enabled = False
            Try
                Dim docStr = cmbDirDocs.SelectedItem.ToString()
                Dim docId As Integer = DocumentIdFromComboItem(docStr)
                If docId <= 0 Then
                    ReportRefusal("Validation Error: Please select a valid document.")
                    Return
                End If

                Dim directive = cmbDirective.SelectedItem.ToString()
                Dim assign = If(cmbDirAssign.SelectedItem IsNot Nothing, cmbDirAssign.SelectedItem.ToString(), "")

                Dim currentUserId As Integer = CurrentStaffUserId()
                Dim currentUserName As String = If(CurrentUser IsNot Nothing, CurrentUser("FullName").ToString(), "System Staff")

                If Program.Coordinator IsNot Nothing Then
                    Program.Coordinator.ApplyDirective(docId, directive, assign, txtDirNotes.Text.Trim(), currentUserName, currentUserId)
                Else
                    EmbeddedDB.AddDirective(docId, directive, assign, txtDirNotes.Text.Trim(), currentUserName, issuedByUserId:=currentUserId, directiveCode:=DesktopDataCoordinator.DirectiveCodeFor(directive))
                    EmbeddedDB.LogAudit(currentUserName, String.Format("Applied SG Directive [{0}] to Doc ID #{1}", directive, docId), userId:=currentUserId, actionType:="DIRECTIVE_ADDED")
                End If

                lblStatusMessage.Text = String.Format("Action Directive Logged: [{0}] applied to Doc ID #{1}", directive, docId)
                txtDirNotes.Text = ""
                RefreshActiveTabGrid()
            Finally
                btnApplyDirective.Enabled = True
            End Try
        End Sub

        ''' <summary>
        ''' The directives combo items are "ID {n}: [{code}] {title}" (built by
        ''' RefreshDirectivesGrid); this parses the id part and returns 0 when the text
        ''' does not match the format. The selection-restore path and ApplyDirective read
        ''' the same fact through this one parser.
        ''' </summary>
        Private Shared Function DocumentIdFromComboItem(text As String) As Integer
            Dim match = System.Text.RegularExpressions.Regex.Match(If(text, ""), "^ID (\d+):")
            Dim id As Integer = 0
            If match.Success Then Integer.TryParse(match.Groups(1).Value, id)
            Return id
        End Function
    End Class
End Namespace
