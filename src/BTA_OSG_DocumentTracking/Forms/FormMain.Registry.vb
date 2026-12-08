Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Private Sub SetupRegistryView()
            viewRegistry = New Panel With {.Dock = DockStyle.Fill, .BackColor = CivicCalmTheme.ColorCanvas}

            Dim tblMain As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 1
            }
            tblMain.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, Dpi(400.0F)))
            tblMain.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))

            ' Left: Form Card Panel
            Dim pnlFormCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16),
                .Margin = New Padding(0, 0, 16, 0)
            }
            ApplyCardBorder(pnlFormCard)

            Dim pnlFormScroll As New Panel With {
                .Dock = DockStyle.Fill,
                .AutoScroll = True,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            txtTitle = New TextBox With {.Height = 28, .Text = "", .PlaceholderText = "Enter official document title or subject", .TabIndex = 1, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            cmbDocType = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Height = 28, .TabIndex = 2, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbDocType.Items.AddRange(New Object() {"Regular Communication", "Legislative", "Finance"})
            cmbDocType.SelectedIndex = 0

            cmbSubcategory = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Height = 28, .TabIndex = 3, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            AddHandler cmbDocType.SelectedIndexChanged, Sub() RefreshSubcategoryOptions()
            RefreshSubcategoryOptions()

            cmbFlowDirection = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Height = 28, .TabIndex = 3, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbFlowDirection.Items.AddRange(New Object() {"Incoming", "Outgoing"})
            cmbFlowDirection.SelectedIndex = 0

            cmbDeadlinePreset = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Height = 28, .TabIndex = 4, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbDeadlinePreset.Items.AddRange(New Object() {"24 Hours", "3 Days", "7 Days", "15 Days", "Custom"})
            cmbDeadlinePreset.SelectedIndex = 1

            ' The picker only applies on the Custom preset; UpdateDeadlineState keeps it
            ' disabled (and the hint clear) until Custom is selected.
            dtpDeadline = New DateTimePicker With {
                .Format = DateTimePickerFormat.Custom,
                .CustomFormat = "yyyy-MM-dd HH:mm",
                .Height = 28,
                .TabIndex = 5,
                .Enabled = False,
                .Value = DateTime.Now.AddDays(3),
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk
            }
            lblDeadlineHint = New Label With {
                .Text = "",
                .AutoSize = True,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Margin = New Padding(0, 0, 0, 6)
            }
            AddHandler cmbDeadlinePreset.SelectedIndexChanged, Sub()
                                                                   If cmbDeadlinePreset.SelectedItem IsNot Nothing Then
                                                                       Select Case cmbDeadlinePreset.SelectedItem.ToString()
                                                                           Case "24 Hours" : dtpDeadline.Value = DateTime.Now.AddHours(24)
                                                                           Case "3 Days" : dtpDeadline.Value = DateTime.Now.AddDays(3)
                                                                           Case "7 Days" : dtpDeadline.Value = DateTime.Now.AddDays(7)
                                                                           Case "15 Days" : dtpDeadline.Value = DateTime.Now.AddDays(15)
                                                                       End Select
                                                                   End If
                                                                   UpdateDeadlineState()
                                                               End Sub
            AddHandler dtpDeadline.ValueChanged, Sub() UpdateDeadlineState()
            UpdateDeadlineState()

            cmbOrigin = NewSuggestionCombo(6)
            cmbDest = NewSuggestionCombo(7)
            cmbCabinet = NewSuggestionCombo(8)
            cmbShelf = NewSuggestionCombo(9)
            cmbBox = NewSuggestionCombo(10)

            txtGDrive = New TextBox With {.Height = 28, .Text = "", .PlaceholderText = "Paste Drive link or attach PDF below", .TabIndex = 11, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            btnAttachScan = CivicCalmTheme.CreateIconButton("&Attach / Scan Document", "folder-open", 14, margin:=New Padding(0, 2, 0, 6), tabIndex:=12)
            AddHandler btnAttachScan.Click, AddressOf OnAttachScanDocument

            cmbAssignedStaff = New ComboBox With {.DropDownStyle = ComboBoxStyle.DropDownList, .Height = 28, .TabIndex = 13, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}

            btnRegister = CivicCalmTheme.CreateIconButton("&Register OPSEC Document", "plus", 18, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 12, 0, 12), tabIndex:=14)
            AddHandler btnRegister.Click, AddressOf OnRegisterDocument

            ' Six equal columns let related fields share a row: a full-width field spans six, a
            ' pair spans three, the landmark triple spans two each. One field per row made the
            ' form taller than its card, so the desk scrolled a form that already had room.
            Dim pnlFormFlow As New TableLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .ColumnCount = 6,
                .BackColor = CivicCalmTheme.ColorSurface
            }
            For c As Integer = 0 To 5
                pnlFormFlow.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F / 6.0F))
            Next

            Dim nextRow As Integer = 0
            Dim openLabel As Integer = -1
            Dim colsUsed As Integer = 0

            Dim EnsureOpen = Sub()
                                  If openLabel >= 0 Then Return
                                  openLabel = nextRow
                                  colsUsed = 0
                                  pnlFormFlow.RowStyles.Add(New RowStyle(SizeType.AutoSize))
                                  pnlFormFlow.RowStyles.Add(New RowStyle(SizeType.AutoSize))
                                  nextRow += 2
                              End Sub

            Dim AddField = Sub(labelText As String, ctrl As Control, span As Integer)
                                EnsureOpen()
                                Dim lbl As New Label With {
                                    .Text = labelText,
                                    .Dock = DockStyle.Fill,
                                    .Font = CivicCalmTheme.FontFieldLabel,
                                    .ForeColor = CivicCalmTheme.ColorInkMuted,
                                    .TextAlign = ContentAlignment.BottomLeft,
                                    .Margin = New Padding(0, 6, 8, 0)
                                }
                                ctrl.Dock = DockStyle.Fill
                                ctrl.Margin = New Padding(0, 0, If(TypeOf ctrl Is TextBox OrElse TypeOf ctrl Is DateTimePicker, 20, 8), 8)
                                pnlFormFlow.Controls.Add(lbl, colsUsed, openLabel)
                                pnlFormFlow.SetColumnSpan(lbl, span)
                                pnlFormFlow.Controls.Add(ctrl, colsUsed, openLabel + 1)
                                pnlFormFlow.SetColumnSpan(ctrl, span)
                                colsUsed += span
                                If colsUsed >= 6 Then openLabel = -1
                            End Sub

            ' A control with no label of its own: it takes a whole row and closes any row still
            ' open, so a wide item never lands beside a field's leftover column space.
            Dim AddWide = Sub(ctrl As Control)
                               openLabel = -1
                               EnsureOpen()
                               ctrl.Dock = If(TypeOf ctrl Is Button, DockStyle.None, DockStyle.Fill)
                               pnlFormFlow.Controls.Add(ctrl, 0, openLabel)
                               pnlFormFlow.SetColumnSpan(ctrl, 6)
                               openLabel = -1
                           End Sub

            AddField("Document Title / Subject *:", txtTitle, 6)
            AddField("Classification Category:", cmbDocType, 3)
            AddField("Flow Direction:", cmbFlowDirection, 3)
            AddField("Subcategory / Document Type:", cmbSubcategory, 6)
            AddField("Processing Deadline Preset:", cmbDeadlinePreset, 3)
            AddField("Target Deadline (Date/Time):", dtpDeadline, 3)
            AddWide(lblDeadlineHint)
            AddField("Originating Office:", cmbOrigin, 3)
            AddField("Destination Office:", cmbDest, 3)
            AddField("Cabinet ID:", cmbCabinet, 2)
            AddField("Shelf No:", cmbShelf, 2)
            AddField("Box Code:", cmbBox, 2)
            AddField("Digital Soft Copy Reference *:", txtGDrive, 6)
            AddWide(btnAttachScan)
            AddField("Assigned Staff Officer:", cmbAssignedStaff, 6)
            Dim flwRegisterRow As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0)
            }
            Dim btnClearForm = CivicCalmTheme.CreateIconButton("&Clear Form", "x", 14, minHeight:=34, margin:=New Padding(0, 12, 8, 12))
            AddHandler btnClearForm.Click, Sub() ClearRegistrationInputs(True)
            flwRegisterRow.Controls.Add(btnClearForm)
            btnRegister.Margin = New Padding(0, 12, 0, 12)
            btnRegister.AutoSize = True
            btnRegister.AutoSizeMode = AutoSizeMode.GrowAndShrink
            flwRegisterRow.Controls.Add(btnRegister)
            lblRegistryAccessNotice = New Label With {
                .Text = "",
                .AutoSize = True,
                .MaximumSize = New Size(CInt(Dpi(350.0F)), 0),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorWarning,
                .Margin = New Padding(0, 0, 0, 8),
                .Visible = False
            }
            AddWide(lblRegistryAccessNotice)
            AddWide(flwRegisterRow)

            pnlFormScroll.Controls.Add(pnlFormFlow)
            pnlFormCard.Controls.Add(pnlFormScroll)

            ' Right: Grid Card Panel
            Dim pnlGridCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12)
            }
            ApplyCardBorder(pnlGridCard)

            Dim flwToolbar As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(0, 0, 0, 8)
            }
            btnViewRegistryDetail = CivicCalmTheme.CreateIconButton("&View Details && History", "eye", margin:=New Padding(0, 0, 8, 0))
            AddHandler btnViewRegistryDetail.Click, Sub() OpenSelectedDocumentDetail(dgvRegistry)
            flwToolbar.Controls.Add(btnViewRegistryDetail)

            Dim btnQuickViewRegistry = CivicCalmTheme.CreateIconButton("&Quick View", "eye", 14, margin:=New Padding(0, 0, 8, 0))
            AddHandler btnQuickViewRegistry.Click, Sub() OpenSelectedDocumentQuickView(dgvRegistry)
            flwToolbar.Controls.Add(btnQuickViewRegistry)

            btnRouteRegistrySelected = CivicCalmTheme.CreateIconButton("Route &Selection", "arrows-split", 16, minHeight:=34, margin:=New Padding(0, 0, 8, 0))
            AddHandler btnRouteRegistrySelected.Click, Sub() RouteSelectedDocuments(dgvRegistry)
            flwToolbar.Controls.Add(btnRouteRegistrySelected)

            Dim btnPrintRegistrySlip = CivicCalmTheme.CreateIconButton("&Print Routing Slip", "printer", 16, minHeight:=34, margin:=New Padding(0))
            AddHandler btnPrintRegistrySlip.Click, Sub() PrintSelectedDocumentRoutingSlip(dgvRegistry)
            flwToolbar.Controls.Add(btnPrintRegistrySlip)

            dgvRegistry = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvRegistry)
            AttachDocumentGridContextMenu(dgvRegistry)
            AddHandler dgvRegistry.CellDoubleClick, Sub(s, e) If e.RowIndex >= 0 Then OpenSelectedDocumentDetail(dgvRegistry)
            AddHandler dgvRegistry.KeyDown, Sub(s, e) HandleDocumentGridKeys(dgvRegistry, e)

            lblRegistryWatermark = CreateGridWatermark(pnlGridCard)

            pnlGridCard.Controls.Add(dgvRegistry)
            pnlGridCard.Controls.Add(flwToolbar)

            tblMain.Controls.Add(pnlFormCard, 0, 0)
            tblMain.Controls.Add(pnlGridCard, 1, 0)
            viewRegistry.Controls.Add(tblMain)

            LoadRegistrySuggestions()
        End Sub

        Private Sub RefreshSubcategoryOptions()
            If cmbSubcategory Is Nothing OrElse cmbDocType Is Nothing Then Return
            Dim selectedCategory = If(cmbDocType.SelectedItem IsNot Nothing, cmbDocType.SelectedItem.ToString(), "Regular Communication")
            Dim items = DocumentService.SubcategoriesForCategory(selectedCategory)
            cmbSubcategory.BeginUpdate()
            Try
                cmbSubcategory.Items.Clear()
                For Each item In items
                    cmbSubcategory.Items.Add(item)
                Next
                If cmbSubcategory.Items.Count > 0 Then cmbSubcategory.SelectedIndex = 0
            Finally
                cmbSubcategory.EndUpdate()
            End Try
        End Sub

        ' Editable dropdown that offers values already used on earlier documents: the arrow
        ' lists the full history, typing filters it, and free text is still accepted.
        Private Function NewSuggestionCombo(tabIndex As Integer) As ComboBox
            Dim cb As New ComboBox With {
                .DropDownStyle = ComboBoxStyle.DropDown,
                .Height = 28,
                .TabIndex = tabIndex,
                .DropDownWidth = 460,
                .BackColor = CivicCalmTheme.ColorSurface,
                .ForeColor = CivicCalmTheme.ColorInk
            }
            Try
                If System.Threading.Thread.CurrentThread.GetApartmentState() = System.Threading.ApartmentState.STA Then
                    cb.AutoCompleteMode = AutoCompleteMode.SuggestAppend
                    cb.AutoCompleteSource = AutoCompleteSource.ListItems
                End If
            Catch ex As System.Threading.ThreadStateException
                ' Suppress in MTA test runners where OLE COM autocomplete is unsupported
            End Try
            Return cb
        End Function

        ' Seed the registry dropdowns with every value already on file so clerks repick
        ' instead of retyping. The document rows are the only store: a registered value
        ' persists with its document, and sync brings in rows from other workstations.
        Private Sub LoadRegistrySuggestions()
            If cmbOrigin Is Nothing Then Return
            FillSuggestionCombo(cmbOrigin, DistinctDocumentColumn("OriginatingOffice"))
            FillSuggestionCombo(cmbDest, DistinctDocumentColumn("DestinationOffice"))
            FillSuggestionCombo(cmbCabinet, DistinctDocumentColumn("CabinetID"))
            FillSuggestionCombo(cmbShelf, DistinctDocumentColumn("ShelfNo"))
            FillSuggestionCombo(cmbBox, DistinctDocumentColumn("BoxCode"))
        End Sub

        Private Sub FillSuggestionCombo(cmb As ComboBox, values As List(Of String))
            If cmb.Focused OrElse cmb.DroppedDown Then Return
            If cmb.Items.Count = values.Count Then
                Dim same As Boolean = True
                For i As Integer = 0 To values.Count - 1
                    If Not String.Equals(cmb.Items(i).ToString(), values(i), StringComparison.Ordinal) Then
                        same = False
                        Exit For
                    End If
                Next
                If same Then Return
            End If

            Dim typed As String = cmb.Text
            cmb.BeginUpdate()
            Try
                cmb.Items.Clear()
                For Each v In values
                    cmb.Items.Add(v)
                Next
                If cmb.Text <> typed Then cmb.Text = typed
            Finally
                cmb.EndUpdate()
            End Try
        End Sub

        Private Function DistinctDocumentColumn(columnName As String) As List(Of String)
            Dim values As New List(Of String)()
            Dim dt = EmbeddedDB.DataSet.Tables("Documents")
            If dt Is Nothing OrElse Not dt.Columns.Contains(columnName) Then Return values
            Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each row As DataRow In dt.Rows
                If IsDBNull(row(columnName)) Then Continue For
                Dim v = row(columnName).ToString().Trim()
                If v.Length > 0 AndAlso seen.Add(v) Then values.Add(v)
            Next
            values.Sort(StringComparer.CurrentCultureIgnoreCase)
            Return values
        End Function

        ' The picker only applies on the Custom preset; presets compute the deadline
        ' themselves. Custom values get a live hint: amber when the deadline lands within
        ' 24 hours, red plus a blocking error when it is already past.
        Private Sub UpdateDeadlineState()
            Dim isCustom As Boolean = cmbDeadlinePreset.SelectedItem IsNot Nothing AndAlso cmbDeadlinePreset.SelectedItem.ToString().Equals("Custom", StringComparison.OrdinalIgnoreCase)
            dtpDeadline.Enabled = isCustom
            epValidation.SetError(dtpDeadline, "")
            If Not isCustom Then
                lblDeadlineHint.Text = ""
                Return
            End If
            If dtpDeadline.Value <= DateTime.Now Then
                lblDeadlineHint.Text = "Target deadline cannot be in the past."
                lblDeadlineHint.ForeColor = CivicCalmTheme.ColorDanger
                epValidation.SetError(dtpDeadline, "Pick a date and time later than now, or choose a preset.")
            ElseIf dtpDeadline.Value <= DateTime.Now.AddHours(24) Then
                lblDeadlineHint.Text = "This deadline falls due within 24 hours."
                lblDeadlineHint.ForeColor = CivicCalmTheme.ColorWarning
            Else
                lblDeadlineHint.Text = ""
            End If
        End Sub

        Private Function DeadlineValidationError() As String
            If cmbDeadlinePreset.SelectedItem Is Nothing OrElse Not cmbDeadlinePreset.SelectedItem.ToString().Equals("Custom", StringComparison.OrdinalIgnoreCase) Then Return ""
            If dtpDeadline.Value <= DateTime.Now Then Return "Target deadline cannot be in the past. Pick a later date and time."
            Return ""
        End Function

        Private Sub OnAttachScanDocument(sender As Object, e As EventArgs)
            Using ofd As New OpenFileDialog()
                ofd.Title = "Select Scanned Document or PDF Attachment"
                ' PDF only: the launch and preview paths (ValidateGDriveURL) accept local .pdf
                ' files, so inviting the operator to attach a JPG or DOCX would store a link
                ' the system then refuses to open.
                ofd.Filter = "PDF Files (*.pdf)|*.pdf"
                If ofd.ShowDialog(Me) = DialogResult.OK Then
                    ' Staging copies the scan into the office's Drive sync folder so Google
                    ' Drive uploads it in the background and every desk previews the same
                    ' stored path. With no folder configured the picked path is stored as is.
                    Dim staged As String = ofd.FileName
                    Dim stageErr As String = ""
                    If AppStartup.PdfService IsNot Nothing AndAlso AppStartup.PdfService.StageScan(ofd.FileName, staged, stageErr) Then
                        txtGDrive.Text = staged
                        lblStatusMessage.Text = If(staged <> ofd.FileName,
                            "Scan filed into the Drive scans folder; Google Drive will upload it in the background.",
                            "Attachment selected: " & System.IO.Path.GetFileName(staged))
                        ' The staging decision is an audit fact: the trail must answer where a
                        ' copy of an official scan was placed, not only what the document row
                        ' finally stored.
                        EmbeddedDB.LogAudit(If(CurrentUser IsNot Nothing, CurrentUser("FullName").ToString(), "SYSTEM"),
                            If(staged <> ofd.FileName,
                               "Scan staged into the scans folder: " & System.IO.Path.GetFileName(staged),
                               "Scan picked without staging (no scans folder configured): " & System.IO.Path.GetFileName(staged)),
                            actionType:="SCAN_STAGED")
                    Else
                        txtGDrive.Text = ofd.FileName
                        lblStatusMessage.Text = "Scan not staged (" & stageErr & "). Storing the picked file as is."
                        EmbeddedDB.LogAudit(If(CurrentUser IsNot Nothing, CurrentUser("FullName").ToString(), "SYSTEM"),
                            "Scan staging failed (" & stageErr & "): stored the picked file instead. " & System.IO.Path.GetFileName(ofd.FileName),
                            actionType:="SCAN_STAGE_FAILED")
                    End If
                End If
            End Using
        End Sub

        Private Function ValidateRegistrationInputs() As Boolean
            If CurrentUser IsNot Nothing AndAlso Not SessionManager.SignedInActorHasPermission(CurrentStaffUserId(), RbacPolicy.DOC_CREATE) Then
                ReportRefusal("Access Denied: Secretary-General oversees and approves documents; section staff handle registration.")
                Return False
            End If

            epValidation.SetError(txtTitle, "")
            epValidation.SetError(dtpDeadline, "")
            epValidation.SetError(txtGDrive, "")

            If String.IsNullOrWhiteSpace(txtTitle.Text) Then
                epValidation.SetError(txtTitle, "Please enter Document Title.")
                ReportRefusal("Validation Error: Document Title is required.")
                txtTitle.Focus()
                Return False
            End If

            Dim deadlineError As String = DeadlineValidationError()
            If deadlineError <> "" Then
                epValidation.SetError(dtpDeadline, deadlineError)
                lblDeadlineHint.Text = "Target deadline cannot be in the past."
                lblDeadlineHint.ForeColor = CivicCalmTheme.ColorDanger
                ReportRefusal("Validation Error: " & deadlineError)
                dtpDeadline.Focus()
                Return False
            End If

            If String.IsNullOrWhiteSpace(txtGDrive.Text) Then
                epValidation.SetError(txtGDrive, "Please attach a scanned PDF or enter a Digital Soft Copy link.")
                ReportRefusal("Validation Error: Digital Soft Copy scan or link is required.")
                txtGDrive.Focus()
                Return False
            End If

            Dim errUrlMsg As String = ""
            If Not EmbeddedDB.ValidateGDriveURL(txtGDrive.Text, errUrlMsg) Then
                epValidation.SetError(txtGDrive, errUrlMsg)
                lblStatusMessage.Text = "Invalid Soft Copy URL: " & errUrlMsg
                txtGDrive.Focus()
                Return False
            End If

            Return True
        End Function

        ''' <param name="fullReset">True from the Clear Form button: also blanks the storage
        ''' landmarks. The post-registration reset keeps Origin/Destination/Cabinet/Shelf/Box
        ''' so a batch clerk registering same-office documents types the title and nothing else.</param>
        Private Sub ClearRegistrationInputs(Optional fullReset As Boolean = False)
            txtTitle.Text = ""
            txtGDrive.Text = ""
            If fullReset Then
                cmbOrigin.Text = ""
                cmbDest.Text = ""
                cmbCabinet.Text = ""
                cmbShelf.Text = ""
                cmbBox.Text = ""
                If cmbDocType.Items.Count > 0 Then cmbDocType.SelectedIndex = 0
                RefreshSubcategoryOptions()
                If cmbFlowDirection.Items.Count > 0 Then cmbFlowDirection.SelectedIndex = 0
                If cmbDeadlinePreset.Items.Count > 1 Then cmbDeadlinePreset.SelectedIndex = 1
            End If
            epValidation.Clear()
            txtTitle.Focus()
        End Sub

        Private Sub OnRegisterDocument(sender As Object, e As EventArgs)
            epValidation.Clear()
            If Not ValidateRegistrationInputs() Then Return
            ' Double-submit guard: a queued second click of a double-click re-validates fine
            ' and would file the same document twice on the office's primary intake action.
            If _registerInFlight Then Return
            _registerInFlight = True
            btnRegister.Enabled = False
            Try
                RegisterDocumentCore()
            Finally
                _registerInFlight = False
                btnRegister.Enabled = SessionManager.HasPermission(RbacPolicy.DOC_CREATE)
            End Try
        End Sub

        Private _registerInFlight As Boolean = False

        Private Sub RegisterDocumentCore()

            Dim docType = If(cmbDocType.SelectedItem IsNot Nothing, cmbDocType.SelectedItem.ToString(), "Regular Communication")
            Dim subcategory = If(cmbSubcategory IsNot Nothing AndAlso cmbSubcategory.SelectedItem IsNot Nothing, cmbSubcategory.SelectedItem.ToString(), "")
            Dim flowDir = If(cmbFlowDirection.SelectedItem IsNot Nothing, cmbFlowDirection.SelectedItem.ToString().ToUpperInvariant(), "INCOMING")
            Dim code = EmbeddedDB.GenerateDocCode(docType)
            Dim assigned = If(cmbAssignedStaff.SelectedItem IsNot Nothing, cmbAssignedStaff.SelectedItem.ToString(), "")
            Dim assignedSec = DocumentService.GetDefaultSectionForCategory(docType)
            ' Constraint the column name hides: TargetDeadlineUTC stores shop-local wall
            ' time exactly as the operator picked it (dtpDeadline is local), and every
            ' reader (grid tint, quick view, detail display) compares it against
            ' DateTime.Now. Converting this to real UTC is an atomic schema-and-readers
            ' change, deliberately not done inline; the portal never reads this column.
            Dim targetDeadline = dtpDeadline.Value.ToString("yyyy-MM-dd HH:mm:ss")
            Dim initialStatus = "FOR_REVIEW"
            Dim currentUserOffice As String = If(CurrentUser IsNot Nothing AndAlso CurrentUser.Table.Columns.Contains("Office") AndAlso Not IsDBNull(CurrentUser("Office")) AndAlso Not String.IsNullOrWhiteSpace(CurrentUser("Office").ToString()),
                                                 CurrentUser("Office").ToString(),
                                                 If(CurrentUser IsNot Nothing AndAlso CurrentUser.Table.Columns.Contains("Role") AndAlso Not IsDBNull(CurrentUser("Role")), CurrentUser("Role").ToString(), SectionNames.Records))
            Dim lastAction = "Registered by " & currentUserOffice & " and routed to " & assignedSec

            Dim currentUserId As Integer = CurrentStaffUserId()
            Dim currentUserName As String = If(CurrentUser IsNot Nothing, CurrentUser("FullName").ToString(), "System Staff")

            If Program.Coordinator IsNot Nothing Then
                ' The coordinator mints the code in SQL when it can reach the server, so the
                ' code that comes back is the one that was filed. The local code above is only
                ' the offline fallback.
                code = Program.Coordinator.RegisterDocument(code, docType, txtTitle.Text.Trim(), cmbOrigin.Text.Trim(), cmbDest.Text.Trim(), cmbCabinet.Text.Trim(), cmbShelf.Text.Trim(), cmbBox.Text.Trim(), txtGDrive.Text.Trim(), initialStatus, assigned, flowDir, assignedSec, targetDeadline, "", lastAction, currentUserName, currentUserId, subcategory:=subcategory, createdByOffice:=currentUserOffice)
            Else
                EmbeddedDB.AddDocument(code, docType, txtTitle.Text.Trim(), cmbOrigin.Text.Trim(), cmbDest.Text.Trim(), cmbCabinet.Text.Trim(), cmbShelf.Text.Trim(), cmbBox.Text.Trim(), txtGDrive.Text.Trim(), initialStatus, assigned, flowDir, assignedSec, targetDeadline, "", lastAction, createdByUserId:=currentUserId, subcategory:=subcategory, createdByOffice:=currentUserOffice)
                EmbeddedDB.LogAudit(currentUserName, String.Format("Registered New OPSEC Document [{0}] : {1} (Auto-routed to {2})", code, txtTitle.Text.Trim(), assignedSec), userId:=currentUserId, actionType:="DOCUMENT_REGISTERED")
            End If

            lblStatusMessage.Text = String.Format("Document Registered: {0} [{1}] routed to {2}", code, txtTitle.Text.Trim(), assignedSec)
            ' This seat created the document: its own sync echo must not ring the
            ' "routed to you" chime back at the registering desk.
            MarkDocumentAsOwn(code)
            ClearRegistrationInputs()
            RefreshActiveTabGrid()
        End Sub
    End Class
End Namespace
