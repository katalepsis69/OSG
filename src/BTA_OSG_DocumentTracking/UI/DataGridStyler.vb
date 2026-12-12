Option Explicit On
Option Strict On

Imports System.Drawing
Imports System.Reflection
Imports System.Windows.Forms

Namespace BTA_OSG
    Public NotInheritable Class DataGridStyler
        Private Sub New()
        End Sub

        ' Badge fills need an 8px gutter so a status colour never touches the neighbouring column's text;
        ' regular columns use 5px so dense 14-column document grids fit cleanly without clipping.
        Private Shared ReadOnly CellGutter As New Padding(5, 2, 5, 2)
        Private Shared ReadOnly StatusCellGutter As New Padding(8, 2, 8, 2)

        ' A Drive URL is one unbreakable token, so rendering it raw clips the text and inflates the
        ' column; the grid states whether a soft copy is attached and keeps the link in the tooltip.
        Private Const SoftCopyLinkLabel As String = "Attached"
        Private Const SoftCopyMissingLabel As String = "Not Attached"

        Public Shared Sub ApplyCivicStyle(dgv As DataGridView)
            If dgv Is Nothing Then Return

            dgv.AutoGenerateColumns = True
            dgv.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None
            dgv.EnableHeadersVisualStyles = False
            dgv.BackgroundColor = CivicCalmTheme.ColorSurface
            dgv.BorderStyle = BorderStyle.FixedSingle
            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal
            dgv.GridColor = CivicCalmTheme.ColorBorder
            dgv.ColumnHeadersHeight = 32
            dgv.RowTemplate.Height = 28
            dgv.SelectionMode = DataGridViewSelectionMode.FullRowSelect
            dgv.MultiSelect = True
            ' Native Ctrl+C: selected rows (or the focused row) copy tab-separated with the
            ' header row included, so pasting into Excel or an email needs no export code.
            dgv.ClipboardCopyMode = DataGridViewClipboardCopyMode.EnableAlwaysIncludeHeaderText
            dgv.RowHeadersVisible = False

            ' Enable DoubleBuffered via reflection to prevent flicker during fast scrolling
            Dim prop = GetType(Control).GetProperty("DoubleBuffered", BindingFlags.Instance Or BindingFlags.NonPublic)
            If prop IsNot Nothing Then
                prop.SetValue(dgv, True, Nothing)
            End If

            ' Column Headers (Tier 2 Recessed Well)
            dgv.ColumnHeadersDefaultCellStyle.BackColor = CivicCalmTheme.ColorWell
            dgv.ColumnHeadersDefaultCellStyle.ForeColor = CivicCalmTheme.ColorInk
            dgv.ColumnHeadersDefaultCellStyle.SelectionBackColor = CivicCalmTheme.ColorWell
            dgv.ColumnHeadersDefaultCellStyle.SelectionForeColor = CivicCalmTheme.ColorInk
            dgv.ColumnHeadersDefaultCellStyle.Font = CivicCalmTheme.FontFieldLabel
            dgv.ColumnHeadersDefaultCellStyle.WrapMode = DataGridViewTriState.True
            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize

            ' Default Row Styling (Pure White)
            dgv.DefaultCellStyle.BackColor = CivicCalmTheme.ColorSurface
            dgv.DefaultCellStyle.ForeColor = CivicCalmTheme.ColorInk
            dgv.DefaultCellStyle.Font = CivicCalmTheme.FontTabular
            dgv.DefaultCellStyle.SelectionBackColor = CivicCalmTheme.ColorPrimarySoft
            dgv.DefaultCellStyle.SelectionForeColor = CivicCalmTheme.ColorPrimary
            dgv.DefaultCellStyle.WrapMode = DataGridViewTriState.True

            ' Alternating Row Styling (Soft Off-White Tint #F9FAFB)
            dgv.AlternatingRowsDefaultCellStyle.BackColor = ColorTranslator.FromHtml("#F9FAFB")
            dgv.AlternatingRowsDefaultCellStyle.ForeColor = CivicCalmTheme.ColorInk
            dgv.AlternatingRowsDefaultCellStyle.SelectionBackColor = CivicCalmTheme.ColorPrimarySoft
            dgv.AlternatingRowsDefaultCellStyle.SelectionForeColor = CivicCalmTheme.ColorPrimary
            dgv.AlternatingRowsDefaultCellStyle.WrapMode = DataGridViewTriState.True

            ' Auto-size row heights to always display full content without truncation.
            ' DisplayedCellsExceptHeaders bounds each layout pass to the rows on screen;
            ' rows re-measure as they scroll into view, so large registries stay responsive.
            dgv.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders

            RemoveHandler dgv.CellFormatting, AddressOf HandleCellFormatting
            AddHandler dgv.CellFormatting, AddressOf HandleCellFormatting
            RemoveHandler dgv.ColumnAdded, AddressOf HandleColumnAdded
            AddHandler dgv.ColumnAdded, AddressOf HandleColumnAdded
            RemoveHandler dgv.DataError, AddressOf HandleDataError
            AddHandler dgv.DataError, AddressOf HandleDataError
        End Sub

        ' A Byte() token auto-generates as an image cell; hiding after binding is too late.
        Private Shared Sub HandleColumnAdded(sender As Object, e As DataGridViewColumnEventArgs)
            If e.Column IsNot Nothing AndAlso String.Equals(e.Column.Name, "RowVersion", StringComparison.Ordinal) Then
                e.Column.Visible = False
            End If
        End Sub

        ' RowVersion Byte() cells can trigger ImageConverter FormatException/ArgumentException
        ' when WinForms probes FormattedValue before hiding; suppress the modal error dialog.
        Private Shared Sub HandleDataError(sender As Object, e As DataGridViewDataErrorEventArgs)
            Dim dgv = TryCast(sender, DataGridView)
            AppGlobalExceptionHandler.LogSilent(e.Exception, If(dgv IsNot Nothing, dgv.Name & " grid data error", "Grid data error"))
            e.ThrowException = False
            e.Cancel = False
        End Sub

        Private Shared Sub ApplyStatusBadge(e As DataGridViewCellFormattingEventArgs, backColor As Color, foreColor As Color)
            e.CellStyle.BackColor = backColor
            e.CellStyle.ForeColor = foreColor
            e.CellStyle.SelectionBackColor = backColor
            e.CellStyle.SelectionForeColor = foreColor
        End Sub

        Private Shared Sub HandleCellFormatting(sender As Object, e As DataGridViewCellFormattingEventArgs)
            Dim dgv = TryCast(sender, DataGridView)
            If dgv Is Nothing OrElse e.RowIndex < 0 OrElse e.ColumnIndex < 0 Then Return

            Select Case dgv.Columns(e.ColumnIndex).Name
                Case "CurrentStatus"
                    FormatStatusCell(e)
                Case "GDriveURL"
                    FormatSoftCopyCell(dgv, e)
                Case "TargetDeadlineUTC"
                    FormatDeadlineCell(dgv, e)
                Case "ActionType", "ActionTaken"
                    FormatAuditActionTypeCell(e)
                Case "SGDirective"
                    FormatDirectiveActionCell(e)
                Case "Category"
                    If dgv.Columns.Contains("ControlNumber") Then FormatPortalCategoryCell(e)
                Case "Status"
                    If dgv.Columns.Contains("StepNo") Then FormatStepStatusCell(e)
            End Select
        End Sub

        ''' <summary>
        ''' The captured target deadline only means something while the document can still
        ''' move: terminal rows keep the plain text. Due-within-24h gets the bold amber
        ''' pair, overdue gets the bold crimson danger pair; unparseable text stays as stored.
        ''' </summary>
        Private Shared Sub FormatDeadlineCell(dgv As DataGridView, e As DataGridViewCellFormattingEventArgs)
            Dim raw As String = ""
            If e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value) Then
                raw = e.Value.ToString().Trim()
            End If
            If raw = "" Then Return

            Dim statusCell = dgv.Rows(e.RowIndex).Cells("CurrentStatus")
            Dim docStatus = If(statusCell IsNot Nothing, Convert.ToString(statusCell.Value), "")

            Dim backColor As Color = Nothing
            Dim foreColor As Color = Nothing
            If DeadlineTint(raw, docStatus, backColor, foreColor) Then
                Dim pillBg = If(foreColor = CivicCalmTheme.ColorDanger, CivicCalmTheme.ColorBadgeRevisionBg, CivicCalmTheme.ColorBadgeReceivedBg)
                ApplyStatusBadge(e, pillBg, CivicCalmTheme.ColorBadgeText)
                e.CellStyle.Font = CivicCalmTheme.FontFieldLabel
            End If
        End Sub

        ''' <summary>
        ''' The deadline tint decision, exposed separately from the grid event so the
        ''' overdue / due-soon / terminal-plain rules stay headless-testable.
        ''' Returns True when the caller should apply the pair.
        ''' </summary>
        Public Shared Function DeadlineTint(rawDeadline As String, statusCode As String, ByRef backColor As Color, ByRef foreColor As Color) As Boolean
            If String.IsNullOrWhiteSpace(rawDeadline) Then Return False
            Dim due As DateTime
            If Not DateTime.TryParse(rawDeadline, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, due) Then Return False
            If DocumentStatus.IsTerminalStatus(statusCode) Then Return False

            If due < DateTime.Now Then
                backColor = CivicCalmTheme.ColorDangerSoft
                foreColor = CivicCalmTheme.ColorDanger
            ElseIf due <= DateTime.Now.AddHours(24) Then
                backColor = CivicCalmTheme.ColorStatusReceivedBg
                foreColor = CivicCalmTheme.ColorStatusReceivedFg
            Else
                Return False
            End If
            Return True
        End Function

        Private Shared Function ResolveStatusBucket(statusCode As String) As String
            Dim code = If(statusCode, "").Trim().ToUpperInvariant()
            If code = "" Then Return ""

            If code = "FOR_REVISION" OrElse code.Contains("REVISION") OrElse code = "REJECTED" OrElse code = "CANCELLED" Then Return "REVISION"
            If code = "FOR_REVIEW" OrElse code.Contains("REVIEW") OrElse code = "ROUTED" OrElse code = "IN_PROGRESS" OrElse code = "PENDING_SG" OrElse code = "DIRECTIVE_ISSUED" Then Return "REVIEW"
            If code = "APPROVED" OrElse code = "COMPLETED" Then Return "APPROVED"
            If code = "RELEASED" Then Return "RELEASED"
            If code = "RECEIVED" OrElse code = "LOGGED" Then Return "RECEIVED"
            If code = "PENDING" OrElse code = "IN_TRANSIT" OrElse code = "IN TRANSIT" Then Return "PENDING"
            If code = "ARCHIVED" OrElse code = "FILED" Then Return "ARCHIVED"
            Return ""
        End Function

        ''' <summary>
        ''' Status-to-soft-wash vocabulary kept for light banners and text-on-white surfaces.
        ''' </summary>
        Public Shared Function StatusColors(statusCode As String, ByRef backColor As Color, ByRef foreColor As Color) As Boolean
            Select Case ResolveStatusBucket(statusCode)
                Case "REVISION"
                    backColor = CivicCalmTheme.ColorStatusRevisionBg : foreColor = CivicCalmTheme.ColorStatusRevisionFg
                Case "REVIEW"
                    backColor = CivicCalmTheme.ColorStatusReviewBg : foreColor = CivicCalmTheme.ColorStatusReviewFg
                Case "APPROVED"
                    backColor = CivicCalmTheme.ColorStatusApprovedBg : foreColor = CivicCalmTheme.ColorStatusApprovedFg
                Case "RELEASED"
                    backColor = CivicCalmTheme.ColorStatusReleasedBg : foreColor = CivicCalmTheme.ColorStatusReleasedFg
                Case "RECEIVED"
                    backColor = CivicCalmTheme.ColorStatusReceivedBg : foreColor = CivicCalmTheme.ColorStatusReceivedFg
                Case "PENDING"
                    backColor = CivicCalmTheme.ColorStatusPendingBg : foreColor = CivicCalmTheme.ColorStatusPendingFg
                Case "ARCHIVED"
                    backColor = CivicCalmTheme.ColorStatusArchivedBg : foreColor = CivicCalmTheme.ColorStatusArchivedFg
                Case Else
                    Return False
            End Select
            Return True
        End Function

        ''' <summary>
        ''' Bold, saturated pill colors with pure white text for status cells and quick-view pills.
        ''' </summary>
        Public Shared Function BoldStatusColors(statusCode As String, ByRef backColor As Color, ByRef foreColor As Color) As Boolean
            Select Case ResolveStatusBucket(statusCode)
                Case "REVISION"
                    backColor = CivicCalmTheme.ColorBadgeRevisionBg
                Case "REVIEW"
                    backColor = CivicCalmTheme.ColorBadgeReviewBg
                Case "APPROVED"
                    backColor = CivicCalmTheme.ColorBadgeApprovedBg
                Case "RELEASED"
                    backColor = CivicCalmTheme.ColorBadgeReleasedBg
                Case "RECEIVED"
                    backColor = CivicCalmTheme.ColorBadgeReceivedBg
                Case "PENDING"
                    backColor = CivicCalmTheme.ColorBadgePendingBg
                Case "ARCHIVED"
                    backColor = CivicCalmTheme.ColorBadgeArchivedBg
                Case Else
                    Return False
            End Select
            foreColor = CivicCalmTheme.ColorBadgeText
            Return True
        End Function

        Private Shared Sub FormatStatusCell(e As DataGridViewCellFormattingEventArgs)
            Dim code As String = ""
            If e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value) Then
                code = e.Value.ToString().Trim().ToUpperInvariant()
            End If
            If code = "" Then Return

            Dim backColor As Color = Nothing
            Dim foreColor As Color = Nothing
            If Not BoldStatusColors(code, backColor, foreColor) Then
                ' Unrecognized status text stays exactly as stored rather than being rewritten.
                Return
            End If
            ApplyStatusBadge(e, backColor, foreColor)

            e.Value = DocumentStatus.DisplayName(code)
            e.FormattingApplied = True
        End Sub

        ''' <summary>
        ''' Maps audit ActionType and routing ActionTaken tokens to bold CivicCalmTheme pill colors
        ''' so security events (failures, locks, revocations) stand out visually.
        ''' </summary>
        Public Shared Function AuditActionColors(actionType As String, ByRef backColor As Color, ByRef foreColor As Color) As Boolean
            Dim code = If(actionType, "").Trim().ToUpperInvariant()
            If code = "" Then Return False

            If code.Contains("FAILURE") OrElse code.Contains("LOCKED") OrElse code.Contains("DENIED") OrElse
               code.Contains("REVOKED") OrElse code.Contains("VOIDED") OrElse code.Contains("FAILED") OrElse
               code.Contains("CONFLICT") OrElse code.Contains("REVISION") OrElse code.Contains("TAMPER") Then
                backColor = CivicCalmTheme.ColorBadgeRevisionBg
            ElseIf code.Contains("TIMEOUT") OrElse code.Contains("LOGOUT") OrElse code.Contains("MOVED") OrElse
                   code.Contains("ROUTE") OrElse code.Contains("RESUBMIT") OrElse code.Contains("UNLOCKED") Then
                backColor = CivicCalmTheme.ColorBadgeReceivedBg
            ElseIf code = "LOGIN_SUCCESS" OrElse code.Contains("REGISTERED") OrElse code.Contains("APPROVED") OrElse
                   code.Contains("RELEASED") OrElse code.Contains("FILED") OrElse code.Contains("COMPLETED") OrElse
                   code.Contains("ARCHIVED") OrElse code.Contains("IMPORTED") OrElse code.Contains("STAGED") OrElse
                   code.Contains("AUTHORIZED") Then
                backColor = CivicCalmTheme.ColorBadgeApprovedBg
            ElseIf code.Contains("DIRECTIVE") OrElse code.Contains("REVIEW") OrElse code.Contains("SOFT_COPY") OrElse code.Contains("MIRROR") Then
                backColor = CivicCalmTheme.ColorBadgeReviewBg
            Else
                backColor = CivicCalmTheme.ColorBadgePendingBg
            End If
            foreColor = CivicCalmTheme.ColorBadgeText
            Return True
        End Function

        Private Shared Sub FormatAuditActionTypeCell(e As DataGridViewCellFormattingEventArgs)
            Dim code As String = ""
            If e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value) Then
                code = e.Value.ToString().Trim().ToUpperInvariant()
            End If
            If code = "" Then Return

            Dim backColor As Color = Nothing
            Dim foreColor As Color = Nothing
            If AuditActionColors(code, backColor, foreColor) Then
                ApplyStatusBadge(e, backColor, foreColor)
            End If
        End Sub

        Private Shared Sub FormatDirectiveActionCell(e As DataGridViewCellFormattingEventArgs)
            Dim text = If(e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value), e.Value.ToString().Trim().ToUpperInvariant(), "")
            If text = "" Then Return

            Dim bg As Color
            If text.Contains("APPROVED") OrElse text.Contains("ARCHIVE") Then
                bg = CivicCalmTheme.ColorBadgeApprovedBg
            ElseIf text.Contains("REVISION") OrElse text.Contains("CANCEL") Then
                bg = CivicCalmTheme.ColorBadgeRevisionBg
            ElseIf text.Contains("IMMEDIATE") Then
                bg = CivicCalmTheme.ColorBadgeReleasedBg
            Else
                bg = CivicCalmTheme.ColorBadgeReviewBg
            End If
            ApplyStatusBadge(e, bg, CivicCalmTheme.ColorBadgeText)
        End Sub

        Private Shared Sub FormatPortalCategoryCell(e As DataGridViewCellFormattingEventArgs)
            Dim cat = If(e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value), e.Value.ToString().Trim().ToUpperInvariant(), "")
            If cat = "" Then Return

            Dim bg As Color
            If cat.Contains("LEGISLATIVE") Then
                bg = CivicCalmTheme.ColorBadgeReviewBg
            ElseIf cat.Contains("FINANCE") Then
                bg = CivicCalmTheme.ColorBadgeApprovedBg
            ElseIf cat.Contains("TRAVEL") Then
                bg = CivicCalmTheme.ColorBadgeReleasedBg
            Else
                bg = CivicCalmTheme.ColorBadgeReleasedBg
            End If
            ApplyStatusBadge(e, bg, CivicCalmTheme.ColorBadgeText)
        End Sub

        Private Shared Sub FormatStepStatusCell(e As DataGridViewCellFormattingEventArgs)
            Dim st = If(e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value), e.Value.ToString().Trim().ToUpperInvariant(), "")
            If st = "" Then Return

            If st.Contains("CURRENT") Then
                ApplyStatusBadge(e, CivicCalmTheme.ColorBadgeReviewBg, CivicCalmTheme.ColorBadgeText)
            ElseIf st = "COMPLETED" Then
                ApplyStatusBadge(e, CivicCalmTheme.ColorBadgeApprovedBg, CivicCalmTheme.ColorBadgeText)
            Else
                ApplyStatusBadge(e, CivicCalmTheme.ColorBadgePendingBg, CivicCalmTheme.ColorBadgeText)
            End If
        End Sub

        Private Shared Sub FormatSoftCopyCell(dgv As DataGridView, e As DataGridViewCellFormattingEventArgs)
            Dim url As String = ""
            If e.Value IsNot Nothing AndAlso Not Convert.IsDBNull(e.Value) Then
                url = e.Value.ToString().Trim()
            End If

            If url = "" Then
                e.Value = SoftCopyMissingLabel
                e.CellStyle.ForeColor = CivicCalmTheme.ColorInkMuted
                e.CellStyle.Font = CivicCalmTheme.FontMicrocopy
            Else
                e.Value = SoftCopyLinkLabel
                e.CellStyle.ForeColor = CivicCalmTheme.ColorPrimary
                e.CellStyle.Font = CivicCalmTheme.FontTabular

                Dim cell = dgv.Rows(e.RowIndex).Cells(e.ColumnIndex)
                If cell.ToolTipText <> url Then cell.ToolTipText = url
            End If

            e.FormattingApplied = True
        End Sub

        Public Shared Sub SetEmptyState(dgv As DataGridView, watermarkLabel As Label, Optional customMessage As String = Nothing)
            If dgv IsNot Nothing AndAlso Not dgv.Visible Then
                dgv.Visible = True
            End If
            If watermarkLabel IsNot Nothing Then
                Dim msg = If(customMessage, "No documents match the current filter criteria. Press Alt+C to clear filters.")
                Dim needsFront = Not watermarkLabel.Visible
                If watermarkLabel.Text <> msg Then watermarkLabel.Text = msg
                If watermarkLabel.ForeColor <> CivicCalmTheme.ColorInkMuted Then watermarkLabel.ForeColor = CivicCalmTheme.ColorInkMuted
                If watermarkLabel.Cursor <> Cursors.Default Then watermarkLabel.Cursor = Cursors.Default
                If Not watermarkLabel.Visible Then watermarkLabel.Visible = True
                If needsFront Then watermarkLabel.BringToFront()
            End If
        End Sub

        Public Shared Sub SetLoadingState(dgv As DataGridView, watermarkLabel As Label)
            If watermarkLabel IsNot Nothing Then
                Dim needsFront = Not watermarkLabel.Visible
                If watermarkLabel.Text <> "Loading document records" Then watermarkLabel.Text = "Loading document records"
                If watermarkLabel.ForeColor <> CivicCalmTheme.ColorInkMuted Then watermarkLabel.ForeColor = CivicCalmTheme.ColorInkMuted
                If Not watermarkLabel.Visible Then watermarkLabel.Visible = True
                If needsFront Then watermarkLabel.BringToFront()
            End If
        End Sub

        Public Shared Sub SetErrorState(dgv As DataGridView, watermarkLabel As Label, errorMessage As String)
            If watermarkLabel IsNot Nothing Then
                Dim msg = "Unable to retrieve records: " & errorMessage & " Click this banner or press Alt+R to retry."
                Dim needsFront = Not watermarkLabel.Visible
                If watermarkLabel.Text <> msg Then watermarkLabel.Text = msg
                If watermarkLabel.ForeColor <> CivicCalmTheme.ColorDanger Then watermarkLabel.ForeColor = CivicCalmTheme.ColorDanger
                If watermarkLabel.Cursor <> Cursors.Hand Then watermarkLabel.Cursor = Cursors.Hand
                If Not watermarkLabel.Visible Then watermarkLabel.Visible = True
                If needsFront Then watermarkLabel.BringToFront()
            End If
        End Sub

        Public Shared Sub SetPopulatedState(dgv As DataGridView, watermarkLabel As Label)
            If watermarkLabel IsNot Nothing AndAlso watermarkLabel.Visible Then
                watermarkLabel.Visible = False
            End If
            If dgv IsNot Nothing AndAlso Not dgv.Visible Then
                dgv.Visible = True
            End If
        End Sub

        Private Shared Sub ConfigureColumn(col As DataGridViewColumn, headerText As String, Optional alignment As DataGridViewContentAlignment = DataGridViewContentAlignment.MiddleLeft, Optional font As Font = Nothing, Optional wrap As Boolean = True, Optional gutter As Padding? = Nothing)
            col.HeaderText = headerText
            col.DefaultCellStyle.WrapMode = If(wrap, DataGridViewTriState.True, DataGridViewTriState.False)
            col.DefaultCellStyle.Alignment = alignment
            col.DefaultCellStyle.Padding = If(gutter.HasValue, gutter.Value, CellGutter)
            col.HeaderCell.Style.Alignment = alignment
            If font IsNot Nothing Then
                col.DefaultCellStyle.Font = font
            End If
        End Sub

        Private Shared Function IsTokenColumn(columnName As String) As Boolean
            Select Case columnName
                Case "DocumentID", "DocCode", "FlowDirection", "CurrentStatus",
                     "CabinetID", "ShelfNo", "BoxCode",
                     "DirectiveID", "UserID", "RFID_UID", "IsActive", "IsLocked",
                     "AuditID", "ActionType", "RoutingID", "MovementID", "SeatStatus"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function MeasureLongestWord(text As String, font As Font, pad As Integer) As Integer
            If String.IsNullOrWhiteSpace(text) Then Return 36
            Dim maxW As Integer = 36
            For Each part In text.Split(New Char() {" "c, "/"c, ControlChars.Lf, ControlChars.Cr}, StringSplitOptions.RemoveEmptyEntries)
                Dim w = TextRenderer.MeasureText(part, font).Width + pad
                If w > maxW Then maxW = w
            Next
            Return Math.Min(maxW, 130)
        End Function

        ' Columns share the grid width proportionally with responsive Fill mode. Token columns
        ' (Document Code, Flow, Status) keep their full single-line width so codes never clip
        ' mid-word, while prose columns wrap cleanly instead of forcing horizontal overflow.
        Private Shared Sub BalanceColumns(dgv As DataGridView, Optional resetWeights As Boolean = False)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Const sampleRows As Integer = 60
            Const cellPadding As Integer = 10
            Dim cellFont = dgv.DefaultCellStyle.Font
            Dim headerFont = dgv.ColumnHeadersDefaultCellStyle.Font

            Dim needs As New List(Of DataGridViewColumn)()
            Dim weights As New List(Of Single)()
            Dim minWidths As New List(Of Integer)()

            For Each col As DataGridViewColumn In dgv.Columns
                If Not col.Visible Then Continue For

                Dim cellPad As Integer = If(IsTokenColumn(col.Name), Math.Max(cellPadding, col.DefaultCellStyle.Padding.Horizontal + 8), cellPadding)
                Dim headerFullW As Single = TextRenderer.MeasureText(col.HeaderText, headerFont).Width + cellPadding
                Dim widest As Single = headerFullW
                Dim headerWordW As Integer = MeasureLongestWord(col.HeaderText, headerFont, cellPadding)

                Dim lastRowIndex As Integer = Math.Min(dgv.RowCount - 1, sampleRows)
                For i As Integer = 0 To lastRowIndex
                    Dim cell = dgv.Rows(i).Cells(col.Index)
                    Dim shown = Convert.ToString(cell.FormattedValue)
                    If Not String.IsNullOrEmpty(shown) Then
                        Dim shownFont = If(cell.InheritedStyle.Font, cellFont)
                        Dim needed As Single = TextRenderer.MeasureText(shown, shownFont).Width + cellPad
                        If needed > widest Then widest = needed
                    End If
                Next

                widest = Math.Min(widest, 320.0F)
                needs.Add(col)
                weights.Add(Math.Max(36.0F, widest))

                If IsTokenColumn(col.Name) Then
                    ' Unbreakable codes/statuses must always fit both their header and their token text.
                    minWidths.Add(CInt(Math.Max(40.0F, Math.Min(widest, 220.0F))))
                Else
                    ' Prose/multi-word columns wrap at word boundaries; reserve at least the longest
                    ' header word so headers like "Destination" never clip mid-word.
                    Dim minW = Math.Max(46, Math.Min(CInt(widest), Math.Max(headerWordW, 50)))
                    If col.Name = "AssignedSection" Then
                        minW = Math.Max(minW, 110)
                    End If
                    minWidths.Add(minW)
                End If
            Next

            Dim totalWeight As Single = 0.0F
            For Each w In weights
                totalWeight += w
            Next
            Dim availWidth As Integer = Math.Max(200, If(dgv.ClientSize.Width > 0, dgv.ClientSize.Width, dgv.Width) - 4)

            For i As Integer = 0 To needs.Count - 1
                Dim col = needs(i)
                Dim measuredMin = minWidths(i)
                ' Drop Fill temporarily so increasing MinimumWidth past Width never enters
                ' WinForms' Fill-mode thickness recalculation before layout is ready.
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.None
                col.MinimumWidth = If(resetWeights, measuredMin, Math.Max(col.MinimumWidth, measuredMin))
                If totalWeight > 0.0F Then
                    col.Width = Math.Max(col.MinimumWidth, CInt(Math.Round(availWidth * (weights(i) / totalWeight))))
                End If
                If resetWeights OrElse col.FillWeight <= 1.0F OrElse col.FillWeight = 100.0F Then
                    col.FillWeight = weights(i)
                End If
                col.AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            Next
        End Sub

        Private Shared Sub FinishLayout(dgv As DataGridView, Optional resetWeights As Boolean = False)
            BalanceColumns(dgv, resetWeights)
            If dgv.RowCount > 0 Then
                dgv.AutoResizeRows(DataGridViewAutoSizeRowsMode.DisplayedCellsExceptHeaders)
            End If
        End Sub

        Public Shared Sub FormatDocumentColumns(dgv As DataGridView, Optional compact As Boolean = False, Optional showStorage As Boolean = False)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "DocumentID"
                            ConfigureColumn(col, "ID", DataGridViewContentAlignment.MiddleRight, wrap:=False)
                            col.Visible = Not compact AndAlso Not showStorage
                        Case "DocCode"
                            ConfigureColumn(col, "Document Code", font:=CivicCalmTheme.FontIdentifier, wrap:=False)
                        Case "DocType"
                            ConfigureColumn(col, "Classification")
                        Case "Title"
                            ConfigureColumn(col, "Document Title / Subject")
                        Case "FlowDirection"
                            ConfigureColumn(col, "Flow", DataGridViewContentAlignment.MiddleCenter, wrap:=False)
                        Case "AssignedSection"
                            ConfigureColumn(col, "Assigned Section")
                        Case "Subcategory"
                            ConfigureColumn(col, "Subcategory")
                            col.Visible = Not compact AndAlso Not showStorage
                        Case "OriginatingOffice"
                            ConfigureColumn(col, "Origin Office")
                            col.Visible = Not compact AndAlso Not showStorage
                        Case "DestinationOffice"
                            ConfigureColumn(col, "Destination")
                            col.Visible = Not compact AndAlso Not showStorage
                        Case "CurrentStatus"
                            ' Bold badge font is declared on the column so measurement reserves its width.
                            ConfigureColumn(col, "Status", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, wrap:=False, gutter:=StatusCellGutter)
                        Case "TargetDeadlineUTC"
                            ConfigureColumn(col, "Target Deadline")
                            col.Visible = Not compact AndAlso Not showStorage
                        Case "LastActionTaken"
                            ConfigureColumn(col, "Last Action Taken")
                        Case "AssignedStaff"
                            ConfigureColumn(col, "Assigned Staff")
                            col.Visible = Not compact
                        Case "DateReceived"
                            ConfigureColumn(col, "Date Received")
                            col.Visible = Not compact
                        Case "GDriveURL"
                            ConfigureColumn(col, "Soft Copy Link")
                        Case "CabinetID"
                            ConfigureColumn(col, "Cabinet", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontIdentifier, wrap:=False)
                            col.Visible = showStorage
                        Case "ShelfNo"
                            ConfigureColumn(col, "Shelf", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontIdentifier, wrap:=False)
                            col.Visible = showStorage
                        Case "BoxCode"
                            ConfigureColumn(col, "Box", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontIdentifier, wrap:=False)
                            col.Visible = showStorage
                        Case "RevisionPunchlist", "ExternalControlNumber",
                             "RequesterGender", "RequesterName", "RequesterEmail", "RequesterPhone",
                             "SubmitterType", "OrganizationName", "Description",
                             "IsRestricted", "RestrictionReason", "VerifiedByUserID", "VerifiedByName", "VerifiedAtUTC", "VerificationNotes",
                             "CreatedByUserID", "CreatedByOffice", "ModifiedByUserID", "IsNewOfflineRecord", "PendingSync", "PortalRevision", "RowVersion"
                            col.Visible = False
                    End Select
                Next
                Dim preferredOrder = {"DocCode", "DocType", "Subcategory", "Title", "AssignedSection", "CurrentStatus", "FlowDirection", "AssignedStaff"}
                Dim nextIdx As Integer = 0
                For Each colName In preferredOrder
                    If dgv.Columns.Contains(colName) AndAlso dgv.Columns(colName).Visible Then
                        dgv.Columns(colName).DisplayIndex = nextIdx
                        nextIdx += 1
                    End If
                Next
                FinishLayout(dgv, resetWeights:=True)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Public Shared Sub FormatDirectiveColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "DirectiveID"
                            ConfigureColumn(col, "ID", DataGridViewContentAlignment.MiddleRight)
                        Case "DocumentID"
                            ConfigureColumn(col, "Doc ID", DataGridViewContentAlignment.MiddleRight)
                        Case "SGDirective"
                            ConfigureColumn(col, "Directive Action", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, gutter:=StatusCellGutter)
                        Case "AssignedTo"
                            ConfigureColumn(col, "Assigned Staff")
                        Case "Notes"
                            ConfigureColumn(col, "Directive Notes / Remarks")
                        Case "LogUser"
                            ConfigureColumn(col, "Issued By")
                        Case "Timestamp"
                            ConfigureColumn(col, "Date / Time Issued")
                        Case "DirectiveCode", "IssuedByUserID", "PendingSync"
                            col.Visible = False
                    End Select
                Next
                FinishLayout(dgv, resetWeights:=True)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        ''' <summary>
        ''' Admin tab's Workstation Sync Status grid. The Status column is computed at bind
        ''' time because the cache holds the raw heartbeat only; a seat whose heartbeat is
        ''' older than three sync intervals reads as Stale, which is how an offline machine
        ''' is meant to look.
        ''' </summary>
        Public Shared Sub FormatSeatColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "MachineName"
                            ConfigureColumn(col, "Workstation")
                        Case "LastSyncUTC"
                            ConfigureColumn(col, "Last Sync (UTC)")
                        Case "AppVersion"
                            ConfigureColumn(col, "App Version", font:=CivicCalmTheme.FontIdentifier)
                        Case "PendingOutbox"
                            ConfigureColumn(col, "Pending Outbox", DataGridViewContentAlignment.MiddleRight)
                        Case "LastError"
                            ConfigureColumn(col, "Last Error")
                        Case "PendingSync"
                            col.Visible = False
                    End Select
                Next

                If dgv.Columns("SeatStatus") Is Nothing Then
                    dgv.Columns.Add("SeatStatus", "Status")
                    Dim statusCol = dgv.Columns("SeatStatus")
                    statusCol.ReadOnly = True
                End If

                Dim staleSeconds = AppSettings.Instance.DatabaseSettings.EffectiveSyncIntervalSeconds() * 3
                For Each row As DataGridViewRow In dgv.Rows
                    Dim parsed As DateTime
                    Dim stale As Boolean = True
                    If DateTime.TryParse(Convert.ToString(row.Cells("LastSyncUTC").Value), parsed) Then
                        stale = (DateTime.UtcNow - DateTime.SpecifyKind(parsed, DateTimeKind.Utc)).TotalSeconds > staleSeconds
                    End If
                    Dim statusCell = row.Cells("SeatStatus")
                    statusCell.Value = If(stale, "Stale (offline?)", "Syncing")
                    Dim seatBg = If(stale, CivicCalmTheme.ColorBadgeReceivedBg, CivicCalmTheme.ColorBadgeApprovedBg)
                    statusCell.Style.BackColor = seatBg
                    statusCell.Style.ForeColor = CivicCalmTheme.ColorBadgeText
                    statusCell.Style.SelectionBackColor = seatBg
                    statusCell.Style.SelectionForeColor = CivicCalmTheme.ColorBadgeText
                    statusCell.Style.Font = CivicCalmTheme.FontFieldLabel
                    statusCell.Style.Alignment = DataGridViewContentAlignment.MiddleCenter
                Next

                FinishLayout(dgv)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Public Shared Sub FormatUserColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "UserID"
                            ConfigureColumn(col, "User ID", DataGridViewContentAlignment.MiddleRight)
                        Case "RFID_UID"
                            ConfigureColumn(col, "RFID Badge UID", font:=CivicCalmTheme.FontIdentifier)
                        Case "FullName"
                            ConfigureColumn(col, "Full Name")
                        Case "Role"
                            ConfigureColumn(col, "Designated Role")
                        Case "Office"
                            ConfigureColumn(col, "Assigned Section Desk")
                        Case "IsActive"
                            ConfigureColumn(col, "Active", DataGridViewContentAlignment.MiddleCenter)
                        Case "IsLocked"
                            ConfigureColumn(col, "Locked", DataGridViewContentAlignment.MiddleCenter)
                        Case "RFID_UID_HASH", "RFID_UID_RAW", "PendingSync", "CanRoute", "CanMove", "CanSoftCopy", "PermissionCodes"
                            col.Visible = False
                    End Select
                Next
                FinishLayout(dgv, resetWeights:=True)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Public Shared Sub FormatAuditColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "AuditID"
                            ConfigureColumn(col, "Audit ID", DataGridViewContentAlignment.MiddleRight)
                            col.MinimumWidth = 80
                            col.FillWeight = 60
                        Case "UserID", "PendingSync"
                            col.Visible = False
                        Case "UserName"
                            ConfigureColumn(col, "User Account")
                            col.MinimumWidth = 160
                            col.FillWeight = 140
                        Case "ActionType"
                            ConfigureColumn(col, "Action Type", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, wrap:=False, gutter:=StatusCellGutter)
                            col.MinimumWidth = 150
                            col.FillWeight = 130
                        Case "ActionDescription"
                            ConfigureColumn(col, "Action Description")
                            col.MinimumWidth = 260
                            col.FillWeight = 340
                        Case "Timestamp"
                            ConfigureColumn(col, "Timestamp (Local)")
                            col.MinimumWidth = 150
                            col.FillWeight = 130
                    End Select
                Next
                If dgv.Columns.Contains("AuditID") AndAlso dgv.Columns.Contains("Timestamp") AndAlso
                   dgv.Columns.Contains("UserName") AndAlso dgv.Columns.Contains("ActionType") AndAlso
                   dgv.Columns.Contains("ActionDescription") Then
                    dgv.Columns("AuditID").DisplayIndex = 0
                    dgv.Columns("Timestamp").DisplayIndex = 1
                    dgv.Columns("UserName").DisplayIndex = 2
                    dgv.Columns("ActionType").DisplayIndex = 3
                    dgv.Columns("ActionDescription").DisplayIndex = 4
                End If
                FinishLayout(dgv, resetWeights:=True)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Public Shared Sub FormatRoutingColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "RoutingID"
                            ConfigureColumn(col, "Log ID", DataGridViewContentAlignment.MiddleRight)
                            col.MinimumWidth = 80
                            col.FillWeight = 60
                        Case "DocumentID", "RoutedByUserID", "PendingSync"
                            col.Visible = False
                        Case "FromOffice"
                            ConfigureColumn(col, "Originating Office")
                            col.MinimumWidth = 140
                            col.FillWeight = 120
                        Case "ToOffice"
                            ConfigureColumn(col, "Destination Office")
                            col.MinimumWidth = 140
                            col.FillWeight = 120
                        Case "ActionTaken"
                            ConfigureColumn(col, "Action Taken", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, wrap:=False, gutter:=StatusCellGutter)
                            col.MinimumWidth = 140
                            col.FillWeight = 110
                        Case "Remarks"
                            ConfigureColumn(col, "Routing Remarks")
                            col.MinimumWidth = 200
                            col.FillWeight = 240
                        Case "RoutedBy"
                            ConfigureColumn(col, "Routed By")
                            col.MinimumWidth = 130
                            col.FillWeight = 110
                        Case "Timestamp"
                            ConfigureColumn(col, "Date Transmitted")
                            col.MinimumWidth = 130
                            col.FillWeight = 110
                    End Select
                Next
                FinishLayout(dgv)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        Public Shared Sub FormatMovementColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "MovementID"
                            ConfigureColumn(col, "Move ID", DataGridViewContentAlignment.MiddleRight)
                            col.MinimumWidth = 80
                            col.FillWeight = 60
                        Case "DocumentID", "MovedByUserID", "PendingSync"
                            col.Visible = False
                        Case "FromLocation"
                            ConfigureColumn(col, "Prior Storage Landmark")
                            col.MinimumWidth = 150
                            col.FillWeight = 130
                        Case "ToLocation"
                            ConfigureColumn(col, "New Storage Landmark")
                            col.MinimumWidth = 150
                            col.FillWeight = 130
                        Case "MovedBy"
                            ConfigureColumn(col, "Transferred By")
                            col.MinimumWidth = 140
                            col.FillWeight = 120
                        Case "Reason"
                            ConfigureColumn(col, "Transfer Reason / Justification")
                            col.MinimumWidth = 220
                            col.FillWeight = 260
                        Case "Timestamp"
                            ConfigureColumn(col, "Date Transferred")
                            col.MinimumWidth = 140
                            col.FillWeight = 120
                    End Select
                Next
                FinishLayout(dgv)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub

        ''' <summary>
        ''' Header text and fill layout for the document detail's step-by-step pipeline grid.
        ''' </summary>
        Public Shared Sub FormatStepsColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return
            If dgv.Columns.Contains("StepNo") Then
                dgv.Columns("StepNo").HeaderText = "Step"
                dgv.Columns("StepNo").MinimumWidth = 60
                dgv.Columns("StepNo").FillWeight = 40
                dgv.Columns("StepNo").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            End If
            If dgv.Columns.Contains("Stage") Then
                dgv.Columns("Stage").HeaderText = "Stage / Station"
                dgv.Columns("Stage").MinimumWidth = 190
                dgv.Columns("Stage").FillWeight = 140
                dgv.Columns("Stage").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            End If
            If dgv.Columns.Contains("ResponsibleOffice") Then
                dgv.Columns("ResponsibleOffice").HeaderText = "Designated Desk"
                dgv.Columns("ResponsibleOffice").MinimumWidth = 160
                dgv.Columns("ResponsibleOffice").FillWeight = 120
                dgv.Columns("ResponsibleOffice").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            End If
            If dgv.Columns.Contains("ActionRequired") Then
                dgv.Columns("ActionRequired").HeaderText = "Action Required"
                dgv.Columns("ActionRequired").MinimumWidth = 240
                dgv.Columns("ActionRequired").FillWeight = 260
                dgv.Columns("ActionRequired").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                dgv.Columns("ActionRequired").DefaultCellStyle.WrapMode = DataGridViewTriState.True
            End If
            If dgv.Columns.Contains("Status") Then
                ConfigureColumn(dgv.Columns("Status"), "Progress Status", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, wrap:=False, gutter:=StatusCellGutter)
                dgv.Columns("Status").MinimumWidth = 185
                dgv.Columns("Status").FillWeight = 140
                dgv.Columns("Status").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            End If
            If dgv.Columns.Contains("CompletedAt") Then
                dgv.Columns("CompletedAt").HeaderText = "Completed Date"
                dgv.Columns("CompletedAt").MinimumWidth = 130
                dgv.Columns("CompletedAt").FillWeight = 100
                dgv.Columns("CompletedAt").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
            End If
            If dgv.Columns.Contains("Remarks") Then
                dgv.Columns("Remarks").HeaderText = "Notes / Custody Remarks"
                dgv.Columns("Remarks").MinimumWidth = 160
                dgv.Columns("Remarks").FillWeight = 150
                dgv.Columns("Remarks").AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill
                dgv.Columns("Remarks").DefaultCellStyle.WrapMode = DataGridViewTriState.True
            End If
        End Sub

        Public Shared Sub FormatPortalQueueColumns(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.Columns.Count = 0 Then Return

            Try
                dgv.SuspendLayout()

                For Each col As DataGridViewColumn In dgv.Columns
                    Select Case col.Name
                        Case "ControlNumber"
                            ConfigureColumn(col, "External CN", font:=CivicCalmTheme.FontTabular)
                            col.MinimumWidth = 180
                            col.FillWeight = 140
                        Case "Category"
                            ConfigureColumn(col, "Category", DataGridViewContentAlignment.MiddleCenter, CivicCalmTheme.FontFieldLabel, wrap:=False, gutter:=StatusCellGutter)
                            col.MinimumWidth = 110
                            col.FillWeight = 85
                        Case "TargetSection"
                            ConfigureColumn(col, "Target Section")
                            col.MinimumWidth = 130
                            col.FillWeight = 115
                        Case "DocumentTitle"
                            ConfigureColumn(col, "Document Title / Subject")
                            col.MinimumWidth = 240
                            col.FillWeight = 260
                        Case "RequesterName"
                            ConfigureColumn(col, "Submitter Name")
                            col.MinimumWidth = 150
                            col.FillWeight = 130
                        Case "RequesterEmail"
                            ConfigureColumn(col, "Submitter Email")
                            col.MinimumWidth = 180
                            col.FillWeight = 150
                        Case "RequesterPhone"
                            ConfigureColumn(col, "Phone")
                            col.MinimumWidth = 130
                            col.FillWeight = 100
                        Case "RequesterGender"
                            ConfigureColumn(col, "Gender", DataGridViewContentAlignment.MiddleCenter)
                            col.MinimumWidth = 90
                            col.FillWeight = 80
                        Case "CreatedAt"
                            ConfigureColumn(col, "Submitted At", font:=CivicCalmTheme.FontTabular)
                            col.DefaultCellStyle.Format = "yyyy-MM-dd HH:mm"
                            col.MinimumWidth = 145
                            col.FillWeight = 120
                    End Select
                Next
                FinishLayout(dgv)
            Finally
                dgv.ResumeLayout()
            End Try
        End Sub
    End Class
End Namespace
