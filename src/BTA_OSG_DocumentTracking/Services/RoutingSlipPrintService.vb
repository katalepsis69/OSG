Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Drawing
Imports System.Drawing.Drawing2D
Imports System.Drawing.Printing
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class RoutingSlipPrintService
        Private ReadOnly _doc As Document
        Private ReadOnly _steps As List(Of RoutingStep)
        Private ReadOnly _directives As List(Of ActionDirective)

        Public Sub New(doc As Document, Optional routingLogs As List(Of RoutingLog) = Nothing, Optional directives As List(Of ActionDirective) = Nothing)
            _doc = doc
            _steps = RoutingStepService.GetStepsForDocument(doc, routingLogs)
            _directives = If(directives, New List(Of ActionDirective)())
        End Sub

        Public Shared Sub ShowPreview(doc As Document, Optional routingLogs As List(Of RoutingLog) = Nothing, Optional directives As List(Of ActionDirective) = Nothing, Optional owner As Form = Nothing)
            If doc Is Nothing Then
                MessageBox.Show("No document selected for routing slip generation.", "Notice", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Dim service As New RoutingSlipPrintService(doc, routingLogs, directives)
            ' Custom A4 canvas avoids WinForms PrintPreviewControl, which crashes with
            ' InvalidPrinterException on workstations without an installed printer.
            Using preview As New RoutingSlipPreviewForm(service, doc.DocCode)
                preview.Text = "Official Routing Slip Preview: " & doc.DocCode
                If owner IsNot Nothing Then
                    preview.ShowDialog(owner)
                Else
                    preview.ShowDialog()
                End If
            End Using
        End Sub

        ' The slip is laid out for A4. Page geometry is pinned rather than inherited because a
        ' receipt or label driver reports a paper too small to hold six columns, and its driver
        ' may not report a size at all.
        Friend Shared Sub ConfigurePage(printDoc As PrintDocument)
            printDoc.DefaultPageSettings.PaperSize = New PaperSize("A4", 827, 1169)
            printDoc.DefaultPageSettings.Margins = New Margins(40, 40, 40, 40)
            printDoc.DefaultPageSettings.Landscape = False
        End Sub

        Friend Function RenderPreviewBitmap(Optional dpiScale As Single = 1.5F) As Bitmap
            Dim widthPx = CInt(Math.Round(827.0F * dpiScale))
            Dim heightPx = CInt(Math.Round(1169.0F * dpiScale))
            Dim bmp As New Bitmap(widthPx, heightPx, Drawing.Imaging.PixelFormat.Format32bppArgb)
            Using g As Graphics = Graphics.FromImage(bmp)
                g.Clear(Color.White)
                g.SmoothingMode = SmoothingMode.AntiAlias
                g.TextRenderingHint = Drawing.Text.TextRenderingHint.ClearTypeGridFit
                g.ScaleTransform(dpiScale, dpiScale)
                Dim bounds As New RectangleF(40.0F, 40.0F, 747.0F, 1089.0F)
                DrawSlipPage(g, bounds)
            End Using
            Return bmp
        End Function

        Friend Sub OnPrintPage(sender As Object, e As PrintPageEventArgs)
            Dim g = e.Graphics
            g.SmoothingMode = SmoothingMode.AntiAlias
            g.TextRenderingHint = Drawing.Text.TextRenderingHint.ClearTypeGridFit

            Dim realBounds = e.MarginBounds
            Const designWidth As Single = 747.0F
            Dim fitScale As Single = Math.Min(1.0F, realBounds.Width / designWidth)
            Dim pageState = g.Save()
            g.ScaleTransform(fitScale, fitScale)
            Try
                Dim bounds As New RectangleF(realBounds.Left, realBounds.Top, designWidth, realBounds.Height / fitScale)
                DrawSlipPage(g, bounds)
            Finally
                g.Restore(pageState)
            End Try
            e.HasMorePages = False
        End Sub

        Private Sub DrawSlipPage(g As Graphics, bounds As RectangleF)
            Dim currentY As Single = bounds.Top

            Using fontHeaderSmall As New Font("Segoe UI", 9.0F, FontStyle.Regular),
                  fontHeaderMain As New Font("Segoe UI", 12.0F, FontStyle.Bold),
                  fontHeaderDoc As New Font("Segoe UI", 14.0F, FontStyle.Bold),
                  fontSectionTitle As New Font("Segoe UI", 9.5F, FontStyle.Bold),
                  fontBold As New Font("Segoe UI", 8.5F, FontStyle.Bold),
                  fontRegular As New Font("Segoe UI", 8.5F, FontStyle.Regular),
                  fontSmall As New Font("Segoe UI", 7.5F, FontStyle.Regular),
                  penBorder As New Pen(Color.FromArgb(40, 50, 65), 1.0F),
                  penThick As New Pen(Color.FromArgb(20, 30, 45), 2.0F),
                  penDotted As New Pen(Color.FromArgb(160, 170, 180), 1.0F) With {.DashStyle = DashStyle.Dot},
                  brushText As New SolidBrush(Color.FromArgb(20, 25, 35)),
                  brushHeaderBg As New SolidBrush(Color.FromArgb(240, 244, 248)),
                  brushCurrentBg As New SolidBrush(Color.FromArgb(232, 244, 253)),
                  brushAccent As New SolidBrush(Color.FromArgb(13, 71, 161)),
                  sfCenter As New StringFormat With {.Alignment = StringAlignment.Center, .LineAlignment = StringAlignment.Center},
                  sfLeft As New StringFormat With {.Alignment = StringAlignment.Near, .LineAlignment = StringAlignment.Center}

                DrawOfficialHeader(g, bounds, currentY, fontHeaderSmall, fontBold, fontHeaderDoc, brushText, penThick, sfCenter)
                DrawMetadataBox(g, bounds, currentY, fontBold, fontHeaderMain, fontRegular, brushText, brushHeaderBg, penBorder)
                DrawMilestoneRoadmap(g, bounds, currentY, fontSectionTitle, fontBold, fontRegular, fontSmall, brushText, brushHeaderBg, brushCurrentBg, brushAccent, penBorder, penDotted, sfCenter, sfLeft)
                DrawDirectivesAndPunchlist(g, bounds, currentY, fontSectionTitle, fontRegular, brushText, penBorder)
                DrawHandlingNotice(g, bounds, currentY, fontSmall, brushText, brushHeaderBg, penBorder)
            End Using
        End Sub

        Private Sub DrawOfficialHeader(g As Graphics, bounds As RectangleF, ByRef currentY As Single, fontSmall As Font, fontBold As Font, fontDoc As Font, brushText As Brush, penThick As Pen, sfCenter As StringFormat)
            Dim strGov = "BANGSAMORO AUTONOMOUS REGION IN MUSLIM MINDANAO"
            Dim strOffice = "BANGSAMORO TRANSITION AUTHORITY  |  OFFICE OF THE PARLIAMENT SECRETARY (OPSEC)"
            Dim strDocTitle = "OFFICIAL DOCUMENT ROUTING & ACTION SLIP"

            g.DrawString(strGov, fontSmall, brushText, New RectangleF(bounds.Left, currentY, bounds.Width, 16), sfCenter)
            currentY += 18
            g.DrawString(strOffice, fontBold, brushText, New RectangleF(bounds.Left, currentY, bounds.Width, 18), sfCenter)
            currentY += 20
            g.DrawString(strDocTitle, fontDoc, brushText, New RectangleF(bounds.Left, currentY, bounds.Width, 24), sfCenter)
            currentY += 28

            g.DrawLine(penThick, bounds.Left, currentY, bounds.Right, currentY)
            currentY += 6
        End Sub

        Private Sub DrawMetadataBox(g As Graphics, bounds As RectangleF, ByRef currentY As Single, fontBold As Font, fontMain As Font, fontRegular As Font, brushText As Brush, brushHeaderBg As Brush, penBorder As Pen)
            Dim metaBoxHeight As Single = 122
            Dim rectMeta As New RectangleF(bounds.Left, currentY, bounds.Width, metaBoxHeight)
            g.FillRectangle(brushHeaderBg, rectMeta)
            g.DrawRectangle(penBorder, rectMeta.X, rectMeta.Y, rectMeta.Width, rectMeta.Height)

            Dim colW As Single = bounds.Width / 2.0F
            Dim rowH As Single = 18.0F
            Dim padX As Single = 8.0F
            Dim innerY As Single = currentY + 6

            ' Left Column
            g.DrawString("Document Code:", fontBold, brushText, bounds.Left + padX, innerY)
            g.DrawString(_doc.DocCode, fontMain, brushText, bounds.Left + padX + 115, innerY - 2)
            innerY += 22

            g.DrawString("Classification:", fontBold, brushText, bounds.Left + padX, innerY)
            Dim classDisplay = GetDocTypeDisplay(_doc)
            If Not String.IsNullOrWhiteSpace(_doc.Subcategory) Then classDisplay &= " - " & _doc.Subcategory
            g.DrawString(classDisplay, fontRegular, brushText, bounds.Left + padX + 115, innerY)
            innerY += rowH

            g.DrawString("Assigned Section:", fontBold, brushText, bounds.Left + padX, innerY)
            g.DrawString(If(String.IsNullOrWhiteSpace(_doc.AssignedSection), SectionNames.Records, _doc.AssignedSection), fontRegular, brushText, bounds.Left + padX + 115, innerY)
            innerY += rowH

            g.DrawString("Flow Direction:", fontBold, brushText, bounds.Left + padX, innerY)
            g.DrawString(_doc.FlowDirection, fontRegular, brushText, bounds.Left + padX + 115, innerY)
            innerY += rowH

            g.DrawString("Document Title:", fontBold, brushText, bounds.Left + padX, innerY)
            Dim rectTitle As New RectangleF(bounds.Left + padX + 115, innerY, colW - padX - 120, 32)
            g.DrawString(_doc.Title, fontRegular, brushText, rectTitle)

            ' Right Column
            innerY = currentY + 6
            Dim rightColX As Single = bounds.Left + colW + padX

            g.DrawString("Date Registered:", fontBold, brushText, rightColX, innerY)
            g.DrawString(_doc.RegisteredAtUTC.ToString("yyyy-MM-dd HH:mm") & " local", fontRegular, brushText, rightColX + 120, innerY)
            innerY += rowH

            g.DrawString("Target Deadline:", fontBold, brushText, rightColX, innerY)
            Dim deadlineStr As String = If(_doc.TargetDeadlineUTC.HasValue, _doc.TargetDeadlineUTC.Value.ToString("yyyy-MM-dd HH:mm") & " local", "None Specified")
            g.DrawString(deadlineStr, fontRegular, brushText, rightColX + 120, innerY)
            innerY += rowH

            g.DrawString("Origin Office:", fontBold, brushText, rightColX, innerY)
            g.DrawString(If(String.IsNullOrEmpty(_doc.OriginOffice), "N/A", _doc.OriginOffice), fontRegular, brushText, rightColX + 120, innerY)
            innerY += rowH

            g.DrawString("Destination Office:", fontBold, brushText, rightColX, innerY)
            g.DrawString(If(String.IsNullOrEmpty(_doc.DestinationOffice), "N/A", _doc.DestinationOffice), fontRegular, brushText, rightColX + 120, innerY)
            innerY += rowH

            Dim landmark As String = ""
            If Not String.IsNullOrWhiteSpace(_doc.CabinetID) Then landmark = "Cabinet " & _doc.CabinetID
            If Not String.IsNullOrWhiteSpace(_doc.ShelfNo) Then landmark &= If(landmark = "", "Shelf ", "  |  Shelf ") & _doc.ShelfNo
            If Not String.IsNullOrWhiteSpace(_doc.BoxCode) Then landmark &= If(landmark = "", "Box ", "  |  Box ") & _doc.BoxCode
            If landmark <> "" Then
                g.DrawString("Storage Location:", fontBold, brushText, rightColX, innerY)
                g.DrawString(landmark, fontRegular, brushText, rightColX + 120, innerY)
            End If

            currentY += metaBoxHeight + 12
        End Sub

        Private Sub DrawMilestoneRoadmap(g As Graphics, bounds As RectangleF, ByRef currentY As Single, fontTitle As Font, fontBold As Font, fontRegular As Font, fontSmall As Font, brushText As Brush, brushHeaderBg As Brush, brushCurrentBg As Brush, brushAccent As Brush, penBorder As Pen, penDotted As Pen, sfCenter As StringFormat, sfLeft As StringFormat)
            g.DrawString("STEP-BY-STEP WORKFLOW & TRACKING ROADMAP", fontTitle, brushText, bounds.Left, currentY)
            currentY += 18

            Dim colStepW As Single = 45
            Dim colStageW As Single = 150
            Dim colOfficeW As Single = 145
            Dim colActionW As Single = 185
            Dim colStatusW As Single = 95
            Dim colSignW As Single = bounds.Width - (colStepW + colStageW + colOfficeW + colActionW + colStatusW)

            Dim tableHeaderH As Single = 24
            Dim rectTblHdr As New RectangleF(bounds.Left, currentY, bounds.Width, tableHeaderH)
            g.FillRectangle(brushHeaderBg, rectTblHdr)
            g.DrawRectangle(penBorder, rectTblHdr.X, rectTblHdr.Y, rectTblHdr.Width, rectTblHdr.Height)

            Dim curX As Single = bounds.Left

            g.DrawString("Step", fontBold, brushText, New RectangleF(curX, currentY, colStepW, tableHeaderH), sfCenter)
            curX += colStepW
            g.DrawString("Stage / Station", fontBold, brushText, New RectangleF(curX + 4, currentY, colStageW - 8, tableHeaderH), sfLeft)
            curX += colStageW
            g.DrawString("Designated Desk", fontBold, brushText, New RectangleF(curX + 4, currentY, colOfficeW - 8, tableHeaderH), sfLeft)
            curX += colOfficeW
            g.DrawString("Action Required", fontBold, brushText, New RectangleF(curX + 4, currentY, colActionW - 8, tableHeaderH), sfLeft)
            curX += colActionW
            g.DrawString("Status", fontBold, brushText, New RectangleF(curX + 4, currentY, colStatusW - 8, tableHeaderH), sfLeft)
            curX += colStatusW
            g.DrawString("Date & Signature", fontBold, brushText, New RectangleF(curX + 4, currentY, colSignW - 8, tableHeaderH), sfLeft)

            currentY += tableHeaderH

            Dim rowHeight As Single = 50.0F
            For Each stp In _steps
                Dim rowRect As New RectangleF(bounds.Left, currentY, bounds.Width, rowHeight)

                If stp.StepStatus = "CURRENT" Then
                    g.FillRectangle(brushCurrentBg, rowRect)
                End If
                g.DrawRectangle(penBorder, rowRect.X, rowRect.Y, rowRect.Width, rowRect.Height)

                curX = bounds.Left
                g.DrawString(stp.StepNumber.ToString(), fontBold, brushText, New RectangleF(curX, currentY + 4, colStepW, rowHeight - 8), sfCenter)
                curX += colStepW

                Dim fStage = If(stp.StepStatus = "CURRENT", fontBold, fontRegular)
                g.DrawString(stp.StageName, fStage, brushText, New RectangleF(curX + 4, currentY + 4, colStageW - 8, rowHeight - 8))
                curX += colStageW

                g.DrawString(stp.ResponsibleOffice, fontRegular, brushText, New RectangleF(curX + 4, currentY + 4, colOfficeW - 8, rowHeight - 8))
                curX += colOfficeW

                g.DrawString(stp.ActionRequired, fontSmall, brushText, New RectangleF(curX + 4, currentY + 4, colActionW - 8, rowHeight - 8))
                curX += colActionW

                If stp.StepStatus = "COMPLETED" Then
                    g.DrawString("[X] COMPLETED", fontBold, brushText, New RectangleF(curX + 4, currentY + 6, colStatusW - 8, 16))
                    If stp.CompletedAtUTC.HasValue Then
                        g.DrawString(stp.CompletedAtUTC.Value.ToString("MM/dd HH:mm"), fontSmall, brushText, New RectangleF(curX + 4, currentY + 22, colStatusW - 8, 14))
                    End If
                ElseIf stp.StepStatus = "CURRENT" Then
                    g.DrawString(">>> CURRENT <<<", fontBold, brushAccent, New RectangleF(curX + 4, currentY + 6, colStatusW - 8, 16))
                    g.DrawString("In Progress", fontSmall, brushAccent, New RectangleF(curX + 4, currentY + 22, colStatusW - 8, 14))
                Else
                    g.DrawString("[ ] UPCOMING", fontRegular, brushText, New RectangleF(curX + 4, currentY + 8, colStatusW - 8, 16))
                End If
                curX += colStatusW

                If stp.StepStatus = "COMPLETED" Then
                    Dim signText = If(String.IsNullOrEmpty(stp.CompletedBy), "Signed / Verified", stp.CompletedBy)
                    g.DrawString(signText, fontSmall, brushText, New RectangleF(curX + 4, currentY + 12, colSignW - 8, 16))
                    g.DrawLine(penDotted, curX + 4, currentY + 36, curX + colSignW - 8, currentY + 36)
                ElseIf stp.StepStatus = "CURRENT" Then
                    g.DrawString("Sig: ____________________", fontSmall, brushText, curX + 4, currentY + 10)
                    g.DrawString("Date: ___________________", fontSmall, brushText, curX + 4, currentY + 28)
                Else
                    g.DrawString("Sig: ____________________", fontSmall, brushText, curX + 4, currentY + 10)
                    g.DrawString("Date: ___________________", fontSmall, brushText, curX + 4, currentY + 28)
                End If

                currentY += rowHeight
            Next

            currentY += 12
        End Sub

        Private Sub DrawDirectivesAndPunchlist(g As Graphics, bounds As RectangleF, ByRef currentY As Single, fontTitle As Font, fontRegular As Font, brushText As Brush, penBorder As Pen)
            g.DrawString("SECRETARY-GENERAL DIRECTIVES & SPECIAL INSTRUCTIONS", fontTitle, brushText, bounds.Left, currentY)
            currentY += 18

            Dim rectDir As New RectangleF(bounds.Left, currentY, bounds.Width, 65)
            g.DrawRectangle(penBorder, rectDir.X, rectDir.Y, rectDir.Width, rectDir.Height)

            Dim dirText As String = ""
            If _directives IsNot Nothing AndAlso _directives.Count > 0 Then
                For Each d In _directives
                    dirText &= $"[{d.IssuedAtUTC:yyyy-MM-dd}] Directive #{d.DirectiveTypeID}: {d.DirectiveText} "
                Next
            ElseIf Not String.IsNullOrWhiteSpace(_doc.RevisionPunchlist) Then
                dirText = "Revision Punchlist: " & _doc.RevisionPunchlist
            Else
                dirText = "Standard processing applies. Ensure full document custody compliance and timely routing."
            End If

            ' The box is a fixed 52px text region: GDI truncates with an explicit ellipsis
            ' (and never paints a line that only half-fits) instead of silently clipping
            ' mid-word on the printed slip. The full text is always in the system record.
            Dim textRect As New RectangleF(bounds.Left + 8, currentY + 6, bounds.Width - 16, 52)
            Dim sfClip As New StringFormat(StringFormat.GenericDefault) With {
                .Trimming = StringTrimming.EllipsisWord,
                .FormatFlags = StringFormatFlags.LineLimit
            }
            g.DrawString(dirText, fontRegular, brushText, textRect, sfClip)
            currentY += 75
        End Sub

        Private Sub DrawHandlingNotice(g As Graphics, bounds As RectangleF, ByRef currentY As Single, fontSmall As Font, brushText As Brush, brushHeaderBg As Brush, penBorder As Pen)
            Dim rectNotice As New RectangleF(bounds.Left, currentY, bounds.Width, 42)
            g.FillRectangle(brushHeaderBg, rectNotice)
            g.DrawRectangle(penBorder, rectNotice.X, rectNotice.Y, rectNotice.Width, rectNotice.Height)

            Dim noticeNotice = "MANDATORY CUSTODY INSTRUCTION: This routing slip must stay firmly affixed to the document folder at all times. Every handling officer or clerk must record their initials and date before forwarding to the next stage. Return completed folder to Records Section upon final action."
            g.DrawString(noticeNotice, fontSmall, brushText, New RectangleF(bounds.Left + 8, currentY + 6, bounds.Width - 16, 30))
        End Sub

        Private Function GetDocTypeDisplay(doc As Document) As String
            Select Case If(doc.DocTypeName, "").Trim().ToUpperInvariant()
                Case "FINANCE", "FIN" : Return "Finance / Disbursement"
                Case "LEGISLATIVE", "LEGISLATIVE DOCUMENTS", "LEG" : Return "Legislative Document"
                Case "REGULAR COMMUNICATION", "REGULAR COMMUNICATIONS", "REG_COMM", "COMM", "COMMUNICATION", "TRAVEL", "TRAVEL ORDER", "TO" : Return "Regular Communication"
            End Select
            Select Case doc.DocumentTypeID
                Case 1 : Return "Regular Communication"
                Case 2 : Return "Legislative Document"
                Case 3 : Return "Finance / Disbursement"
                Case 4 : Return "Regular Communication"
                Case Else
                    If Not String.IsNullOrEmpty(doc.DocCode) Then
                        If doc.DocCode.StartsWith("FIN") Then Return "Finance / Disbursement"
                        If doc.DocCode.StartsWith("LEG") Then Return "Legislative Document"
                        If doc.DocCode.StartsWith("COMM") OrElse doc.DocCode.StartsWith("TO") Then Return "Regular Communication"
                    End If
                    Return "Regular Communication"
            End Select
        End Function
    End Class

    ' Self-contained A4 slip previewer: renders directly via GDI+ without requiring Windows
    ' Print Spooler or an installed printer (preventing InvalidPrinterException crashes).
    Friend Class RoutingSlipPreviewForm
        Inherits Form

        Private ReadOnly _service As RoutingSlipPrintService
        Private ReadOnly _docCode As String
        Private ReadOnly _pageBmp As Bitmap
        Private ReadOnly _scrollHost As Panel
        Private ReadOnly _pageSurface As SlipPageCanvas
        Private ReadOnly _lblZoom As Label
        Private ReadOnly _lblPrintStatus As Label
        Private _fitWidthMode As Boolean = True
        Private _zoom As Double = 1.0

        Public Sub New(service As RoutingSlipPrintService, docCode As String)
            _service = service
            _docCode = If(docCode, "SLIP")
            _pageBmp = service.RenderPreviewBitmap(1.5F)

            AppAssets.ApplyFormIcon(Me)
            Me.Font = CivicCalmTheme.FontBody
            Me.BackColor = CivicCalmTheme.ColorCanvas
            Me.Size = New Size(1000, 800)
            Me.MinimumSize = New Size(760, 560)
            Me.MinimizeBox = False
            Me.StartPosition = FormStartPosition.CenterParent
            Me.KeyPreview = True

            Dim flwToolbar As New FlowLayoutPanel With {
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = True,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(10, 8, 10, 8)
            }

            Dim btnZoomOut = CivicCalmTheme.CreateIconButton("Zoom &Out", Nothing, 14, minHeight:=30, margin:=New Padding(0, 2, 6, 2))
            AddHandler btnZoomOut.Click, Sub() ApplyZoom(_zoom - 0.25)
            flwToolbar.Controls.Add(btnZoomOut)

            _lblZoom = New Label With {
                .Text = "Fit Width",
                .AutoSize = True,
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Margin = New Padding(8, 8, 8, 0)
            }
            flwToolbar.Controls.Add(_lblZoom)

            Dim btnZoomIn = CivicCalmTheme.CreateIconButton("Zoom &In", Nothing, 14, minHeight:=30, margin:=New Padding(0, 2, 6, 2))
            AddHandler btnZoomIn.Click, Sub() ApplyZoom(_zoom + 0.25)
            flwToolbar.Controls.Add(btnZoomIn)

            Dim btnFit = CivicCalmTheme.CreateIconButton("&Fit Width", Nothing, 14, minHeight:=30, margin:=New Padding(0, 2, 12, 2))
            AddHandler btnFit.Click, Sub() ApplyFitWidth()
            flwToolbar.Controls.Add(btnFit)

            Dim btnPrint = CivicCalmTheme.CreateIconButton("&Print", "printer", 14, backColor:=CivicCalmTheme.ColorPrimary, minHeight:=30, margin:=New Padding(4, 2, 6, 2))
            AddHandler btnPrint.Click, AddressOf OnPrintClicked
            flwToolbar.Controls.Add(btnPrint)

            Dim btnSaveImg = CivicCalmTheme.CreateIconButton("&Save Image...", "floppy-disk", 14, minHeight:=30, margin:=New Padding(0, 2, 6, 2))
            AddHandler btnSaveImg.Click, AddressOf OnSaveImageClicked
            flwToolbar.Controls.Add(btnSaveImg)

            Dim btnClose = CivicCalmTheme.CreateIconButton("C&lose", "x", 14, minHeight:=30, margin:=New Padding(0, 2, 6, 2))
            AddHandler btnClose.Click, Sub() Me.Close()
            flwToolbar.Controls.Add(btnClose)

            _lblPrintStatus = New Label With {
                .Text = If(Not HasAvailablePrinter(), "No printer installed (Save Image available)", ""),
                .AutoSize = True,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Margin = New Padding(8, 9, 0, 0)
            }
            flwToolbar.Controls.Add(_lblPrintStatus)

            _scrollHost = New Panel With {
                .Dock = DockStyle.Fill,
                .AutoScroll = True,
                .BackColor = CivicCalmTheme.ColorWell,
                .Padding = New Padding(20)
            }
            _pageSurface = New SlipPageCanvas(_pageBmp)
            _scrollHost.Controls.Add(_pageSurface)
            AddHandler _scrollHost.Resize, Sub() LayoutPageCanvas()
            AddHandler _scrollHost.MouseWheel, AddressOf OnPreviewWheel
            AddHandler _pageSurface.MouseWheel, AddressOf OnPreviewWheel

            Me.Controls.Add(_scrollHost)
            Me.Controls.Add(flwToolbar)
            Me.CancelButton = btnClose
            UiBuffering.EnableDeep(Me)
            LayoutPageCanvas()

            AddHandler Me.KeyDown, Sub(s As Object, e As KeyEventArgs)
                                       If e.Control AndAlso e.KeyCode = Keys.P Then
                                           OnPrintClicked(Me, EventArgs.Empty)
                                           e.Handled = True
                                       ElseIf e.KeyCode = Keys.Oemplus OrElse e.KeyCode = Keys.Add Then
                                           ApplyZoom(_zoom + 0.25)
                                           e.Handled = True
                                       ElseIf e.KeyCode = Keys.OemMinus OrElse e.KeyCode = Keys.Subtract Then
                                           ApplyZoom(_zoom - 0.25)
                                           e.Handled = True
                                       End If
                                   End Sub
        End Sub

        Protected Overrides Sub Dispose(disposing As Boolean)
            If disposing Then
                _pageBmp?.Dispose()
            End If
            MyBase.Dispose(disposing)
        End Sub

        Private NotInheritable Class SlipPageCanvas
            Inherits Control

            Private ReadOnly _bmp As Bitmap

            Public Sub New(bmp As Bitmap)
                _bmp = bmp
                SetStyle(ControlStyles.OptimizedDoubleBuffer Or ControlStyles.AllPaintingInWmPaint Or ControlStyles.UserPaint, True)
                BackColor = Color.White
            End Sub

            Protected Overrides Sub OnPaint(e As PaintEventArgs)
                MyBase.OnPaint(e)
                Dim g = e.Graphics
                g.InterpolationMode = InterpolationMode.HighQualityBicubic
                g.DrawImage(_bmp, New Rectangle(0, 0, Width, Height))
                Using p As New Pen(CivicCalmTheme.ColorBorder, 1.0F)
                    g.DrawRectangle(p, 0, 0, Width - 1, Height - 1)
                End Using
            End Sub
        End Class

        Private Sub LayoutPageCanvas()
            If _scrollHost Is Nothing OrElse _pageSurface Is Nothing Then Return
            Dim availW = Math.Max(320, _scrollHost.ClientSize.Width - 48)
            If _fitWidthMode Then
                _zoom = Math.Min(1.5, CDbl(availW) / 827.0)
            End If
            Dim w = CInt(Math.Round(827.0 * _zoom))
            Dim h = CInt(Math.Round(1169.0 * _zoom))
            _pageSurface.Size = New Size(w, h)
            Dim x = Math.Max(20, (_scrollHost.ClientSize.Width - w) \ 2)
            _pageSurface.Location = New Point(x, 20)
            _pageSurface.Invalidate()
        End Sub

        Private Sub OnPreviewWheel(sender As Object, e As MouseEventArgs)
            If (ModifierKeys And Keys.Control) = Keys.None Then Return
            Dim notches As Integer = Math.Max(1, Math.Abs(e.Delta) \ 120)
            ApplyZoom(_zoom + (CDbl(Math.Sign(e.Delta)) * CDbl(notches) * 0.25))
        End Sub

        Private Sub ApplyZoom(value As Double)
            _fitWidthMode = False
            _zoom = Math.Max(0.25, Math.Min(2.5, value))
            _lblZoom.Text = CInt(Math.Round(_zoom * 100)).ToString() & "%"
            LayoutPageCanvas()
        End Sub

        Private Sub ApplyFitWidth()
            _fitWidthMode = True
            _lblZoom.Text = "Fit Width"
            LayoutPageCanvas()
        End Sub

        Private Sub OnSaveImageClicked(sender As Object, e As EventArgs)
            Using sfd As New SaveFileDialog() With {
                .Title = "Save Routing Slip Image",
                .Filter = "PNG Image (*.png)|*.png",
                .FileName = "RoutingSlip_" & _docCode & ".png"
            }
                If sfd.ShowDialog(Me) <> DialogResult.OK Then Return
                _pageBmp.Save(sfd.FileName, Drawing.Imaging.ImageFormat.Png)
                _lblPrintStatus.Text = "Saved slip image: " & IO.Path.GetFileName(sfd.FileName)
            End Using
        End Sub

        Private Shared Function HasAvailablePrinter() As Boolean
            Try
                Return PrinterSettings.InstalledPrinters.Count > 0
            Catch
                ' Spooler disabled / RPC unavailable should never crash preview or print checks.
                Return False
            End Try
        End Function

        Private Sub OnPrintClicked(sender As Object, e As EventArgs)
            If Not HasAvailablePrinter() Then
                _lblPrintStatus.Text = "No printer installed; use Save Image instead."
                MessageBox.Show("No printers are installed on this workstation (or print spooler is unavailable). Use 'Save Image...' to export the routing slip, or enable Microsoft Print to PDF.", "No Printer Found", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If

            Try
                Using printDoc As New PrintDocument() With {.DocumentName = "RoutingSlip_" & _docCode}
                    RoutingSlipPrintService.ConfigurePage(printDoc)
                    AddHandler printDoc.PrintPage, AddressOf _service.OnPrintPage

                    Using printDlg As New PrintDialog() With {
                        .Document = printDoc,
                        .UseEXDialog = True
                    }
                        If printDlg.ShowDialog(Me) <> DialogResult.OK Then Return
                        RoutingSlipPrintService.ConfigurePage(printDoc)
                        printDoc.Print()
                        _lblPrintStatus.Text = "Slip sent to " & printDlg.PrinterSettings.PrinterName & "."
                    End Using
                End Using
            Catch ex As InvalidPrinterException
                _lblPrintStatus.Text = "No valid printer available; use Save Image instead."
                MessageBox.Show("No valid printer is configured on this workstation (" & ex.Message & ").", "No Printer Available", MessageBoxButtons.OK, MessageBoxIcon.Information)
            Catch ex As Exception
                _lblPrintStatus.Text = ""
                MessageBox.Show("Printing failed: " & ex.Message, "Print Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub
    End Class
End Namespace
