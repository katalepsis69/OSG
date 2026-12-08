Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Windows.Forms

Namespace BTA_OSG
    ' Shared document-grid behavior: keyboard open (Enter = full details, Shift+Enter =
    ' quick view), the bulk routing entry point, and the persisted dashboard filters.
    Partial Public Class FormMain
        ''' <summary>
        ''' Document grids open on the keyboard the way the Portal queue already does:
        ''' Enter opens the full detail dialog, Shift+Enter the quick view. Suppressing
        ''' the keypress stops the grid from swallowing Enter as a row move.
        ''' </summary>
        Private Sub HandleDocumentGridKeys(dgv As DataGridView, e As KeyEventArgs)
            If e.KeyCode <> Keys.Enter Then Return
            e.Handled = True
            e.SuppressKeyPress = True
            If e.Shift Then
                OpenSelectedDocumentQuickView(dgv)
            Else
                OpenSelectedDocumentDetail(dgv)
            End If
        End Sub

        Private Sub AttachDocumentGridContextMenu(dgv As DataGridView)
            Dim menu As New ContextMenuStrip()
            Dim mnuDetails As New ToolStripMenuItem("Open Full Details (Enter)")
            Dim mnuQuickView As New ToolStripMenuItem("Quick View (Shift+Enter)")
            Dim mnuRoute As New ToolStripMenuItem("Route Selection...")
            Dim mnuPrint As New ToolStripMenuItem("Print Routing Slip")
            Dim mnuCopy As New ToolStripMenuItem("Copy Selected Row(s) (Ctrl+C)")

            AddHandler mnuDetails.Click, Sub() OpenSelectedDocumentDetail(dgv)
            AddHandler mnuQuickView.Click, Sub() OpenSelectedDocumentQuickView(dgv)
            AddHandler mnuRoute.Click, Sub() RouteSelectedDocuments(dgv)
            AddHandler mnuPrint.Click, Sub() PrintSelectedDocumentRoutingSlip(dgv)
            AddHandler mnuCopy.Click, Sub()
                                          If dgv.GetClipboardContent() IsNot Nothing Then
                                              Clipboard.SetDataObject(dgv.GetClipboardContent())
                                              ReportStatus("Copied selected document row(s) to clipboard.")
                                          End If
                                      End Sub

            menu.Items.AddRange(New ToolStripItem() {mnuDetails, mnuQuickView, New ToolStripSeparator(), mnuRoute, mnuPrint, New ToolStripSeparator(), mnuCopy})
            AddHandler menu.Opening, Sub(s, e)
                                         Dim hasRow = (dgv.CurrentRow IsNot Nothing)
                                         mnuDetails.Enabled = hasRow
                                         mnuQuickView.Enabled = hasRow
                                         Dim canRoute = CurrentUser IsNot Nothing AndAlso SessionManager.SignedInActorHasPermission(CurrentStaffUserId(), RbacPolicy.DOC_ROUTE)
                                         mnuRoute.Enabled = canRoute AndAlso (dgv.SelectedRows.Count > 0 OrElse hasRow)
                                         mnuPrint.Enabled = hasRow
                                         mnuCopy.Enabled = hasRow
                                     End Sub
            AddHandler dgv.MouseUp, Sub(s, e)
                                        If e.Button <> MouseButtons.Right Then Return
                                        Dim hit = dgv.HitTest(e.X, e.Y)
                                        If hit.RowIndex >= 0 AndAlso hit.RowIndex < dgv.Rows.Count Then
                                            Dim clickedRow = dgv.Rows(hit.RowIndex)
                                            If Not clickedRow.Selected Then
                                                dgv.ClearSelection()
                                                clickedRow.Selected = True
                                            End If
                                            Dim firstCell = clickedRow.Cells.Cast(Of DataGridViewCell)().FirstOrDefault(Function(c) c.Visible)
                                            If firstCell IsNot Nothing AndAlso Not Object.ReferenceEquals(dgv.CurrentCell, firstCell) Then
                                                dgv.CurrentCell = firstCell
                                            End If
                                        End If
                                        If Not menu.Visible Then
                                            menu.Show(dgv, e.Location)
                                        End If
                                    End Sub
            dgv.ContextMenuStrip = menu
        End Sub

        Private Sub OpenSelectedDocumentQuickView(dgv As DataGridView)
            If dgv Is Nothing OrElse dgv.CurrentRow Is Nothing OrElse dgv.CurrentRow.Cells("DocumentID").Value Is Nothing OrElse IsDBNull(dgv.CurrentRow.Cells("DocumentID").Value) Then
                ReportStatus("Please select a document row from the grid first.")
                Return
            End If
            Dim docId = CInt(dgv.CurrentRow.Cells("DocumentID").Value)
            ' Same guard as OpenSelectedDocumentDetail: the row can vanish between grid
            ' paint and keypress, and the quick view constructor would dispose itself,
            ' turning ShowDialog into an ObjectDisposedException on a dead object.
            If EmbeddedDB.GetDocumentByID(docId) Is Nothing Then
                ReportStatus("This document is no longer available. Refresh the grid and try again.")
                Return
            End If
            Using dlg As New FormDocumentQuickView(docId)
                ' Full Details hands back OK so the complete dialog opens from the same
                ' seat the quick view was launched on.
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    OpenSelectedDocumentDetail(dgv)
                End If
            End Using
        End Sub

        ''' <summary>
        ''' Route every selected document through one dialog: destination, action, and
        ''' remarks are asked once; each document's From office is its current holding
        ''' section, so custody never records a wrong leg. One dialog, per-document
        ''' guards and reporting.
        ''' </summary>
        Private Sub RouteSelectedDocuments(dgv As DataGridView)
            If CurrentUser Is Nothing Then
                ReportRefusal("Authentication Required: Tap RFID card to route documents.")
                Return
            End If
            If Not SessionManager.SignedInActorHasPermission(CurrentStaffUserId(), RbacPolicy.DOC_ROUTE) Then
                ReportRefusal("Access Denied: Current user does not have permission to route documents.")
                Return
            End If

            Dim docIds As New List(Of Integer)()
            For Each row As DataGridViewRow In dgv.SelectedRows
                If row.Cells("DocumentID").Value IsNot Nothing AndAlso Not IsDBNull(row.Cells("DocumentID").Value) Then
                    docIds.Add(CInt(row.Cells("DocumentID").Value))
                End If
            Next
            If docIds.Count = 0 Then
                ReportStatus("Select one or more document rows to route.")
                Return
            End If

            ' A vanished row (sync delete, refilter) drops out before the dialog opens.
            docIds.RemoveAll(Function(id) EmbeddedDB.GetDocumentByID(id) Is Nothing)
            If docIds.Count = 0 Then
                ReportStatus("The selected documents are no longer available. Refresh the grid and try again.")
                Return
            End If

            Dim staffUserId As Integer = CurrentStaffUserId()
            Dim singleHoldingOffice As String = ""
            Dim bulkList As List(Of Integer) = Nothing
            If docIds.Count = 1 Then
                Dim singleDoc = EmbeddedDB.GetDocumentByID(docIds(0))
                If singleDoc IsNot Nothing Then
                    Dim docRows = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docIds(0).ToString())
                    Dim currentStatus = If(docRows.Length > 0, docRows(0)("CurrentStatus").ToString(), "")
                    Dim stage = RoutingStepService.GetRouteStage(singleDoc, currentStatus)
                    If stage <> "INTAKE" AndAlso stage <> "DESK" OrElse currentStatus = "FOR_REVISION" Then
                        OpenSelectedDocumentDetail(dgv)
                        Return
                    End If
                    singleHoldingOffice = If(Not String.IsNullOrWhiteSpace(singleDoc.AssignedSection), singleDoc.AssignedSection, singleDoc.DestinationOffice)
                End If
            Else
                bulkList = docIds
            End If

            Using dlg As New FormRouteDocument(docIds(0), singleHoldingOffice, CurrentUser("FullName").ToString(), staffUserId, OfficeHistoryForRouting(), LastRoutedOfficeFor(docIds(0)), bulkList)
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    RefreshActiveTabGrid()
                    If Program.Coordinator IsNot Nothing Then
                        Dim unusedFlush = Program.Coordinator.PushPortalStatusOutboxAsync()
                    End If
                End If
            End Using
        End Sub

        Friend Function OfficeHistoryForRouting() As List(Of String)
            ' Only suggest internal routing destinations: OriginatingOffice carries external
            ' citizen/agency senders ("Name (email)"), and Central Archival is a terminal
            ' filing stage rather than an office desk to route live documents to.
            Dim offices As New List(Of String)()
            Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
            For Each v As String In DistinctDocumentColumn("DestinationOffice")
                If Not String.IsNullOrWhiteSpace(v) AndAlso
                   Not v.Contains("@"c) AndAlso
                   Not v.Equals(SectionNames.Archival, StringComparison.OrdinalIgnoreCase) AndAlso
                   seen.Add(v) Then
                    offices.Add(v)
                End If
            Next
            Return offices
        End Function

        ''' <summary>
        ''' The most recent To office this document was routed to, or "" when it has never
        ''' moved: prefilling the route dialog with the last hop is the lazy 20% of saved
        ''' routing templates.
        ''' </summary>
        Friend Function LastRoutedOfficeFor(docId As Integer) As String
            Dim logs = EmbeddedDB.GetRoutingLogsForDocument(docId)
            If logs.Count = 0 Then Return ""
            Dim lastOffice = If(logs(logs.Count - 1).ToOffice, "")
            If lastOffice.Contains("@"c) OrElse lastOffice.Equals(SectionNames.Archival, StringComparison.OrdinalIgnoreCase) Then Return ""
            Return lastOffice
        End Function

        Private Sub SaveDashboardUiState()
            Try
                Dim ui = AppSettings.Instance.UiStateSettings
                If ui Is Nothing Then
                    ui = New UiStateSettings()
                    AppSettings.Instance.UiStateSettings = ui
                End If
                ui.DashboardSection = If(cmbDashSection.SelectedItem, "").ToString()
                ui.DashboardCategory = If(cmbDashCategory.SelectedItem, "").ToString()
                ui.DashboardStatus = If(cmbDashStatus.SelectedItem, "").ToString()
                ui.DashboardOnlyMine = chkDashOnlyMine.Checked
                AppSettings.Save(AppSettings.Instance)
            Catch ex As Exception
                System.Diagnostics.Trace.TraceWarning("Dashboard filters could not be saved: " & ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Restores last session's dashboard filters, but only entries the live lists
        ''' still carry: a renamed section desk fails open to "All" instead of filtering
        ''' the grid to nothing.
        ''' </summary>
        Private Sub ApplySavedDashboardUiState()
            Dim ui = AppSettings.Instance.UiStateSettings
            If ui Is Nothing Then Return
            If cmbDashSection Is Nothing Then Return
            If ui.DashboardSection.Length > 0 AndAlso cmbDashSection.Items.Contains(ui.DashboardSection) Then
                cmbDashSection.SelectedItem = ui.DashboardSection
            End If
            If ui.DashboardCategory.Length > 0 AndAlso cmbDashCategory.Items.Contains(ui.DashboardCategory) Then
                cmbDashCategory.SelectedItem = ui.DashboardCategory
            End If
            If ui.DashboardStatus.Length > 0 AndAlso cmbDashStatus.Items.Contains(ui.DashboardStatus) Then
                cmbDashStatus.SelectedItem = ui.DashboardStatus
            End If
            chkDashOnlyMine.Checked = ui.DashboardOnlyMine
        End Sub
    End Class
End Namespace
