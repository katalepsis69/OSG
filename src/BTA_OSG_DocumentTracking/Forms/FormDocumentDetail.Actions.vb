Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Drawing
Imports System.IO
Imports System.Threading.Tasks
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormDocumentDetail
        Private Sub UpdateActionButtons()
            Dim user = MainFrm.CurrentUser
            If user Is Nothing Then
                btnRequestRevision.Visible = False
                btnResubmit.Visible = False
                btnApprove.Visible = False
                btnReject.Visible = False
                btnRelease.Visible = False
                If btnArchive IsNot Nothing Then btnArchive.Visible = False
                If btnReopen IsNot Nothing Then btnReopen.Visible = False
                btnVoid.Visible = False
                btnRoute.Enabled = False
                btnMove.Enabled = False
                If btnAttachLink IsNot Nothing Then btnAttachLink.Enabled = False
                btnLaunchPdf.Enabled = False
                Return
            End If

            Dim canRouteUser As Boolean = True
            If user.Table.Columns.Contains("CanRoute") AndAlso Not IsDBNull(user("CanRoute")) Then
                canRouteUser = Convert.ToBoolean(user("CanRoute"))
            End If

            Dim canMoveUser As Boolean = True
            If user.Table.Columns.Contains("CanMove") AndAlso Not IsDBNull(user("CanMove")) Then
                canMoveUser = Convert.ToBoolean(user("CanMove"))
            End If

            ' Soft-copy access is deny-by-default: only an explicit True grants it. The old
            ' allow-unless-False shape failed open exactly when the session was in the
            ' anomalous state (dropped mid-dialog, NULL flag) where enforcement matters.
            Dim canSoftCopyUser As Boolean = False
            If user.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(user("CanSoftCopy")) Then
                canSoftCopyUser = Convert.ToBoolean(user("CanSoftCopy"))
            End If

            Dim role = user("Role").ToString()
            Dim office = If(user.Table.Columns.Contains("Office") AndAlso Not IsDBNull(user("Office")), user("Office").ToString(), "")
            Dim isManager As Boolean = (role = "Secretary-General" OrElse role = "System Administrator" OrElse role = "OSG Chief")
            Dim status = DocRow("CurrentStatus").ToString().ToUpperInvariant()
            ' Routing is role-gated AND status-gated: a filed, released, archived, or
            ' completed document has left the active workflow and cannot be re-routed.
            btnRoute.Enabled = canRouteUser AndAlso Not DocumentStatus.IsTerminalStatus(status)
            btnMove.Enabled = canMoveUser
            If btnAttachLink IsNot Nothing Then btnAttachLink.Enabled = canSoftCopyUser AndAlso status = "RELEASED"
            btnLaunchPdf.Enabled = canSoftCopyUser

            Dim assignedSec = DocRow("AssignedSection").ToString()
            Dim userSection = If(Not String.IsNullOrWhiteSpace(office), office, role)

            ' Sec Gen / Manager can request revision while the document is still in the
            ' active workflow; terminal states refuse server-side too, so the button goes.
            btnRequestRevision.Visible = isManager AndAlso Not DocumentStatus.IsTerminalStatus(status)

            ' Void is narrower than release: only the two records-owner roles, and never a
            ' document that already left the active workflow.
            btnVoid.Visible = DesktopDataCoordinator.IsVoidAuthorized(role) AndAlso Not DocumentStatus.IsTerminalStatus(status)

             ' Approval is a review decision, never a shortcut from intake or processing.
             btnApprove.Visible = isManager AndAlso (status = "FOR_REVIEW" OrElse status.Contains("REVIEW"))

             ' Rejection is a review decision and requires a reason in OnReject.
             btnReject.Visible = isManager AndAlso (status = "FOR_REVIEW" OrElse status.Contains("REVIEW"))

            ' Resubmit is visible if status is FOR_REVISION and user belongs to assigned section or is manager
            Dim canResubmit As Boolean = (status = "FOR_REVISION" OrElse status.Contains("REVISION")) AndAlso (isManager OrElse role = assignedSec OrElse userSection = assignedSec)
            btnResubmit.Visible = canResubmit

             ' Release is visible only after the accepted document enters processing.
             Dim canRelease As Boolean = (status = "IN_PROGRESS") AndAlso (isManager OrElse role = SectionNames.Records OrElse userSection = SectionNames.Records)
            btnRelease.Visible = canRelease

            ' Step 5 Central Archival: complete RELEASED documents once filed in Records archive
            If btnArchive IsNot Nothing Then
                btnArchive.Visible = (status = "RELEASED") AndAlso (isManager OrElse role = SectionNames.Records OrElse userSection = SectionNames.Records)
            End If

            ' Reopen is restricted to managers when an approved/released/filed document requires renewed review
             If btnReopen IsNot Nothing Then
                 btnReopen.Visible = isManager AndAlso (status = "APPROVED" OrElse status = "RELEASED" OrElse status = "FILED" OrElse status = "ARCHIVED")
             End If
        End Sub

        Private Function GetCurrentDocumentObject() As Document
            Return EmbeddedDB.MapRowToDocument(DocRow)
        End Function

        ''' <summary>
        ''' The held DocRow can be detached under the dialog by a sync tick that removes or
        ''' re-keys the row; touching it then throws RowNotInTableException out of the click
        ''' handler. Every action validates first and closes the dialog when the document
        ''' is gone, mirroring what OpenSelectedDocumentDetail does before opening.
        ''' </summary>
        Private Function EnsureDocRowLive() As Boolean
            If DocRow Is Nothing OrElse DocRow.RowState = System.Data.DataRowState.Deleted OrElse DocRow.RowState = System.Data.DataRowState.Detached OrElse EmbeddedDB.GetDocumentByID(DocID) Is Nothing Then
                MessageBox.Show("This document is no longer available. It may have been removed or changed by another workstation.", "Document Unavailable", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Me.Close()
                Return False
            End If
            ' The buttons were computed when the dialog opened; a sync tick that moved the
            ' document (another seat approved it, a directive landed) must re-gate them
            ' now, or a still-visible button would drive a second transition.
            UpdateActionButtons()
            Return True
        End Function

        ''' <summary>
        ''' The status id this dialog is showing, for the server-side from-status guard.
        ''' The cache stores status codes while SQL compares ids, so resolve here. When a
        ''' connected write cannot verify the shown status (unknown code), the caller must
        ''' refuse instead of writing unguarded: 0 would mean "no guard" server-side.
        ''' </summary>
        Private Shared Function IsLiveSqlConnected() As Boolean
            Return Program.IsDatabaseConnected AndAlso Program.Coordinator IsNot Nothing AndAlso Program.Coordinator.IsDatabaseConnected
        End Function

        Private Function ExpectedFromStatusId() As Integer
            If Not IsLiveSqlConnected() OrElse AppStartup.ReferenceDataRepo Is Nothing Then Return 0
            Try
                Dim status = AppStartup.ReferenceDataRepo.GetStatusByCode(DocRow("CurrentStatus").ToString())
                Return If(status IsNot Nothing, status.StatusID, 0)
            Catch
                Return 0
            End Try
        End Function

        ''' <summary>
        ''' Fail-closed for the connected transitions: when the server is reachable and the
        ''' dialog's status code does not resolve to a seeded id, the from-status guard would
        ''' degrade to "no guard", so the action is refused with a refresh hint instead.
        ''' </summary>
        Private Function StatusUnverifiableForConnectedWrite() As Boolean
            If Not IsLiveSqlConnected() Then Return False
            If AppStartup.ReferenceDataRepo Is Nothing Then Return False
            Return ExpectedFromStatusId() = 0
        End Function

        ''' <summary>
        ''' True when the server's live row no longer carries the status this dialog was
        ''' opened with: another seat approved, released, or routed it while it sat open.
        ''' </summary>
        Private Function DocumentStateMovedOnServer() As Boolean
            If Not IsLiveSqlConnected() Then Return False
            If AppStartup.DocumentRepo Is Nothing Then Return False
            Dim expected = ExpectedFromStatusId()
            If expected = 0 Then Return False
            Try
                Dim liveDoc = AppStartup.DocumentRepo.GetById(DocID)
                If liveDoc Is Nothing Then Return False
                Return liveDoc.StatusID <> expected
            Catch
                Return False
            End Try
        End Function

        Private Sub WarnStateMoved(actionName As String)
            Program.Coordinator.RefreshFromServer("Documents")
            RefreshGrids()
            MessageBox.Show("This document's state changed on the server while you were viewing it. The view has been refreshed; check the current status before " & actionName & ".", "Document State Changed", MessageBoxButtons.OK, MessageBoxIcon.Information)
        End Sub

        ''' <summary>
        ''' The signed-in officer's identity for action attribution: the session row's
        ''' name and user id (sentinel 1 when the mirrored row predates the column).
        ''' Requires a live session; every caller checks MainFrm.CurrentUser first.
        ''' </summary>
        Private Function CurrentStaffIdentity() As (Name As String, UserId As Integer)
            Return (MainFrm.CurrentUser("FullName").ToString(), MainFrm.CurrentStaffUserId())
        End Function

        ''' <summary>
        ''' Connected-transition guard, in the canonical order: another seat may have moved
        ''' the document past the status this dialog shows, or the shown status may not
        ''' resolve to a seeded id (which would leave the server-side from-status guard
        ''' open). When either fires the view is refreshed and the operator warned, and
        ''' the caller returns without writing.
        ''' </summary>
        Private Function GuardTransitionState(verb As String) As Boolean
            If DocumentStateMovedOnServer() Then
                WarnStateMoved(verb)
                Return True
            End If
            If StatusUnverifiableForConnectedWrite() Then
                WarnStateMoved(verb)
                Return True
            End If
            Return False
        End Function

        Private Function GetCurrentRoutingLogsList() As List(Of RoutingLog)
            Return EmbeddedDB.GetRoutingLogsForDocument(DocID)
        End Function

        ''' <summary>
        ''' Directives used to be fire-and-forget: the assignee had no way to record they
        ''' had seen one. The acknowledgement is an audit fact (Rule 4), not a status, so
        ''' it writes a DIRECTIVE_ACK trail entry naming the directive; the button only
        ''' arms for a directive assigned to the signed-in officer.
        ''' </summary>
        Private Sub UpdateAcknowledgeButtonState()
            If btnAckDirective Is Nothing Then Return
            btnAckDirective.Visible = False
            If MainFrm.CurrentUser Is Nothing OrElse dgvDirectives.CurrentRow Is Nothing OrElse dgvDirectives.CurrentRow.Cells("AssignedTo") Is Nothing Then Return
            Dim assignedTo = dgvDirectives.CurrentRow.Cells("AssignedTo").Value.ToString().Trim()
            btnAckDirective.Visible = assignedTo.Length > 0 AndAlso assignedTo.Equals(MainFrm.CurrentUser("FullName").ToString().Trim(), StringComparison.OrdinalIgnoreCase)
        End Sub

        Private Sub OnAcknowledgeDirective(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            ' The DocRow can be detached under the dialog by a sync tick, same as every
            ' other action; the acknowledgement names the doc code in the audit entry.
            If Not EnsureDocRowLive() Then Return
            If dgvDirectives.CurrentRow Is Nothing OrElse dgvDirectives.CurrentRow.Cells("SGDirective") Is Nothing Then Return
            Dim directiveText = dgvDirectives.CurrentRow.Cells("SGDirective").Value.ToString()
            Dim assignedTo = dgvDirectives.CurrentRow.Cells("AssignedTo").Value.ToString()
            EmbeddedDB.LogAudit(MainFrm.CurrentUser("FullName").ToString(),
                                String.Format("Acknowledged directive '{0}' (assigned to {1}) on document [{2}].", directiveText, assignedTo, DocRow("DocCode")),
                                userId:=MainFrm.CurrentStaffUserId(),
                                actionType:="DIRECTIVE_ACK")
            MainFrm.ReportStatus("Directive acknowledged. The confirmation is recorded in the audit trail.")
        End Sub

        Private Function GetCurrentDirectivesList() As List(Of ActionDirective)
            Return EmbeddedDB.GetDirectivesForDocument(DocID)
        End Function

        Private Sub OnPrintRoutingSlip(sender As Object, e As EventArgs)
            If Not EnsureDocRowLive() Then Return
            Dim docObj = GetCurrentDocumentObject()
            Dim logs = GetCurrentRoutingLogsList()
            Dim directives = GetCurrentDirectivesList()
            RoutingSlipPrintService.ShowPreview(docObj, logs, directives, Me)
        End Sub

        Private Sub OnRequestRevision(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Using dlg As New FormRevisionDialog(DocID, DocRow("DocCode").ToString(), DocRow("Title").ToString(), DocRow("AssignedSection").ToString())
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    If GuardTransitionState("requesting a revision") Then Return
                    Dim expectedFrom = ExpectedFromStatusId()
                    Dim staff = CurrentStaffIdentity()
                    Try
                        If Program.Coordinator IsNot Nothing Then
                            Program.Coordinator.RequestRevision(DocID, dlg.PunchlistNotes, dlg.TargetSection, staff.Name, staff.UserId, expectedFromStatusId:=expectedFrom)
                        Else
                            EmbeddedDB.RequestRevision(DocID, dlg.PunchlistNotes, dlg.TargetSection, staff.Name, staff.UserId)
                        End If
                    Catch ex As Exception
                        MessageBox.Show(ex.Message, "Revision Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        RefreshGrids()
                        Return
                    End Try
                    MainFrm.ReportStatus("Revision order logged and returned to " & dlg.TargetSection & ".")
                    RefreshGrids()
                    MainFrm.RefreshActiveTabGrid()
                End If
            End Using
        End Sub

        Private Sub OnVoidDocument(sender As Object, e As EventArgs)
            Dim user = MainFrm.CurrentUser
            If user Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            ' Capture the session before any dialog: a timeout can log the seat out while a
            ' modal prompt is pumping messages.
            Dim staff = CurrentStaffIdentity()
            Dim staffRole = user("Role").ToString()
            If Not DesktopDataCoordinator.IsVoidAuthorized(staffRole) Then
                MessageBox.Show("Access Denied: only the Secretary-General or a System Administrator may void a document.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim code = DocRow("DocCode").ToString()
            Dim reason As String = ""
            Using dlg As New FormInputPrompt("Void Document", "Voiding removes " & code & " from the active registry. Enter the reason; it stays in the audit trail.", "", True)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                reason = dlg.PromptValue.Trim()
            End Using
            If reason.Length < 5 Then
                MessageBox.Show("Enter a reason of at least 5 characters.", "Reason Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If reason.Length > 255 Then
                MessageBox.Show("Keep the reason under 255 characters.", "Reason Too Long", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim confirm = MessageBox.Show(
                "Void " & code & "?" & vbCrLf & vbCrLf &
                reason & vbCrLf & vbCrLf &
                "The document leaves the active registry. The void and its reason stay in the audit trail.",
                "Confirm Void", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2)
            If confirm <> DialogResult.Yes Then Return

            Dim voided As Boolean = Program.Coordinator IsNot Nothing AndAlso
                                    Program.Coordinator.VoidDocument(DocID, reason, staff.Name, staff.UserId, staffRole)
            If Not voided Then
                MessageBox.Show("The void did not complete. The document may already have left the active workflow, or this seat may be offline.",
                                "Void Not Completed", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            MainFrm.ReportStatus("Document " & code & " was voided. The reason is in the audit trail.")
            Me.Close()
            MainFrm.RefreshActiveTabGrid()
        End Sub

        Private Sub OnResubmit(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return
            If DocumentStateMovedOnServer() Then
                WarnStateMoved("resubmitting")
                Return
            End If

            Using promptDlg As New FormInputPrompt("Resubmit Document for Sec Gen Review", "Enter resubmission remarks or notes detailing amendments made:", "Punchlist requirements completed.", True)
                If promptDlg.ShowDialog(Me) = DialogResult.OK Then
                    Dim notes = promptDlg.PromptValue
                    If Not String.IsNullOrWhiteSpace(notes) Then
                        If StatusUnverifiableForConnectedWrite() Then
                            WarnStateMoved("resubmitting")
                            Return
                        End If
                        Dim staff = CurrentStaffIdentity()
                        Try
                            If Program.Coordinator IsNot Nothing Then
                                Program.Coordinator.ResubmitDocument(DocID, staff.Name, notes, staff.UserId, ExpectedFromStatusId())
                            Else
                                EmbeddedDB.ResubmitDocument(DocID, staff.Name, notes, staff.UserId)
                            End If
                        Catch ex As Exception
                            MessageBox.Show(ex.Message, "Resubmit Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                            RefreshGrids()
                            Return
                        End Try
                        MainFrm.ReportStatus("Document resubmitted to the Secretary-General for review.")
                        RefreshGrids()
                        MainFrm.RefreshActiveTabGrid()
                    End If
                End If
            End Using
        End Sub

        Private Sub OnApprove(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim confirm = MessageBox.Show("Approve document " & DocRow("DocCode").ToString() & " for official transmittal?", "Confirm Approval", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If confirm = DialogResult.Yes Then
                Dim staff = CurrentStaffIdentity()
                ' Attribute the action to the actual role: OSG Chief and System Administrator
                ' approvals must not be recorded as Secretary-General approvals.
                Dim approverRole As String = "OSG Staff"
                If MainFrm.CurrentUser.Table.Columns.Contains("Role") AndAlso Not IsDBNull(MainFrm.CurrentUser("Role")) Then
                    approverRole = MainFrm.CurrentUser("Role").ToString()
                End If
                Dim notes = "Approved by " & approverRole & "."
                If GuardTransitionState("approving") Then Return
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.ApproveDocument(DocID, staff.Name, notes, staff.UserId, ExpectedFromStatusId())
                    Else
                        EmbeddedDB.ApproveDocument(DocID, staff.Name, notes, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Approval Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus("Document approved and routed to Records Section for release.")
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
            End If
        End Sub

        Private Sub OnReject(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Using dlg As New FormInputPrompt("Reject Document", "Enter the reason this document is being rejected:", "", isMultiline:=True)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                Dim reason = dlg.PromptValue.Trim()
                If String.IsNullOrWhiteSpace(reason) Then
                    MessageBox.Show("Please specify a reason before rejecting the document.", "Reason Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                If GuardTransitionState("rejecting") Then Return
                Dim staff = CurrentStaffIdentity()
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.RejectDocument(DocID, staff.Name, reason, staff.UserId, ExpectedFromStatusId())
                    Else
                        EmbeddedDB.RejectDocument(DocID, staff.Name, reason, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Rejection Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus("Document rejected. The reason is recorded in the audit trail.")
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
            End Using
        End Sub

        Private Async Sub OnRelease(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim confirm = MessageBox.Show("Release document " & DocRow("DocCode").ToString() & " to destination office " & DocRow("DestinationOffice").ToString() & "?", "Confirm Release", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If confirm = DialogResult.Yes Then
                Dim staff = CurrentStaffIdentity()
                If GuardTransitionState("releasing") Then Return
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.ReleaseDocument(DocID, staff.Name, "Released to destination office.", staff.UserId, ExpectedFromStatusId())
                    Else
                        EmbeddedDB.ReleaseDocument(DocID, staff.Name, "Released to destination office.", staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Release Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus("Document released and logged in the archive.")
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()

                ' Automatically open soft-copy attachment right after release so staff can link/upload the final scan in one step.
                If HasSoftCopyPermission() AndAlso Not Me.IsDisposed AndAlso EnsureDocRowLive() Then
                    Await PromptAndSaveSoftCopyAsync()
                End If
            End If
        End Sub

        Private Sub OnArchive(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim confirm = MessageBox.Show("Mark document " & DocRow("DocCode").ToString() & " as Filed / Completed in Central Archival?", "Confirm Central Archival", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
            If confirm <> DialogResult.Yes Then Return

            Dim staff = CurrentStaffIdentity()
            If GuardTransitionState("archiving") Then Return
            Try
                If Program.Coordinator IsNot Nothing Then
                    Program.Coordinator.ArchiveDocument(DocID, staff.Name, "Filed in Central Archival.", staff.UserId)
                Else
                    EmbeddedDB.ArchiveDocument(DocID, staff.Name, "Filed in Central Archival.", staff.UserId)
                End If
            Catch ex As Exception
                MessageBox.Show(ex.Message, "Archival Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                RefreshGrids()
                Return
            End Try
            MainFrm.ReportStatus("Document filed in Central Archival (100% completed).")
            RefreshGrids()
            MainFrm.RefreshActiveTabGrid()
        End Sub

        Private Sub OnReopenReview(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Using dlg As New FormInputPrompt("Reopen Document for Review",
                                             "Enter reason for returning this document to Secretary-General review:",
                                             "",
                                             isMultiline:=True)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                Dim notes = dlg.PromptValue.Trim()
                If String.IsNullOrWhiteSpace(notes) Then
                    MessageBox.Show("Please specify a reason before reopening the document for review.", "Reason Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                Dim staff = CurrentStaffIdentity()
                If GuardTransitionState("reopening for review") Then Return
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.ReopenForReview(DocID, notes, staff.Name, staff.UserId)
                    Else
                        EmbeddedDB.ReopenForReview(DocID, notes, staff.Name, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Reopen Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus("Document reopened for Secretary-General review.")
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
            End Using
        End Sub

        Private Sub OnRouteDocument(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            If MainFrm.CurrentUser.Table.Columns.Contains("CanRoute") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanRoute")) AndAlso Not Convert.ToBoolean(MainFrm.CurrentUser("CanRoute")) Then
                MessageBox.Show("Access Denied: Current user does not have permission to route documents.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim staffUserId As Integer = MainFrm.CurrentStaffUserId()

            ' The From office is where the document sits NOW (its assigned section), not
            ' where it is ultimately destined: prefilling from DestinationOffice recorded
            ' wrong custody legs in the transit log.
            Dim holdingOffice = DocRow("AssignedSection").ToString()
            If String.IsNullOrWhiteSpace(holdingOffice) Then holdingOffice = DocRow("DestinationOffice").ToString()
            Using dlg As New FormRouteDocument(DocID, holdingOffice, MainFrm.CurrentUser("FullName").ToString(), staffUserId, MainFrm.OfficeHistoryForRouting(), MainFrm.LastRoutedOfficeFor(DocID))
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    ' SQL Server writes the ordered portal event in the same transaction.
                    LoadDocData()
                    RefreshGrids()
                    MainFrm.RefreshActiveTabGrid()
                End If
            End Using
        End Sub

        Private Sub OnMoveStorage(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            If MainFrm.CurrentUser.Table.Columns.Contains("CanMove") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanMove")) AndAlso Not Convert.ToBoolean(MainFrm.CurrentUser("CanMove")) Then
                MessageBox.Show("Access Denied: Current user does not have permission to transfer document storage locations.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim staffUserId As Integer = MainFrm.CurrentStaffUserId()

            Dim currentLoc = String.Format("{0}/{1}/{2}", DocRow("CabinetID"), DocRow("ShelfNo"), DocRow("BoxCode"))
            Using dlg As New FormMoveStorage(DocID, currentLoc, MainFrm.CurrentUser("FullName").ToString(), staffUserId)
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    RefreshGrids()
                    MainFrm.RefreshActiveTabGrid()
                End If
            End Using
        End Sub

        Private Sub RefreshPreviewHeaderState()
            Dim canSoftCopyUser As Boolean = False
            If MainFrm.CurrentUser IsNot Nothing AndAlso MainFrm.CurrentUser.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanSoftCopy")) Then
                canSoftCopyUser = Convert.ToBoolean(MainFrm.CurrentUser("CanSoftCopy"))
            End If
            Dim rawSoftCopyUrl As String = If(DocRow Is Nothing OrElse IsDBNull(DocRow("GDriveURL")), "", DocRow("GDriveURL").ToString().Trim())
            Dim errCheck As String = ""
            Dim hasValidSoftCopyUrl As Boolean = Not String.IsNullOrEmpty(rawSoftCopyUrl) AndAlso EmbeddedDB.ValidateGDriveURL(rawSoftCopyUrl, errCheck)

            If btnPreviewOpenExt IsNot Nothing Then
                btnPreviewOpenExt.Enabled = canSoftCopyUser AndAlso hasValidSoftCopyUrl
            End If
            If lblPreviewUrlInfo IsNot Nothing Then
                lblPreviewUrlInfo.Text = "Source: " & WrapSoftCopyLink(rawSoftCopyUrl)
            End If
        End Sub

        Private Function HasSoftCopyPermission() As Boolean
            If MainFrm.CurrentUser Is Nothing Then Return False
            If MainFrm.CurrentUser.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanSoftCopy")) Then
                Return Convert.ToBoolean(MainFrm.CurrentUser("CanSoftCopy"))
            End If
            Return False
        End Function

        Private Async Sub OnAttachLink(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not HasSoftCopyPermission() Then
                MessageBox.Show("Access Denied: Current user does not have permission to attach or modify soft-copy links.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim currentStatusCode = DocRow("CurrentStatus").ToString().Trim().ToUpperInvariant()
            If currentStatusCode <> "RELEASED" Then
                MessageBox.Show("Soft-copy links can only be attached after the document status is Released.", "Attach Link Restricted", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Await PromptAndSaveSoftCopyAsync()
        End Sub

        Private Async Function PromptAndSaveSoftCopyAsync() As Task
            Dim currentUrl = If(IsDBNull(DocRow("GDriveURL")), "", DocRow("GDriveURL").ToString().Trim())
            Dim extCn = If(DocRow.Table.Columns.Contains("ExternalControlNumber") AndAlso Not IsDBNull(DocRow("ExternalControlNumber")), DocRow("ExternalControlNumber").ToString().Trim(), "")
            Using dlg As New FormAttachSoftCopy(currentUrl, extCn)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                Dim candidate = dlg.SelectedSoftCopyValue.Trim()
                Dim shouldUploadPortal = dlg.UploadSelectedPdfToPortal
                Dim errUrl As String = ""
                If Not String.IsNullOrEmpty(candidate) AndAlso Not EmbeddedDB.ValidateGDriveURL(candidate, errUrl) Then
                    MessageBox.Show(errUrl, "Invalid Soft-Copy Link", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                Dim staff = CurrentStaffIdentity()
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.UpdateSoftCopyLink(DocID, candidate, staff.Name, staff.UserId)
                    Else
                        EmbeddedDB.UpdateSoftCopyLink(DocID, candidate, staff.Name, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show("Failed to save soft-copy link: " & ex.Message, "Save Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End Try

                previewNavigatedUrl = Nothing
                If shouldUploadPortal AndAlso Not String.IsNullOrWhiteSpace(extCn) AndAlso File.Exists(candidate) AndAlso AppStartup.PortalBridgeClient IsNot Nothing Then
                    If btnAttachLink IsNot Nothing Then btnAttachLink.Enabled = False
                    Try
                        Dim uploadedUrl = Await AppStartup.PortalBridgeClient.UploadReleasePdfAsync(extCn, candidate)
                        If Not String.IsNullOrWhiteSpace(uploadedUrl) Then
                            MainFrm.ReportStatus("PDF uploaded to the portal; delivery to the verified requester is queued.")
                        Else
                            MainFrm.ReportStatus("Soft-copy link saved locally; portal PDF upload failed.")
                        End If
                    Finally
                        If Not Me.IsDisposed AndAlso btnAttachLink IsNot Nothing Then UpdateActionButtons()
                    End Try
                Else
                    MainFrm.ReportStatus(If(String.IsNullOrEmpty(candidate), "Soft-copy link cleared.", "Soft-copy link attached."))
                End If

                If Not Me.IsDisposed Then
                    RefreshGrids()
                    MainFrm.RefreshActiveTabGrid()
                End If
            End Using
        End Function

        Private Sub OnLaunchPDF(sender As Object, e As EventArgs)
            ' Deny-by-default: no session, missing column, or NULL flag all refuse.
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            Dim canSoftCopy As Boolean = False
            If MainFrm.CurrentUser.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(MainFrm.CurrentUser("CanSoftCopy")) Then
                canSoftCopy = Convert.ToBoolean(MainFrm.CurrentUser("CanSoftCopy"))
            End If
            If Not canSoftCopy Then
                MessageBox.Show("Access Denied: Current user does not have permission to view or launch soft-copy attachments.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim url = DocRow("GDriveURL").ToString()
            If String.IsNullOrWhiteSpace(url) Then
                MessageBox.Show("No soft-copy attachment is linked to this document.", "No Attachment", MessageBoxButtons.OK, MessageBoxIcon.Information)
                Return
            End If
            Dim errUrl As String = ""
            If Not EmbeddedDB.ValidateGDriveURL(url, errUrl) Then
                MessageBox.Show(errUrl, "Security Validation Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            Try
                Process.Start(New ProcessStartInfo With {.FileName = url, .UseShellExecute = True})
                If MainFrm.CurrentUser IsNot Nothing Then
                    EmbeddedDB.LogAudit(MainFrm.CurrentUser("FullName").ToString(), "Launched Document Soft Copy: " & url, userId:=MainFrm.CurrentStaffUserId(), actionType:="SOFT_COPY_LAUNCHED")
                End If
            Catch ex As Exception
                MessageBox.Show("Error opening document: " & ex.Message, "Launch Failed", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End Sub
    End Class
End Namespace
