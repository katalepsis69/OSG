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
                btnStartProcessing.Visible = False
                btnRelease.Visible = False
                If btnArchive IsNot Nothing Then btnArchive.Visible = False
                If btnReopen IsNot Nothing Then btnReopen.Visible = False
                btnVoid.Visible = False
                btnRoute.Enabled = False
                If btnVerify IsNot Nothing Then
                    btnVerify.Visible = False
                    btnVerify.Enabled = False
                End If
                If btnEditDetails IsNot Nothing Then
                    btnEditDetails.Visible = False
                    btnEditDetails.Enabled = False
                End If
                btnMove.Enabled = False
                If btnAttachLink IsNot Nothing Then btnAttachLink.Enabled = False
                If btnIssueDirective IsNot Nothing Then
                    btnIssueDirective.Visible = False
                    btnIssueDirective.Enabled = False
                End If
                UpdateDirectiveActionsStripVisibility()
                btnLaunchPdf.Enabled = False
                Me.AcceptButton = Nothing
                Return
            End If

            Dim actorId = MainFrm.CurrentStaffUserId()
            Dim role = user("Role").ToString()
            Dim office = If(user.Table.Columns.Contains("Office") AndAlso Not IsDBNull(user("Office")), user("Office").ToString(), "")
            Dim isManager = SessionManager.ActorHasManagerRole(actorId)
            Dim isSecGen = SessionManager.ActorIsSecretaryGeneral(actorId)
            Dim status = DocRow("CurrentStatus").ToString().Trim().ToUpperInvariant()
            Dim doc = GetCurrentDocumentObject()
            Dim routeStage = RoutingStepService.GetRouteStage(doc, status)
            Dim ownsDocument = RoutingStepService.SameOffice(office, doc.AssignedSection)
            Dim canWork = ownsDocument OrElse (isManager AndAlso Not isSecGen)
            Dim canRoute = SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DOC_ROUTE)
            Dim canDecide = isManager AndAlso SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DOC_DIRECTIVE)
            Dim labels = ProcessingLabels(doc)

            Dim canForward = Not isSecGen AndAlso ownsDocument AndAlso canRoute AndAlso (routeStage = "INTAKE" OrElse routeStage = "DESK") AndAlso status <> "FOR_REVISION"
            btnRoute.Visible = canForward
            btnRoute.Enabled = canForward
            Dim canVerify = Not isSecGen AndAlso canWork AndAlso Not DocumentStatus.IsTerminalStatus(status) AndAlso
                            (routeStage = "INTAKE" OrElse routeStage = "DESK" OrElse status = "FOR_REVISION")
            If btnVerify IsNot Nothing Then
                btnVerify.Visible = canVerify
                btnVerify.Enabled = canVerify
                Dim alreadyVerified = DocRow.Table.Columns.Contains("VerifiedAtUTC") AndAlso Not IsDBNull(DocRow("VerifiedAtUTC")) AndAlso Not String.IsNullOrWhiteSpace(DocRow("VerifiedAtUTC").ToString())
                btnVerify.Text = If(alreadyVerified, "Re-&Verify", "Valida&te && Verify")
            End If
            Dim nextOffice = RoutingStepService.GetExpectedRouteOffice(doc, status)
            btnRoute.Text = If(String.IsNullOrWhiteSpace(nextOffice), "&Route", "&Send to " & nextOffice)

            Dim canStart = Not isSecGen AndAlso ownsDocument AndAlso canRoute AndAlso
                           (status = "APPROVED" OrElse status = "ROUTED" OrElse RoutingStepService.NeedsProcessingTransfer(doc, status))
            btnStartProcessing.Visible = canStart
            btnStartProcessing.Enabled = canStart
            btnStartProcessing.Text = If(RoutingStepService.SameOffice(doc.AssignedSection, RoutingStepService.GetProcessingOffice(doc)),
                                        labels.Start, "&Send to " & RoutingStepService.GetProcessingOffice(doc))
            Dim canComplete = Not isSecGen AndAlso canWork AndAlso RoutingStepService.SameOffice(doc.AssignedSection, RoutingStepService.GetProcessingOffice(doc)) AndAlso
                              status = "IN_PROGRESS" AndAlso SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DOC_EDIT)
            btnRelease.Visible = canComplete
            btnRelease.Enabled = canComplete
            btnRelease.Text = labels.Complete
            Dim legacyReleased = status = "RELEASED" AndAlso String.Equals(doc.AssignedSection, "Archived / Released", StringComparison.OrdinalIgnoreCase)
            Dim canFile = Not isSecGen AndAlso status = "RELEASED" AndAlso SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DOC_ARCHIVE) AndAlso
                          ((isManager AndAlso Not isSecGen) OrElse (RoutingStepService.SameOffice(office, RoutingStepService.GetFilingOffice(doc)) AndAlso (ownsDocument OrElse legacyReleased)))
            btnArchive.Visible = canFile
            btnArchive.Enabled = canFile
            btnArchive.Text = "Ma&rk Filed"

            Dim canSoftCopyUser = HasSoftCopyPermission()
            Dim isCreator = (doc.RegisteredByUserID > 0 AndAlso doc.RegisteredByUserID = actorId) OrElse
                            (Not String.IsNullOrWhiteSpace(doc.CreatedByOffice) AndAlso RoutingStepService.SameOffice(office, doc.CreatedByOffice))
            If btnEditDetails IsNot Nothing Then
                btnEditDetails.Visible = Not isSecGen
                btnEditDetails.Enabled = Not isSecGen AndAlso Not DocumentStatus.IsTerminalStatus(status) AndAlso
                                         SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DOC_EDIT) AndAlso
                                         (canWork OrElse isCreator)
            End If
            btnMove.Visible = Not isSecGen
            btnMove.Enabled = Not isSecGen AndAlso canWork AndAlso SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.STORAGE_MANAGE) AndAlso
                              user.Table.Columns.Contains("CanMove") AndAlso Not IsDBNull(user("CanMove")) AndAlso Convert.ToBoolean(user("CanMove"))
            If btnAttachLink IsNot Nothing Then
                btnAttachLink.Visible = Not isSecGen
                btnAttachLink.Enabled = Not isSecGen AndAlso canWork AndAlso canSoftCopyUser AndAlso status = "RELEASED"
            End If
            btnLaunchPdf.Enabled = canSoftCopyUser
            Dim executiveDecision = canDecide AndAlso routeStage = "EXEC" AndAlso status = "FOR_REVIEW"
            btnRequestRevision.Visible = executiveDecision
            btnRequestRevision.Enabled = executiveDecision
            btnApprove.Visible = executiveDecision
            btnApprove.Enabled = executiveDecision
            btnReject.Visible = executiveDecision
            btnReject.Enabled = executiveDecision
            btnVoid.Visible = canDecide AndAlso DesktopDataCoordinator.IsVoidAuthorized(role) AndAlso Not DocumentStatus.IsTerminalStatus(status)
            Dim canResubmit = Not isSecGen AndAlso status = "FOR_REVISION" AndAlso canWork AndAlso canRoute
            btnResubmit.Visible = canResubmit
            btnResubmit.Enabled = canResubmit
            btnReopen.Visible = canDecide AndAlso (status = "APPROVED" OrElse status = "RELEASED" OrElse status = "FILED" OrElse status = "ARCHIVED")
            btnReopen.Enabled = canDecide AndAlso (status = "APPROVED" OrElse status = "RELEASED" OrElse status = "FILED" OrElse status = "ARCHIVED")
            Dim canIssueDir = SessionManager.SignedInActorHasPermission(actorId, RbacPolicy.DIRECTIVE_ISSUE) AndAlso
                              Not DocumentStatus.IsTerminalStatus(status)
            If btnIssueDirective IsNot Nothing Then
                btnIssueDirective.Visible = canIssueDir
                btnIssueDirective.Enabled = canIssueDir
            End If
            UpdateDirectiveActionsStripVisibility()
            Me.AcceptButton = If(canStart, btnStartProcessing, If(canComplete, btnRelease, If(canFile, btnArchive, If(canResubmit, btnResubmit, Nothing))))
        End Sub

        Private Shared Function ProcessingLabels(doc As Document) As (Start As String, Complete As String, File As String)
            Select Case RoutingStepService.GetStepsForDocument(doc)(3).StageCode
                Case "CASHIER"
                    Return ("&Start Disbursement", "Con&firm Disbursement", "Ma&rk Filed")
                Case "REFERRAL"
                    Return ("&Start Referral", "Con&firm Referral", "Ma&rk Filed")
                Case Else
                    Return ("&Start Dispatch", "Con&firm Dispatch", "Ma&rk Filed")
            End Select
        End Function

        Private Shared Function WorkflowActionHint(doc As Document, status As String) As String
            Dim labels = ProcessingLabels(doc)
            Select Case status
                Case "APPROVED", "ROUTED"
                    Return "Next action: " & labels.Start.Replace("&", "") & " (" & RoutingStepService.GetProcessingOffice(doc) & ")"
                Case "IN_PROGRESS"
                    If RoutingStepService.NeedsProcessingTransfer(doc, status) Then Return "Next action: Send to " & RoutingStepService.GetProcessingOffice(doc)
                    Return "Next action: " & labels.Complete.Replace("&", "") & " (" & RoutingStepService.GetProcessingOffice(doc) & ")"
                Case "RELEASED"
                    Return "Next action: " & labels.File.Replace("&", "") & " (" & RoutingStepService.GetFilingOffice(doc) & ")"
                Case "FOR_REVISION"
                    Return "Next action: Complete the punchlist and resubmit for SG review"
                Case "REJECTED", "CANCELLED"
                    Return "No further workflow action. The decision remains in the audit trail."
                Case "FILED", "COMPLETED", "ARCHIVED"
                    Return "Workflow complete. The document and its history remain available."
                Case Else
                    If RoutingStepService.GetRouteStage(doc, status) = "EXEC" Then Return "Next action: SG approval, rejection, or revision"
                    Return "Next action: Send to " & RoutingStepService.GetExpectedRouteOffice(doc, status)
            End Select
        End Function

        Private Sub OnStartProcessing(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing OrElse Not EnsureDocRowLive() Then Return
            If Not btnStartProcessing.Enabled Then Return
            If GuardTransitionState("starting processing") Then Return
            Dim staff = CurrentStaffIdentity()
            Try
                Dim coordinator = If(Program.Coordinator, New DesktopDataCoordinator(False))
                coordinator.StartProcessingDocument(DocID, staff.Name, btnStartProcessing.Text.Replace("&", ""), staff.UserId, ExpectedFromStatusId())
            Catch ex As Exception
                MessageBox.Show(ex.Message, "Processing Not Started", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                RefreshGrids()
                Return
            End Try
            MainFrm.ReportStatus("Processing started at " & RoutingStepService.GetProcessingOffice(GetCurrentDocumentObject()) & ".")
            RefreshGrids()
            MainFrm.RefreshActiveTabGrid()
            FlushPortalStatusOutbox()
        End Sub

        Private Sub FlushPortalStatusOutbox()
            If Program.Coordinator IsNot Nothing Then
                Dim unusedFlush = Program.Coordinator.PushPortalStatusOutboxAsync()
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
            If MainFrm.CurrentUser Is Nothing Then Return False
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
            If MainFrm.CurrentUser Is Nothing OrElse dgvDirectives.CurrentRow Is Nothing OrElse dgvDirectives.CurrentRow.Cells("AssignedTo") Is Nothing Then
                UpdateDirectiveActionsStripVisibility()
                Return
            End If
            Dim assignedTo = dgvDirectives.CurrentRow.Cells("AssignedTo").Value.ToString().Trim()
            btnAckDirective.Visible = assignedTo.Length > 0 AndAlso assignedTo.Equals(MainFrm.CurrentUser("FullName").ToString().Trim(), StringComparison.OrdinalIgnoreCase)
            UpdateDirectiveActionsStripVisibility()
        End Sub

        Private Sub UpdateDirectiveActionsStripVisibility()
            If flwDirActions Is Nothing Then Return
            Dim hasIssue = btnIssueDirective IsNot Nothing AndAlso btnIssueDirective.Visible
            Dim hasAck = btnAckDirective IsNot Nothing AndAlso btnAckDirective.Visible
            flwDirActions.Visible = hasIssue OrElse hasAck
        End Sub

        Private Sub OnIssueDirective(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            Dim staff = CurrentStaffIdentity()
            If Not SessionManager.SignedInActorHasPermission(staff.UserId, RbacPolicy.DIRECTIVE_ISSUE) Then
                MessageBox.Show("Only authorized executive or administrative officers may issue directives.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim staffNames As New List(Of String)()
            SyncLock EmbeddedDB.SyncRoot
                For Each row As System.Data.DataRow In EmbeddedDB.DataSet.Tables("Users").Rows
                    Dim active = Not row.Table.Columns.Contains("IsActive") OrElse IsDBNull(row("IsActive")) OrElse Convert.ToBoolean(row("IsActive"))
                    If active Then staffNames.Add(row("FullName").ToString())
                Next
            End SyncLock

            Using dlg As New FormIssueDirective(DocID, DocRow("DocCode").ToString(), DocRow("Title").ToString(), staffNames)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                If Not EnsureDocRowLive() Then Return
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.ApplyDirective(DocID, dlg.SelectedDirective, dlg.SelectedStaff, dlg.Remarks, staff.Name, staff.UserId)
                    Else
                        EmbeddedDB.AddDirective(DocID, dlg.SelectedDirective, dlg.SelectedStaff, dlg.Remarks, staff.Name,
                                                issuedByUserId:=staff.UserId,
                                                directiveCode:=DesktopDataCoordinator.DirectiveCodeFor(dlg.SelectedDirective))
                        EmbeddedDB.LogAudit(staff.Name, String.Format("Applied SG Directive [{0}] to Doc ID #{1}", dlg.SelectedDirective, DocID),
                                            userId:=staff.UserId, actionType:="DIRECTIVE_ADDED")
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Directive Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try

                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
                MainFrm.ReportStatus(String.Format("Action Directive Logged: [{0}] applied to [{1}].", dlg.SelectedDirective, DocRow("DocCode")))
            End Using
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
                    If Not EnsureDocRowLive() OrElse Not btnRequestRevision.Enabled Then Return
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
                    FlushPortalStatusOutbox()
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
                    If Not EnsureDocRowLive() OrElse Not btnResubmit.Enabled Then Return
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
                        FlushPortalStatusOutbox()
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

            Dim isDocRestricted = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            Dim extCn = If(DocRow.Table.Columns.Contains("ExternalControlNumber") AndAlso Not IsDBNull(DocRow("ExternalControlNumber")), DocRow("ExternalControlNumber").ToString().Trim(), "")
            Dim confirmText = If(isDocRestricted AndAlso extCn.Length > 0,
                                 "Warning: document " & DocRow("DocCode").ToString() & " is marked Restricted / Prohibited. Approving it will NOT release a copy to the external requester (use Reject with Prohibited flag to notify the requester instead). Approve for internal handling anyway?",
                                 "Approve document " & DocRow("DocCode").ToString() & " for official transmittal?")
            Dim defaultBtn = If(isDocRestricted AndAlso extCn.Length > 0, MessageBoxDefaultButton.Button2, MessageBoxDefaultButton.Button1)
            Dim confirm = MessageBox.Show(confirmText, "Confirm Approval", MessageBoxButtons.YesNo, If(isDocRestricted AndAlso extCn.Length > 0, MessageBoxIcon.Warning, MessageBoxIcon.Question), defaultBtn)
            If confirm = DialogResult.Yes Then
                If Not EnsureDocRowLive() OrElse Not btnApprove.Enabled Then Return
                Dim staff = CurrentStaffIdentity()
                ' Attribute the action to the actual role: OSG Chief and System Administrator
                ' approvals must not be recorded as Secretary-General approvals.
                Dim approverRole As String = "OPSEC Staff"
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
                MainFrm.ReportStatus("Document approved and sent to " & RoutingStepService.GetProcessingOffice(GetCurrentDocumentObject()) & " for processing.")
                FlushPortalStatusOutbox()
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

            Dim currentRestricted As Boolean = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            Using dlg As New FormInputPrompt("Reject Document",
                                             "Enter the reason this document is being rejected:",
                                             "",
                                             isMultiline:=True,
                                             checkBoxText:="&Prohibited / Restricted document (block public release and notify requester)",
                                             checkBoxDefault:=currentRestricted)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                If Not EnsureDocRowLive() OrElse Not btnReject.Enabled Then Return
                Dim reason = dlg.PromptValue.Trim()
                If String.IsNullOrWhiteSpace(reason) Then
                    MessageBox.Show("Please specify a reason before rejecting the document.", "Reason Required", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End If

                Dim markProhibited = dlg.CheckBoxChecked
                If GuardTransitionState("rejecting") Then Return
                Dim staff = CurrentStaffIdentity()
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.RejectDocument(DocID, staff.Name, reason, staff.UserId, ExpectedFromStatusId(), markProhibited)
                    ElseIf markProhibited Then
                        EmbeddedDB.RejectProhibitedDocument(DocID, staff.Name, reason, staff.UserId)
                    Else
                        EmbeddedDB.RejectDocument(DocID, staff.Name, reason, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Rejection Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus(If(markProhibited,
                                        "Document rejected as Prohibited / Restricted. Requester notice queued.",
                                        "Document rejected. The reason is recorded in the audit trail."))
                FlushPortalStatusOutbox()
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

            Dim action = ProcessingLabels(GetCurrentDocumentObject()).Complete.Replace("&", "")
            Dim confirm = MessageBox.Show(action & " for document " & DocRow("DocCode").ToString() & "? Confirm only after the required work is complete.", action, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2)
            If confirm = DialogResult.Yes Then
                If Not EnsureDocRowLive() OrElse Not btnRelease.Enabled Then Return
                Dim staff = CurrentStaffIdentity()
                If GuardTransitionState("releasing") Then Return
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.ReleaseDocument(DocID, staff.Name, action & " completed.", staff.UserId, ExpectedFromStatusId())
                    Else
                        EmbeddedDB.ReleaseDocument(DocID, staff.Name, action & " completed.", staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Release Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    RefreshGrids()
                    Return
                End Try
                MainFrm.ReportStatus(action & " recorded. Final filing is assigned to " & RoutingStepService.GetFilingOffice(GetCurrentDocumentObject()) & ".")
                FlushPortalStatusOutbox()
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()

                ' Automatically open soft-copy attachment right after release so staff can link/upload the final scan in one step.
                If HasSoftCopyPermission() AndAlso Not Me.IsDisposed AndAlso EnsureDocRowLive() Then
                    Dim existingUrl = If(IsDBNull(DocRow("GDriveURL")), "", DocRow("GDriveURL").ToString().Trim())
                    Dim extCn = If(DocRow.Table.Columns.Contains("ExternalControlNumber") AndAlso Not IsDBNull(DocRow("ExternalControlNumber")), DocRow("ExternalControlNumber").ToString().Trim(), "")
                    Dim isRestricted = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
                    If ShouldAutoPromptSoftCopyOnRelease(extCn, existingUrl, isRestricted) Then
                        Await PromptAndSaveSoftCopyAsync()
                    End If
                End If
            End If
        End Sub

        Friend Shared Function ShouldAutoPromptSoftCopyOnRelease(externalControlNumber As String, existingUrl As String, Optional isRestricted As Boolean = False) As Boolean
            If isRestricted Then Return False
            Return (Not String.IsNullOrWhiteSpace(externalControlNumber)) OrElse String.IsNullOrWhiteSpace(existingUrl)
        End Function

        Private Sub OnEditDetails(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() OrElse btnEditDetails Is Nothing OrElse Not btnEditDetails.Enabled Then Return

            Dim doc = GetCurrentDocumentObject()
            Using dlg As New FormEditDocument(doc)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return
                Dim staff = CurrentStaffIdentity()
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.UpdateDocumentDetails(DocID, dlg.EditedTitle, dlg.EditedOriginOffice, dlg.EditedDestinationOffice,
                                                                  dlg.EditedFlowDirection, dlg.EditedSubcategory, dlg.EditedGDriveUrl, dlg.EditedRemarks,
                                                                  staff.Name, staff.UserId)
                    Else
                        EmbeddedDB.UpdateDocumentDetails(DocID, dlg.EditedTitle, dlg.EditedOriginOffice, dlg.EditedDestinationOffice,
                                                         dlg.EditedFlowDirection, dlg.EditedSubcategory, dlg.EditedGDriveUrl, dlg.EditedRemarks,
                                                         staff.Name, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show("Failed to save document details: " & ex.Message, "Update Failed", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return
                End Try

                previewNavigatedUrl = Nothing
                MainFrm.ReportStatus("Document details updated.")
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
            End Using
        End Sub

        Private Sub OnArchive(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim filingAction = ProcessingLabels(GetCurrentDocumentObject()).File.Replace("&", "")
            Dim confirm = MessageBox.Show(filingAction & " for document " & DocRow("DocCode").ToString() & "? Confirm that all final supporting records have been filed.", "Confirm Filing", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2)
            If confirm <> DialogResult.Yes Then Return
            If Not EnsureDocRowLive() OrElse Not btnArchive.Enabled Then Return

            Dim staff = CurrentStaffIdentity()
            If GuardTransitionState("archiving") Then Return
            Try
                If Program.Coordinator IsNot Nothing Then
                    Program.Coordinator.ArchiveDocument(DocID, staff.Name, filingAction & " completed.", staff.UserId)
                Else
                    EmbeddedDB.ArchiveDocument(DocID, staff.Name, filingAction & " completed.", staff.UserId)
                End If
            Catch ex As Exception
                MessageBox.Show(ex.Message, "Archival Not Logged", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                RefreshGrids()
                Return
            End Try
            MainFrm.ReportStatus("Final filing recorded. The document workflow is 100% complete.")
            FlushPortalStatusOutbox()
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
                If Not EnsureDocRowLive() OrElse Not btnReopen.Enabled Then Return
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
                FlushPortalStatusOutbox()
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
            End Using
        End Sub

        Private Sub OnVerifyDocument(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return
            RunVerifyDocumentDialog()
        End Sub

        Private Function RunVerifyDocumentDialog() As Boolean
            Dim currentRestricted = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
            Dim currentReason = If(DocRow.Table.Columns.Contains("RestrictionReason") AndAlso Not IsDBNull(DocRow("RestrictionReason")), DocRow("RestrictionReason").ToString(), "")
            Using dlg As New FormVerifyDocument(DocRow("DocCode").ToString(), DocRow("Title").ToString(), currentRestricted, currentReason)
                If dlg.ShowDialog(Me) <> DialogResult.OK Then Return False
                If Not EnsureDocRowLive() Then Return False
                Dim staff = CurrentStaffIdentity()
                Try
                    If Program.Coordinator IsNot Nothing Then
                        Program.Coordinator.VerifyDocument(DocID, staff.Name, dlg.VerificationNotes, dlg.MarkRestricted, dlg.RestrictionReason, staff.UserId)
                    Else
                        EmbeddedDB.VerifyDocument(DocID, staff.Name, dlg.VerificationNotes, dlg.MarkRestricted, dlg.RestrictionReason, staff.UserId)
                    End If
                Catch ex As Exception
                    MessageBox.Show(ex.Message, "Verification Not Saved", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    Return False
                End Try
                MainFrm.ReportStatus(If(dlg.MarkRestricted,
                                        "Document validated and marked Restricted / Prohibited.",
                                        "Document validated and verified for executive approval."))
                RefreshGrids()
                MainFrm.RefreshActiveTabGrid()
                Return True
            End Using
        End Function

        Private Sub OnRouteDocument(sender As Object, e As EventArgs)
            If MainFrm.CurrentUser Is Nothing Then
                MessageBox.Show("Authentication Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            If Not SessionManager.SignedInActorHasPermission(MainFrm.CurrentStaffUserId(), RbacPolicy.DOC_ROUTE) Then
                MessageBox.Show("Access Denied: Current user does not have permission to route documents.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If
            If Not EnsureDocRowLive() Then Return

            Dim staffUserId As Integer = MainFrm.CurrentStaffUserId()
            If Not btnRoute.Enabled Then Return

            ' The From office is where the document sits NOW (its assigned section), not
            ' where it is ultimately destined: prefilling from DestinationOffice recorded
            ' wrong custody legs in the transit log.
            Dim holdingOffice = DocRow("AssignedSection").ToString()
            If String.IsNullOrWhiteSpace(holdingOffice) Then holdingOffice = DocRow("DestinationOffice").ToString()
            Dim nextExpectedOffice = RoutingStepService.GetExpectedRouteOffice(GetCurrentDocumentObject(), DocRow("CurrentStatus").ToString())
            Dim isVerified = DocRow.Table.Columns.Contains("VerifiedAtUTC") AndAlso Not IsDBNull(DocRow("VerifiedAtUTC")) AndAlso Not String.IsNullOrWhiteSpace(DocRow("VerifiedAtUTC").ToString())
            If Not isVerified AndAlso RoutingStepService.SameOffice(nextExpectedOffice, SectionNames.SGOffice) Then
                If Not RunVerifyDocumentDialog() Then Return
                If Not EnsureDocRowLive() Then Return
            End If
            Using dlg As New FormRouteDocument(DocID, holdingOffice, MainFrm.CurrentUser("FullName").ToString(), staffUserId, MainFrm.OfficeHistoryForRouting(), MainFrm.LastRoutedOfficeFor(DocID))
                If dlg.ShowDialog(Me) = DialogResult.OK Then
                    ' SQL Server writes the ordered portal event in the same transaction.
                    LoadDocData()
                    FlushPortalStatusOutbox()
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
            Dim canSoftCopyUser As Boolean = HasSoftCopyPermission()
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
                Return Convert.ToBoolean(MainFrm.CurrentUser("CanSoftCopy")) AndAlso
                       SessionManager.SignedInActorHasPermission(MainFrm.CurrentStaffUserId(), RbacPolicy.PDF_OPEN)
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
                Dim docIsRestricted As Boolean = DocRow.Table.Columns.Contains("IsRestricted") AndAlso Not IsDBNull(DocRow("IsRestricted")) AndAlso Convert.ToBoolean(DocRow("IsRestricted"))
                If shouldUploadPortal AndAlso docIsRestricted Then
                    MessageBox.Show("This document is marked Restricted / Prohibited and cannot be uploaded for external portal release.", "Portal Upload Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                    MainFrm.ReportStatus("Soft-copy saved internally; external portal upload blocked because document is Restricted / Prohibited.")
                ElseIf shouldUploadPortal AndAlso Not String.IsNullOrWhiteSpace(extCn) AndAlso File.Exists(candidate) AndAlso AppStartup.PortalBridgeClient IsNot Nothing Then
                    If btnAttachLink IsNot Nothing Then btnAttachLink.Enabled = False
                    Try
                        Dim uploadedUrl = If(Program.Coordinator IsNot Nothing,
                                             Await Program.Coordinator.UploadReleasePdfWithSyncAsync(extCn, candidate),
                                             Await AppStartup.PortalBridgeClient.UploadReleasePdfAsync(extCn, candidate))
                        If Not String.IsNullOrWhiteSpace(uploadedUrl) Then
                            MainFrm.ReportStatus("PDF uploaded to the portal; delivery to the verified requester is queued.")
                        Else
                            MainFrm.ReportStatus("Soft-copy link saved locally; portal PDF upload failed.")
                        End If
                    Catch ex As InvalidOperationException
                        MessageBox.Show(ex.Message, "Portal Upload Blocked", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        MainFrm.ReportStatus("Soft-copy saved locally; " & ex.Message)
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
            If Not HasSoftCopyPermission() Then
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
