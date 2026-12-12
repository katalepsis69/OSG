Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Imports System.Threading.Tasks

Namespace BTA_OSG
    ''' <summary>
    ''' Thrown when the server-side from-status guard refuses a transition. The
    ''' coordinator's offline fallback must rethrow this instead of caching the move:
    ''' replaying a transition the server deliberately rejected would file phantom
    ''' custody and audit rows for an action that never happened.
    ''' </summary>
    Public Class GuardRefusedException
        Inherits InvalidOperationException

        Public Sub New(message As String)
            MyBase.New(message)
        End Sub
    End Class

    Public Class RoutingService
        Private ReadOnly _routingRepo As RoutingRepository
        Private ReadOnly _docRepo As DocumentRepository
        Private ReadOnly _refRepo As ReferenceDataRepository
        Private ReadOnly _auditService As AuditService
        Private ReadOnly _portalBridge As IPortalBridge

        Public Sub New(routingRepo As RoutingRepository, docRepo As DocumentRepository, refRepo As ReferenceDataRepository, auditService As AuditService, Optional portalBridge As IPortalBridge = Nothing)
            _routingRepo = routingRepo
            _docRepo = docRepo
            _refRepo = refRepo
            _auditService = auditService
            _portalBridge = If(portalBridge, New PortalBridge(auditService:=auditService))
        End Sub

        Public Function ResubmitDocument(docId As Integer, resubmittedByUserId As Integer, notes As String, Optional expectedFromStatusId As Integer = 0) As Boolean
            RequirePermission(resubmittedByUserId, RbacPolicy.ROUTING_CREATE)
            Dim doc = _docRepo.GetById(docId)
            RequireTransition(doc, "FOR_REVIEW", expectedFromStatusId, "resubmit")
            RequireResubmissionActor(doc, resubmittedByUserId)
            Dim statusId = RequiredStatusId("FOR_REVIEW")
            Dim fromSec As String = If(doc IsNot Nothing AndAlso Not String.IsNullOrEmpty(doc.AssignedSection), doc.AssignedSection, "Section")

            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using trans = conn.BeginTransaction()
                    Try
                        ApplyGuardedState(trans, docId, doc.StatusID, statusId, SectionNames.SGOffice, Nothing, "Resubmitted by " & fromSec & ": " & notes, resubmittedByUserId)
                        Dim routingLog As New RoutingLog With {
                            .DocumentID = docId,
                            .FromStatusID = If(doc IsNot Nothing, doc.StatusID, statusId),
                            .ToStatusID = statusId,
                            .FromOffice = fromSec,
                            .ToOffice = SectionNames.SGOffice,
                            .RoutingRemarks = "Resubmitted: " & notes,
                            .RoutedByUserID = resubmittedByUserId,
                            .RoutedAtUTC = DateTime.UtcNow
                        }
                        _routingRepo.Insert(routingLog, trans)
                        ' The audit row joins the transaction: an audit failure after a bare
                        ' commit used to reach the coordinator's offline fallback and re-apply
                        ' the transition locally.
                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent("DOCUMENT_RESUBMITTED", "Document", docId.ToString(),
                                                   If(doc IsNot Nothing, doc.DocCode, Nothing),
                                                   StatusJson(doc), """Status"":""FOR_REVIEW""", True, Nothing, trans)
                        End If
                        trans.Commit()
                    Catch
                        trans.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            Return True
        End Function

        Public Function ApproveDocument(docId As Integer, approvedByUserId As Integer, notes As String, Optional expectedFromStatusId As Integer = 0) As Boolean
            RequirePermission(approvedByUserId, RbacPolicy.DIRECTIVE_ISSUE)
            Dim doc = _docRepo.GetById(docId)
            RequireTransition(doc, "APPROVED", expectedFromStatusId, "approve")
            RoutingStepService.RequireOfficeActor(doc, approvedByUserId, SectionNames.SGOffice)
            Dim statusId = RequiredStatusId("APPROVED")
            Dim processingOffice = RoutingStepService.GetProcessingOffice(doc)

            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using trans = conn.BeginTransaction()
                    Try
                        ApplyGuardedState(trans, docId, doc.StatusID, statusId, processingOffice, Nothing, "Approved by Secretary-General: " & notes, approvedByUserId)
                        Dim routingLog As New RoutingLog With {
                            .DocumentID = docId,
                            .FromStatusID = If(doc IsNot Nothing, doc.StatusID, statusId),
                            .ToStatusID = statusId,
                            .FromOffice = doc.AssignedSection,
                            .ToOffice = processingOffice,
                            .RoutingRemarks = "Approved: " & notes,
                            .RoutedByUserID = approvedByUserId,
                            .RoutedAtUTC = DateTime.UtcNow
                        }
                        _routingRepo.Insert(routingLog, trans)
                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent("DOCUMENT_APPROVED", "Document", docId.ToString(),
                                                   If(doc IsNot Nothing, doc.DocCode, Nothing),
                                                   StatusJson(doc), """Status"":""APPROVED""", True, Nothing, trans)
                        End If
                        trans.Commit()
                    Catch
                        trans.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            Return True
        End Function

        Public Function RejectDocument(docId As Integer, rejectedByUserId As Integer, reason As String, Optional expectedFromStatusId As Integer = 0, Optional isProhibited As Boolean = False) As Boolean
            If String.IsNullOrWhiteSpace(reason) Then Throw New ArgumentException("A rejection reason is required.", NameOf(reason))
            RequirePermission(rejectedByUserId, RbacPolicy.DIRECTIVE_ISSUE)
            Dim doc = _docRepo.GetById(docId)
            RequireTransition(doc, "REJECTED", expectedFromStatusId, "reject")
            RoutingStepService.RequireOfficeActor(doc, rejectedByUserId, SectionNames.SGOffice)
            Dim statusId = RequiredStatusId("REJECTED")

            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using trans = conn.BeginTransaction()
                    Try
                        If isProhibited Then
                            _docRepo.UpdateRestriction(docId, True, reason.Trim(), rejectedByUserId, trans)
                        End If
                        ApplyGuardedState(trans, docId, doc.StatusID, statusId, SectionNames.Records, Nothing, If(isProhibited, "Rejected (Prohibited): ", "Rejected: ") & reason.Trim(), rejectedByUserId)
                        _routingRepo.Insert(New RoutingLog With {
                            .DocumentID = docId,
                            .FromStatusID = doc.StatusID,
                            .ToStatusID = statusId,
                            .FromOffice = If(String.IsNullOrWhiteSpace(doc.AssignedSection), SectionNames.SGOffice, doc.AssignedSection),
                            .ToOffice = SectionNames.Records,
                            .RoutingRemarks = If(isProhibited, "[PROHIBITED] ", "") & reason.Trim(),
                            .RoutedByUserID = rejectedByUserId,
                            .RoutedAtUTC = DateTime.UtcNow
                        }, trans)
                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent(If(isProhibited, "DOCUMENT_PROHIBITED_REJECTED", "DOCUMENT_REJECTED"), "Document", docId.ToString(), doc.DocCode,
                                                   StatusJson(doc), "{""Status"":""REJECTED"",""IsRestricted"":" & If(isProhibited, "true", "false") & ",""Reason"":""" & AuditService.JsonText(reason.Trim()) & """}",
                                                   True, Nothing, trans)
                        End If
                        trans.Commit()
                    Catch
                        trans.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            Return True
        End Function

        Public Function ReleaseDocument(docId As Integer, releasedByUserId As Integer, notes As String, Optional expectedFromStatusId As Integer = 0) As Boolean
            RequirePermission(releasedByUserId, RbacPolicy.DOC_EDIT)
            Dim doc = _docRepo.GetById(docId)
            RequireTransition(doc, "RELEASED", expectedFromStatusId, "release")
            If doc.CurrentStatusCode <> "IN_PROGRESS" Then Throw New GuardRefusedException("Only a document in processing may be released.")
            RoutingStepService.RequireOfficeActor(doc, releasedByUserId, RoutingStepService.GetProcessingOffice(doc))
            Dim statusId = RequiredStatusId("RELEASED")
            Dim filingOffice = RoutingStepService.GetFilingOffice(doc)

            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using trans = conn.BeginTransaction()
                    Try
                        ApplyGuardedState(trans, docId, doc.StatusID, statusId, filingOffice, Nothing, "Released to destination office: " & notes, releasedByUserId)
                        Dim routingLog As New RoutingLog With {
                            .DocumentID = docId,
                            .FromStatusID = If(doc IsNot Nothing, doc.StatusID, statusId),
                            .ToStatusID = statusId,
                            .FromOffice = doc.AssignedSection,
                            .ToOffice = filingOffice,
                            .RoutingRemarks = "Released: " & notes,
                            .RoutedByUserID = releasedByUserId,
                            .RoutedAtUTC = DateTime.UtcNow
                        }
                        _routingRepo.Insert(routingLog, trans)
                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent("DOCUMENT_RELEASED", "Document", docId.ToString(),
                                                   If(doc IsNot Nothing, doc.DocCode, Nothing),
                                                   StatusJson(doc), """Status"":""RELEASED""", True, Nothing, trans)
                        End If
                        trans.Commit()
                    Catch
                        trans.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            Return True
        End Function

        ''' <summary>
        ''' Before/after bag for a transition audit row: the status (and the desk it sat at)
        ''' the document is leaving. AGENTS.md Rule 4 wants JSON snapshots, not just the fact
        ''' that something happened.
        ''' </summary>
        Private Shared Function StatusJson(doc As Document) As String
            Dim code As String = If(doc IsNot Nothing, DesktopDataCoordinator.StatusCodeFor(doc.StatusID), "")
            Dim section As String = If(doc IsNot Nothing, doc.AssignedSection, "")
            Return "{""Status"":""" & AuditService.JsonText(code) & """,""Section"":""" & AuditService.JsonText(section) & """}"
        End Function

        ''' <summary>
        ''' One guarded workflow update for the connected transitions: when the caller states
        ''' the status its form was showing, the write lands only if the server row still
        ''' carries it, so a document another seat already moved cannot be approved, released,
        ''' or resubmitted a second time. Zero means no guard (callers that have no snapshot).
        ''' </summary>
        Private Sub ApplyGuardedState(trans As Microsoft.Data.SqlClient.SqlTransaction, docId As Integer, expectedFromStatusId As Integer, statusId As Integer, assignedSection As String, punchlist As String, lastAction As String, modifiedBy As Integer)
            Dim applied = _docRepo.UpdateWorkflowStateFromStatus(docId, expectedFromStatusId, statusId, assignedSection, punchlist, lastAction, modifiedBy, transaction:=trans)
            If applied = 0 Then Throw New GuardRefusedException("The document's state changed on the server. Refresh the document and try again.")
        End Sub

        Private Function RequiredStatusId(statusCode As String) As Integer
            Dim status = _refRepo.GetStatusByCode(statusCode)
            If status Is Nothing Then Throw New GuardRefusedException("Required status " & statusCode & " is not configured.")
            Return status.StatusID
        End Function

        Private Sub RequireTransition(doc As Document, targetCode As String, expectedFromStatusId As Integer, action As String)
            If doc Is Nothing Then Throw New GuardRefusedException("The document no longer exists.")
            If expectedFromStatusId > 0 AndAlso expectedFromStatusId <> doc.StatusID Then
                Throw New GuardRefusedException("The document's state changed on the server. Refresh the document and try again.")
            End If
            Dim currentCode = ""
            For Each status In _refRepo.GetDocumentStatuses()
                If status.StatusID = doc.StatusID Then
                    currentCode = status.StatusCode
                    Exit For
                End If
            Next
            doc.CurrentStatusCode = currentCode
            If Not DocumentStatus.CanTransition(currentCode, targetCode) Then
                Throw New GuardRefusedException("A document in " & DocumentStatus.DisplayName(currentCode) & " cannot " & action & ".")
            End If
        End Sub

        Private Shared Sub RequirePermission(userId As Integer, permissionCode As String)
            If Not SessionManager.SignedInActorHasPermission(userId, permissionCode) Then
                Throw New GuardRefusedException("Your signed-in account does not have permission to perform this action.")
            End If
        End Sub

        Friend Shared Sub RequireResubmissionActor(doc As Document, userId As Integer)
            RoutingStepService.RequireOfficeActor(doc, userId, If(doc Is Nothing, "", doc.AssignedSection))
            If doc.CurrentStatusCode <> "FOR_REVISION" OrElse RoutingStepService.SameOffice(doc.AssignedSection, SectionNames.SGOffice) Then
                Throw New GuardRefusedException("Resubmit from the assigned revision desk.")
            End If
        End Sub

    End Class
End Namespace
