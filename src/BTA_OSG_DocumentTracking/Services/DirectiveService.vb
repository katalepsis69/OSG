Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Imports System.Threading.Tasks

Namespace BTA_OSG
    Public Class DirectiveService
        Private ReadOnly _directiveRepo As DirectiveRepository
        Private ReadOnly _docRepo As DocumentRepository
        Private ReadOnly _refRepo As ReferenceDataRepository
        Private ReadOnly _auditService As AuditService
        Private ReadOnly _portalBridge As IPortalBridge
        Private ReadOnly _routingRepo As RoutingRepository

        Public Sub New(directiveRepo As DirectiveRepository, docRepo As DocumentRepository, refRepo As ReferenceDataRepository, auditService As AuditService, Optional portalBridge As IPortalBridge = Nothing, Optional routingRepo As RoutingRepository = Nothing)
            _directiveRepo = directiveRepo
            _docRepo = docRepo
            _refRepo = refRepo
            _auditService = auditService
            _portalBridge = If(portalBridge, New PortalBridge(auditService:=auditService))
            _routingRepo = routingRepo
        End Sub

        Public Function IssueDirective(docId As Integer, directiveTypeId As Integer, directiveText As String, remarks As String, issuedByUserId As Integer, Optional assignedTo As String = "") As ActionDirective
            RequirePermission(issuedByUserId)
            Dim directive As New ActionDirective With {
                .DocumentID = docId,
                .DirectiveTypeID = directiveTypeId,
                .DirectiveText = directiveText,
                .IssuedByUserID = issuedByUserId,
                .IssuedAtUTC = DateTime.UtcNow,
                .IsActive = True,
                .Remarks = remarks,
                .AssignedTo = assignedTo
            }

            Dim targetStatusId As Integer = 0
            For Each dt In _refRepo.GetDirectiveTypes()
                If dt.DirectiveTypeID = directiveTypeId AndAlso dt.ResultStatusID.HasValue Then
                    targetStatusId = dt.ResultStatusID.Value
                    Exit For
                End If
            Next

            ' The status side effect must not reopen a finished document (for example the
            ' "Approved & Archived" directive on a RELEASED row), and the refusal has to
            ' reach the operator rather than fall back to the offline cache.
            Dim doc = _docRepo.GetById(docId)
            If targetStatusId > 0 AndAlso doc IsNot Nothing Then
                Dim currentCode = DesktopDataCoordinator.StatusCodeFor(doc.StatusID)
                Dim targetCode = DesktopDataCoordinator.StatusCodeFor(targetStatusId)
                RequireTransition(currentCode, targetCode, "receive this directive")
            ElseIf targetStatusId > 0 Then
                Throw New GuardRefusedException("The document no longer exists.")
            End If

            ' The assignee combo carries the staff name; resolve it once, before the
            ' transaction, so the assignment row joins the same fact as the directive.
            Dim assigneeId As Integer? = DesktopDataCoordinator.ResolveUserId(assignedTo)

            ' Directive insert, status side effect, custody log, assignment, and audit row
            ' are one fact: a mid-way failure must not leave a status change the directive
            ' record does not support.
            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using tx = conn.BeginTransaction()
                    Try
                        WriteDirectiveTransaction(directive, targetStatusId, doc, assigneeId, assignedTo, tx)
                        tx.Commit()
                    Catch
                        tx.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            If targetStatusId > 0 Then
                Dim statuses = _refRepo.GetDocumentStatuses()
                For Each s As DocumentStatus In statuses
                    If s.StatusID = targetStatusId Then Exit For
                Next
            End If
            Return directive
        End Function

        ''' <summary>
        ''' Before/after bag for the audit row: the status (and desk) the document is
        ''' leaving. AGENTS.md Rule 4 wants JSON snapshots, not just the fact.
        ''' </summary>
        Private Shared Function StatusJson(doc As Document) As String
            Dim code As String = If(doc IsNot Nothing, DesktopDataCoordinator.StatusCodeFor(doc.StatusID), "")
            Dim section As String = If(doc IsNot Nothing, doc.AssignedSection, "")
            Return "{""Status"":""" & AuditService.JsonText(code) & """,""Section"":""" & AuditService.JsonText(section) & """}"
        End Function

        ''' <summary>The directive transaction body, inside the caller's transaction: the
        ''' directive row, the status side effect with its custody log, the optional
        ''' assignment, and the audit row. Reads the issuer and text off the directive
        ''' itself so the caller passes one bag plus the resolved context.</summary>
        Private Sub WriteDirectiveTransaction(directive As ActionDirective, targetStatusId As Integer, doc As Document, assigneeId As Integer?, assignedTo As String, tx As Microsoft.Data.SqlClient.SqlTransaction)
            Dim docId = directive.DocumentID
            directive.DirectiveID = _directiveRepo.Insert(directive, tx)
            If targetStatusId > 0 Then
                Dim applied = _docRepo.UpdateWorkflowStateFromStatus(docId, doc.StatusID, targetStatusId, Nothing, Nothing, Nothing, directive.IssuedByUserID, transaction:=tx)
                If applied = 0 Then Throw New GuardRefusedException("The document's state changed on the server. Refresh the document and try again.")
                If _routingRepo IsNot Nothing Then
                    _routingRepo.Insert(New RoutingLog With {
                        .DocumentID = docId,
                        .FromStatusID = If(doc IsNot Nothing, doc.StatusID, CType(Nothing, Integer?)),
                        .ToStatusID = targetStatusId,
                        .FromOffice = If(doc IsNot Nothing, doc.AssignedSection, ""),
                        .ToOffice = If(doc IsNot Nothing, doc.AssignedSection, ""),
                        .RoutingRemarks = "SG Directive: " & directive.DirectiveText,
                        .RoutedByUserID = directive.IssuedByUserID,
                        .RoutedAtUTC = DateTime.UtcNow
                    }, tx)
                End If
            End If
            If assigneeId.HasValue Then
                _docRepo.AddAssignment(New DocumentAssignment With {
                    .DocumentID = docId,
                    .AssignedUserID = assigneeId.Value,
                    .AssignedByUserID = directive.IssuedByUserID,
                    .AssignedAtUTC = DateTime.UtcNow,
                    .Remarks = "Assigned via SG directive"
                }, tx)
            End If
            If _auditService IsNot Nothing Then
                _auditService.LogEvent("DIRECTIVE_ADDED", "Directive", docId.ToString(),
                                       If(doc IsNot Nothing, doc.DocCode, Nothing),
                                       StatusJson(doc),
                                       "{""Directive"":""" & AuditService.JsonText(directive.DirectiveText) & """,""AssignedTo"":""" & AuditService.JsonText(assignedTo) & """}",
                                       True, Nothing, tx)
            End If
        End Sub

        Public Function RequestRevision(docId As Integer, punchlistNotes As String, issuedByUserId As Integer, returnToSection As String, Optional expectedFromStatusId As Integer = 0) As ActionDirective
            RequirePermission(issuedByUserId)
            Dim directiveTypeId As Integer = 1
            Dim directiveTypes = _refRepo.GetDirectiveTypes()
            For Each dt In directiveTypes
                If dt.DirectiveCode.IndexOf("REVIS", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    directiveTypeId = dt.DirectiveTypeID
                    Exit For
                End If
            Next

            Dim doc = _docRepo.GetById(docId)
            If doc Is Nothing Then Throw New GuardRefusedException("The document no longer exists.")
            RoutingStepService.RequireOfficeActor(doc, issuedByUserId, SectionNames.SGOffice)
            If expectedFromStatusId > 0 AndAlso expectedFromStatusId <> doc.StatusID Then
                Throw New GuardRefusedException("The document's state changed on the server. Refresh the document and try again.")
            End If
            RequireTransition(DesktopDataCoordinator.StatusCodeFor(doc.StatusID), "FOR_REVISION", "be returned for revision")
            Dim targetSec As String = If(Not String.IsNullOrWhiteSpace(returnToSection), returnToSection, If(doc IsNot Nothing, doc.AssignedSection, SectionNames.Records))
            Dim directive As New ActionDirective With {
                .DocumentID = docId,
                .DirectiveTypeID = directiveTypeId,
                .DirectiveText = "Revision Requested: " & punchlistNotes,
                .IssuedByUserID = issuedByUserId,
                .IssuedAtUTC = DateTime.UtcNow,
                .IsActive = True,
                .Remarks = punchlistNotes,
                .AssignedTo = targetSec
            }

            Dim forRevisionStatus = _refRepo.GetStatusByCode("FOR_REVISION")
            If forRevisionStatus Is Nothing Then Throw New GuardRefusedException("Required status FOR_REVISION is not configured.")
            Dim statusId As Integer = forRevisionStatus.StatusID

            Dim combinedPunchlist As String = punchlistNotes
            If doc IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(doc.RevisionPunchlist) Then
                combinedPunchlist = doc.RevisionPunchlist & vbCrLf & "[" & DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm") & "] " & punchlistNotes
            End If

            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using tx = conn.BeginTransaction()
                    Try
                        directive.DirectiveID = _directiveRepo.Insert(directive, tx)
                        Dim applied = _docRepo.UpdateWorkflowStateFromStatus(docId, doc.StatusID, statusId, targetSec, combinedPunchlist, "Sec Gen requested revision: " & punchlistNotes, issuedByUserId, transaction:=tx)
                        If applied = 0 Then Throw New GuardRefusedException("The document's state changed on the server. Refresh the document and try again.")
                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent("REVISION_REQUESTED", "Directive", docId.ToString(),
                                                   If(doc IsNot Nothing, doc.DocCode, Nothing),
                                                   StatusJson(doc),
                                                   "{""Status"":""FOR_REVISION"",""Section"":""" & AuditService.JsonText(targetSec) & """}",
                                                   True, Nothing, tx)
                        End If
                        tx.Commit()
                    Catch
                        tx.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            Return directive
        End Function

        Private Shared Sub RequirePermission(userId As Integer)
            If Not SessionManager.SignedInActorHasPermission(userId, RbacPolicy.DIRECTIVE_ISSUE) Then
                Throw New GuardRefusedException("Your signed-in account does not have permission to perform this action.")
            End If
        End Sub

        Private Shared Sub RequireTransition(currentCode As String, targetCode As String, action As String)
            If Not DocumentStatus.CanTransition(currentCode, targetCode) Then
                Throw New GuardRefusedException("A document in " & DocumentStatus.DisplayName(currentCode) & " cannot " & action & ".")
            End If
        End Sub

    End Class
End Namespace
