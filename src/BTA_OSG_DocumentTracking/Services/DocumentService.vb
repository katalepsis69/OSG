Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Imports System.Threading.Tasks

Namespace BTA_OSG
    Public Class DocumentService
        Private ReadOnly _docRepo As DocumentRepository
        Private ReadOnly _seqRepo As SequenceRepository
        Private ReadOnly _refRepo As ReferenceDataRepository
        Private ReadOnly _auditService As AuditService
        Private ReadOnly _portalBridge As IPortalBridge
        Private ReadOnly _routingRepo As RoutingRepository
        Private ReadOnly _storageRepo As StorageRepository

        Public Sub New(docRepo As DocumentRepository, seqRepo As SequenceRepository, refRepo As ReferenceDataRepository, auditService As AuditService, Optional portalBridge As IPortalBridge = Nothing, Optional routingRepo As RoutingRepository = Nothing, Optional storageRepo As StorageRepository = Nothing)
            _docRepo = docRepo
            _seqRepo = seqRepo
            _refRepo = refRepo
            _auditService = auditService
            _portalBridge = If(portalBridge, New PortalBridge(auditService:=auditService))
            _routingRepo = routingRepo
            _storageRepo = storageRepo
        End Sub

        Public Shared Function GetDefaultSectionForCategory(categoryCode As String) As String
            If String.IsNullOrWhiteSpace(categoryCode) Then Return SectionNames.Records
            Select Case categoryCode.Trim().ToUpperInvariant()
                Case "REG_COMM", "COMM", "COMMUNICATION", "REGULAR COMMUNICATION", "REGULAR COMMUNICATIONS", "TRAVEL", "TRAVEL ORDER", "TO", "REQUEST FOR TRAVEL" : Return SectionNames.Secretariat
                Case "LEG", "LEGISLATIVE", "LEGISLATIVE DOCUMENTS" : Return SectionNames.Legislative
                Case "FIN", "FINANCE" : Return SectionNames.Finance
                Case Else : Return SectionNames.Records
            End Select
        End Function

        Friend Shared Function SubcategoriesForCategory(categoryCode As String) As String()
            Select Case If(categoryCode, "").Trim().ToUpperInvariant()
                Case "LEG", "LEGISLATIVE", "LEGISLATIVE DOCUMENTS"
                    Return {
                        "Bangsamoro Autonomy Act",
                        "Approved Resolution",
                        "Bills",
                        "Proposed Resolution",
                        "Journals"
                    }
                Case "FIN", "FINANCE"
                    Return {
                        "Budget proposal",
                        "Fund allocation",
                        "Financial report",
                        "Billing or payment request",
                        "Liquidation",
                        "Other financial matter"
                    }
                Case Else
                    Return {
                        "Memorandum",
                        "Request for Travel",
                        "Regular Communication (thru email)",
                        "Journals",
                        "Endorsement Letter",
                        "Transmittal",
                        "Request for Signature",
                        "Invitation",
                        "Solicitation"
                    }
            End Select
        End Function

        ''' <summary>
        ''' The seeded TypeName for a portal or desktop category code. Offline portal
        ''' imports write the document type column, and every reader treats that column as
        ''' a display name, so the raw portal code must be translated before it is stored.
        ''' </summary>
        Friend Shared Function CategoryDisplayName(categoryCode As String) As String
            Select Case If(categoryCode, "").Trim().ToUpperInvariant()
                Case "COMM", "REG_COMM", "COMMUNICATION", "REGULAR COMMUNICATION", "REGULAR COMMUNICATIONS", "TO", "TRAVEL", "TRAVEL ORDER" : Return "Regular Communication"
                Case "LEG", "LEGISLATIVE", "LEGISLATIVE DOCUMENTS" : Return "Legislative"
                Case "FIN", "FINANCE" : Return "Finance"
                Case Else : Return If(categoryCode, "").Trim()
            End Select
        End Function

        ''' <summary>
        ''' Stored document-type values that belong to the dashboard's category display
        ''' name. Offline portal imports have historically written the raw portal code
        ''' (COMM/LEG/FIN/TO), while mirrored rows and the filter combo carry the seeded
        ''' TypeName, so both vocabularies must match the same filter.
        ''' </summary>
        Friend Shared Function CategoryFilterValues(categoryName As String) As String()
            Dim name = If(categoryName, "").Trim()
            Select Case name.ToUpperInvariant()
                Case "REGULAR COMMUNICATION" : Return {"Regular Communication", "COMM", "REG_COMM", "COMMUNICATION", "Travel Order", "TO", "TRAVEL"}
                Case "LEGISLATIVE" : Return {"Legislative", "LEG", "Legislative Documents"}
                Case "FINANCE" : Return {"Finance", "FIN"}
                Case Else : Return {name}
            End Select
        End Function

        ''' <summary>
        ''' Creates the document row. When the caller supplies a transaction, the sequence
        ''' reservation, the insert, and the audit entry all join it, so a caller wrapping
        ''' the whole registration workflow can roll back every write together.
        ''' preferredDocCode (the code minted offline) is reused when free and re-minted on
        ''' a unique-key collision with another workstation's sequence. requesterGender
        ''' carries the portal-captured field so a replayed offline import keeps it.
        ''' </summary>
        Public Function RegisterDocumentWithWorkflow(title As String, typeCode As String, flowDirection As String, originOffice As String, destOffice As String, targetDeadline As DateTime?, googleDriveUrl As String, remarks As String, registeredByUserId As Integer, Optional receivedDate As DateTime? = Nothing, Optional transaction As Microsoft.Data.SqlClient.SqlTransaction = Nothing, Optional externalControlNumber As String = "", Optional preferredDocCode As String = "", Optional requesterGender As String = "", Optional requesterName As String = "", Optional requesterEmail As String = "", Optional requesterPhone As String = "", Optional submitterType As String = "", Optional organizationName As String = "", Optional subcategory As String = "", Optional description As String = "") As Document
            If String.IsNullOrWhiteSpace(title) Then Throw New ArgumentException("Title is required.")
            Dim resolvedCode As String = If(String.IsNullOrWhiteSpace(typeCode), "DOC", typeCode.Trim().ToUpperInvariant())
            If resolvedCode = "TRAVEL" OrElse resolvedCode = "TO" Then resolvedCode = "REG_COMM"
            Dim prefix As String = resolvedCode
            If prefix = "REG_COMM" Then prefix = "COMM"

            ' The type resolves by the caller's TypeCode, which is the seeded vocabulary
            ' (REG_COMM/LEG/FIN); only the sequence key uses the shorter mint prefix.
            Dim docType = _refRepo.GetDocumentTypeByCode(resolvedCode)
            Dim typeId As Integer = If(docType IsNot Nothing, docType.DocumentTypeID, 1)

            Dim assignedSec As String = GetDefaultSectionForCategory(typeCode)
            Dim receivedStatus = _refRepo.GetStatusByCode("RECEIVED")
            Dim statusId As Integer = If(receivedStatus IsNot Nothing, receivedStatus.StatusID, 1)

            Dim doc As New Document With {
                .Title = title,
                .DocumentTypeID = typeId,
                .FlowDirection = If(String.IsNullOrWhiteSpace(flowDirection), "INCOMING", flowDirection.Trim().ToUpperInvariant()),
                .OriginOffice = originOffice,
                .DestinationOffice = destOffice,
                .AssignedSection = assignedSec,
                .StatusID = statusId,
                .ReceivedDate = If(receivedDate.HasValue, receivedDate.Value, DateTime.Now),
                .TargetDeadlineUTC = targetDeadline,
                .GoogleDriveUrl = googleDriveUrl,
                .Remarks = remarks,
                .LastActionTaken = "Registered by Records Section and routed to " & assignedSec,
                .RegisteredByUserID = registeredByUserId,
                .RegisteredAtUTC = DateTime.UtcNow,
                .ExternalControlNumber = externalControlNumber,
                .RequesterGender = requesterGender,
                .RequesterName = requesterName,
                .RequesterEmail = requesterEmail,
                .RequesterPhone = requesterPhone,
                .SubmitterType = submitterType,
                .OrganizationName = organizationName,
                .Subcategory = subcategory,
                .Description = description
            }

            If Not String.IsNullOrWhiteSpace(preferredDocCode) Then
                doc.DocCode = preferredDocCode.Trim().ToUpperInvariant()
                Dim resolvedTypeCode = If(docType IsNot Nothing, docType.TypeCode, typeCode)
                Try
                    Dim preferredId As Integer = _docRepo.Insert(doc, transaction)
                    doc.DocumentID = preferredId
                    ' The offline number skipped the counter, so the counter has to be told.
                    _seqRepo.RaiseSequenceTo(doc.DocCode, prefix, transaction)
                    LogCreated(doc, resolvedTypeCode, registeredByUserId, transaction)
                    Return doc
                Catch dup As Microsoft.Data.SqlClient.SqlException When IsDuplicateKey(dup)
                    ' Another workstation's sequence already minted this number offline;
                    ' fall through to the shared sequence so the insert still lands.
                End Try
            End If

            Dim code As String = _seqRepo.GetNextDocCode(prefix, prefix, CShort(DateTime.Now.Year), transaction)
            doc.DocCode = code
            Dim newId As Integer = _docRepo.Insert(doc, transaction)
            doc.DocumentID = newId
            LogCreated(doc, If(docType IsNot Nothing, docType.TypeCode, typeCode), registeredByUserId, transaction)
            Return doc
        End Function

        Private Sub LogCreated(doc As Document, typeCode As String, registeredByUserId As Integer, transaction As Microsoft.Data.SqlClient.SqlTransaction)
            If _auditService IsNot Nothing Then
                ' JSON snapshot per AGENTS.md Rule 4: the row records what was filed, not
                ' just that a filing happened.
                _auditService.LogEvent("DOCUMENT_CREATED", "Document", doc.DocumentID.ToString(), doc.DocCode, Nothing,
                                       "{""Title"":""" & AuditService.JsonText(doc.Title) & """,""Type"":""" & AuditService.JsonText(typeCode) & """,""Status"":""" & AuditService.JsonText(DesktopDataCoordinator.StatusCodeFor(doc.StatusID)) & """}",
                                       True, Nothing, transaction)
            End If
        End Sub

        Private Shared Function IsDuplicateKey(ex As Microsoft.Data.SqlClient.SqlException) As Boolean
            For i As Integer = 0 To ex.Errors.Count - 1
                If ex.Errors(i).Number = 2601 OrElse ex.Errors(i).Number = 2627 Then Return True
            Next
            Return False
        End Function

        Public Shared Function MapToPublicStatus(statusCode As String) As String
            If String.IsNullOrWhiteSpace(statusCode) Then Return ""
            Select Case statusCode.Trim().ToUpperInvariant()
                Case "RECEIVED"
                    Return "Received"
                Case "FOR_REVIEW", "PENDING_REVIEW", "PENDING_SG"
                    Return "Under Review"
                Case "ROUTED", "IN_PROGRESS", "PROCESSING"
                    Return "For Processing"
                Case "FOR_REVISION", "REVISION_REQUESTED"
                    Return "Under Review"
                Case "APPROVED"
                    Return "Approved"
                Case "RELEASED", "FILED", "COMPLETED", "ARCHIVED"
                    Return "Ready for Release"
                Case "REJECTED", "CANCELLED"
                    Return If(statusCode.Trim().Equals("CANCELLED", StringComparison.OrdinalIgnoreCase), "Cancelled", "Rejected")
                Case Else
                    Return ""
            End Select
        End Function

        Public Function RegisterImportedExternalDocument(submission As PortalSubmission, registeredByUserId As Integer) As Document
            If submission Is Nothing Then Throw New ArgumentNullException(NameOf(submission))
            If String.IsNullOrWhiteSpace(submission.ControlNumber) Then Throw New ArgumentException("Control number is required.")

            ' Deduplication guard: check if already imported
            Dim existing = _docRepo.GetByExternalControlNumber(submission.ControlNumber)
            If existing IsNot Nothing Then
                Return existing
            End If

            Dim category = If(String.IsNullOrWhiteSpace(submission.Category), "COMM", submission.Category.Trim().ToUpperInvariant())
            If category = "TRAVEL" OrElse category = "TO" Then category = "COMM"
            Dim prefix As String = category
            If prefix = "REG_COMM" Then prefix = "COMM"

            ' The seeded TypeCodes are REG_COMM/LEG/FIN, so the type resolves by the
            ' unmapped category and never by the mint prefix (COMM is a sequence key only).
            Dim typeCode = category
            If typeCode = "COMM" Then typeCode = "REG_COMM"
            Dim docType = _refRepo.GetDocumentTypeByCode(typeCode)
            Dim typeId As Integer = If(docType IsNot Nothing, docType.DocumentTypeID, 1)

            Dim assignedSec As String = GetDefaultSectionForCategory(category)
            Dim receivedStatus = _refRepo.GetStatusByCode("RECEIVED")
            Dim statusId As Integer = If(receivedStatus IsNot Nothing, receivedStatus.StatusID, 1)

            Dim origin = "Public Portal Intake"

            Dim doc As New Document With {
                .Title = submission.DocumentTitle,
                .DocumentTypeID = typeId,
                .FlowDirection = "INCOMING",
                .OriginOffice = origin,
                .DestinationOffice = SectionNames.SGOffice,
                .AssignedSection = assignedSec,
                .StatusID = statusId,
                .ReceivedDate = submission.CreatedAt,
                .Remarks = "Imported from Public Intake Portal. External CN: " & submission.ControlNumber,
                .LastActionTaken = "Imported from Public Portal and routed to " & assignedSec,
                .RegisteredByUserID = registeredByUserId,
                .RegisteredAtUTC = DateTime.UtcNow,
                .ExternalControlNumber = submission.ControlNumber,
                .RequesterGender = If(String.IsNullOrWhiteSpace(submission.RequesterGender), "", submission.RequesterGender),
                .RequesterName = submission.RequesterName,
                .RequesterEmail = submission.RequesterEmail,
                .RequesterPhone = submission.RequesterPhone,
                .SubmitterType = submission.SubmitterType,
                .OrganizationName = submission.OrganizationName,
                .Subcategory = submission.Subcategory,
                .Description = submission.Description
            }

            ' The document row, its workflow state, the routing log, and the initial storage
            ' movement are one fact: they land whole in one transaction or not at all, so a
            ' mirror row can never replay them into a second registration.
            Using conn = _docRepo.ConnectionFactory.CreateConnection()
                Using tx = conn.BeginTransaction()
                    Try
                        doc.DocCode = _seqRepo.GetNextDocCode(prefix, prefix, CShort(DateTime.Now.Year), tx)
                        Dim newId As Integer = _docRepo.Insert(doc, tx)
                        doc.DocumentID = newId

                        ' Offline imports assign the importing officer; the connected path
                        ' must do the same or the mirrored AssignedStaff column stays blank
                        ' and "Assigned to Me" cannot find the document.
                        If registeredByUserId > 0 Then
                            _docRepo.AddAssignment(New DocumentAssignment With {
                                .DocumentID = newId,
                                .AssignedUserID = registeredByUserId,
                                .AssignedByUserID = registeredByUserId,
                                .AssignedAtUTC = DateTime.UtcNow,
                                .Remarks = "Imported from Public Intake Portal"
                            }, tx)
                        End If

                        _docRepo.UpdateWorkflowState(newId, statusId, assignedSec, Nothing, doc.LastActionTaken, registeredByUserId, destinationOffice:=doc.DestinationOffice, transaction:=tx)

                        If _routingRepo IsNot Nothing Then
                            _routingRepo.Insert(New RoutingLog With {
                                .DocumentID = newId,
                                .FromStatusID = Nothing,
                                .ToStatusID = statusId,
                                .FromOffice = "Public Portal",
                                .ToOffice = doc.DestinationOffice,
                                .RoutedByUserID = registeredByUserId,
                                .RoutedAtUTC = DateTime.UtcNow,
                                .RoutingRemarks = "Imported from Public Intake Portal."
                            }, tx)
                        End If

                        If _storageRepo IsNot Nothing Then
                            Dim locationId = _storageRepo.GetOrCreateByKey("UNFILED", "", "", tx)
                            _storageRepo.InsertMovement(New DocumentMovement With {
                                .DocumentID = newId,
                                .StorageLocationID = locationId,
                                .MovedByUserID = registeredByUserId,
                                .MovedAtUTC = DateTime.UtcNow,
                                .MovementReason = "Initial storage assignment (awaiting physical filing)."
                            }, tx)
                            _docRepo.UpdateStorageLocation(newId, locationId, tx)
                        End If

                        If _auditService IsNot Nothing Then
                            _auditService.LogEvent("PORTAL_DOCUMENT_IMPORTED", "Document", newId.ToString(), doc.DocCode, Nothing, Nothing, True, "External CN: " & submission.ControlNumber, tx)
                        End If

                        tx.Commit()
                    Catch
                        tx.Rollback()
                        Throw
                    End Try
                End Using
            End Using

            If _portalBridge IsNot Nothing Then
                Task.Run(Async Function()
                             Await _portalBridge.AcknowledgeImportAsync(submission.ControlNumber).ConfigureAwait(False)
                         End Function)
            End If

            Return doc
        End Function

    End Class
End Namespace
