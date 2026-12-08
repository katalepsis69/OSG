Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic

Namespace BTA_OSG
    Public Class RoutingStepService
        Public Const ExceptionRouteAction As String = "EXCEPTION_ROUTE"

        Public Shared Function GetStepsForDocument(doc As Document, Optional routingLogs As List(Of RoutingLog) = Nothing) As List(Of RoutingStep)
            Dim steps As List(Of RoutingStep)
            If doc Is Nothing Then Return New List(Of RoutingStep)()

            Dim docType As String = GetDocTypeIdentifier(doc)

            Select Case docType
                Case "FIN"
                    steps = CreateFinancePipeline()
                Case "LEG"
                    steps = CreateLegislativePipeline()
                Case Else
                    steps = CreateCommunicationPipeline()
            End Select

            AssignStepStatuses(doc, steps, routingLogs)
            Return steps
        End Function

        Public Shared Function GetProcessingOffice(doc As Document) As String
            Dim steps = GetStepsForDocument(doc)
            Return If(steps.Count >= 4, NormalizeOffice(steps(3).ResponsibleOffice), "")
        End Function

        Public Shared Function GetFilingOffice(doc As Document) As String
            Dim steps = GetStepsForDocument(doc)
            Return If(steps.Count >= 5, NormalizeOffice(steps(4).ResponsibleOffice), "")
        End Function

        Public Shared Function NeedsProcessingTransfer(doc As Document, currentStatusCode As String) As Boolean
            Return doc IsNot Nothing AndAlso currentStatusCode = "IN_PROGRESS" AndAlso
                   SameOffice(doc.AssignedSection, SectionNames.Records) AndAlso
                   Not SameOffice(doc.AssignedSection, GetProcessingOffice(doc))
        End Function

        Friend Shared Sub RequireOfficeActor(doc As Document, userId As Integer, expectedOffice As String)
            If doc Is Nothing Then Throw New GuardRefusedException("The document no longer exists.")
            Dim legacyReleased = String.Equals(doc.CurrentStatusCode, "RELEASED", StringComparison.OrdinalIgnoreCase) AndAlso
                                 String.Equals(doc.AssignedSection, "Archived / Released", StringComparison.OrdinalIgnoreCase) AndAlso
                                 SameOffice(expectedOffice, GetFilingOffice(doc))
            If Not SameOffice(doc.AssignedSection, expectedOffice) AndAlso Not legacyReleased Then
                Throw New GuardRefusedException("This action requires custody at " & expectedOffice & ".")
            End If
            If (SessionManager.ActorIsSecretaryGeneral(userId) AndAlso Not SameOffice(expectedOffice, SectionNames.SGOffice)) OrElse
               (Not SessionManager.ActorHasManagerRole(userId) AndAlso
                Not SameOffice(SessionManager.GetActorOffice(userId), expectedOffice)) Then
                Throw New GuardRefusedException("Only the assigned " & expectedOffice & " may perform this action.")
            End If
        End Sub

        Private Shared Function CreateFinancePipeline() As List(Of RoutingStep)
            Return New List(Of RoutingStep) From {
                New RoutingStep With {
                    .StepNumber = 1,
                    .StageCode = "INTAKE",
                    .StageName = "Intake & Document Verification",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Verify digital attachments, assign control code, and log electronic intake"
                },
                New RoutingStep With {
                    .StepNumber = 2,
                    .StageCode = "OBLIGATION",
                    .StageName = "Obligation & Pre-Audit Processing",
                    .ResponsibleOffice = SectionNames.Finance,
                    .ActionRequired = "Review budget allocation and process obligation request"
                },
                New RoutingStep With {
                    .StepNumber = 3,
                    .StageCode = "APPROVAL",
                    .StageName = "Executive Review & Sign-Off",
                    .ResponsibleOffice = SectionNames.SGOffice,
                    .ActionRequired = "Review and approve disbursement directive"
                },
                New RoutingStep With {
                    .StepNumber = 4,
                    .StageCode = "CASHIER",
                    .StageName = "Cashiering & Disbursement",
                    .ResponsibleOffice = "Cashier / Disbursing Unit",
                    .ActionRequired = "Disburse check or payment advice to recipient"
                },
                New RoutingStep With {
                    .StepNumber = 5,
                    .StageCode = "RELEASE",
                    .StageName = "Official Release & Archiving",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Issue official release and file voucher in archive"
                }
            }
        End Function

        Private Shared Function CreateLegislativePipeline() As List(Of RoutingStep)
            Return New List(Of RoutingStep) From {
                New RoutingStep With {
                    .StepNumber = 1,
                    .StageCode = "INTAKE",
                    .StageName = "Intake & Legislative Logging",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Log legislative measure and generate digital tracking identifier"
                },
                New RoutingStep With {
                    .StepNumber = 2,
                    .StageCode = "REVIEW",
                    .StageName = "Legislative Technical Review",
                    .ResponsibleOffice = SectionNames.Legislative,
                    .ActionRequired = "Substantive legal analysis and committee preparation"
                },
                New RoutingStep With {
                    .StepNumber = 3,
                    .StageCode = "APPROVAL",
                    .StageName = "Executive Review & Sign-Off",
                    .ResponsibleOffice = SectionNames.SGOffice,
                    .ActionRequired = "Executive review and official endorsement"
                },
                New RoutingStep With {
                    .StepNumber = 4,
                    .StageCode = "REFERRAL",
                    .StageName = "Plenary & Committee Referral",
                    .ResponsibleOffice = SectionNames.Legislative,
                    .ActionRequired = "Transmit to committee or calendar for plenary session"
                },
                New RoutingStep With {
                    .StepNumber = 5,
                    .StageCode = "RELEASE",
                    .StageName = "Gazetting & Archival",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Release official copy and archive legislative record"
                }
            }
        End Function

        Private Shared Function CreateCommunicationPipeline() As List(Of RoutingStep)
            Return New List(Of RoutingStep) From {
                New RoutingStep With {
                    .StepNumber = 1,
                    .StageCode = "INTAKE",
                    .StageName = "Intake & Classification",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Register electronic transmittal and generate digital tracking barcode"
                },
                New RoutingStep With {
                    .StepNumber = 2,
                    .StageCode = "PROCESSING",
                    .StageName = "Desk Processing & Endorsement",
                    .ResponsibleOffice = SectionNames.Secretariat,
                    .ActionRequired = "Review communication and draft executive endorsement"
                },
                New RoutingStep With {
                    .StepNumber = 3,
                    .StageCode = "APPROVAL",
                    .StageName = "Executive Action & Directive",
                    .ResponsibleOffice = SectionNames.SGOffice,
                    .ActionRequired = "Review communication and issue executive directive"
                },
                New RoutingStep With {
                    .StepNumber = 4,
                    .StageCode = "DISPATCH",
                    .StageName = "Transmittal & Dispatch",
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "Transmit official communication to destination office"
                },
                New RoutingStep With {
                    .StepNumber = 5,
                    .StageCode = "ARCHIVE",
                    .StageName = SectionNames.Archival,
                    .ResponsibleOffice = SectionNames.Records,
                    .ActionRequired = "File official electronic record in OPSEC digital records archive"
                }
            }
        End Function

        Private Shared Function GetDocTypeIdentifier(doc As Document) As String
            If Not String.IsNullOrWhiteSpace(doc.DocCode) Then
                Dim prefix = doc.DocCode.Split("-"c)(0).ToUpperInvariant()
                If prefix = "FIN" Then Return "FIN"
                If prefix = "LEG" OrElse prefix = "BLL" OrElse prefix = "RES" Then Return "LEG"
                If prefix = "COMM" OrElse prefix = "REG" OrElse prefix = "TO" OrElse prefix = "TRAVEL" Then Return "REG_COMM"
            End If

            Select Case If(doc.DocTypeName, "").Trim().ToUpperInvariant()
                Case "FINANCE", "FIN" : Return "FIN"
                Case "LEGISLATIVE", "LEGISLATIVE DOCUMENTS", "LEG" : Return "LEG"
                Case "REGULAR COMMUNICATION", "REGULAR COMMUNICATIONS", "REG_COMM", "COMM", "COMMUNICATION", "TRAVEL", "TRAVEL ORDER", "TO" : Return "REG_COMM"
            End Select

            If doc.DocumentTypeID = 3 Then Return "FIN"
            If doc.DocumentTypeID = 2 Then Return "LEG"
            Return "REG_COMM"
        End Function

        Private Shared Sub AssignStepStatuses(doc As Document, steps As List(Of RoutingStep), routingLogs As List(Of RoutingLog))
            Dim currentStepNumber As Integer = 1
            Dim assignedOffice = If(doc.AssignedSection, "")
            Dim lastRoutingLog As RoutingLog = Nothing
            If routingLogs IsNot Nothing AndAlso routingLogs.Count > 0 Then
                lastRoutingLog = routingLogs(routingLogs.Count - 1)
                If String.Equals(lastRoutingLog.ActionTaken, ExceptionRouteAction, StringComparison.OrdinalIgnoreCase) Then
                    assignedOffice = If(lastRoutingLog.FromOffice, assignedOffice)
                End If
            End If

            Dim statusCode = CanonicalStatusCode(doc.CurrentStatusCode)
            If statusCode.Length > 0 Then
                Select Case statusCode
                    Case "APPROVED", "ROUTED", "IN_PROGRESS"
                        currentStepNumber = 4
                    Case "RELEASED"
                        currentStepNumber = 5
                    Case "FILED", "COMPLETED", "ARCHIVED", "CANCELLED"
                        currentStepNumber = 6
                    Case "FOR_REVISION", "REJECTED"
                        currentStepNumber = 2
                    Case "FOR_REVIEW"
                        currentStepNumber = If(SameOffice(assignedOffice, SectionNames.SGOffice), 3, 2)
                    Case "RECEIVED"
                        currentStepNumber = If(SameOffice(assignedOffice, steps(0).ResponsibleOffice), 1, 2)
                End Select
            Else
            Select Case doc.StatusID
                Case 1 ' RECEIVED / LOGGED / ROUTED / IN_PROGRESS (desk stage)
                    Dim action = If(doc.LastActionTaken, "")
                    If action.IndexOf("IN_PROGRESS", StringComparison.OrdinalIgnoreCase) >= 0 Then
                        If SameOffice(assignedOffice, steps(4).ResponsibleOffice) AndAlso
                           Not SameOffice(steps(3).ResponsibleOffice, steps(4).ResponsibleOffice) Then
                            currentStepNumber = 5
                        ElseIf SameOffice(assignedOffice, steps(3).ResponsibleOffice) OrElse
                               SameOffice(assignedOffice, steps(4).ResponsibleOffice) Then
                            currentStepNumber = 4
                        Else
                            currentStepNumber = 2
                        End If
                    ElseIf SameOffice(assignedOffice, steps(0).ResponsibleOffice) Then
                        currentStepNumber = 1
                    ElseIf SameOffice(assignedOffice, steps(1).ResponsibleOffice) Then
                        currentStepNumber = 2
                    ElseIf SameOffice(assignedOffice, steps(3).ResponsibleOffice) Then
                        currentStepNumber = 4
                    ElseIf SameOffice(assignedOffice, steps(4).ResponsibleOffice) Then
                        currentStepNumber = 5
                    Else
                        currentStepNumber = 2
                    End If
                Case 2 ' FOR_REVIEW
                    ' The status alone cannot tell desk work from SG review: registration
                    ' auto-routes a new document to its section desk already as FOR_REVIEW,
                    ' so the assigned desk decides the station. Only the SG's own desk
                    ' (resubmit, route to SG) moves the station to the executive step.
                    If SameOffice(assignedOffice, SectionNames.SGOffice) Then
                        currentStepNumber = 3
                    Else
                        currentStepNumber = 2
                    End If
                Case 3 ' FOR_REVISION
                    currentStepNumber = 2
                Case 6 ' APPROVED
                    currentStepNumber = 4
                Case 7 ' RELEASED
                    currentStepNumber = 5
                Case 8 ' FILED / ARCHIVED
                    currentStepNumber = 6 ' Beyond last step, all done
                Case Else
                    ' Check LastActionTaken or AssignedSection heuristic
                    If doc.LastActionTaken IsNot Nothing AndAlso doc.LastActionTaken.IndexOf("Approved", StringComparison.OrdinalIgnoreCase) >= 0 Then
                        currentStepNumber = 4
                    ElseIf doc.AssignedSection = "Secretary-General" Then
                        currentStepNumber = 3
                    ElseIf doc.AssignedSection = SectionNames.Records AndAlso doc.LastActionTaken IsNot Nothing AndAlso doc.LastActionTaken.IndexOf("Released", StringComparison.OrdinalIgnoreCase) >= 0 Then
                        currentStepNumber = 5
                    Else
                        currentStepNumber = 2
                    End If
            End Select
            End If

            For Each stp In steps
                If stp.StepNumber < currentStepNumber Then
                    stp.StepStatus = "COMPLETED"
                ElseIf stp.StepNumber = currentStepNumber Then
                    stp.StepStatus = "CURRENT"
                    If statusCode = "FOR_REVISION" OrElse (statusCode.Length = 0 AndAlso doc.StatusID = 3) Then
                        stp.Remarks = "Revision Punchlist: " & doc.RevisionPunchlist
                    End If
                Else
                    stp.StepStatus = "UPCOMING"
                End If
            Next

            ' The only log-to-step binding that is true by construction is registration itself
            ' (the first log, lowest RoutingID, is always the REGISTERED entry). Freeform route
            ' hops do not line up with pipeline stages, so other completed steps keep an empty
            ' completion stamp instead of a guessed one; the transit logs grid carries the real
            ' chronology, and the routing slip prints blank rather than an invented date.
            If routingLogs IsNot Nothing AndAlso routingLogs.Count > 0 Then
                steps(0).CompletedAtUTC = routingLogs(0).RoutedAtUTC
                steps(0).Remarks = routingLogs(0).RoutingRemarks
                steps(0).CompletedBy = routingLogs(0).FromOffice
            End If
        End Sub

        Public Shared Function GetCurrentStation(steps As List(Of RoutingStep)) As RoutingStep
            If steps Is Nothing Then Return Nothing
            For Each stp In steps
                If stp.StepStatus = "CURRENT" Then Return stp
            Next
            If steps.Count > 0 AndAlso steps(steps.Count - 1).StepStatus = "COMPLETED" Then
                Return steps(steps.Count - 1)
            End If
            Return If(steps.Count > 0, steps(0), Nothing)
        End Function

        Public Shared Function GetNextStation(steps As List(Of RoutingStep)) As RoutingStep
            If steps Is Nothing Then Return Nothing
            Dim foundCurrent As Boolean = False
            For Each stp In steps
                If foundCurrent AndAlso stp.StepStatus = "UPCOMING" Then
                    Return stp
                End If
                If stp.StepStatus = "CURRENT" Then
                    foundCurrent = True
                End If
            Next
            Return Nothing
        End Function

        ' Route policy stage, derived from the status CODE because the embedded store maps
        ' ROUTED and IN_PROGRESS onto the same StatusID as RECEIVED.
        Public Shared Function GetRouteStage(doc As Document, Optional currentStatusCode As String = "") As String
            If doc Is Nothing Then Return ""
            Dim code = CanonicalStatusCode(If(String.IsNullOrWhiteSpace(currentStatusCode), If(String.IsNullOrWhiteSpace(doc.CurrentStatusCode), StatusCodeFromId(doc.StatusID), doc.CurrentStatusCode), currentStatusCode))
            Select Case code
                Case "RECEIVED", "FOR_REVIEW"
                    Dim steps = GetStepsForDocument(doc)
                    If steps.Count >= 2 AndAlso SameOffice(doc.AssignedSection, steps(1).ResponsibleOffice) Then Return "DESK"
                    If SameOffice(doc.AssignedSection, SectionNames.SGOffice) Then Return "EXEC"
                    Return "INTAKE"
                Case "FOR_REVISION"
                    Return "DESK"
                Case "APPROVED", "ROUTED", "IN_PROGRESS"
                    Return "PROCESSING"
                Case "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "REJECTED", "CANCELLED"
                    Return "TERMINAL"
                Case Else
                    Return ""
            End Select
        End Function

        Public Shared Function GetExpectedRouteOffice(doc As Document, Optional currentStatusCode As String = "") As String
            If doc Is Nothing Then Return ""
            Dim steps = GetStepsForDocument(doc)
            If steps.Count < 3 Then Return ""
            Select Case GetRouteStage(doc, currentStatusCode)
                Case "INTAKE"
                    Return steps(1).ResponsibleOffice
                Case "DESK"
                    Return steps(2).ResponsibleOffice
                Case "PROCESSING"
                    Return GetProcessingOffice(doc)
                Case Else
                    Return ""
            End Select
        End Function

        Public Shared Function GetExpectedRouteAction(doc As Document, Optional currentStatusCode As String = "") As String
            If doc Is Nothing Then Return ""
            Select Case GetRouteStage(doc, currentStatusCode)
                Case "INTAKE", "DESK"
                    Return "FOR_REVIEW"
                Case "PROCESSING"
                    Return "IN_PROGRESS"
                Case Else
                    Return ""
            End Select
        End Function

        Public Shared Function ValidateRoute(doc As Document,
                                             currentStatusCode As String,
                                             actorOffice As String,
                                             targetOffice As String,
                                             actionCode As String,
                                             crossSectionRoutingAllowed As Boolean,
                                             remarks As String,
                                             Optional routingLogs As List(Of RoutingLog) = Nothing) As String
            If doc Is Nothing Then Return "The document no longer exists."
            If String.IsNullOrWhiteSpace(actorOffice) OrElse Not SameOffice(actorOffice, doc.AssignedSection) Then
                Return "Only the assigned office may route this document."
            End If

            Dim action = If(actionCode, "").Trim().ToUpperInvariant()
            If action = ExceptionRouteAction Then
                If GetRouteStage(doc, currentStatusCode) = "TERMINAL" Then Return "This document has left the active workflow and cannot be routed."
                If Not crossSectionRoutingAllowed Then Return "Your account cannot route documents across sections."
                If String.IsNullOrWhiteSpace(remarks) Then Return "An exception route requires a reason."
                If Not IsKnownRoutingOffice(doc, targetOffice) Then Return "Choose a listed OPSEC office for the exception route."
                Return ""
            End If

            Select Case GetRouteStage(doc, currentStatusCode)
                Case "INTAKE", "DESK"
                    Dim expectedOffice = GetExpectedRouteOffice(doc, currentStatusCode)
                    If Not String.Equals(action, "FOR_REVIEW", StringComparison.OrdinalIgnoreCase) OrElse
                       Not SameOffice(targetOffice, expectedOffice) Then
                        Return "Route this document to " & expectedOffice & " with status FOR_REVIEW."
                    End If
                    If Not DocumentStatus.CanRouteTransition(currentStatusCode, "FOR_REVIEW") Then
                        Return "A document in " & DocumentStatus.DisplayName(currentStatusCode) & " cannot be forwarded for review."
                    End If
                    Return ""
                Case "EXEC"
                    Return "Use Approve, Reject, or Request Revision to complete executive review. This document cannot be routed forward from the Secretary-General."
                Case "PROCESSING"
                    If CanonicalStatusCode(If(String.IsNullOrWhiteSpace(currentStatusCode), doc.CurrentStatusCode, currentStatusCode)) = "IN_PROGRESS" AndAlso
                       Not NeedsProcessingTransfer(doc, "IN_PROGRESS") Then Return "Processing has started. Complete processing before filing the document."
                    If action <> "IN_PROGRESS" OrElse Not SameOffice(targetOffice, GetProcessingOffice(doc)) Then
                        Return "Start processing at " & GetProcessingOffice(doc) & " with status IN_PROGRESS."
                    End If
                    If Not DocumentStatus.CanRouteTransition(currentStatusCode, action) Then
                        Return "A document in " & DocumentStatus.DisplayName(currentStatusCode) & " cannot be routed to " & DocumentStatus.DisplayName(action) & "."
                    End If
                    Return ""
                Case "TERMINAL"
                    Return "This document has left the active workflow and cannot be routed."
                Case Else
                    Return "This document cannot be routed from its current state."
            End Select
        End Function

        Private Shared Function CanonicalStatusCode(code As String) As String
            Select Case If(code, "").Trim().ToUpperInvariant()
                Case "RECEIVED", "LOGGED" : Return "RECEIVED"
                Case "FOR_REVIEW", "PENDING_REVIEW", "PENDING_SG", "RESUBMITTED" : Return "FOR_REVIEW"
                Case "FOR_REVISION", "REVISION_REQUESTED" : Return "FOR_REVISION"
                Case "APPROVED", "ROUTED", "IN_PROGRESS", "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "REJECTED", "CANCELLED"
                    Return code.Trim().ToUpperInvariant()
                Case Else
                    Return ""
            End Select
        End Function

        Private Shared Function StatusCodeFromId(statusId As Integer) As String
            Select Case statusId
                Case 2 : Return "FOR_REVIEW"
                Case 3 : Return "FOR_REVISION"
                Case 6 : Return "APPROVED"
                Case 7 : Return "RELEASED"
                Case 8 : Return "FILED"
                Case Else : Return ""
            End Select
        End Function

        Public Shared Function SameOffice(firstOffice As String, secondOffice As String) As Boolean
            Dim first = NormalizeOffice(firstOffice)
            Dim second = NormalizeOffice(secondOffice)
            Return first.Length > 0 AndAlso String.Equals(first, second, StringComparison.OrdinalIgnoreCase)
        End Function

        Public Shared Function IsKnownRoutingOffice(doc As Document, office As String) As Boolean
            If String.IsNullOrWhiteSpace(office) Then Return False
            If SameOffice(office, SectionNames.SGOffice) OrElse SameOffice(office, SectionNames.Archival) Then Return True
            For Each desk In SectionNames.DeskNames
                If SameOffice(office, desk) Then Return True
            Next
            Dim steps = GetStepsForDocument(doc)
            For Each routeStep In steps
                If SameOffice(office, routeStep.ResponsibleOffice) Then Return True
            Next
            Return False
        End Function

        Private Shared ReadOnly OfficeAliases As New Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
            {"Secretary-General", SectionNames.SGOffice},
            {"Office of the Secretary-General", SectionNames.SGOffice},
            {"OPSEC", SectionNames.SGOffice},
            {"Cashier / Disbursing Unit", SectionNames.Finance},
            {"Travel Section", SectionNames.Secretariat},
            {"Cashier / Travel Desk", SectionNames.Secretariat}
        }

        Friend Shared Function NormalizeOffice(office As String) As String
            Dim normalized = If(office, "").Trim()
            Dim canonical As String = Nothing
            If OfficeAliases.TryGetValue(normalized, canonical) Then Return canonical
            Return normalized
        End Function

        Friend Shared Function EquivalentOfficeNames(office As String) As List(Of String)
            Dim names As New List(Of String) From {NormalizeOffice(office)}
            For Each aliasName In OfficeAliases.Keys
                If SameOffice(aliasName, office) Then names.Add(aliasName)
            Next
            Return names
        End Function

        Public Shared Function GetProgressPercentage(steps As List(Of RoutingStep)) As Integer
            If steps Is Nothing OrElse steps.Count = 0 Then Return 0
            Dim completed As Integer = 0
            For Each stp In steps
                If stp.StepStatus = "COMPLETED" Then completed += 1
            Next
            Return CInt(Math.Round((completed / CDbl(steps.Count)) * 100.0))
        End Function
    End Class
End Namespace
