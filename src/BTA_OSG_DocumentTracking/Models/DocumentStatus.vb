Option Explicit On
Option Strict On

Namespace BTA_OSG
    Public Class DocumentStatus
        Public Property StatusID As Integer
        Public Property StatusCode As String
        Public Property StatusName As String
        Public Property SortOrder As Integer
        Public Property IsActive As Boolean

        ' The seeded status codes an operator can route a document into (db/scripts 007/008).
        ' Single source of truth: the route dialog offers exactly this list, and the offline
        ' routing path moves CurrentStatus for exactly this set. Deliberately a constant, not
        ' a live lookup, so the connected and offline paths can never disagree.
        Public Shared ReadOnly RouteTargetStatusCodes As String() = {
            "ROUTED", "FOR_REVIEW", "IN_PROGRESS"
        }

        ' Workflow end states: routing, revision, and directives must refuse to move a
        ' document out of one of these. Moving into the state it already sits in stays
        ' legal so the internal transitions (Release, Approve&Archive) that re-log their
        ' own target do not refuse themselves.
        Public Shared ReadOnly TerminalStatusCodes As String() = {
            "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "REJECTED", "CANCELLED"
        }

        ' The full status vocabulary a desk can filter a grid by: the registration default,
        ' every routing target, review/approval states, and every terminal end state.
        ' Derived from the canonical lists above rather than restated.
        Public Shared ReadOnly FilterableStatusCodes As String() = BuildFilterableStatusCodes()

        Private Shared Function BuildFilterableStatusCodes() As String()
            Dim codes As New List(Of String) From {"RECEIVED"}
            For Each code In RouteTargetStatusCodes
                If Not codes.Contains(code) Then codes.Add(code)
            Next
            For Each code In {"FOR_REVISION", "APPROVED"}
                If Not codes.Contains(code) Then codes.Add(code)
            Next
            For Each code In TerminalStatusCodes
                If Not codes.Contains(code) Then codes.Add(code)
            Next
            Return codes.ToArray()
        End Function

        Public Shared Function IsTerminalStatus(code As String) As Boolean
            Dim c = If(code, "").Trim().ToUpperInvariant()
            Return c.Length > 0 AndAlso Array.IndexOf(TerminalStatusCodes, c) >= 0
        End Function

        Public Shared Function CanTransition(fromCode As String, toCode As String) As Boolean
            Dim current = CanonicalCode(fromCode)
            Dim target = CanonicalCode(toCode)
            If current.Length = 0 OrElse target.Length = 0 Then Return False
            If current = target Then Return True

            Select Case current
                Case "RECEIVED"
                    Return target = "FOR_REVIEW"
                Case "FOR_REVIEW"
                    Return target = "APPROVED" OrElse target = "FOR_REVISION" OrElse target = "REJECTED"
                Case "FOR_REVISION"
                    Return target = "FOR_REVIEW"
                Case "APPROVED"
                    Return target = "ROUTED" OrElse target = "IN_PROGRESS" OrElse target = "FOR_REVIEW"
                Case "ROUTED"
                    Return target = "IN_PROGRESS"
                Case "IN_PROGRESS"
                    Return target = "RELEASED" OrElse target = "FOR_REVISION"
                Case "RELEASED"
                    Return target = "FILED" OrElse target = "COMPLETED" OrElse target = "ARCHIVED" OrElse target = "FOR_REVIEW"
                Case "FILED", "ARCHIVED"
                    Return target = "FOR_REVIEW"
                Case Else
                    Return False
            End Select
        End Function

        Public Shared Function CanRouteTransition(fromCode As String, toCode As String) As Boolean
            Dim current = CanonicalCode(fromCode)
            Dim target = CanonicalCode(toCode)
            If current = "" OrElse target = "" Then Return False
            If target = "FOR_REVIEW" AndAlso current <> "RECEIVED" AndAlso current <> "FOR_REVIEW" Then Return False
            Return CanTransition(current, target)
        End Function

        Private Shared Function CanonicalCode(code As String) As String
            Select Case If(code, "").Trim().ToUpperInvariant()
                Case "RECEIVED", "LOGGED" : Return "RECEIVED"
                Case "FOR_REVIEW", "PENDING_REVIEW", "PENDING_SG" : Return "FOR_REVIEW"
                Case "FOR_REVISION", "REVISION_REQUESTED" : Return "FOR_REVISION"
                Case "ROUTED", "IN_PROGRESS", "APPROVED", "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "CANCELLED", "REJECTED"
                    Return code.Trim().ToUpperInvariant()
                Case Else
                    Return ""
            End Select
        End Function

        ' Names match tbl_DocumentStatuses.StatusName; callers keep the raw code for filters and audit.
        Public Shared Function DisplayName(statusCode As String) As String
            If String.IsNullOrWhiteSpace(statusCode) Then Return ""

            Select Case statusCode.Trim().ToUpperInvariant()
                Case "RECEIVED", "LOGGED"
                    Return "Received"
                Case "ROUTED"
                    Return "Routed"
                Case "IN_PROGRESS"
                    Return "In Progress"
                Case "FOR_REVIEW", "PENDING_REVIEW", "PENDING_SG"
                    Return "For Review"
                Case "DIRECTIVE_ISSUED"
                    Return "Directive Issued"
                Case "FOR_REVISION", "REVISION_REQUESTED"
                    Return "For Revision"
                Case "APPROVED"
                    Return "Approved"
                Case "REJECTED"
                    Return "Rejected"
                Case "RELEASED"
                    Return "Released"
                Case "FILED"
                    Return "Filed"
                Case "COMPLETED"
                    Return "Completed"
                Case "ARCHIVED"
                    Return "Archived"
                Case "CANCELLED"
                    Return "Cancelled"
                Case "PENDING"
                    Return "Pending"
                Case "IN_TRANSIT", "IN TRANSIT"
                    Return "In Transit"
                Case Else
                    ' Legacy and imported rows can carry alias codes, so unknown text shows as stored.
                    Return statusCode.Trim()
            End Select
        End Function


    End Class
End Namespace
