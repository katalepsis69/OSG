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
            "ROUTED", "FOR_REVIEW", "FOR_REVISION", "APPROVED", "RELEASED", "FILED",
            "IN_PROGRESS", "COMPLETED", "ARCHIVED"
        }

        ' Workflow end states: routing, revision, and directives must refuse to move a
        ' document out of one of these. Moving into the state it already sits in stays
        ' legal so the internal transitions (Release, Approve&Archive) that re-log their
        ' own target do not refuse themselves.
        Public Shared ReadOnly TerminalStatusCodes As String() = {
            "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "CANCELLED"
        }

        ' The full status vocabulary a desk can filter a grid by: the registration default,
        ' every routing target, and the voided end state. Derived from the two lists above
        ' rather than restated, so a status added to routing becomes filterable with it.
        Public Shared ReadOnly FilterableStatusCodes As String() = BuildFilterableStatusCodes()

        Private Shared Function BuildFilterableStatusCodes() As String()
            Dim codes As New List(Of String) From {"RECEIVED"}
            codes.AddRange(RouteTargetStatusCodes)
            codes.Add("CANCELLED")
            Return codes.ToArray()
        End Function

        Public Shared Function IsTerminalStatus(code As String) As Boolean
            Dim c = If(code, "").Trim().ToUpperInvariant()
            Return c.Length > 0 AndAlso Array.IndexOf(TerminalStatusCodes, c) >= 0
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
