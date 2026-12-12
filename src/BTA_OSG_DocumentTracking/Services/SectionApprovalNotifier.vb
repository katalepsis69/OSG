Option Explicit On
Option Strict On

' Maintained for BTA OSG Document Tracking (-Natsumi Scwartz)

Imports System
Imports System.Collections.Generic
Imports System.Data

Namespace BTA_OSG
    Public Class SectionApprovalAlert
        Public Property DocumentID As Integer
        Public Property DocCode As String
        Public Property Title As String
        Public Property AssignedSection As String
    End Class

    Public NotInheritable Class SectionApprovalNotifier
        Private Sub New()
        End Sub

        Public Shared Function FindNewlyApprovedForSection(docsTable As DataTable, userOffice As String, alreadyNotifiedIds As HashSet(Of Integer)) As List(Of SectionApprovalAlert)
            Dim result As New List(Of SectionApprovalAlert)()
            If docsTable Is Nothing OrElse String.IsNullOrWhiteSpace(userOffice) Then Return result
            If RoutingStepService.SameOffice(userOffice, SectionNames.SGOffice) Then Return result
            If Not docsTable.Columns.Contains("DocumentID") OrElse
               Not docsTable.Columns.Contains("CurrentStatus") OrElse
               Not docsTable.Columns.Contains("AssignedSection") Then Return result

            For Each row As DataRow In docsTable.Rows
                If row.RowState = DataRowState.Deleted Then Continue For
                Dim statusCode = If(IsDBNull(row("CurrentStatus")), "", row("CurrentStatus").ToString().Trim().ToUpperInvariant())
                If statusCode <> "APPROVED" Then Continue For

                Dim section = If(IsDBNull(row("AssignedSection")), "", row("AssignedSection").ToString().Trim())
                If Not RoutingStepService.SameOffice(userOffice, section) Then Continue For

                Dim docId = Convert.ToInt32(row("DocumentID"))
                If alreadyNotifiedIds IsNot Nothing AndAlso alreadyNotifiedIds.Contains(docId) Then Continue For

                result.Add(New SectionApprovalAlert With {
                    .DocumentID = docId,
                    .DocCode = If(docsTable.Columns.Contains("DocCode") AndAlso Not IsDBNull(row("DocCode")), row("DocCode").ToString(), "#" & docId.ToString()),
                    .Title = If(docsTable.Columns.Contains("Title") AndAlso Not IsDBNull(row("Title")), row("Title").ToString(), ""),
                    .AssignedSection = section
                })
            Next
            Return result
        End Function

        Public Shared Function FormatBannerMessage(sectionName As String, alerts As IReadOnlyList(Of SectionApprovalAlert)) As String
            If alerts Is Nothing OrElse alerts.Count = 0 Then Return ""
            If alerts.Count = 1 Then
                Return String.Format("Approved by Secretary-General for {0}: [{1}] {2}", sectionName, alerts(0).DocCode, alerts(0).Title)
            End If
            Return String.Format("{0} documents approved by the Secretary-General are ready for {1} processing.", alerts.Count, sectionName)
        End Function

        Public Shared Function FormatToastMessage(sectionName As String, alerts As IReadOnlyList(Of SectionApprovalAlert)) As String
            If alerts Is Nothing OrElse alerts.Count = 0 Then Return ""
            If alerts.Count = 1 Then
                Return String.Format("[{0}] {1} was approved by the Secretary-General for {2}.", alerts(0).DocCode, alerts(0).Title, sectionName)
            End If
            Return String.Format("{0} documents approved by the Secretary-General are waiting in {1} ({2} and others).", alerts.Count, sectionName, alerts(0).DocCode)
        End Function
    End Class
End Namespace
