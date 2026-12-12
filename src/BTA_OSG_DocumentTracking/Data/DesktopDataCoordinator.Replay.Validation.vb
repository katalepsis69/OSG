Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data

Namespace BTA_OSG
    Partial Public Class DesktopDataCoordinator
        Private Function ValidatePendingWorkflowTransitions(docId As Integer, fromCode As String, targetCode As String, fallbackActor As Integer?, ByRef failure As String, Optional initialDocument As Document = Nothing) As Boolean
            Dim events As New List(Of RoutingLog)()
            Dim dtRouting = EmbeddedDB.DataSet.Tables("RoutingLogs")
            If dtRouting IsNot Nothing AndAlso dtRouting.Columns.Contains("PendingSync") Then
                SyncLock EmbeddedDB.SyncRoot
                    For Each eventRow In dtRouting.Select("DocumentID = " & docId.ToString() & " AND PendingSync = True", "Timestamp ASC, RoutingID ASC")
                        Dim action = eventRow("ActionTaken").ToString().Trim().ToUpperInvariant()
                        If action = "REGISTERED" Then Continue For
                        events.Add(New RoutingLog With {
                            .ActionTaken = action,
                            .RoutedByUserID = ReplayUserId(eventRow, "RoutedByUserID").GetValueOrDefault(),
                            .FromOffice = eventRow("FromOffice").ToString(),
                            .ToOffice = eventRow("ToOffice").ToString(),
                            .RoutingRemarks = eventRow("Remarks").ToString()
                        })
                    Next
                End SyncLock
            End If
            Dim cachedOffice As String = Nothing
            SyncLock EmbeddedDB.SyncRoot
                Dim cached = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
                If cached IsNot Nothing Then cachedOffice = cached("AssignedSection").ToString()
            End SyncLock
            Dim currentDoc = initialDocument
            Dim currentCode = fromCode
            If initialDocument IsNot Nothing Then
                If events.Count = 0 Then Return True
                currentDoc.AssignedSection = events(0).FromOffice
                currentCode = targetCode
                ' Old caches store registration's recipient, so the first custody row supplies the starting office.
                For Each workflowEvent In events
                    If workflowEvent.ActionTaken = RoutingStepService.ExceptionRouteAction Then Continue For
                    Select Case workflowEvent.ActionTaken
                        Case "RESUBMITTED" : currentCode = "FOR_REVISION"
                        Case "APPROVED", "REJECTED", "FOR_REVISION", "REVISION_REQUESTED" : currentCode = "FOR_REVIEW"
                        Case "ROUTED", "IN_PROGRESS" : currentCode = "APPROVED"
                        Case "RELEASED" : currentCode = "IN_PROGRESS"
                        Case "FILED", "COMPLETED", "ARCHIVED" : currentCode = "RELEASED"
                        Case Else : currentCode = fromCode
                    End Select
                    Exit For
                Next
                currentDoc.CurrentStatusCode = currentCode
            End If
            If events.Count = 0 AndAlso String.Equals(fromCode, targetCode, StringComparison.OrdinalIgnoreCase) Then
                If cachedOffice Is Nothing Then Return True
                currentDoc = AppStartup.DocumentRepo.GetById(docId)
                If currentDoc IsNot Nothing AndAlso (String.Equals(cachedOffice, currentDoc.AssignedSection, StringComparison.OrdinalIgnoreCase) OrElse
                                                     RoutingStepService.SameOffice(cachedOffice, currentDoc.AssignedSection)) Then Return True
            End If
            If events.Count = 0 Then events.Add(New RoutingLog With {.ActionTaken = targetCode, .RoutedByUserID = fallbackActor.GetValueOrDefault()})

            For Each workflowEvent In events
                Dim actorId = workflowEvent.RoutedByUserID
                If actorId <= 0 Then
                    failure = "actor permission refused"
                    Return False
                End If
                Dim isException = workflowEvent.ActionTaken = RoutingStepService.ExceptionRouteAction
                Dim nextCode = If(isException, currentCode, ReplayStatusCode(workflowEvent.ActionTaken))
                If Not DocumentStatus.CanTransition(currentCode, nextCode) Then
                    failure = "transition refused"
                    Return False
                End If
                Dim isDeskRoute = nextCode = "FOR_REVIEW" AndAlso
                                  (currentCode = "RECEIVED" OrElse currentCode = "FOR_REVIEW" OrElse currentCode = "FOR_REVISION")
                Dim isRoute = isException OrElse isDeskRoute OrElse nextCode = "ROUTED" OrElse nextCode = "IN_PROGRESS"
                Dim permission = If(isRoute, RbacPolicy.ROUTING_CREATE, ReplayPermissionFor(currentCode, nextCode))
                Dim actor = If(AppStartup.UserRepo Is Nothing, Nothing, AppStartup.UserRepo.GetById(actorId))
                If actor Is Nothing OrElse Not actor.IsActive OrElse actor.IsLocked OrElse permission.Length = 0 OrElse
                   Not SessionManager.StoredActorHasPermission(actorId, permission) Then
                    failure = "actor permission refused"
                    Return False
                End If
                If currentDoc Is Nothing Then currentDoc = AppStartup.DocumentRepo.GetById(docId)
                If currentDoc Is Nothing Then
                    failure = "server document missing"
                    Return False
                End If
                If String.IsNullOrWhiteSpace(workflowEvent.FromOffice) Then workflowEvent.FromOffice = currentDoc.AssignedSection
                If String.IsNullOrWhiteSpace(workflowEvent.ToOffice) Then workflowEvent.ToOffice = cachedOffice
                If Not RoutingStepService.SameOffice(workflowEvent.FromOffice, currentDoc.AssignedSection) Then
                    failure = "offline custody history does not match the server"
                    Return False
                End If
                Dim reason = If(workflowEvent.RoutingRemarks, "").Trim()
                If isException AndAlso reason.StartsWith("EXCEPTION_ROUTE:", StringComparison.OrdinalIgnoreCase) Then reason = reason.Substring("EXCEPTION_ROUTE:".Length).Trim()
                If isRoute AndAlso (currentCode <> "FOR_REVISION" OrElse isException) Then
                    failure = RoutingStepService.ValidateRoute(currentDoc, currentCode, actor.Office, workflowEvent.ToOffice,
                                                              If(isException, RoutingStepService.ExceptionRouteAction, nextCode), actor.CanRoute, reason)
                    If failure.Length > 0 Then Return False
                Else
                    Dim manager = SessionManager.StoredActorHasManagerRole(actorId)
                    Dim requiredOffice = currentDoc.AssignedSection
                    Select Case nextCode
                        Case "FOR_REVIEW"
                            If currentCode = "FOR_REVISION" AndAlso RoutingStepService.SameOffice(currentDoc.AssignedSection, SectionNames.SGOffice) Then
                                failure = "revision desk refused"
                                Return False
                            End If
                            If currentCode <> "FOR_REVISION" AndAlso (Not manager OrElse reason.Length = 0) Then
                                failure = "manager authorization or reopen reason refused"
                                Return False
                            End If
                            If Not RoutingStepService.SameOffice(workflowEvent.ToOffice, SectionNames.SGOffice) Then
                                failure = "review destination refused"
                                Return False
                            End If
                        Case "APPROVED", "REJECTED", "FOR_REVISION"
                            requiredOffice = SectionNames.SGOffice
                            If Not manager Then
                                failure = "manager authorization refused"
                                Return False
                            End If
                            If (nextCode = "APPROVED" AndAlso Not RoutingStepService.SameOffice(workflowEvent.ToOffice, RoutingStepService.GetProcessingOffice(currentDoc))) OrElse
                               (nextCode = "REJECTED" AndAlso (reason.Length = 0 OrElse Not RoutingStepService.SameOffice(workflowEvent.ToOffice, SectionNames.Records))) OrElse
                               (nextCode = "FOR_REVISION" AndAlso (reason.Length = 0 OrElse RoutingStepService.SameOffice(workflowEvent.ToOffice, SectionNames.SGOffice) OrElse Not RoutingStepService.IsKnownRoutingOffice(currentDoc, workflowEvent.ToOffice))) Then
                                failure = "executive action destination or reason refused"
                                Return False
                            End If
                        Case "RELEASED"
                            requiredOffice = RoutingStepService.GetProcessingOffice(currentDoc)
                            If currentCode <> "IN_PROGRESS" OrElse Not RoutingStepService.SameOffice(workflowEvent.ToOffice, RoutingStepService.GetFilingOffice(currentDoc)) Then
                                failure = "processing completion refused"
                                Return False
                            End If
                        Case "FILED", "COMPLETED", "ARCHIVED"
                            requiredOffice = RoutingStepService.GetFilingOffice(currentDoc)
                            If currentCode <> "RELEASED" OrElse Not RoutingStepService.SameOffice(workflowEvent.ToOffice, requiredOffice) Then
                                failure = "filing transition refused"
                                Return False
                            End If
                    End Select
                    Dim legacyReleased = currentCode = "RELEASED" AndAlso currentDoc.AssignedSection = "Archived / Released"
                    If (Not RoutingStepService.SameOffice(currentDoc.AssignedSection, requiredOffice) AndAlso Not legacyReleased) OrElse
                       (Not manager AndAlso Not RoutingStepService.SameOffice(actor.Office, requiredOffice)) Then
                        failure = "actor custody refused"
                        Return False
                    End If
                End If
                currentCode = nextCode
                currentDoc.CurrentStatusCode = nextCode
                currentDoc.AssignedSection = workflowEvent.ToOffice
            Next
            If Not String.Equals(currentCode, targetCode, StringComparison.OrdinalIgnoreCase) Then
                failure = "offline history does not reach the cached status"
                Return False
            End If
            If cachedOffice IsNot Nothing AndAlso Not RoutingStepService.SameOffice(currentDoc.AssignedSection, cachedOffice) Then
                failure = "offline history does not reach the cached office"
                Return False
            End If
            Return True
        End Function

        Private Shared Function ReplayStatusCode(action As String) As String
            Select Case If(action, "").Trim().ToUpperInvariant()
                Case "RECEIVED", "LOGGED" : Return "RECEIVED"
                Case "FOR_REVIEW", "PENDING_REVIEW", "PENDING_SG", "RESUBMITTED" : Return "FOR_REVIEW"
                Case "FOR_REVISION", "REVISION_REQUESTED" : Return "FOR_REVISION"
                Case "APPROVED", "REJECTED", "ROUTED", "IN_PROGRESS", "RELEASED", "FILED", "COMPLETED", "ARCHIVED", "CANCELLED"
                    Return action.Trim().ToUpperInvariant()
                Case Else
                    Return ""
            End Select
        End Function

        Private Shared Function ReplayPermissionFor(fromCode As String, toCode As String) As String
            Select Case toCode
                Case "FOR_REVIEW"
                    Return If(String.Equals(fromCode, "RECEIVED", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(fromCode, "FOR_REVIEW", StringComparison.OrdinalIgnoreCase) OrElse String.Equals(fromCode, "FOR_REVISION", StringComparison.OrdinalIgnoreCase), RbacPolicy.ROUTING_CREATE, RbacPolicy.DIRECTIVE_ISSUE)
                Case "FOR_REVISION", "APPROVED", "REJECTED"
                    Return RbacPolicy.DIRECTIVE_ISSUE
                Case "RELEASED"
                    Return RbacPolicy.DOC_EDIT
                Case "FILED", "COMPLETED", "ARCHIVED", "CANCELLED"
                    Return RbacPolicy.DOC_ARCHIVE
                Case "ROUTED", "IN_PROGRESS"
                    Return RbacPolicy.ROUTING_CREATE
                Case Else
                    Return ""
            End Select
        End Function

        Private Shared Sub DiscardPendingWorkflowChildren(docId As Integer)
            SyncLock EmbeddedDB.SyncRoot
                For Each tableName In {"RoutingLogs", "Directives"}
                    Dim table = EmbeddedDB.DataSet.Tables(tableName)
                    If table Is Nothing OrElse Not table.Columns.Contains("PendingSync") Then Continue For
                    For Each eventRow In table.Select("DocumentID = " & docId.ToString() & " AND PendingSync = True")
                        If tableName = "Directives" OrElse Not eventRow("ActionTaken").ToString().Equals("REGISTERED", StringComparison.OrdinalIgnoreCase) Then eventRow("PendingSync") = False
                    Next
                Next
            End SyncLock
        End Sub
    End Class
End Namespace
