Option Explicit On
Option Strict On

Imports System
Imports System.Data

Namespace BTA_OSG
    ' Offline custody-transition verbs: directive/routing/movement/audit log writes and the
    ' RequestRevision, Resubmit, Approve and Release transitions. Split from EmbeddedDB.vb
    ' (same partial class, zero behavior change) so the store file stays under the 1k-line
    ' review threshold; schema setup and query helpers remain in the main file.
    Partial Public Class EmbeddedDB

        Public Shared Sub AddDirective(docId As Integer, directive As String, assignedTo As String, notes As String, staffName As String, Optional isOffline As Boolean = True, Optional issuedByUserId As Integer = 1, Optional directiveCode As String = "IMMEDIATE_ACTION")
            Dim targetCode As String = ""
            Dim extCn As String = ""
            Dim releaseUrl As String = ""
            SyncLock _syncLock
                Dim docRows = DataSet.Tables("Documents").Select("DocumentID = " & docId)
                If docRows.Length = 0 Then Throw New InvalidOperationException("The document no longer exists.")
                If directive = "REVISION_REQUESTED" Then
                    targetCode = "FOR_REVISION"
                ElseIf directive = "APPROVED" Then
                    targetCode = "APPROVED"
                ElseIf directive = DesktopDataCoordinator.DirectiveNameApproveArchive Then
                    targetCode = "ARCHIVED"
                End If
                If targetCode.Length > 0 Then
                    RequireTransition(docRows(0), targetCode, "receive this directive")
                End If

                Dim dt = DataSet.Tables("Directives")
                Dim r = dt.NewRow()
                r("DocumentID") = docId
                r("SGDirective") = directive
                r("AssignedTo") = assignedTo
                r("Notes") = notes
                r("LogUser") = staffName
                r("Timestamp") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                If dt.Columns.Contains("DirectiveCode") Then r("DirectiveCode") = directiveCode
                If dt.Columns.Contains("IssuedByUserID") Then r("IssuedByUserID") = issuedByUserId
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = isOffline
                dt.Rows.Add(r)

                If docRows.Length > 0 Then
                    ' Only directives with a real status outcome move the status column; the
                    ' directive text itself belongs in LastActionTaken. Free text in
                    ' CurrentStatus replayed to a RECEIVED fallback corrupted the status.
                    ' "Approved & Archived" maps to ARCHIVED to match the connected path,
                    ' where the APPROVE_ARCHIVE type's ResultStatusID is the archived status.
                    If targetCode.Length > 0 Then
                        Dim currentCode = docRows(0)("CurrentStatus").ToString().Trim().ToUpperInvariant()
                        docRows(0)("CurrentStatus") = targetCode
                        EnqueuePortalStatusIfDemo(docRows(0), currentCode, targetCode)
                        extCn = RowString(docRows(0), "ExternalControlNumber")
                        releaseUrl = RowString(docRows(0), "GDriveURL")
                    End If
                    docRows(0)("LastActionTaken") = "SG Directive: " & directive
                    If Not String.IsNullOrEmpty(assignedTo) Then docRows(0)("AssignedStaff") = assignedTo
                    If docRows(0).Table.Columns.Contains("ModifiedByUserID") Then docRows(0)("ModifiedByUserID") = issuedByUserId
                    If isOffline AndAlso docRows(0).Table.Columns.Contains("PendingSync") Then
                        docRows(0)("PendingSync") = True
                    End If
                End If
                MarkDirty()
            End SyncLock

        End Sub

        Public Shared Sub AddRoutingLog(docId As Integer, fromOffice As String, toOffice As String, routedBy As String, action As String, remarks As String, Optional isOffline As Boolean = True, Optional routedByUserId As Integer = 1, Optional actorOffice As String = Nothing, Optional canRouteAcrossSections As Boolean = False, Optional enforceRoutingPolicy As Boolean = False)
            Dim pushedStatusCode As String = ""
            Dim extCn As String = ""
            Dim releaseUrl As String = ""
            SyncLock _syncLock
                Dim docRows = DataSet.Tables("Documents").Select("DocumentID = " & docId)
                If docRows.Length = 0 Then Throw New InvalidOperationException("The document no longer exists.")
                Dim actionCode = If(action, "").Trim().ToUpperInvariant()

                Dim isRouteTarget = Array.IndexOf(DocumentStatus.RouteTargetStatusCodes, actionCode) >= 0
                If isRouteTarget AndAlso
                   Not DocumentStatus.CanRouteTransition(docRows(0)("CurrentStatus").ToString(), actionCode) Then
                    Throw New InvalidOperationException("A document in " & DocumentStatus.DisplayName(docRows(0)("CurrentStatus").ToString()) & " cannot be routed to " & DocumentStatus.DisplayName(actionCode) & ".")
                End If

                If enforceRoutingPolicy Then
                    Dim currentDoc = GetDocumentByID(docId)
                    Dim routeError = RoutingStepService.ValidateRoute(
                        currentDoc,
                        docRows(0)("CurrentStatus").ToString(),
                        If(actorOffice, fromOffice),
                        toOffice,
                        actionCode,
                        canRouteAcrossSections,
                        remarks,
                        GetRoutingLogsForDocument(docId))
                    If routeError.Length > 0 Then Throw New InvalidOperationException(routeError)
                End If

                Dim dt = DataSet.Tables("RoutingLogs")
                Dim r = dt.NewRow()
                r("DocumentID") = docId
                r("FromOffice") = fromOffice
                r("ToOffice") = toOffice
                r("RoutedBy") = routedBy
                r("ActionTaken") = action
                r("Remarks") = If(actionCode = RoutingStepService.ExceptionRouteAction, "EXCEPTION_ROUTE: " & remarks.Trim(), remarks)
                r("Timestamp") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                If dt.Columns.Contains("RoutedByUserID") Then r("RoutedByUserID") = routedByUserId
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = isOffline
                dt.Rows.Add(r)

                If docRows.Length > 0 Then
                    ' Internal handoffs belong in the custody log. They do not replace the
                    ' document's original office or final recipient.
                    If Array.IndexOf(DocumentStatus.RouteTargetStatusCodes, actionCode) >= 0 Then
                        Dim prevCode = docRows(0)("CurrentStatus").ToString()
                        docRows(0)("CurrentStatus") = actionCode
                        EnqueuePortalStatusIfDemo(docRows(0), prevCode, actionCode)
                        If Not String.IsNullOrWhiteSpace(toOffice) Then
                            docRows(0)("AssignedSection") = If(toOffice.IndexOf("Secretary-General", StringComparison.OrdinalIgnoreCase) >= 0 OrElse toOffice.IndexOf("Parliament Secretary", StringComparison.OrdinalIgnoreCase) >= 0 OrElse toOffice.Trim().Equals("OPSEC", StringComparison.OrdinalIgnoreCase), SectionNames.SGOffice, toOffice.Trim())
                        End If
                        pushedStatusCode = actionCode
                        extCn = RowString(docRows(0), "ExternalControlNumber")
                        releaseUrl = RowString(docRows(0), "GDriveURL")
                    ElseIf actionCode = RoutingStepService.ExceptionRouteAction Then
                        docRows(0)("AssignedSection") = toOffice.Trim()
                    End If
                    If actionCode <> RoutingStepService.ExceptionRouteAction AndAlso
                       Not action.Equals("REVISION_REQUESTED", StringComparison.OrdinalIgnoreCase) AndAlso
                       Not action.Equals("REGISTERED", StringComparison.OrdinalIgnoreCase) Then
                        docRows(0)("LastActionTaken") = "Routed to " & toOffice & ": " & action
                    End If
                    If docRows(0).Table.Columns.Contains("ModifiedByUserID") Then docRows(0)("ModifiedByUserID") = routedByUserId
                    If isOffline AndAlso docRows(0).Table.Columns.Contains("PendingSync") Then
                        docRows(0)("PendingSync") = True
                    End If
                End If
                MarkDirty()
            End SyncLock

        End Sub

        Public Shared Sub AddMovementLog(docId As Integer, fromLoc As String, toLoc As String, movedBy As String, reason As String, Optional isOffline As Boolean = True, Optional movedByUserId As Integer = 1, Optional updateLastAction As Boolean = True)
            SyncLock _syncLock
                Dim dt = DataSet.Tables("Movements")
                Dim r = dt.NewRow()
                r("DocumentID") = docId
                r("FromLocation") = fromLoc
                r("ToLocation") = toLoc
                r("MovedBy") = movedBy
                r("Reason") = reason
                r("Timestamp") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                If dt.Columns.Contains("MovedByUserID") Then r("MovedByUserID") = movedByUserId
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = isOffline
                dt.Rows.Add(r)

                Dim parts = toLoc.Split(New Char() {"/"c, "|"c})
                Dim docRows = DataSet.Tables("Documents").Select("DocumentID = " & docId)
                If docRows.Length > 0 Then
                    If parts.Length >= 3 Then
                        docRows(0)("CabinetID") = parts(0).Trim()
                        docRows(0)("ShelfNo") = parts(1).Trim()
                        docRows(0)("BoxCode") = parts(2).Trim()
                    End If
                    If updateLastAction Then
                        docRows(0)("LastActionTaken") = "Moved storage to " & toLoc
                    End If
                    If docRows(0).Table.Columns.Contains("ModifiedByUserID") Then docRows(0)("ModifiedByUserID") = movedByUserId
                    If isOffline AndAlso docRows(0).Table.Columns.Contains("PendingSync") Then
                        docRows(0)("PendingSync") = True
                    End If
                End If
                MarkDirty()
            End SyncLock
        End Sub

        Public Shared Sub LogAudit(user As String, action As String, Optional isOffline As Boolean = True, Optional userId As Integer = 1, Optional actionType As String = "")
            SyncLock _syncLock
                Dim dt = DataSet.Tables("AuditTrail")
                Dim r = dt.NewRow()
                r("UserName") = user
                r("ActionDescription") = action
                r("Timestamp") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                If dt.Columns.Contains("ActionType") Then r("ActionType") = actionType
                If dt.Columns.Contains("UserID") Then r("UserID") = userId
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = isOffline
                dt.Rows.Add(r)
                MarkDirty()
            End SyncLock
        End Sub

        Public Shared Sub RequestRevision(docId As Integer, punchlistNotes As String, returnSection As String, staffName As String, Optional staffUserId As Integer = 1)
            If String.IsNullOrWhiteSpace(punchlistNotes) Then Throw New ArgumentException("A revision reason is required.", NameOf(punchlistNotes))
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                RequireTransition(doc, "FOR_REVISION", "be returned for revision")

                Dim prevCode = doc("CurrentStatus").ToString()
                doc("CurrentStatus") = "FOR_REVISION"
                EnqueuePortalStatusIfDemo(doc, prevCode, "FOR_REVISION")
                Dim prevPunchlist As String = doc("RevisionPunchlist").ToString()
                Dim stamp As String = "[" & DateTime.Now.ToString("yyyy-MM-dd HH:mm") & "] " & punchlistNotes
                doc("RevisionPunchlist") = If(String.IsNullOrWhiteSpace(prevPunchlist), stamp, prevPunchlist & vbCrLf & stamp)

                Dim targetSec As String = If(Not String.IsNullOrWhiteSpace(returnSection), returnSection, DocumentService.GetDefaultSectionForCategory(doc("DocType").ToString()))
                doc("AssignedSection") = targetSec
                doc("LastActionTaken") = "Revision requested by " & staffName & ": " & punchlistNotes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                MarkDirty()

                AddDirective(docId, "REVISION_REQUESTED", targetSec, punchlistNotes, staffName, isOffline:=True, issuedByUserId:=staffUserId)
                AddRoutingLog(docId, SectionNames.SGOffice, targetSec, staffName, "REVISION_REQUESTED", punchlistNotes, isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Revision requested for Document #" & docId & " with punchlist: " & punchlistNotes, isOffline:=True, userId:=staffUserId, actionType:="REVISION_REQUESTED")
            End SyncLock
        End Sub

        Public Shared Sub ResubmitDocument(docId As Integer, staffName As String, notes As String, Optional staffUserId As Integer = 1)
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                RequireTransition(doc, "FOR_REVIEW", "be resubmitted")

                Dim prevCode = doc("CurrentStatus").ToString()
                Dim originSec As String = doc("AssignedSection").ToString()
                doc("CurrentStatus") = "FOR_REVIEW"
                EnqueuePortalStatusIfDemo(doc, prevCode, "FOR_REVIEW")
                doc("AssignedSection") = SectionNames.SGOffice
                doc("LastActionTaken") = "Resubmitted for Sec Gen review: " & notes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                MarkDirty()

                AddRoutingLog(docId, originSec, SectionNames.SGOffice, staffName, "RESUBMITTED", notes, isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Document #" & docId & " resubmitted by " & originSec & " to Sec Gen: " & notes, isOffline:=True, userId:=staffUserId, actionType:="DOCUMENT_RESUBMITTED")
            End SyncLock
        End Sub

        Public Shared Sub ApproveDocument(docId As Integer, staffName As String, notes As String, Optional staffUserId As Integer = 1)
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                RequireTransition(doc, "APPROVED", "be approved")

                Dim prevCode = doc("CurrentStatus").ToString()
                Dim fromOffice = doc("AssignedSection").ToString()
                Dim processingOffice = RoutingStepService.GetProcessingOffice(GetDocumentByID(docId))
                doc("CurrentStatus") = "APPROVED"
                EnqueuePortalStatusIfDemo(doc, prevCode, "APPROVED")
                doc("AssignedSection") = processingOffice
                doc("LastActionTaken") = "Approved by " & staffName & ": " & notes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                MarkDirty()

                AddDirective(docId, "APPROVED", processingOffice, notes, staffName, isOffline:=True, issuedByUserId:=staffUserId)
                AddRoutingLog(docId, fromOffice, processingOffice, staffName, "APPROVED", notes, isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Document #" & docId & " approved by " & staffName & ": " & notes, isOffline:=True, userId:=staffUserId, actionType:="APPROVED")
            End SyncLock
        End Sub

        Public Const DefaultRestrictedPublicNotice As String = "The requested document is classified as restricted or prohibited from public release."

        Public Shared Sub SetDocumentRestriction(docId As Integer, isRestricted As Boolean, reason As String, staffName As String, Optional staffUserId As Integer = 1)
            Dim cleanReason = If(reason, "").Trim()
            If isRestricted AndAlso String.IsNullOrWhiteSpace(cleanReason) Then
                Throw New ArgumentException("A reason is required before marking a document restricted or prohibited.", NameOf(reason))
            End If
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Throw New InvalidOperationException("The document no longer exists.")
                If doc.Table.Columns.Contains("IsRestricted") Then doc("IsRestricted") = isRestricted
                If doc.Table.Columns.Contains("RestrictionReason") Then doc("RestrictionReason") = If(isRestricted, cleanReason, "")
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()
                LogAudit(staffName,
                         If(isRestricted, "Document #" & docId & " marked restricted/prohibited: " & cleanReason, "Document #" & docId & " restriction cleared."),
                         isOffline:=True, userId:=staffUserId,
                         actionType:=If(isRestricted, "DOCUMENT_RESTRICTED", "DOCUMENT_UNRESTRICTED"))
            End SyncLock
        End Sub

        Public Shared Sub VerifyDocument(docId As Integer, staffName As String, notes As String, isRestricted As Boolean, restrictionReason As String, Optional staffUserId As Integer = 1)
            Dim cleanReason = If(restrictionReason, "").Trim()
            Dim cleanNotes = If(notes, "").Trim()
            If isRestricted AndAlso String.IsNullOrWhiteSpace(cleanReason) Then
                Throw New ArgumentException("A reason is required before marking a document restricted or prohibited.", NameOf(restrictionReason))
            End If
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Throw New InvalidOperationException("The document no longer exists.")
                Dim currentCode = RowString(doc, "CurrentStatus").Trim().ToUpperInvariant()
                If DocumentStatus.IsTerminalStatus(currentCode) Then
                    Throw New GuardRefusedException("Documents in " & DocumentStatus.DisplayName(currentCode) & " status cannot be verified or reclassified.")
                End If
                If doc.Table.Columns.Contains("VerifiedByUserID") Then doc("VerifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("VerifiedByName") Then doc("VerifiedByName") = If(staffName, "").Trim()
                If doc.Table.Columns.Contains("VerifiedAtUTC") Then doc("VerifiedAtUTC") = DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss")
                If doc.Table.Columns.Contains("VerificationNotes") Then doc("VerificationNotes") = cleanNotes
                If doc.Table.Columns.Contains("IsRestricted") Then doc("IsRestricted") = isRestricted
                If doc.Table.Columns.Contains("RestrictionReason") Then doc("RestrictionReason") = If(isRestricted, cleanReason, "")
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()
                Dim summary = "Document #" & docId & " validated and verified by " & If(staffName, "").Trim()
                If isRestricted Then summary &= " [RESTRICTED: " & cleanReason & "]"
                If cleanNotes.Length > 0 Then summary &= ": " & cleanNotes
                LogAudit(staffName, summary, isOffline:=True, userId:=staffUserId, actionType:="DOCUMENT_VERIFIED")
            End SyncLock
        End Sub

        Public Shared Function IsDocumentRestrictedByExternalControlNumber(controlNumber As String) As Boolean
            Dim cleanCn = If(controlNumber, "").Trim()
            If cleanCn.Length = 0 Then Return False
            SyncLock _syncLock
                EnsureInitialized()
                Dim dt = DataSet.Tables("Documents")
                If dt Is Nothing OrElse Not dt.Columns.Contains("ExternalControlNumber") OrElse Not dt.Columns.Contains("IsRestricted") Then Return False
                For Each row As DataRow In dt.Rows
                    If String.Equals(RowString(row, "ExternalControlNumber").Trim(), cleanCn, StringComparison.OrdinalIgnoreCase) Then
                        Return RowBool(row, "IsRestricted")
                    End If
                Next
                Return False
            End SyncLock
        End Function

        Public Shared Sub RejectDocument(docId As Integer, staffName As String, reason As String, Optional staffUserId As Integer = 1)
            RejectDocumentCore(docId, staffName, reason, staffUserId, isProhibited:=False)
        End Sub

        Public Shared Sub RejectProhibitedDocument(docId As Integer, staffName As String, reason As String, Optional staffUserId As Integer = 1)
            RejectDocumentCore(docId, staffName, reason, staffUserId, isProhibited:=True)
        End Sub

        Private Shared Sub RejectDocumentCore(docId As Integer, staffName As String, reason As String, staffUserId As Integer, isProhibited As Boolean)
            If String.IsNullOrWhiteSpace(reason) Then Throw New ArgumentException("A rejection reason is required.", NameOf(reason))
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Throw New InvalidOperationException("The document no longer exists.")
                RequireTransition(doc, "REJECTED", "be rejected")

                Dim prevCode = doc("CurrentStatus").ToString()
                If isProhibited Then
                    If doc.Table.Columns.Contains("IsRestricted") Then doc("IsRestricted") = True
                    If doc.Table.Columns.Contains("RestrictionReason") Then doc("RestrictionReason") = reason.Trim()
                End If
                doc("CurrentStatus") = "REJECTED"
                EnqueuePortalStatusIfDemo(doc, prevCode, "REJECTED")
                doc("AssignedSection") = SectionNames.Records
                doc("LastActionTaken") = If(isProhibited, "Rejected (Prohibited) by ", "Rejected by ") & staffName & ": " & reason.Trim()
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()

                AddRoutingLog(docId, SectionNames.SGOffice, SectionNames.Records, staffName, "REJECTED", If(isProhibited, "[PROHIBITED] ", "") & reason.Trim(), isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Document #" & docId & If(isProhibited, " rejected as prohibited: ", " rejected: ") & reason.Trim(), isOffline:=True, userId:=staffUserId, actionType:=If(isProhibited, "DOCUMENT_PROHIBITED_REJECTED", "DOCUMENT_REJECTED"))
            End SyncLock
        End Sub

        Public Shared Sub ReleaseDocument(docId As Integer, staffName As String, notes As String, Optional staffUserId As Integer = 1)
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                RequireTransition(doc, "RELEASED", "be released")

                Dim prevCode = doc("CurrentStatus").ToString()
                Dim dest As String = doc("DestinationOffice").ToString()
                Dim fromOffice = doc("AssignedSection").ToString()
                Dim filingOffice = RoutingStepService.GetFilingOffice(GetDocumentByID(docId))
                doc("CurrentStatus") = "RELEASED"
                EnqueuePortalStatusIfDemo(doc, prevCode, "RELEASED")
                doc("AssignedSection") = filingOffice
                doc("LastActionTaken") = "Released to " & dest & ": " & notes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                MarkDirty()

                AddRoutingLog(docId, fromOffice, filingOffice, staffName, "RELEASED", notes, isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Document #" & docId & " released: " & notes, isOffline:=True, userId:=staffUserId, actionType:="RELEASED")
            End SyncLock
        End Sub

        Public Shared Sub ArchiveDocument(docId As Integer, staffName As String, notes As String, Optional staffUserId As Integer = 1)
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                Dim currentCode = doc("CurrentStatus").ToString().Trim().ToUpperInvariant()
                RequireTransition(doc, "FILED", "be filed into Central Archival")

                Dim fromOffice = doc("AssignedSection").ToString()
                Dim filingOffice = RoutingStepService.GetFilingOffice(GetDocumentByID(docId))
                doc("CurrentStatus") = "FILED"
                EnqueuePortalStatusIfDemo(doc, currentCode, "FILED")
                doc("AssignedSection") = filingOffice
                doc("LastActionTaken") = "Filed into Central Archival by " & staffName & ": " & notes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()

                AddRoutingLog(docId, fromOffice, filingOffice, staffName, "FILED", notes, isOffline:=True, routedByUserId:=staffUserId)
                LogAudit(staffName, "Document #" & docId & " filed in Central Archival: " & notes, isOffline:=True, userId:=staffUserId, actionType:="ARCHIVED")
            End SyncLock
        End Sub

        Public Shared Sub ReopenForReview(docId As Integer, notes As String, staffName As String, Optional staffUserId As Integer = 1)
            If String.IsNullOrWhiteSpace(notes) Then Throw New ArgumentException("A reason is required to reopen the document.", NameOf(notes))
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                Dim currentCode = doc("CurrentStatus").ToString().Trim().ToUpperInvariant()
                RequireTransition(doc, "FOR_REVIEW", "be reopened for review")

                Dim priorOffice = RowString(doc, "AssignedSection")
                If String.IsNullOrWhiteSpace(priorOffice) Then priorOffice = SectionNames.Records

                doc("CurrentStatus") = "FOR_REVIEW"
                EnqueuePortalStatusIfDemo(doc, currentCode, "FOR_REVIEW")
                doc("AssignedSection") = SectionNames.SGOffice
                doc("LastActionTaken") = "Reopened for executive review by " & staffName & ": " & notes
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()

                AddRoutingLog(docId, priorOffice, SectionNames.SGOffice, staffName, "FOR_REVIEW", "Reopened for review: " & notes, isOffline:=True, routedByUserId:=staffUserId, enforceRoutingPolicy:=False)
                LogAudit(staffName, "Document #" & docId & " reopened for review from " & currentCode & ": " & notes, isOffline:=True, userId:=staffUserId, actionType:="REOPENED_FOR_REVIEW")
            End SyncLock
        End Sub

        Public Shared Sub UpdateSoftCopyLink(docId As Integer, newUrl As String, staffName As String, Optional staffUserId As Integer = 1)
            Dim cleanUrl = If(newUrl, "").Trim()
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                doc("GDriveURL") = cleanUrl
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()

                Dim desc = If(String.IsNullOrEmpty(cleanUrl),
                              $"Cleared soft-copy link on Document #{docId}",
                              $"Updated soft-copy link on Document #{docId}: {cleanUrl}")
                LogAudit(staffName, desc, isOffline:=True, userId:=staffUserId, actionType:="SOFT_COPY_LINK_UPDATED")
            End SyncLock

        End Sub

        Private Shared Function FindDocumentRow(docId As Integer) As DataRow
            EnsureInitialized()
            Dim dt = DataSet.Tables("Documents")
            If dt Is Nothing Then Return Nothing
            Dim rows = dt.Select("DocumentID = " & docId)
            If rows.Length = 0 Then Return Nothing
            Return rows(0)
        End Function

        Private Shared Sub RequireTransition(doc As DataRow, targetCode As String, verb As String)
            Dim currentCode = doc("CurrentStatus").ToString().Trim().ToUpperInvariant()
            If Not DocumentStatus.CanTransition(currentCode, targetCode) Then
                Throw New InvalidOperationException("A document in " & DocumentStatus.DisplayName(currentCode) & " cannot " & verb & ".")
            End If
        End Sub

        Private Shared Sub EnqueuePortalStatusIfDemo(doc As DataRow, previousStatusCode As String, nextStatusCode As String)
            If doc Is Nothing Then Return
            If AppSettings.Instance Is Nothing OrElse AppSettings.Instance.DatabaseSettings Is Nothing OrElse
               AppSettings.Instance.DatabaseSettings.UseSqlServer Then Return
            Dim controlNumber = RowString(doc, "ExternalControlNumber").Trim()
            If controlNumber.Length = 0 Then Return

            Dim prevCode = If(previousStatusCode, "").Trim().ToUpperInvariant()
            Dim nextCode = If(nextStatusCode, "").Trim().ToUpperInvariant()
            If prevCode = nextCode Then Return

            Dim nextPublic = DocumentService.MapToPublicStatus(nextCode)
            If nextPublic.Length = 0 Then Return
            Dim isRestricted = RowBool(doc, "IsRestricted")
            If isRestricted AndAlso String.Equals(nextPublic, "Ready for Release", StringComparison.Ordinal) Then Return
            Dim prevPublic = DocumentService.MapToPublicStatus(prevCode)

            Dim hasRevCol = doc.Table.Columns.Contains("PortalRevision")
            Dim currentRev As Long = If(hasRevCol AndAlso Not IsDBNull(doc("PortalRevision")), Convert.ToInt64(doc("PortalRevision")), 0L)
            Dim nextRev As Long = currentRev + 1L
            If hasRevCol Then doc("PortalRevision") = nextRev

            Dim outbox = DataSet.Tables("PortalOutbox")
            If outbox Is Nothing Then Return
            Dim r = outbox.NewRow()
            r("DocumentID") = CInt(doc("DocumentID"))
            r("ControlNumber") = controlNumber
            r("PreviousPublicStatus") = prevPublic
            r("PublicStatus") = nextPublic
            r("Revision") = nextRev
            If outbox.Columns.Contains("IsRestricted") Then r("IsRestricted") = isRestricted
            If outbox.Columns.Contains("PublicNotice") Then r("PublicNotice") = If(isRestricted, DefaultRestrictedPublicNotice, "")
            r("DeliveredAtUTC") = ""
            r("LastError") = ""
            outbox.Rows.Add(r)
        End Sub

        Public Shared Function GetPendingPortalOutbox() As List(Of Tuple(Of Long, String, String, Long, String, Boolean, String))
            Dim events As New List(Of Tuple(Of Long, String, String, Long, String, Boolean, String))()
            SyncLock _syncLock
                EnsureInitialized()
                Dim dt = DataSet.Tables("PortalOutbox")
                If dt Is Nothing Then Return events
                For Each r As DataRow In dt.Select("DeliveredAtUTC = '' OR DeliveredAtUTC IS NULL", "OutboxID ASC")
                    events.Add(Tuple.Create(
                        Convert.ToInt64(r("OutboxID")),
                        RowString(r, "ControlNumber"),
                        RowString(r, "PublicStatus"),
                        If(IsDBNull(r("Revision")), 0L, Convert.ToInt64(r("Revision"))),
                        RowString(r, "PreviousPublicStatus"),
                        RowBool(r, "IsRestricted"),
                        RowString(r, "PublicNotice")))
                Next
            End SyncLock
            Return events
        End Function

        Public Shared Function MarkPortalOutboxDelivered(outboxId As Long) As Integer
            SyncLock _syncLock
                Dim dt = DataSet.Tables("PortalOutbox")
                If dt Is Nothing Then Return 0
                Dim row = dt.Rows.Find(outboxId)
                If row Is Nothing OrElse Not String.IsNullOrEmpty(RowString(row, "DeliveredAtUTC")) Then Return 0
                row("DeliveredAtUTC") = DateTime.UtcNow.ToString("yyyy-MM-dd HH:mm:ss")
                row("LastError") = ""
                MarkDirty()
                Return 1
            End SyncLock
        End Function

        Public Shared Sub MarkPortalOutboxError(outboxId As Long, errorMessage As String)
            SyncLock _syncLock
                Dim dt = DataSet.Tables("PortalOutbox")
                If dt Is Nothing Then Return
                Dim row = dt.Rows.Find(outboxId)
                If row Is Nothing OrElse Not String.IsNullOrEmpty(RowString(row, "DeliveredAtUTC")) Then Return
                row("LastError") = If(errorMessage, "")
                MarkDirty()
            End SyncLock
        End Sub


        Public Shared Sub UpdateDocumentDetails(docId As Integer, title As String, originOffice As String, destinationOffice As String, flowDirection As String, subcategory As String, gDriveUrl As String, remarks As String, staffName As String, Optional staffUserId As Integer = 1)
            Dim cleanTitle = If(title, "").Trim()
            If String.IsNullOrWhiteSpace(cleanTitle) Then Throw New ArgumentException("Document title is required.")
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return
                Dim currentCode = RowString(doc, "CurrentStatus").Trim().ToUpperInvariant()
                If DocumentStatus.IsTerminalStatus(currentCode) Then
                    Throw New InvalidOperationException("Documents in " & DocumentStatus.DisplayName(currentCode) & " status cannot be edited.")
                End If
                doc("Title") = cleanTitle
                doc("OriginatingOffice") = If(originOffice, "").Trim()
                doc("DestinationOffice") = If(destinationOffice, "").Trim()
                doc("FlowDirection") = If(String.IsNullOrWhiteSpace(flowDirection), "INCOMING", flowDirection.Trim().ToUpperInvariant())
                If doc.Table.Columns.Contains("Subcategory") Then doc("Subcategory") = If(subcategory, "").Trim()
                doc("GDriveURL") = If(gDriveUrl, "").Trim()
                If doc.Table.Columns.Contains("Remarks") Then doc("Remarks") = If(remarks, "").Trim()
                If doc.Table.Columns.Contains("ModifiedByUserID") Then doc("ModifiedByUserID") = staffUserId
                If doc.Table.Columns.Contains("PendingSync") Then doc("PendingSync") = True
                MarkDirty()
                LogAudit(staffName, $"Updated document details for [{RowString(doc, "DocCode")}]: {cleanTitle}", isOffline:=True, userId:=staffUserId, actionType:="DOCUMENT_UPDATED")
            End SyncLock
        End Sub

    End Class
End Namespace
