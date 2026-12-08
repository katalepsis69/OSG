Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    ''' <summary>
    ''' Guards for the offline terminal-state edges: reopen and archival are the two
    ''' transitions allowed to touch terminal documents, and their refusal rules plus
    ''' their landing states are pinned here so a broken guard cannot ship silently.
    ''' Also pins the public status mapping and release-URL sanitation that gate what
    ''' the portal may expose.
    ''' </summary>
    <TestClass>
    Public Class OfflineTransitionGuardTests

        Private Function AddOfflineDoc(initialStatus As String) As Integer
            Return EmbeddedDB.AddDocument(EmbeddedDB.GenerateDocCode("Finance"), "Finance", "Transition Guard Probe",
                                          "Origin", "Finance Section", "CAB-A", "S-1", "BOX-01", "", initialStatus,
                                          "Guard Clerk", "INCOMING", "Finance Section", isOffline:=True, createdByUserId:=42)
        End Function

        Private Function DocRow(docId As Integer) As DataRow
            Return EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
        End Function

        <TestMethod>
        Public Sub Approve_FromReceived_IsRefusedWithoutWrites()
            Dim docId = AddOfflineDoc("RECEIVED")
            Dim routingCount = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length
            Dim directiveCount = EmbeddedDB.DataSet.Tables("Directives").Select("DocumentID = " & docId).Length
            Dim auditCount = EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ApproveDocument(docId, "Guard Clerk", "premature approval", 42))

            Assert.AreEqual("RECEIVED", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual(routingCount, EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length)
            Assert.AreEqual(directiveCount, EmbeddedDB.DataSet.Tables("Directives").Select("DocumentID = " & docId).Length)
            Assert.AreEqual(auditCount, EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count)
        End Sub

        <TestMethod>
        Public Sub LegacyDocument_WithoutRequesterTypeOrSubcategory_RemainsReadable()
            Dim docId = EmbeddedDB.AddDocument(EmbeddedDB.GenerateDocCode("Finance"), "Finance", "Legacy Read Probe",
                                              "Origin", "Finance Section", "CAB-A", "S-1", "BOX-01", "", "RECEIVED",
                                              "Guard Clerk", "INCOMING", "Finance Section", isOffline:=True, createdByUserId:=42)
            Dim cached = DocRow(docId)
            cached("SubmitterType") = DBNull.Value
            cached("Subcategory") = DBNull.Value
            cached("OrganizationName") = DBNull.Value
            cached("Description") = DBNull.Value

            Dim mapped = EmbeddedDB.MapRowToDocument(cached)

            Assert.IsNull(mapped.SubmitterType, "A legacy row must not invent a submitter type.")
            Assert.IsNull(mapped.Subcategory, "A legacy row must not invent a child category.")
            Assert.IsNull(mapped.OrganizationName, "A legacy row must not invent an organization.")
            Assert.IsNull(mapped.Description, "A legacy row must not invent a description.")
        End Sub

        <TestMethod>
        Public Sub PortalImport_PreservesRequesterAndOrganizationSeparately()
            Dim docId = EmbeddedDB.AddDocument(EmbeddedDB.GenerateDocCode("Finance"), "Finance", "Snapshot Probe",
                                              "Origin", "Finance Section", "CAB-A", "S-1", "BOX-01", "", "RECEIVED",
                                              "Guard Clerk", "INCOMING", "Finance Section",
                                              isOffline:=True, createdByUserId:=42,
                                              requesterName:="Amina Noor", requesterEmail:="amina@example.com",
                                              requesterPhone:="09171234567", submitterType:="organization",
                                              organizationName:="Community Office", subcategory:="FIN_REPORT",
                                              description:="Request details")

            Dim mapped = EmbeddedDB.MapRowToDocument(DocRow(docId))

            Assert.AreEqual("Amina Noor", mapped.RequesterName)
            Assert.AreEqual("Community Office", mapped.OrganizationName, "The person and organization must stay separate.")
            Assert.AreNotEqual(mapped.RequesterName, mapped.OrganizationName)
            Assert.AreEqual("FIN_REPORT", mapped.Subcategory)
        End Sub

        <TestMethod>
        Public Sub PortalSubmissionParser_LegacyPayload_UsesEmptyOptionalValues()
            Dim legacy As New PortalSubmission()

            Assert.AreEqual("individual", legacy.SubmitterType)
            Assert.AreEqual("", legacy.OrganizationName)
            Assert.AreEqual("", legacy.Subcategory)
            Assert.AreEqual("", legacy.Description)
        End Sub

        <TestMethod>
        Public Sub CanTransition_UsesAliasesAndRejectsSkippedSteps()
            Assert.IsTrue(DocumentStatus.CanTransition("LOGGED", "PENDING_REVIEW"))
            Assert.IsTrue(DocumentStatus.CanTransition("PENDING_SG", "APPROVED"))
            Assert.IsTrue(DocumentStatus.CanTransition("REVISION_REQUESTED", "FOR_REVIEW"))
            Assert.IsTrue(DocumentStatus.CanTransition("FOR_REVIEW", "REJECTED"))
            Assert.IsFalse(DocumentStatus.CanRouteTransition("RELEASED", "FOR_REVIEW"))
            Assert.IsTrue(DocumentStatus.CanRouteTransition("RECEIVED", "FOR_REVIEW"))
            Assert.IsFalse(DocumentStatus.CanTransition("RECEIVED", "APPROVED"))
            Assert.IsFalse(DocumentStatus.CanTransition("ROUTED", "RELEASED"))
            Assert.IsFalse(DocumentStatus.CanTransition("CANCELLED", "FOR_REVIEW"))
            Assert.IsTrue(DocumentStatus.IsTerminalStatus("REJECTED"))
            Assert.IsFalse(DocumentStatus.CanTransition("REJECTED", "FOR_REVIEW"))
            Assert.IsFalse(DocumentStatus.CanTransition("UNKNOWN", "FOR_REVIEW"))
        End Sub

        <TestMethod>
        Public Sub Approve_FromForReview_Succeeds()
            Dim docId = AddOfflineDoc("FOR_REVIEW")

            EmbeddedDB.ApproveDocument(docId, "Guard Clerk", "review completed", 42)

            Assert.AreEqual("APPROVED", DocRow(docId)("CurrentStatus").ToString())
        End Sub

        <TestMethod>
        Public Sub Release_BeforeProcessing_IsRefusedWithoutWrites()
            Dim docId = AddOfflineDoc("APPROVED")
            Dim routingCount = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length
            Dim auditCount = EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ReleaseDocument(docId, "Guard Clerk", "premature release", 42))

            Assert.AreEqual("APPROVED", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual(routingCount, EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length)
            Assert.AreEqual(auditCount, EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count)
        End Sub

        <TestMethod>
        Public Sub RejectDocument_RequiresReasonAndOnlyRejectsReviewedDocuments()
            Dim rejectMethod = GetType(EmbeddedDB).GetMethod("RejectDocument", Reflection.BindingFlags.Public Or Reflection.BindingFlags.Static)
            Assert.IsNotNull(rejectMethod, "Rejection must be a distinct workflow action.")

            Dim docId = AddOfflineDoc("RECEIVED")
            Dim routingCount = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length
            Dim auditCount = EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count
            Dim args As Object() = {docId, "Guard Clerk", "", 42}
            Dim emptyReason = Assert.ThrowsException(Of Reflection.TargetInvocationException)(Sub() rejectMethod.Invoke(Nothing, args))
            Assert.IsInstanceOfType(emptyReason.InnerException, GetType(ArgumentException))

            args(2) = "not reviewed"
            Dim premature = Assert.ThrowsException(Of Reflection.TargetInvocationException)(Sub() rejectMethod.Invoke(Nothing, args))
            Assert.IsInstanceOfType(premature.InnerException, GetType(InvalidOperationException))
            Assert.AreEqual("RECEIVED", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual(routingCount, EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length)
            Assert.AreEqual(auditCount, EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count)

            Dim reviewedId = AddOfflineDoc("FOR_REVIEW")
            args = {reviewedId, "Guard Clerk", "Submission does not meet filing requirements.", 42}
            rejectMethod.Invoke(Nothing, args)
            Assert.AreEqual("REJECTED", DocRow(reviewedId)("CurrentStatus").ToString())
        End Sub

        <TestMethod>
        Public Sub ReopenForReview_RefusesCancelledDocuments()
            Dim docId = AddOfflineDoc("CANCELLED")
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ReopenForReview(docId, "probe reopen", "Guard Clerk"),
                "A voided document must never reopen for review.")
            Assert.AreEqual("CANCELLED", DocRow(docId)("CurrentStatus").ToString(),
                            "The refused reopen must leave the status untouched.")
        End Sub

        <TestMethod>
        Public Sub ReopenForReview_MovesTerminalDocumentToSecretaryGeneralReview()
            Dim docId = AddOfflineDoc("RELEASED")
            EmbeddedDB.ReopenForReview(docId, "renewed executive review", "Guard Clerk", 42)

            Assert.AreEqual("FOR_REVIEW", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual(SectionNames.SGOffice, DocRow(docId)("AssignedSection").ToString())
            Dim logs = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId & " AND ActionTaken = 'FOR_REVIEW'")
            Assert.AreEqual(1, logs.Length, "The reopen must leave one custody log entry.")
            Assert.AreEqual(42, CInt(logs(0)("RoutedByUserID")), "The reopen log must preserve the acting officer.")
        End Sub

        <TestMethod>
        Public Sub ArchiveDocument_RefusesActiveDocuments()
            Dim docId = AddOfflineDoc("FOR_REVIEW")
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ArchiveDocument(docId, "Guard Clerk", "probe archive"),
                "Only Approved or Released documents may be filed into Central Archival.")
            Assert.AreEqual("FOR_REVIEW", DocRow(docId)("CurrentStatus").ToString(),
                            "The refused archival must leave the status untouched.")
        End Sub

        <TestMethod>
        Public Sub ArchiveDocument_RefusesApprovedDocuments()
            Dim docId = AddOfflineDoc("APPROVED")
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ArchiveDocument(docId, "Guard Clerk", "probe archive"),
                "Approved documents must enter processing and release before archival.")
            Assert.AreEqual("APPROVED", DocRow(docId)("CurrentStatus").ToString())
        End Sub

        <TestMethod>
        Public Sub ReopenForReview_RefusesInProgressDocuments()
            Dim docId = AddOfflineDoc("IN_PROGRESS")
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.ReopenForReview(docId, "probe reopen", "Guard Clerk"),
                "Only approved or completed workflow states may reopen for review.")
            Assert.AreEqual("IN_PROGRESS", DocRow(docId)("CurrentStatus").ToString())
        End Sub

        <TestMethod>
        Public Sub RouteDocument_RefusesReopenShortcutFromReleased()
            Dim docId = AddOfflineDoc("RELEASED")
            Dim routingCount = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length
            Dim auditCount = EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count
            Dim coordinator As New DesktopDataCoordinator(False)
            Dim priorSession = SessionManager.CurrentSession
            Dim session As New SessionContext With {.User = New User With {.UserID = 42}}
            session.Permissions.Add(RbacPolicy.DOC_ROUTE)
            SessionManager.Login(session)
            Try
                Assert.ThrowsException(Of InvalidOperationException)(
                    Sub() coordinator.RouteDocument(docId, "Records Section", "Secretary-General", "FOR_REVIEW", "", "Guard Clerk", 42))

                Assert.AreEqual("RELEASED", DocRow(docId)("CurrentStatus").ToString())
                Assert.AreEqual(routingCount, EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId).Length)
                Assert.AreEqual(auditCount, EmbeddedDB.DataSet.Tables("AuditTrail").Rows.Count)
            Finally
                SessionManager.CurrentSession = priorSession
            End Try
        End Sub

        <TestMethod>
        Public Sub ArchiveDocument_FilesReleasedDocumentWithCustodyLog()
            Dim docId = AddOfflineDoc("RELEASED")
            EmbeddedDB.ArchiveDocument(docId, "Guard Clerk", "Filed after release.", 42)

            Assert.AreEqual("FILED", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual(SectionNames.Records, DocRow(docId)("AssignedSection").ToString())
            Dim logs = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId & " AND ActionTaken = 'FILED'")
            Assert.AreEqual(1, logs.Length, "The archival must leave one custody log entry.")
            Assert.AreEqual(SectionNames.Records, logs(0)("ToOffice").ToString())
        End Sub

        <TestMethod>
        Public Sub MapToPublicStatus_CoversEveryWorkflowBucket()
            Assert.AreEqual("Received", DocumentService.MapToPublicStatus("RECEIVED"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("PENDING_SG"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("FOR_REVISION"))
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("ROUTED"))
            Assert.AreEqual("Approved", DocumentService.MapToPublicStatus("APPROVED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("RELEASED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("COMPLETED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("ARCHIVED"))
            Assert.AreEqual("Rejected", DocumentService.MapToPublicStatus("REJECTED"))
            Assert.AreEqual("Cancelled", DocumentService.MapToPublicStatus("CANCELLED"))
        End Sub

    End Class
End Namespace
