Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class CategoryWorkflowTests
        Private _previousSession As SessionContext
        Private ReadOnly _coordinator As New DesktopDataCoordinator(False)

        <TestInitialize>
        Public Sub Initialize()
            EmbeddedDB.Initialize()
            _previousSession = SessionManager.CurrentSession
        End Sub

        <TestCleanup>
        Public Sub Cleanup()
            SessionManager.CurrentSession = _previousSession
        End Sub

        <DataTestMethod>
        <DataRow("COMM", "Regular Communication", SectionNames.Records, SectionNames.Records)>
        <DataRow("TO", "Travel Order", SectionNames.Records, SectionNames.Records)>
        <DataRow("FIN", "Finance", SectionNames.Finance, SectionNames.Records)>
        <DataRow("LEG", "Legislative", SectionNames.Legislative, SectionNames.Records)>
        Public Sub CategoryLifecycle_UsesCanonicalOwnersAndFiveStageProgress(prefix As String, category As String, processingOffice As String, filingOffice As String)
            Dim id = AddDocument(prefix, category, "FOR_REVIEW", SectionNames.SGOffice)
            AssertProgress(id, 40)
            Login(SectionNames.SGOffice, RbacPolicy.DIRECTIVE_ISSUE)
            _coordinator.ApproveDocument(id, "Executive", "Approved", 901)
            AssertState(id, "APPROVED", processingOffice, 60)

            Login(processingOffice, RbacPolicy.ROUTING_CREATE, RbacPolicy.DOC_EDIT)
            StartProcessing(id)
            AssertState(id, "IN_PROGRESS", processingOffice, 60)
            _coordinator.MoveStorage(id, "UNFILED", "CAB|SHELF|BOX", "Store working copy", "Processor", 901)
            AssertProgress(id, 60)
            _coordinator.ReleaseDocument(id, "Processor", "Completed category processing", 901)
            AssertState(id, "RELEASED", filingOffice, 80)
            AssertLastHop(id, processingOffice, filingOffice)

            Login(filingOffice, RbacPolicy.DOC_ARCHIVE)
            _coordinator.ArchiveDocument(id, "Filing officer", "Filed final record", 901)
            AssertState(id, "FILED", filingOffice, 100)
            AssertLastHop(id, filingOffice, filingOffice)
            Assert.AreEqual("Final recipient", EmbeddedDB.GetDocumentByID(id).DestinationOffice)
        End Sub

        <TestMethod>
        Public Sub StartProcessing_LegacyFinanceHeldByRecords_CorrectsCustody()
            Dim id = AddDocument("FIN", "Finance", "APPROVED", SectionNames.Records)
            Login(SectionNames.Records, RbacPolicy.ROUTING_CREATE, RbacPolicy.DOC_EDIT)
            StartProcessing(id)
            AssertState(id, "IN_PROGRESS", SectionNames.Finance, 60)
            AssertLastHop(id, SectionNames.Records, SectionNames.Finance)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() _coordinator.ReleaseDocument(id, "Records", "Wrong processing desk", 901))
        End Sub

        <TestMethod>
        Public Sub WorkflowActions_WrongDeskCannotStartCompleteOrFile()
            Login(SectionNames.Secretariat, RbacPolicy.ROUTING_CREATE, RbacPolicy.DOC_EDIT, RbacPolicy.DOC_ARCHIVE)
            Dim approved = AddDocument("FIN", "Finance", "APPROVED", SectionNames.Finance)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() StartProcessing(approved))
            AssertState(approved, "APPROVED", SectionNames.Finance, 60)
            Dim processing = AddDocument("FIN", "Finance", "IN_PROGRESS", SectionNames.Finance)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() _coordinator.ReleaseDocument(processing, "Wrong desk", "Refused", 901))
            AssertState(processing, "IN_PROGRESS", SectionNames.Finance, 60)
            Dim released = AddDocument("COMM", "Regular Communication", "RELEASED", SectionNames.Records)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() _coordinator.ArchiveDocument(released, "Wrong desk", "Refused", 901))
            AssertState(released, "RELEASED", SectionNames.Records, 80)
        End Sub

        <TestMethod>
        Public Sub StartProcessing_LegacyRecoveryOutsideRecords_IsRefusedWithoutWrites()
            Dim id = AddDocument("FIN", "Finance", "IN_PROGRESS", SectionNames.Secretariat)
            Login(SectionNames.Secretariat, RbacPolicy.ROUTING_CREATE)
            Dim count = EmbeddedDB.GetRoutingLogsForDocument(id).Count

            Assert.ThrowsException(Of GuardRefusedException)(Sub() StartProcessing(id))

            AssertState(id, "IN_PROGRESS", SectionNames.Secretariat, 60)
            Assert.AreEqual(count, EmbeddedDB.GetRoutingLogsForDocument(id).Count)
        End Sub

        <DataTestMethod>
        <DataRow("APPROVED", SectionNames.Legislative, "IN_PROGRESS")>
        <DataRow("APPROVED", SectionNames.Finance, "ROUTED")>
        <DataRow("IN_PROGRESS", SectionNames.Finance, "IN_PROGRESS")>
        Public Sub ProcessingRoute_RejectsRandomOfficeStatusAndRepeatedStart(status As String, target As String, action As String)
            Dim id = AddDocument("FIN", "Finance", status, SectionNames.Finance)
            Login(SectionNames.Finance, RbacPolicy.ROUTING_CREATE)
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() _coordinator.RouteDocument(id, SectionNames.Finance, target, action, "No bypass", "Finance", 901))
            AssertState(id, status, SectionNames.Finance, 60)
        End Sub

        <TestMethod>
        Public Sub ProcessingRoute_CanonicalStartAllowsSameOffice()
            Dim id = AddDocument("FIN", "Finance", "ROUTED", SectionNames.Finance)
            Login(SectionNames.Finance, RbacPolicy.ROUTING_CREATE)
            _coordinator.RouteDocument(id, SectionNames.Finance, SectionNames.Finance, "IN_PROGRESS", "Start payment", "Finance", 901)
            AssertState(id, "IN_PROGRESS", SectionNames.Finance, 60)
        End Sub

        <DataTestMethod>
        <DataRow("approve")>
        <DataRow("reject")>
        <DataRow("revision")>
        Public Sub ExecutiveDecision_RequiresExecutiveCustody(action As String)
            Dim id = AddDocument("COMM", "Regular Communication", "FOR_REVIEW", SectionNames.Secretariat)
            Login(SectionNames.Secretariat, RbacPolicy.DIRECTIVE_ISSUE)
            Assert.ThrowsException(Of GuardRefusedException)(Sub()
                                                               Select Case action
                                                                   Case "approve" : _coordinator.ApproveDocument(id, "Desk", "Premature", 901)
                                                                   Case "reject" : _coordinator.RejectDocument(id, "Desk", "Premature", 901)
                                                                   Case Else : _coordinator.RequestRevision(id, "Premature", SectionNames.Secretariat, "Desk", 901)
                                                               End Select
                                                           End Sub)
            AssertState(id, "FOR_REVIEW", SectionNames.Secretariat, 20)
        End Sub

        <DataTestMethod>
        <DataRow("COMM", "Regular Communication")>
        <DataRow("FIN", "Finance")>
        <DataRow("LEG", "Legislative")>
        <DataRow("TO", "Travel Order")>
        Public Sub RejectDocument_CachedCustodyMatchesPendingHistory(prefix As String, category As String)
            Dim id = AddDocument(prefix, category, "FOR_REVIEW", SectionNames.SGOffice)
            Login(SectionNames.SGOffice, RbacPolicy.DIRECTIVE_ISSUE)
            Dim beforeCount = EmbeddedDB.GetRoutingLogsForDocument(id).Count

            _coordinator.RejectDocument(id, "Executive", "Request declined", 901)

            Dim row = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(id)
            Assert.AreEqual("REJECTED", CStr(row("CurrentStatus")))
            Assert.AreEqual(SectionNames.Records, EmbeddedDB.GetDocumentByID(id).AssignedSection,
                            "Replay must find the document at the destination recorded by its rejection event.")
            Assert.IsTrue(CBool(row("PendingSync")))
            AssertLastHop(id, SectionNames.SGOffice, SectionNames.Records)
            Assert.AreEqual(beforeCount + 1, EmbeddedDB.GetRoutingLogsForDocument(id).Count)
            Assert.AreEqual("Final recipient", EmbeddedDB.GetDocumentByID(id).DestinationOffice)
        End Sub

        <TestMethod>
        Public Sub Resubmit_RequiresRevisionDeskAndPreservesRoutingGrant()
            Dim id = AddDocument("FIN", "Finance", "FOR_REVISION", SectionNames.Finance)
            Login(SectionNames.Records, RbacPolicy.ROUTING_CREATE)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() _coordinator.ResubmitDocument(id, "Records", "Wrong owner", 901))
            Login(SectionNames.Finance, RbacPolicy.ROUTING_CREATE)
            _coordinator.ResubmitDocument(id, "Finance", "Corrected", 901)
            AssertState(id, "FOR_REVIEW", SectionNames.SGOffice, 40)
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ReplayPermissionFor", BindingFlags.NonPublic Or BindingFlags.Static)
            Assert.AreEqual(RbacPolicy.ROUTING_CREATE, CStr(method.Invoke(Nothing, {"FOR_REVISION", "FOR_REVIEW"})))
            Assert.AreEqual(RbacPolicy.ROUTING_CREATE, CStr(method.Invoke(Nothing, {"APPROVED", "IN_PROGRESS"})))
            Assert.AreEqual(RbacPolicy.DOC_EDIT, CStr(method.Invoke(Nothing, {"IN_PROGRESS", "RELEASED"})))
            Assert.AreEqual(RbacPolicy.DOC_ARCHIVE, CStr(method.Invoke(Nothing, {"RELEASED", "FILED"})))
        End Sub

        <DataTestMethod>
        <DataRow("RELEASED")>
        <DataRow("FILED")>
        Public Sub ExceptionRoute_RefusesFinishedDocument(status As String)
            Dim id = AddDocument("COMM", "Regular Communication", status, SectionNames.Records)
            Login(SectionNames.Records, RbacPolicy.ROUTING_CREATE)
            SessionManager.CurrentSession.User.CanRoute = True
            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() _coordinator.RouteDocument(id, SectionNames.Records, SectionNames.Finance, "EXCEPTION_ROUTE", "Still refused", "Records", 901))
            Assert.AreEqual(SectionNames.Records, EmbeddedDB.GetDocumentByID(id).AssignedSection)
        End Sub

        <TestMethod>
        Public Sub StartProcessing_RequiresSignedInPermissionAndCurrentSnapshot()
            Dim id = AddDocument("COMM", "Regular Communication", "APPROVED", SectionNames.Records)
            Login(SectionNames.Records)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() StartProcessing(id))
            Login(SectionNames.Records, RbacPolicy.ROUTING_CREATE)
            Assert.ThrowsException(Of GuardRefusedException)(Sub() StartProcessing(id, 2))
            AssertState(id, "APPROVED", SectionNames.Records, 60)
        End Sub

        <DataTestMethod>
        <DataRow("COMM", "Regular Communication", SectionNames.Records)>
        <DataRow("TO", "Travel Order", SectionNames.Records)>
        Public Sub Archive_LegacyReleasedSentinel_UsesFinalDeskAndTruthfulHistory(prefix As String, category As String, filingOffice As String)
            Dim id = AddDocument(prefix, category, "RELEASED", "Archived / Released")
            Login(filingOffice, RbacPolicy.DOC_ARCHIVE)
            _coordinator.ArchiveDocument(id, "Filing officer", "Recover legacy released custody", 901)
            AssertState(id, "FILED", filingOffice, 100)
            AssertLastHop(id, "Archived / Released", filingOffice)
        End Sub

        <DataTestMethod>
        <DataRow("RELEASED", "release")>
        <DataRow("FILED", "file")>
        Public Sub CompletedWorkflow_RefusesRepeatedCompletion(status As String, action As String)
            Dim id = AddDocument("COMM", "Regular Communication", status, SectionNames.Records)
            Login(SectionNames.Records, RbacPolicy.DOC_EDIT, RbacPolicy.DOC_ARCHIVE)
            Dim beforeCount = EmbeddedDB.GetRoutingLogsForDocument(id).Count
            Assert.ThrowsException(Of GuardRefusedException)(Sub()
                                                               If action = "release" Then
                                                                   _coordinator.ReleaseDocument(id, "Records", "Duplicate completion", 901)
                                                               Else
                                                                   _coordinator.ArchiveDocument(id, "Records", "Duplicate filing", 901)
                                                               End If
                                                           End Sub)
            Assert.AreEqual(status, EmbeddedDB.DataSet.Tables("Documents").Rows.Find(id)("CurrentStatus").ToString())
            Assert.AreEqual(beforeCount, EmbeddedDB.GetRoutingLogsForDocument(id).Count)
        End Sub

        Private Sub StartProcessing(id As Integer, Optional expectedStatus As Integer = 0)
            _coordinator.StartProcessingDocument(id, "Processor", "Start category processing", 901, expectedStatus)
        End Sub

        Private Shared Sub Login(office As String, ParamArray permissions As String())
            SessionManager.Login(New SessionContext With {
                .User = New User With {.UserID = 901, .Office = office, .FullName = "Workflow officer", .CanRoute = False},
                .Roles = New List(Of Role)(),
                .Permissions = New HashSet(Of String)(permissions, StringComparer.OrdinalIgnoreCase)
            })
        End Sub

        Private Shared Function AddDocument(prefix As String, category As String, status As String, office As String) As Integer
            Return EmbeddedDB.AddDocument(prefix & "-WORKFLOW-" & Guid.NewGuid().ToString("N"), category, "Category workflow regression",
                                          "Original sender", "Final recipient", "UNFILED", "", "", "", status,
                                          "Workflow officer", "INCOMING", office, isOffline:=True)
        End Function

        Private Shared Sub AssertState(id As Integer, status As String, office As String, progress As Integer)
            Dim doc = EmbeddedDB.GetDocumentByID(id)
            Assert.AreEqual(status, EmbeddedDB.DataSet.Tables("Documents").Rows.Find(id)("CurrentStatus").ToString())
            Assert.IsTrue(RoutingStepService.SameOffice(office, doc.AssignedSection), "Unexpected document owner: " & doc.AssignedSection)
            Assert.AreEqual("Final recipient", doc.DestinationOffice)
            AssertProgress(id, progress)
        End Sub

        Private Shared Sub AssertProgress(id As Integer, expected As Integer)
            Assert.AreEqual(expected, RoutingStepService.GetProgressPercentage(RoutingStepService.GetStepsForDocument(EmbeddedDB.GetDocumentByID(id))))
        End Sub

        Private Shared Sub AssertLastHop(id As Integer, fromOffice As String, toOffice As String)
            Dim logs = EmbeddedDB.GetRoutingLogsForDocument(id)
            Dim last = logs(logs.Count - 1)
            Assert.IsTrue(RoutingStepService.SameOffice(fromOffice, last.FromOffice), "History must record actual prior custody.")
            Assert.IsTrue(RoutingStepService.SameOffice(toOffice, last.ToOffice), "History must record actual new custody.")
        End Sub
    End Class
End Namespace
