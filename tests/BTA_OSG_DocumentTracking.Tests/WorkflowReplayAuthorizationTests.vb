Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Reflection
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public NotInheritable Class WorkflowReplayAuthorizationTests
        Private Const ProbeDocumentId As Integer = -906120

        <TestCleanup>
        Public Sub Cleanup()
            Dim table = EmbeddedDB.DataSet.Tables("RoutingLogs")
            For Each row In table.Select("DocumentID = " & ProbeDocumentId)
                table.Rows.Remove(row)
            Next
            Dim document = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(ProbeDocumentId)
            If document IsNot Nothing Then EmbeddedDB.DataSet.Tables("Documents").Rows.Remove(document)
            Dim directives = EmbeddedDB.DataSet.Tables("Directives")
            For Each row In directives.Select("DocumentID = " & ProbeDocumentId)
                directives.Rows.Remove(row)
            Next
        End Sub

        <TestMethod>
        <DataRow("FOR_REVIEW")>
        <DataRow("EXCEPTION_ROUTE")>
        Public Sub ValidatePendingWorkflowTransitions_SameStatusCustodyWithoutActor_IsRefused(action As String)
            AddEvent(action)
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ValidatePendingWorkflowTransitions", BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(method)
            Dim args As Object() = {ProbeDocumentId, "FOR_REVIEW", "FOR_REVIEW", Nothing, Nothing, Nothing}

            Dim accepted = CBool(method.Invoke(New DesktopDataCoordinator(False), args))

            Assert.IsFalse(accepted, "Every custody event needs a resolvable actor even when its status is unchanged.")
            Assert.AreNotEqual("", Convert.ToString(args(4)), "A refused event must explain the conflict.")
        End Sub

        <TestMethod>
        Public Sub ValidatePendingWorkflowTransitions_UnchangedMetadataWithoutCustody_IsAccepted()
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ValidatePendingWorkflowTransitions", BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(method)
            Dim args As Object() = {ProbeDocumentId, "FOR_REVIEW", "FOR_REVIEW", Nothing, Nothing, Nothing}

            Assert.IsTrue(CBool(method.Invoke(New DesktopDataCoordinator(False), args)), "A metadata-only replay does not invent a workflow event.")
        End Sub

        <TestMethod>
        Public Sub DiscardPendingWorkflowChildren_RefusedException_DoesNotUploadCustodyLater()
            Dim row = AddEvent("EXCEPTION_ROUTE")
            Dim method = GetType(DesktopDataCoordinator).GetMethod("DiscardPendingWorkflowChildren", BindingFlags.Static Or BindingFlags.NonPublic)
            Assert.IsNotNull(method)

            method.Invoke(Nothing, {ProbeDocumentId})

            Assert.IsFalse(CBool(row("PendingSync")), "A refused exception must not replay later as an independent custody row.")
        End Sub

        <TestMethod>
        Public Sub ParentDocumentReady_PendingStateUpdate_KeepsChildrenQueued()
            Dim table = EmbeddedDB.DataSet.Tables("Documents")
            Dim row = table.NewRow()
            row("DocumentID") = ProbeDocumentId
            row("PendingSync") = True
            row("IsNewOfflineRecord") = False
            table.Rows.Add(row)
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ParentDocumentReady", BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(method)

            Assert.IsFalse(CBool(method.Invoke(New DesktopDataCoordinator(False), {ProbeDocumentId})), "History waits until the parent workflow has passed validation and committed.")
        End Sub

        <TestMethod>
        Public Sub DiscardPendingWorkflowChildren_RefusedFriendlyDirective_DoesNotUploadHistoryLater()
            Dim table = EmbeddedDB.DataSet.Tables("Directives")
            Dim row = table.NewRow()
            row("DocumentID") = ProbeDocumentId
            row("SGDirective") = "Approved for release"
            row("PendingSync") = True
            table.Rows.Add(row)
            Dim method = GetType(DesktopDataCoordinator).GetMethod("DiscardPendingWorkflowChildren", BindingFlags.Static Or BindingFlags.NonPublic)
            Assert.IsNotNull(method)

            method.Invoke(Nothing, {ProbeDocumentId})

            Assert.IsFalse(CBool(row("PendingSync")), "A friendly directive label must not escape a refused parent workflow.")
        End Sub

        <TestMethod>
        <DataRow("FOR_REVIEW", "RECEIVED")>
        <DataRow("EXCEPTION_ROUTE", "FOR_REVIEW")>
        Public Sub ValidatePendingWorkflowTransitions_NewRegistration_ReconstructsCustodyBeforeRefusal(action As String, initialStatus As String)
            Dim row = AddEvent(action)
            Dim initial As New Document With {.DocumentID = ProbeDocumentId, .DocCode = "COMM-2026-REPLAY", .AssignedSection = SectionNames.SGOffice}
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ValidatePendingWorkflowTransitions", BindingFlags.Instance Or BindingFlags.NonPublic)
            Dim args As Object() = {ProbeDocumentId, "RECEIVED", "FOR_REVIEW", Nothing, Nothing, initial}

            Assert.IsFalse(CBool(method.Invoke(New DesktopDataCoordinator(False), args)))

            Assert.AreEqual(SectionNames.Secretariat, initial.AssignedSection, "The registration recipient is not the office that held the first custody event.")
            Assert.AreEqual(initialStatus, initial.CurrentStatusCode, "An exception preserves status; an ordinary first handoff starts from intake.")
            Assert.IsTrue(CBool(row("PendingSync")), "A denied new registration keeps its custody event queued.")
        End Sub

        <TestMethod>
        Public Sub ValidatePendingWorkflowTransitions_NewRegistrationWithoutCustody_AcceptsOriginalImport()
            Dim initial As New Document With {.DocumentID = ProbeDocumentId, .AssignedSection = SectionNames.Secretariat}
            Dim method = GetType(DesktopDataCoordinator).GetMethod("ValidatePendingWorkflowTransitions", BindingFlags.Instance Or BindingFlags.NonPublic)
            Dim args As Object() = {ProbeDocumentId, "RECEIVED", "FOR_REVIEW", Nothing, Nothing, initial}

            Assert.IsTrue(CBool(method.Invoke(New DesktopDataCoordinator(False), args)))
            Assert.AreEqual(SectionNames.Secretariat, initial.AssignedSection)
        End Sub

        Private Shared Function AddEvent(action As String) As DataRow
            Dim table = EmbeddedDB.DataSet.Tables("RoutingLogs")
            Dim row = table.NewRow()
            row("DocumentID") = ProbeDocumentId
            row("FromOffice") = SectionNames.Secretariat
            row("ToOffice") = SectionNames.SGOffice
            row("ActionTaken") = action
            row("Remarks") = "Offline custody probe"
            row("Timestamp") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
            row("PendingSync") = True
            row("RoutedByUserID") = DBNull.Value
            table.Rows.Add(row)
            Return row
        End Function
    End Class
End Namespace
