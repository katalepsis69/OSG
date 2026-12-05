Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Net
Imports System.Net.Http
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    ''' <summary>
    ''' Fake in-memory test double for IPortalBridge to test isolated bridge integration.
    ''' </summary>
    Public Class FakePortalBridge
        Implements IPortalBridge

        Public ReadOnly Queue As New List(Of PortalSubmission)()
        Public ReadOnly AcknowledgedNumbers As New List(Of String)()
        Public ReadOnly StatusPushes As New Dictionary(Of String, String)()
        Public ReadOnly ReleaseUrlPushes As New Dictionary(Of String, String)()
        Public ReadOnly StatusRevisions As New Dictionary(Of String, Long)()
        Public ReadOnly UploadedPdfs As New Dictionary(Of String, String)()

        Public Function FetchExternalQueueAsync() As Task(Of List(Of PortalSubmission)) Implements IPortalBridge.FetchExternalQueueAsync
            Dim result = New List(Of PortalSubmission)(Queue)
            Return Task.FromResult(result)
        End Function

        Public Function AcknowledgeImportAsync(controlNumber As String) As Task(Of Boolean) Implements IPortalBridge.AcknowledgeImportAsync
            AcknowledgedNumbers.Add(controlNumber)
            Queue.RemoveAll(Function(item) item.ControlNumber = controlNumber)
            Return Task.FromResult(True)
        End Function

        Public Function AcknowledgeBatchImportAsync(controlNumbers As IEnumerable(Of String)) As Task(Of Boolean) Implements IPortalBridge.AcknowledgeBatchImportAsync
            If controlNumbers IsNot Nothing Then
                For Each cn In controlNumbers
                    AcknowledgedNumbers.Add(cn)
                    Queue.RemoveAll(Function(item) item.ControlNumber = cn)
                Next
            End If
            Return Task.FromResult(True)
        End Function

        Public Function PushPublicStatusAsync(controlNumber As String, publicStatus As String, Optional releaseUrl As String = Nothing, Optional portalRevision As Long = 0, Optional previousPublicStatus As String = Nothing) As Task(Of Boolean) Implements IPortalBridge.PushPublicStatusAsync
            If portalRevision > 0 Then
                StatusPushes(controlNumber) = publicStatus
                StatusRevisions(controlNumber) = portalRevision
            End If
            Return Task.FromResult(True)
        End Function

        Public Function UploadReleasePdfAsync(controlNumber As String, filePath As String) As Task(Of String) Implements IPortalBridge.UploadReleasePdfAsync
            UploadedPdfs(controlNumber) = filePath
            Return Task.FromResult("queued")
        End Function
    End Class

    <TestClass>
    Public Class PortalBridgeTests
        <TestMethod>
        Public Sub PortalSettings_Defaults_AreSafeAndOffline()
            Dim settings As New PortalSettings()
            Assert.IsFalse(settings.PortalEnabled, "Portal must be disabled by default for offline safety.")
            Assert.IsTrue(settings.TimeoutSeconds >= 3, "Timeout should be at least 3 seconds.")
            Assert.IsFalse(String.IsNullOrWhiteSpace(settings.BaseUrl))
        End Sub

        <TestMethod>
        Public Sub PortalBridge_ResolveEffectiveTimeoutSeconds_EnforcesRemoteFloorOverLegacyLocalSetting()
            Dim remoteLegacy As New PortalSettings With {
                .BaseUrl = "https://bta-osg-portal.alwaysdata.net",
                .TimeoutSeconds = 10
            }
            Assert.AreEqual(25, PortalBridge.ResolveEffectiveTimeoutSeconds(remoteLegacy))

            Dim loopbackFast As New PortalSettings With {
                .BaseUrl = "http://127.0.0.1:8085",
                .TimeoutSeconds = 5
            }
            Assert.AreEqual(5, PortalBridge.ResolveEffectiveTimeoutSeconds(loopbackFast))

            Dim loopbackTiny As New PortalSettings With {
                .BaseUrl = "http://127.0.0.1:8085",
                .TimeoutSeconds = 1
            }
            Assert.AreEqual(3, PortalBridge.ResolveEffectiveTimeoutSeconds(loopbackTiny))
        End Sub

        <TestMethod>
        Public Async Function PortalBridge_WhenDisabled_ReturnsSafeFallbacksWithoutNetwork() As Task
            Dim settings As New PortalSettings With {
                .PortalEnabled = False,
                .BaseUrl = "http://127.0.0.1:65534"
            }
            Dim bridge As New PortalBridge(settings)

            Dim queue = Await bridge.FetchExternalQueueAsync()
            Assert.IsNotNull(queue)
            Assert.AreEqual(0, queue.Count)

            Dim ack = Await bridge.AcknowledgeImportAsync("COMM-2026-0001-K9X2")
            Assert.IsTrue(ack, "Disabled bridge returns true immediately for ack.")

            Dim push = Await bridge.PushPublicStatusAsync("COMM-2026-0001-K9X2", "Approved", portalRevision:=1)
            Assert.IsTrue(push, "Disabled bridge returns true immediately for status push.")
        End Function

        <TestMethod>
        Public Sub PortalBridge_ParsePortalTimestamp_ConvertsPortalUtcToLocalClock()
            ' The portal emits created_at in UTC with no zone suffix (lib/db.php forces UTC).
            ' The connected import must stamp the same local wall clock the offline import does.
            Dim received = PortalBridge.ParsePortalTimestamp("2026-11-12 01:00:00")

            Assert.AreEqual(DateTimeKind.Local, received.Kind,
                            "The importer must hand the registry a local wall clock, not a raw UTC value.")
            Assert.AreEqual(New DateTime(2026, 11, 12, 1, 0, 0, DateTimeKind.Utc), received.ToUniversalTime(),
                            "The local stamp must denote the same instant the portal recorded.")

            Dim withZone = PortalBridge.ParsePortalTimestamp("2026-11-12T01:00:00Z")
            Assert.AreEqual(New DateTime(2026, 11, 12, 1, 0, 0, DateTimeKind.Utc), withZone.ToUniversalTime(),
                            "An ISO-8601 UTC form must land on the same instant.")
        End Sub

        <TestMethod>
        Public Sub PortalBridge_ParsePortalTimestamp_MalformedFallsBackToLocalNow()
            Dim fallback = PortalBridge.ParsePortalTimestamp("not a timestamp")
            Assert.AreEqual(DateTimeKind.Local, fallback.Kind,
                            "The fallback joins the local wall-clock basis the offline import uses.")
        End Sub

        <TestMethod>
        Public Async Function PortalBridge_AcknowledgeBatchImportAsync_ReturnsTrueOnDisabledPortal() As Task
            Dim settings As New PortalSettings With {.PortalEnabled = False}
            Dim bridge As New PortalBridge(settings)
            Dim result = Await bridge.AcknowledgeBatchImportAsync(New List(Of String) From {"CN-001", "CN-002"})
            Assert.IsTrue(result)
        End Function

        <TestMethod>
        Public Async Function PortalBridge_WhenServerUnreachable_SwallowsExceptionAndReturnsFallback() As Task
            Dim settings As New PortalSettings With {
                .PortalEnabled = True,
                .BaseUrl = "http://127.0.0.1:65534",
                .TimeoutSeconds = 1
            }
            Dim bridge As New PortalBridge(settings)

            ' Must never throw unhandled exception even if endpoint is down
            Dim queue = Await bridge.FetchExternalQueueAsync()
            Assert.IsNotNull(queue)
            Assert.AreEqual(0, queue.Count)
            Assert.IsFalse(bridge.LastQueueFetchSucceeded, "Unreachable portal fetch must record failure so UI does not report Connected (0 pending).")
            Assert.IsFalse(String.IsNullOrWhiteSpace(bridge.LastQueueError), "Unreachable portal fetch must retain failure reason.")

            Dim ack = Await bridge.AcknowledgeImportAsync("COMM-2026-0001-K9X2")
            Assert.IsFalse(ack)

            Dim push = Await bridge.PushPublicStatusAsync("COMM-2026-0001-K9X2", "Approved", portalRevision:=1)
            Assert.IsFalse(push)
        End Function

        Private Class StubResponseHandler
            Inherits HttpMessageHandler

            Private ReadOnly _status As HttpStatusCode
        Private ReadOnly _body As String
            Public LastRequestBody As String

            Public Sub New(status As HttpStatusCode, body As String)
                _status = status
                _body = body
            End Sub

            Protected Overrides Async Function SendAsync(request As HttpRequestMessage, cancellationToken As CancellationToken) As Task(Of HttpResponseMessage)
                If request.Content IsNot Nothing Then LastRequestBody = Await request.Content.ReadAsStringAsync().ConfigureAwait(False)
                Dim resp As New HttpResponseMessage(_status) With {
                    .Content = New StringContent(_body, Encoding.UTF8, "application/json")
                }
                Return resp
            End Function
        End Class

        <TestMethod>
        Public Async Function PortalBridge_FetchExternalQueue_TracksHttpErrorsAndSuccess() As Task
            Dim settings As New PortalSettings With {
                .PortalEnabled = True,
                .BaseUrl = "http://localhost:8085",
                .BridgeKey = "test-key"
            }

            Using unauthorizedClient As New HttpClient(New StubResponseHandler(HttpStatusCode.Unauthorized, "{""success"":false,""error"":""Unauthorized""}"))
                Dim badBridge As New PortalBridge(settings, unauthorizedClient)
                Dim badItems = Await badBridge.FetchExternalQueueAsync()
                Assert.AreEqual(0, badItems.Count)
                Assert.IsFalse(badBridge.LastQueueFetchSucceeded, "HTTP 401 must mark LastQueueFetchSucceeded = False.")
                StringAssert.Contains(badBridge.LastQueueError, "401")
            End Using

            Using okClient As New HttpClient(New StubResponseHandler(HttpStatusCode.OK, "{""success"":true,""items"":[]}"))
                Dim okBridge As New PortalBridge(settings, okClient)
                Dim okItems = Await okBridge.FetchExternalQueueAsync()
                Assert.AreEqual(0, okItems.Count)
                Assert.IsTrue(okBridge.LastQueueFetchSucceeded, "HTTP 200 with success=true must mark LastQueueFetchSucceeded = True.")
                Assert.AreEqual("", okBridge.LastQueueError)
            End Using
        End Function

        <TestMethod>
        Public Sub PortalBridge_BuildEndpointUrl_NormalizesLocalhostToIpv4Loopback()
            Assert.AreEqual("http://127.0.0.1:8085/api/external_queue.php",
                            PortalBridge.BuildEndpointUrl("http://localhost:8085", "/api/external_queue.php"),
                            "Built-in PHP listens on 127.0.0.1; localhost must map to 127.0.0.1 so IPv6 ::1 does not intercept.")
            Assert.AreEqual("https://portal.example.com/api/external_queue.php",
                            PortalBridge.BuildEndpointUrl("https://portal.example.com/", "/api/external_queue.php"))
        End Sub

        <TestMethod>
        Public Sub DocumentService_MapToPublicStatus_CorrectlyProjectsInternalStatuses()
            ' Verification against Spec Section 7 Public Mapping Table
            Assert.AreEqual("Received", DocumentService.MapToPublicStatus("RECEIVED"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("FOR_REVIEW"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("PENDING_REVIEW"))
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("ROUTED"))
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("IN_PROGRESS"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("FOR_REVISION"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("REVISION_REQUESTED"))
            Assert.AreEqual("Approved", DocumentService.MapToPublicStatus("APPROVED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("RELEASED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("FILED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("COMPLETED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("ARCHIVED"))
            Assert.AreEqual("Rejected", DocumentService.MapToPublicStatus("REJECTED"))
            Assert.AreEqual("Cancelled", DocumentService.MapToPublicStatus("CANCELLED"))
            Assert.AreEqual("", DocumentService.MapToPublicStatus(Nothing))
            Assert.AreEqual("", DocumentService.MapToPublicStatus("UNKNOWN_CODE"))
        End Sub

        <TestMethod>
        Public Async Function ImportAck_FailedSharedImport_RemainsPending() As Task
            Dim settings As New PortalSettings With {
                .PortalEnabled = True,
                .BaseUrl = "http://127.0.0.1:65534",
                .TimeoutSeconds = 1
            }
            Dim bridge As New PortalBridge(settings)
            Dim acknowledged = Await bridge.AcknowledgeImportAsync("COMM-2026-0001-NOPE")
            Assert.IsFalse(acknowledged, "A failed acknowledgement must be reported as not acknowledged so it retries.")
        End Function

        <TestMethod>
        Public Async Function PortalBridge_StatusPushRequiresPositiveRevisionAndSendsIt() As Task
            Dim settings As New PortalSettings With {.PortalEnabled = True, .BaseUrl = "http://localhost:8085", .BridgeKey = "test-key"}
            Dim handler As New StubResponseHandler(HttpStatusCode.OK, "{""success"":true}")
            Using client As New HttpClient(handler)
                Dim bridge As New PortalBridge(settings, client)
                Assert.IsFalse(Await bridge.PushPublicStatusAsync("CN-001", "Approved"), "Unversioned fire-and-forget pushes are refused.")
                Assert.IsTrue(Await bridge.PushPublicStatusAsync("CN-001", "Approved", portalRevision:=7))
                StringAssert.Contains(handler.LastRequestBody, """portal_revision"":7")
            End Using
        End Function

        <TestMethod>
        Public Sub WorkflowCompletion_ArchiveReopenAndPortalDownloadUrl_BehaveCorrectly()
            Dim extCn = "COMM-2026-0777-STEP5"
            Dim docId = EmbeddedDB.AddDocument("COMM-STEP5-777", "Communication", "Step 5 Completion & Reopen",
                                               "Requester", "OSG", "UNFILED", "", "", "",
                                               "FOR_REVIEW", "Secretary-General", "INCOMING", SectionNames.Records,
                                               externalControlNumber:=extCn)
            Try
                EmbeddedDB.ApproveDocument(docId, "Secretary-General", "Accepted for processing")
                EmbeddedDB.AddRoutingLog(docId, SectionNames.Records, "Finance Section", "Records Officer", "IN_PROGRESS", "Forwarded for processing", isOffline:=True)
                EmbeddedDB.ReleaseDocument(docId, "Records Officer", "Released to requester")
                Dim releasedDoc = EmbeddedDB.GetDocumentByID(docId)
                Dim releasedSteps = RoutingStepService.GetStepsForDocument(releasedDoc)
                Assert.AreEqual(5, RoutingStepService.GetCurrentStation(releasedSteps).StepNumber)
                Assert.AreEqual(80, RoutingStepService.GetProgressPercentage(releasedSteps))

                EmbeddedDB.ArchiveDocument(docId, "Records Officer", "Filed in Central Archival")
                Dim afterArchive = EmbeddedDB.GetDocumentByID(docId)
                Dim rowAfterArchive = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
                Assert.AreEqual("FILED", rowAfterArchive("CurrentStatus").ToString())
                Dim archivedSteps = RoutingStepService.GetStepsForDocument(afterArchive)
                Assert.AreEqual("COMPLETED", archivedSteps(4).StepStatus, "Step 5 must transition to COMPLETED once filed")
                Assert.AreEqual(100, RoutingStepService.GetProgressPercentage(archivedSteps), "Archiving a RELEASED document must complete Step 5 (100%)")
                EmbeddedDB.ReopenForReview(docId, "Post-release amendment requested", "Secretary-General")
                Dim afterReopen = EmbeddedDB.GetDocumentByID(docId)
                Dim rowAfterReopen = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
                Assert.AreEqual("FOR_REVIEW", rowAfterReopen("CurrentStatus").ToString(), "Manager reopen must move document back to FOR_REVIEW")
                Assert.AreEqual("Secretary-General", afterReopen.AssignedSection)
            Finally
                For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives"}
                    For Each r As System.Data.DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                EmbeddedDB.Save()
            End Try
        End Sub
    End Class
End Namespace
