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

        Public Function PushPublicStatusAsync(controlNumber As String, publicStatus As String, Optional releaseUrl As String = Nothing) As Task(Of Boolean) Implements IPortalBridge.PushPublicStatusAsync
            StatusPushes(controlNumber) = publicStatus
            If Not String.IsNullOrWhiteSpace(releaseUrl) Then
                ReleaseUrlPushes(controlNumber) = releaseUrl
            End If
            Return Task.FromResult(True)
        End Function

        Public Function UploadReleasePdfAsync(controlNumber As String, filePath As String) As Task(Of String) Implements IPortalBridge.UploadReleasePdfAsync
            UploadedPdfs(controlNumber) = filePath
            Dim url = "download.php?cn=" & Uri.EscapeDataString(controlNumber) & "&f=test.pdf&sig=" & New String("a"c, 64)
            ReleaseUrlPushes(controlNumber) = url
            Return Task.FromResult(url)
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

            Dim push = Await bridge.PushPublicStatusAsync("COMM-2026-0001-K9X2", "Approved")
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

            Dim push = Await bridge.PushPublicStatusAsync("COMM-2026-0001-K9X2", "Approved")
            Assert.IsFalse(push)
        End Function

        Private Class StubResponseHandler
            Inherits HttpMessageHandler

            Private ReadOnly _status As HttpStatusCode
            Private ReadOnly _body As String

            Public Sub New(status As HttpStatusCode, body As String)
                _status = status
                _body = body
            End Sub

            Protected Overrides Function SendAsync(request As HttpRequestMessage, cancellationToken As CancellationToken) As Task(Of HttpResponseMessage)
                Dim resp As New HttpResponseMessage(_status) With {
                    .Content = New StringContent(_body, Encoding.UTF8, "application/json")
                }
                Return Task.FromResult(resp)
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
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("FOR_REVISION"))
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("REVISION_REQUESTED"))
            Assert.AreEqual("Approved", DocumentService.MapToPublicStatus("APPROVED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("RELEASED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("FILED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("COMPLETED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("ARCHIVED"))
            Assert.AreEqual("Rejected", DocumentService.MapToPublicStatus("REJECTED"))
            Assert.AreEqual("Rejected", DocumentService.MapToPublicStatus("CANCELLED"))
            Assert.AreEqual("Received", DocumentService.MapToPublicStatus(Nothing))
            Assert.AreEqual("Received", DocumentService.MapToPublicStatus("UNKNOWN_CODE"))
        End Sub

        <TestMethod>
        Public Async Function DocumentService_PushPortalStatusSafe_PushesMappedStatusToBridge() As Task
            Dim fake As New FakePortalBridge()
            DocumentService.PushPortalStatusSafe("LEG-2026-0001-AB23", "APPROVED", fake)
            Await WaitForStatusAsync(fake, "LEG-2026-0001-AB23")
            Assert.IsTrue(fake.StatusPushes.ContainsKey("LEG-2026-0001-AB23"))
            Assert.AreEqual("Approved", fake.StatusPushes("LEG-2026-0001-AB23"))

            DocumentService.PushPortalStatusSafe("LEG-2026-0001-AB23", "RELEASED", fake)
            Await WaitForStatusAsync(fake, "LEG-2026-0001-AB23", "Ready for Release")
            Assert.AreEqual("Ready for Release", fake.StatusPushes("LEG-2026-0001-AB23"))

            DocumentService.PushPortalStatusSafe("LEG-2026-0001-AB23", "FOR_REVISION", fake)
            Await WaitForStatusAsync(fake, "LEG-2026-0001-AB23", "For Processing")
            Assert.AreEqual("For Processing", fake.StatusPushes("LEG-2026-0001-AB23"))

            DocumentService.PushPortalStatusSafe("LEG-2026-0001-AB23", "FOR_REVIEW", fake)
            Await WaitForStatusAsync(fake, "LEG-2026-0001-AB23", "Under Review")
            Assert.AreEqual("Under Review", fake.StatusPushes("LEG-2026-0001-AB23"))
        End Function

        ''' <summary>
        ''' The push is fire-and-forget; a single fixed sleep loses the race on a loaded
        ''' runner, so poll until the mapped status lands (or the budget expires).
        ''' </summary>
        Private Shared Async Function WaitForStatusAsync(fake As FakePortalBridge, controlNumber As String, Optional expectedStatus As String = Nothing, Optional timeoutMs As Integer = 5000) As Task
            Dim deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs)
            While DateTime.UtcNow < deadline
                Dim current As String = Nothing
                If fake.StatusPushes.TryGetValue(controlNumber, current) AndAlso (expectedStatus Is Nothing OrElse current = expectedStatus) Then Return
                Await Task.Delay(25)
            End While
        End Function

        <TestMethod>
        Public Sub DocumentService_PushPortalStatusSafe_WhenEmptyControlNumber_NoOpWithoutError()
            Dim fake As New FakePortalBridge()
            DocumentService.PushPortalStatusSafe("", "APPROVED", fake)
            DocumentService.PushPortalStatusSafe(Nothing, "APPROVED", fake)
            Assert.AreEqual(0, fake.StatusPushes.Count)
        End Sub

        <TestMethod>
        Public Async Function DocumentService_PushPortalStatusSafe_ForwardsOnlySafeHttpsReleaseUrls() As Task
            Dim fake As New FakePortalBridge()

            DocumentService.PushPortalStatusSafe("COMM-2026-0001-AAAA", "FOR_REVIEW", fake, "https://drive.google.com/file/d/abc/view")
            Await WaitForStatusAsync(fake, "COMM-2026-0001-AAAA", "Under Review")
            Assert.IsFalse(fake.ReleaseUrlPushes.ContainsKey("COMM-2026-0001-AAAA"), "Non-release statuses must not expose release_url.")

            DocumentService.PushPortalStatusSafe("COMM-2026-0002-BBBB", "RELEASED", fake, "C:\local\scan.pdf")
            Await WaitForStatusAsync(fake, "COMM-2026-0002-BBBB", "Ready for Release")
            Assert.IsFalse(fake.ReleaseUrlPushes.ContainsKey("COMM-2026-0002-BBBB"), "Local filesystem scan paths must never be sent to the public portal.")

            DocumentService.PushPortalStatusSafe("COMM-2026-0003-CCCC", "RELEASED", fake, "https://drive.google.com/file/d/xyz/view")
            Await WaitForStatusAsync(fake, "COMM-2026-0003-CCCC", "Ready for Release")
            Assert.AreEqual("https://drive.google.com/file/d/xyz/view", fake.ReleaseUrlPushes("COMM-2026-0003-CCCC"))
        End Function

        <TestMethod>
        Public Async Function EmbeddedDB_OfflineRouteDirectiveAndSoftCopyLink_PushPortalStatusAndReleaseUrl() As Task
            Dim prevBridge = AppStartup.PortalBridgeClient
            Dim fake As New FakePortalBridge()
            AppStartup.PortalBridgeClient = fake
            Dim extCn = "FIN-2026-0999-LIVE"
            Dim docId = EmbeddedDB.AddDocument("FIN-TEST-LIVE", "Financial Matter", "Release Link Probe",
                                               "Requester", "OSG", "UNFILED", "", "", "",
                                               "RECEIVED", "Records Officer", "INCOMING", "Finance Section",
                                               externalControlNumber:=extCn)
            Try
                EmbeddedDB.AddRoutingLog(docId, "Records Section", "Finance Section", "Records Officer", "ROUTED", "Forwarded for review", isOffline:=True)
                Await WaitForStatusAsync(fake, extCn, "For Processing")
                Assert.AreEqual("For Processing", fake.StatusPushes(extCn), "Offline routing must push updated milestone status to portal")

                EmbeddedDB.ApproveDocument(docId, "Secretary-General", "Approved for release")
                Await WaitForStatusAsync(fake, extCn, "Approved")
                Assert.AreEqual("Approved", fake.StatusPushes(extCn))

                Dim driveUrl = "https://drive.google.com/file/d/release-doc-999/view"
                EmbeddedDB.UpdateSoftCopyLink(docId, driveUrl, "Records Officer")
                Dim deadline = DateTime.UtcNow.AddMilliseconds(5000)
                While DateTime.UtcNow < deadline AndAlso Not fake.ReleaseUrlPushes.ContainsKey(extCn)
                    Await Task.Delay(25)
                End While
                Assert.AreEqual(driveUrl, fake.ReleaseUrlPushes(extCn), "Attaching a soft-copy link after approval must push release_url to portal")
            Finally
                AppStartup.PortalBridgeClient = prevBridge
                For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives"}
                    For Each r As System.Data.DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                EmbeddedDB.Save()
            End Try
        End Function

        <TestMethod>
        Public Async Function WorkflowCompletion_ArchiveReopenAndPortalDownloadUrl_BehaveCorrectly() As Task
            Assert.AreEqual("download.php?cn=TO-2026-0001&f=doc.pdf&sig=" & New String("a"c, 64),
                            DocumentService.SanitizePublicReleaseUrl("download.php?cn=TO-2026-0001&f=doc.pdf&sig=" & New String("a"c, 64)),
                            "Signed portal download URLs must pass public release sanitization")
            Assert.AreEqual("",
                            DocumentService.SanitizePublicReleaseUrl("C:\scans\secret.pdf"),
                            "Local filesystem paths must never leak to public release URLs")

            Dim prevBridge = AppStartup.PortalBridgeClient
            Dim fake As New FakePortalBridge()
            AppStartup.PortalBridgeClient = fake
            Dim extCn = "COMM-2026-0777-STEP5"
            Dim docId = EmbeddedDB.AddDocument("COMM-STEP5-777", "Communication", "Step 5 Completion & Reopen",
                                               "Requester", "OSG", "UNFILED", "", "", "",
                                               "APPROVED", "Secretary-General", "INCOMING", SectionNames.Records,
                                               externalControlNumber:=extCn)
            Try
                EmbeddedDB.AddRoutingLog(docId, SectionNames.Records, "Office of the Secretary-General", "Records Officer", "FOR_REVIEW", "Returned for additional review", isOffline:=True)
                Dim afterRoute = EmbeddedDB.GetDocumentByID(docId)
                Dim rowAfterRoute = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
                Assert.AreEqual("FOR_REVIEW", rowAfterRoute("CurrentStatus").ToString())
                Assert.AreEqual("Secretary-General", afterRoute.AssignedSection, "FOR_REVIEW routing must update AssignedSection to Secretary-General desk")
                Await WaitForStatusAsync(fake, extCn, "Under Review")

                EmbeddedDB.ApproveDocument(docId, "Secretary-General", "Approved after re-review")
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
                Await WaitForStatusAsync(fake, extCn, "Ready for Release")

                EmbeddedDB.ReopenForReview(docId, "Post-release amendment requested", "Secretary-General")
                Dim afterReopen = EmbeddedDB.GetDocumentByID(docId)
                Dim rowAfterReopen = EmbeddedDB.DataSet.Tables("Documents").Select("DocumentID = " & docId)(0)
                Assert.AreEqual("FOR_REVIEW", rowAfterReopen("CurrentStatus").ToString(), "Manager reopen must move document back to FOR_REVIEW")
                Assert.AreEqual("Secretary-General", afterReopen.AssignedSection)
                Await WaitForStatusAsync(fake, extCn, "Under Review")
            Finally
                AppStartup.PortalBridgeClient = prevBridge
                For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives"}
                    For Each r As System.Data.DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                EmbeddedDB.Save()
            End Try
        End Function
    End Class
End Namespace
