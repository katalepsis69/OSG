Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Threading.Tasks
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class DocumentRestrictionTests

        <TestMethod>
        Public Sub SetDocumentRestriction_MarksRestrictedRequiresReason_AndLogsAudit()
            EmbeddedDB.Initialize()
            Dim docId = EmbeddedDB.AddDocument("COMM-REST-001", "Regular Communication", "Confidential Executive Memo",
                                               "Internal Office", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "FOR_REVIEW", "Records Officer", "INCOMING", SectionNames.SGOffice,
                                               externalControlNumber:="COMM-2026-8101-REST", isOffline:=True)
            Try
                Dim blankThrew As Boolean = False
                Try
                    EmbeddedDB.SetDocumentRestriction(docId, True, "   ", "Secretary-General", 1)
                Catch ex As ArgumentException
                    blankThrew = True
                End Try
                Assert.IsTrue(blankThrew, "Marking a document restricted must require a reason.")

                EmbeddedDB.SetDocumentRestriction(docId, True, "Contains sealed executive session minutes.", "Secretary-General", 1)

                Dim doc = EmbeddedDB.GetDocumentByID(docId)
                Assert.IsNotNull(doc)
                Assert.IsTrue(doc.IsRestricted)
                Assert.AreEqual("Contains sealed executive session minutes.", doc.RestrictionReason)

                Dim auditRows = EmbeddedDB.DataSet.Tables("AuditTrail").Select("ActionType = 'DOCUMENT_RESTRICTED'")
                Assert.IsTrue(auditRows.Length > 0, "Restricting a document must append an audit trail entry.")
            Finally
                CleanupDocument(docId)
            End Try
        End Sub

        <TestMethod>
        Public Async Function UploadReleasePdf_RestrictedDocument_IsRefused() As Task
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortalEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousBridge = AppStartup.PortalBridgeClient
            Dim docId As Integer = 0
            Dim extCn = "COMM-2026-8102-BLK1"
            Try
                EmbeddedDB.Initialize()
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = True
                Dim bridge As New FakePortalBridge()
                AppStartup.PortalBridgeClient = bridge

                docId = EmbeddedDB.AddDocument("COMM-REST-002", "Regular Communication", "Restricted Personnel File",
                                               "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "RELEASED", "Records Officer", "INCOMING", SectionNames.Records,
                                               externalControlNumber:=extCn, isOffline:=True)
                EmbeddedDB.SetDocumentRestriction(docId, True, "Protected personnel record.", "Records Officer", 2)

                Dim coordinator As New DesktopDataCoordinator(False)
                Dim refused As Boolean = False
                Try
                    Await coordinator.UploadReleasePdfWithSyncAsync(extCn, "restricted.pdf")
                Catch ex As InvalidOperationException
                    refused = True
                End Try

                Assert.IsTrue(refused, "Uploading a release PDF for a restricted document must be refused.")
                Assert.IsFalse(bridge.UploadedPdfs.ContainsKey(extCn), "Restricted document PDF must never reach the portal bridge.")
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortalEnabled
                AppStartup.PortalBridgeClient = previousBridge
                CleanupDocument(docId)
            End Try
        End Function

        <TestMethod>
        Public Async Function RejectAsProhibited_MarksRestricted_AndEnqueuesSafePortalNotice() As Task
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim previousPortalEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousBridge = AppStartup.PortalBridgeClient
            Dim docId As Integer = 0
            Dim extCn = "COMM-2026-8103-PRHB"
            Try
                EmbeddedDB.Initialize()
                EmbeddedDB.DataSet.Tables("PortalOutbox").Clear()
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = True
                Dim bridge As New FakePortalBridge()
                AppStartup.PortalBridgeClient = bridge

                docId = EmbeddedDB.AddDocument("COMM-REST-003", "Regular Communication", "Request for Sealed Session Notes",
                                               "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "FOR_REVIEW", "Secretary-General", "INCOMING", SectionNames.SGOffice,
                                               externalControlNumber:=extCn, isOffline:=True)

                Dim internalNote = "Internal confidential note: executive committee closed session #42."
                EmbeddedDB.RejectProhibitedDocument(docId, "Secretary-General", internalNote, 1)

                Dim doc = EmbeddedDB.GetDocumentByID(docId)
                Assert.IsNotNull(doc)
                Assert.AreEqual("REJECTED", doc.CurrentStatusCode)
                Assert.IsTrue(doc.IsRestricted)
                Assert.AreEqual(internalNote, doc.RestrictionReason)

                Dim coordinator As New DesktopDataCoordinator(False)
                Dim delivered = Await coordinator.PushPortalStatusOutboxAsync()
                Assert.AreEqual(1, delivered)
                Assert.IsTrue(bridge.RestrictedPushes.ContainsKey(extCn) AndAlso bridge.RestrictedPushes(extCn), "Portal status push must carry is_restricted = True.")
                Assert.IsTrue(bridge.PublicNoticePushes.ContainsKey(extCn) AndAlso Not String.IsNullOrWhiteSpace(bridge.PublicNoticePushes(extCn)), "Portal push must include a safe public notice.")
                Assert.IsFalse(bridge.PublicNoticePushes(extCn).Contains("committee closed session #42"), "Internal rejection remarks must never leak in public_notice.")
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
                AppSettings.Instance.PortalSettings.PortalEnabled = previousPortalEnabled
                AppStartup.PortalBridgeClient = previousBridge
                CleanupDocument(docId)
            End Try
        End Function

        <TestMethod>
        Public Sub RestrictedDocument_ReleaseDoesNotEnqueueReadyForReleaseOrPromptPortalUpload()
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim docId As Integer = 0
            Dim extCn = "COMM-2026-8104-NOREL"
            Try
                EmbeddedDB.Initialize()
                EmbeddedDB.DataSet.Tables("PortalOutbox").Clear()
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False

                docId = EmbeddedDB.AddDocument("COMM-REST-004", "Regular Communication", "Restricted Internal Release",
                                               "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "",
                                               "IN_PROGRESS", "Records Officer", "INCOMING", SectionNames.Records,
                                               externalControlNumber:=extCn, isOffline:=True)
                EmbeddedDB.SetDocumentRestriction(docId, True, "Confidential internal memo.", "Records Officer", 2)
                EmbeddedDB.ReleaseDocument(docId, "Records Officer", "Released internally only")

                Dim pending = EmbeddedDB.GetPendingPortalOutbox()
                Assert.IsFalse(pending.Exists(Function(e) e.Item2 = extCn AndAlso e.Item3 = "Ready for Release"),
                               "Restricted document must never enqueue Ready for Release into the portal outbox.")
                Assert.IsFalse(FormDocumentDetail.ShouldAutoPromptSoftCopyOnRelease(extCn, "", isRestricted:=True),
                               "Restricted document must not auto-prompt portal soft-copy upload on release.")
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
                CleanupDocument(docId)
            End Try
        End Sub

        Private Shared Sub CleanupDocument(docId As Integer)
            If docId <= 0 Then Return
            For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives", "PortalOutbox"}
                If EmbeddedDB.DataSet.Tables.Contains(tableName) Then
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                End If
            Next
            EmbeddedDB.Save()
        End Sub
    End Class
End Namespace
