Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Reflection
Imports System.Threading.Tasks
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class PortalIntakeRecoveryTests
        <TestMethod>
        Public Async Function PortalQueue_LocalImport_HidesDuplicateUntilSqlConfirmationThenAcknowledges() As Task
            Dim previousBridge = AppStartup.PortalBridgeClient
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Try
                Program.IsDatabaseConnected = False
                AppSettings.Instance.DatabaseSettings.UseSqlServer = True
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Dim bridge As New FakePortalBridge()
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "QUEUE-LOCAL"})
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "QUEUE-NEW"})
                AppStartup.PortalBridgeClient = bridge
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument("QUEUE-LOCAL-DOC", "Regular Communication", "Offline portal import",
                                                       "Public Portal", SectionNames.SGOffice, "UNFILED", "", "", "", "RECEIVED",
                                                       "Importer", "INCOMING", SectionNames.Secretariat,
                                                       externalControlNumber:="QUEUE-LOCAL", isOffline:=True)
                    Dim pending = Await Reconcile(main, Await bridge.FetchExternalQueueAsync())
                    Assert.AreEqual(1, pending.Count)
                    Assert.AreEqual("QUEUE-NEW", pending(0).ControlNumber)
                    Assert.AreEqual(2, (Await bridge.FetchExternalQueueAsync()).Count,
                                    "A local-only document must remain available remotely until SQL confirms registration.")
                    main.UpdatePortalIntakeBadgeAndQueue(Await bridge.FetchExternalQueueAsync())
                    Dim displayed = DirectCast(GetType(FormMain).GetField("_portalSubmissions", BindingFlags.Instance Or BindingFlags.NonPublic).GetValue(main), List(Of PortalSubmission))
                    Assert.AreEqual(1, displayed.Count, "A stale queue response must not restore an already imported document.")
                    Assert.AreEqual("QUEUE-NEW", displayed(0).ControlNumber)
                    Dim row = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
                    Assert.IsTrue(CBool(row("IsNewOfflineRecord")))
                    Assert.IsTrue(CBool(row("PendingSync")))
                    Assert.AreEqual("RECEIVED", row("CurrentStatus").ToString())

                    row("IsNewOfflineRecord") = False
                    row("PendingSync") = False
                    pending = Await Reconcile(main, Await bridge.FetchExternalQueueAsync())
                    Assert.AreEqual(1, pending.Count)
                    Dim remotePending = Await bridge.FetchExternalQueueAsync()
                    Assert.AreEqual(1, remotePending.Count)
                    Assert.AreEqual("QUEUE-NEW", remotePending(0).ControlNumber)
                    Assert.AreEqual("RECEIVED", EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)("CurrentStatus").ToString())
                End Using
            Finally
                AppStartup.PortalBridgeClient = previousBridge
                Program.IsDatabaseConnected = previousConnected
                AppSettings.Instance.PortalSettings.PortalEnabled = previousEnabled
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
            End Try
        End Function

        <TestMethod>
        Public Async Function PortalQueue_ConfirmedImport_RetriesFailedAcknowledgementWithoutDuplicateRegistration() As Task
            Dim previousBridge = AppStartup.PortalBridgeClient
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Try
                Program.IsDatabaseConnected = False
                AppSettings.Instance.DatabaseSettings.UseSqlServer = True
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Dim bridge As New FakePortalBridge With {.ImportAcknowledgementSucceeds = False}
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "QUEUE-RETRY"})
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "QUEUE-OTHER"})
                AppStartup.PortalBridgeClient = bridge
                Using main As New FormMain()
                    Dim docId = EmbeddedDB.AddDocument("QUEUE-RETRY-DOC", "Regular Communication", "Confirmed portal import",
                                                       "Public Portal", SectionNames.SGOffice, "UNFILED", "", "", "", "FOR_REVIEW",
                                                       "Importer", "INCOMING", "Secretary-General",
                                                       externalControlNumber:="QUEUE-RETRY", isOffline:=False)
                    Dim pending = Await Reconcile(main, Await bridge.FetchExternalQueueAsync())
                    Assert.AreEqual(1, pending.Count, "An already imported document must not be offered for registration again.")
                    Assert.AreEqual("QUEUE-OTHER", pending(0).ControlNumber)
                    Assert.AreEqual(2, (Await bridge.FetchExternalQueueAsync()).Count)

                    bridge.ImportAcknowledgementSucceeds = True
                    pending = Await Reconcile(main, Await bridge.FetchExternalQueueAsync())
                    Assert.AreEqual(1, pending.Count)
                    Dim remotePending = Await bridge.FetchExternalQueueAsync()
                    Assert.AreEqual(1, remotePending.Count, "A later successful acknowledgement must clear the remote pending queue.")
                    Assert.AreEqual("QUEUE-OTHER", remotePending(0).ControlNumber)
                    Assert.AreEqual(1, EmbeddedDB.DataSet.Tables("Documents").Select("ExternalControlNumber = 'QUEUE-RETRY'").Length)
                    Assert.AreEqual("FOR_REVIEW", EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)("CurrentStatus").ToString(),
                                    "Acknowledging import must preserve the document and its progress.")
                    Assert.AreEqual(1, (Await Reconcile(main, Await bridge.FetchExternalQueueAsync())).Count)
                End Using
            Finally
                AppStartup.PortalBridgeClient = previousBridge
                Program.IsDatabaseConnected = previousConnected
                AppSettings.Instance.PortalSettings.PortalEnabled = previousEnabled
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
            End Try
        End Function

        <TestMethod>
        Public Async Function PortalQueue_DemoModeImport_AcknowledgesWithoutSqlServer() As Task
            Dim previousBridge = AppStartup.PortalBridgeClient
            Dim previousConnected = Program.IsDatabaseConnected
            Dim previousEnabled = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim previousUseSql = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim docId As Integer = 0
            Try
                EmbeddedDB.Initialize()
                Program.IsDatabaseConnected = False
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = True
                Dim bridge As New FakePortalBridge()
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "DEMO-LOCAL"})
                bridge.Queue.Add(New PortalSubmission With {.ControlNumber = "DEMO-NEW"})
                AppStartup.PortalBridgeClient = bridge
                Using main As New FormMain()
                    docId = EmbeddedDB.AddDocument("DEMO-LOCAL-DOC", "Regular Communication", "Demo mode portal import",
                                                   "Public Portal Intake", SectionNames.SGOffice, "UNFILED", "", "", "", "RECEIVED",
                                                   "Importer", "INCOMING", SectionNames.Secretariat,
                                                   externalControlNumber:="DEMO-LOCAL", isOffline:=True)
                    Dim pending = Await Reconcile(main, Await bridge.FetchExternalQueueAsync())
                    Assert.AreEqual(1, pending.Count)
                    Assert.AreEqual("DEMO-NEW", pending(0).ControlNumber)
                    Assert.IsTrue(bridge.AcknowledgedNumbers.Contains("DEMO-LOCAL"), "Demo mode imports must acknowledge on the portal without SQL Server.")
                    Assert.AreEqual(1, (Await bridge.FetchExternalQueueAsync()).Count)
                End Using
            Finally
                AppStartup.PortalBridgeClient = previousBridge
                Program.IsDatabaseConnected = previousConnected
                AppSettings.Instance.PortalSettings.PortalEnabled = previousEnabled
                AppSettings.Instance.DatabaseSettings.UseSqlServer = previousUseSql
                If docId > 0 Then
                    For Each tableName In {"Documents", "RoutingLogs", "Movements", "Directives"}
                        For Each r As System.Data.DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                            r.Delete()
                        Next
                    Next
                    EmbeddedDB.Save()
                End If
            End Try
        End Function

        Private Shared Function Reconcile(main As FormMain, items As List(Of PortalSubmission)) As Task(Of List(Of PortalSubmission))
            Dim method = GetType(FormMain).GetMethod("ReconcilePortalQueueAsync", BindingFlags.Instance Or BindingFlags.NonPublic)
            Assert.IsNotNull(method, "Queue refresh must reconcile submissions already present in the registry.")
            Return DirectCast(method.Invoke(main, New Object() {items}), Task(Of List(Of PortalSubmission)))
        End Function
    End Class
End Namespace
