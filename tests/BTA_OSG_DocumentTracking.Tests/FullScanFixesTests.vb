Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class FullScanFixesTests

        <TestMethod>
        Public Sub DirectivesMirrorSql_SelectsDirectiveAssignedToNotIssuer()
            Dim sql = DesktopDataCoordinator.SqlFor("Directives")
            Assert.IsTrue(sql.Contains("ad.AssignedTo"), "Directives mirror must read AssignedTo from tbl_ActionDirectives, not IssuedByUserID.")
        End Sub

        <TestMethod>
        Public Sub DatabaseProvisioner_EmbeddedMigration017ExistsAndCatalogResolves()
            Using stream = GetType(DatabaseProvisioner).Assembly.GetManifestResourceStream("osgsql.017_add_directive_assignee.sql")
                Assert.IsNotNull(stream, "Migration 017 must be embedded as osgsql.017_add_directive_assignee.sql.")
            End Using

            Assert.AreEqual(DatabaseProvisioner.AppDatabaseName, DatabaseProvisioner.ResolveTargetCatalog("Server=.;Database=master;"))
            Assert.AreEqual("CustomOsgDb", DatabaseProvisioner.ResolveTargetCatalog("Server=.;Database=CustomOsgDb;"))
            Assert.AreEqual("ExplicitDb", DatabaseProvisioner.ResolveTargetCatalog("Server=.;Database=CustomOsgDb;", "ExplicitDb"))
        End Sub

        <TestMethod>
        Public Sub Program_RemoveSelfCheckBadges_RemovesMaskedAndHashedBadges()
            EmbeddedDB.Initialize()
            EmbeddedDB.AddUser("SELFCHKSG9", "Self-Check Secretary-General", "Secretary-General", "Office of the Secretary-General")
            EmbeddedDB.AddUser("SELFCHKDK9", "Self-Check Clerk", "Administrative Staff", "Records Section")

            Program.RemoveSelfCheckBadges("SELFCHKSG9", "SELFCHKDK9")

            Assert.IsNull(EmbeddedDB.AuthenticateRFID("SELFCHKSG9"), "Self-check badge must be deleted cleanly even when stored masked + hashed.")
            Assert.IsNull(EmbeddedDB.AuthenticateRFID("SELFCHKDK9"), "Self-check desk badge must be deleted cleanly even when stored masked + hashed.")
        End Sub

        <TestMethod>
        Public Sub Program_OperatorWarningSink_FlushesBufferedWarningsOnAttach()
            Dim originalSink = Program.OperatorWarningSink
            Try
                Program.OperatorWarningSink = Nothing
                Program.ReportOperatorWarning("Startup seal notice")

                Dim delivered As New List(Of String)()
                Program.OperatorWarningSink = Sub(msg) delivered.Add(msg)

                Assert.IsTrue(delivered.Contains("Startup seal notice"), "Startup warnings emitted before FormMain attaches must flush to the sink.")
            Finally
                Program.OperatorWarningSink = originalSink
            End Try
        End Sub

        <TestMethod>
        Public Sub FormConnect_AuthorizeSetupBadge_RejectsLockedAndNonAdminBadges()
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()

            EmbeddedDB.AddUser("LOCKADMIN1", "Locked Admin", "System Administrator", "Office of the Secretary-General")
            Dim lockedRow = EmbeddedDB.AuthenticateRFID("LOCKADMIN1")
            Assert.IsNotNull(lockedRow)
            lockedRow("IsLocked") = True

            Dim lockedAuth = FormConnect.AuthorizeSetupBadge("LOCKADMIN1")
            Assert.IsFalse(lockedAuth.Authorized, "Locked SYSADMIN badge must not authorize station setup.")

            EmbeddedDB.AddUser("CLERK00099", "Regular Clerk", "Administrative Staff", "Records Section")
            Dim clerkAuth = FormConnect.AuthorizeSetupBadge("CLERK00099")
            Assert.IsFalse(clerkAuth.Authorized, "Non-SYSADMIN badge must not authorize station setup.")

            EmbeddedDB.AddUser("REALADM099", "Active Admin", "System Administrator", "Office of the Secretary-General")
            Dim adminAuth = FormConnect.AuthorizeSetupBadge("REALADM099")
            Assert.IsTrue(adminAuth.Authorized, "Active unlocked SYSADMIN badge must authorize station setup.")
        End Sub

        <TestMethod>
        Public Sub DesktopDataCoordinator_OfflineFallbacks_AttributeStaffUserId()
            EmbeddedDB.Initialize()
            Dim staffId As Integer = 42
            Dim staffName As String = "Attributable Officer"
            Dim coordinator As New DesktopDataCoordinator(False)
            Dim docId = EmbeddedDB.AddDocument(EmbeddedDB.GenerateDocCode("Finance"), "Finance", "Offline Attribution Probe",
                                                "Origin", "Finance Section", "CAB-A", "S-1", "BOX-01", "", "FOR_REVIEW",
                                                staffName, "INCOMING", "Finance Section", isOffline:=True, createdByUserId:=staffId)

            coordinator.RouteDocument(docId, "Finance Section", "Records Section", "ROUTED", "Hand-off", staffName, staffId)
            coordinator.ApplyDirective(docId, "For Immediate Action", staffName, "Review today", staffName, staffId)
            coordinator.MoveStorage(docId, "CAB-A|S-1|BOX-01", "CAB-B|S-2|BOX-02", "Shelf transfer", staffName, staffId)
            coordinator.RequestRevision(docId, "Missing attachment", "Finance Section", staffName, staffId)
            coordinator.ResubmitDocument(docId, staffName, "Attached missing sheet", staffId)
            coordinator.ApproveDocument(docId, staffName, "Approved for release", staffId)
            coordinator.ReleaseDocument(docId, staffName, "Released to requester", staffId)

            Dim routingRows = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId)
            Assert.IsTrue(routingRows.Length >= 5)
            For Each r In routingRows
                Assert.AreEqual(staffId, CInt(r("RoutedByUserID")), "Every offline routing log must preserve staffUserId.")
            Next

            Dim dirRows = EmbeddedDB.DataSet.Tables("Directives").Select("DocumentID = " & docId)
            Assert.IsTrue(dirRows.Length >= 2)
            For Each r In dirRows
                Assert.AreEqual(staffId, CInt(r("IssuedByUserID")), "Every offline directive must preserve staffUserId.")
            Next

            Dim moveRows = EmbeddedDB.DataSet.Tables("Movements").Select("DocumentID = " & docId)
            Assert.IsTrue(moveRows.Length >= 2)
            For Each r In moveRows
                Assert.AreEqual(staffId, CInt(r("MovedByUserID")), "Every offline storage movement must preserve staffUserId.")
            Next
        End Sub

        <TestMethod>
        Public Sub DatabaseProvisioner_BuildEnsureTcpEnabledSql_UsesValidSqlRegistryKeys()
            Dim sql = DatabaseProvisioner.BuildEnsureTcpEnabledSql()
            Assert.IsFalse(sql.Contains("SuperSocket.NetLib"), "Typo key SuperSocket.NetLib must not be used; real key is SuperSocketNetLib.")
            Assert.IsTrue(sql.Contains("SuperSocketNetLib\Tcp'"), "Must enable TCP under SuperSocketNetLib\Tcp.")
            Assert.IsTrue(sql.Contains("SuperSocketNetLib\Tcp\IPAll"), "Static TcpPort=1433 must be written to SuperSocketNetLib\Tcp\IPAll.")
        End Sub

        <TestMethod>
        Public Sub NetworkPrep_PrepScript_SetsSqlServerServiceStartupAutomatic()
            Assert.IsTrue(NetworkPrep.PrepScript.Contains("Set-Service -Name $svc.Name -StartupType Automatic"),
                          "SQL Server service startup must be set to Automatic so reboots do not leave client workstations offline.")
        End Sub
    End Class
End Namespace
