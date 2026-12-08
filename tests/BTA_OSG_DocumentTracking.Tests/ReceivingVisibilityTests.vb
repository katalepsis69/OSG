Option Explicit On
Option Strict On

Imports System.Data
Imports System.Linq
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class ReceivingVisibilityTests
        <DataTestMethod>
        <DataRow("Records Section", "COMM", True)>
        <DataRow("Records Section", "FIN", True)>
        <DataRow("Records Section", "LEG", True)>
        <DataRow("Records Section", "TO", True)>
        <DataRow("Secretariat", "COMM", False)>
        <DataRow("Finance Section", "FIN", False)>
        Public Sub GetVisibleDocuments_LegacyRelease_StaysLiveAndScopedToFinalDesk(office As String, category As String, expected As Boolean)
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser("VISLEGACY", "Legacy Filing Officer", "Administrative Staff", office)
            Dim user = EmbeddedDB.AuthenticateRFID("VISLEGACY")
            Dim docId = EmbeddedDB.AddDocument("VIS-LEGACY", category, "Legacy release visibility",
                                               "Applicant", "Recipient", "UNFILED", "", "", "", "IN_PROGRESS",
                                               "Sending Officer", "INCOMING", "Archived / Released")
            Dim visible = EmbeddedDB.GetVisibleDocuments(user, office)
            Dim row = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(entry) CInt(entry("DocumentID")) = docId))

            row("CurrentStatus") = "RELEASED"

            Assert.AreEqual(expected, visible.Cast(Of DataRowView)().Any(Function(entry) CInt(entry("DocumentID")) = docId))
            Assert.AreEqual("Archived / Released", row("AssignedSection").ToString(), "Visibility must not rewrite custody history.")
            Assert.IsFalse(EmbeddedDB.GetVisibleDocuments(user, SectionNames.Secretariat).
                           Cast(Of DataRowView)().Any(Function(entry) CInt(entry("DocumentID")) = docId))
            row("CurrentStatus") = "FILED"
            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(entry) CInt(entry("DocumentID")) = docId))
        End Sub

        <DataTestMethod>
        <DataRow("")>
        <DataRow("All Sections")>
        <DataRow("Records Section")>
        Public Sub GetVisibleDocuments_SectionFilters_IncludeIncomingAssignedToSenderAndExcludeOtherDesk(sectionFilter As String)
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser("VISDESK", "Receiving Records Officer", "Administrative Staff", SectionNames.Records)
            Dim user = EmbeddedDB.AuthenticateRFID("VISDESK")
            Dim incoming = EmbeddedDB.AddDocument("VIS-DESK-IN", "Regular Communication", "Receiving desk document",
                                                  "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                                  "Sending Officer", "INCOMING", SectionNames.Records)
            Dim other = EmbeddedDB.AddDocument("VIS-DESK-OTHER", "Finance", "Another desk document",
                                               "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                               "Receiving Records Officer", "INCOMING", SectionNames.Finance)

            Dim visible = EmbeddedDB.GetVisibleDocuments(user, sectionFilter)

            Assert.IsTrue(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = incoming))
            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = other))
            Assert.IsFalse(EmbeddedDB.GetVisibleDocuments(user, sectionFilter, assignedStaff:="Receiving Records Officer").
                           Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = incoming),
                           "Assigned to Me remains an optional narrowing filter.")
        End Sub

        <TestMethod>
        Public Sub GetVisibleDocuments_ExplicitOtherSection_CannotOverrideReceivingOffice()
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser("VISSCOPE", "Scoped Records Officer", "Administrative Staff", SectionNames.Records)
            Dim user = EmbeddedDB.AuthenticateRFID("VISSCOPE")
            Dim other = EmbeddedDB.AddDocument("VIS-OVERRIDE", "Finance", "Forbidden other desk",
                                               "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                               "Scoped Records Officer", "INCOMING", SectionNames.Finance)

            Dim visible = EmbeddedDB.GetVisibleDocuments(user, SectionNames.Finance)

            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = other))
        End Sub

        <DataTestMethod>
        <DataRow("Finance Section", "Cashier / Disbursing Unit", "Finance")>
        <DataRow("Cashier / Disbursing Unit", "Finance Section", "Finance")>
        <DataRow("Office of the Secretary-General", "Secretary-General", "Regular Communication")>
        <DataRow("Secretary-General", "Office of the Secretary-General", "Regular Communication")>
        <DataRow("Office of the Parliament Secretary", "Office of the Secretary-General", "Regular Communication")>
        <DataRow("OPSEC", "Office of the Parliament Secretary", "Regular Communication")>
        Public Sub GetVisibleDocuments_RoutingOfficeAliases_StayVisibleInLiveView(office As String, routedOffice As String, category As String)
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser("VISALIAS", "Alias Receiving Officer", "Administrative Staff", office)
            Dim user = EmbeddedDB.AuthenticateRFID("VISALIAS")
            Dim docId = EmbeddedDB.AddDocument("VIS-ALIAS", category, "Office alias routing",
                                               "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                               "Sending Officer", "INCOMING", SectionNames.Secretariat)
            Dim other = EmbeddedDB.AddDocument("VIS-ALIAS-OTHER", category, "Other office alias routing",
                                               "Applicant", "Recipient", "UNFILED", "", "", "", "RECEIVED",
                                               "Alias Receiving Officer", "INCOMING", SectionNames.Records)
            Dim visible = EmbeddedDB.GetVisibleDocuments(user, office)
            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = docId))

            Dim document = EmbeddedDB.DataSet.Tables("Documents").Rows.Find(docId)
            document("AssignedSection") = routedOffice

            Assert.IsTrue(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = docId),
                          "A view created before routing must include equivalent office names when the row changes.")
            Assert.IsFalse(visible.Cast(Of DataRowView)().Any(Function(row) CInt(row("DocumentID")) = other))
        End Sub

        <DataTestMethod>
        <DataRow(SectionNames.Records, SectionNames.Finance, "Finance")>
        <DataRow(SectionNames.Secretariat, SectionNames.Legislative, "Legislative")>
        <DataRow(SectionNames.Legislative, SectionNames.Secretariat, "Regular Communication")>
        <DataRow(SectionNames.Finance, SectionNames.Secretariat, "Regular Communication")>
        Public Sub GetVisibleDocuments_CreatorOfficeRetainsVisibility_AcrossAllCreatingSections(creatorOffice As String, routedOffice As String, category As String)
            EmbeddedDB.Initialize()
            EmbeddedDB.ResetTerminalLockout()
            EmbeddedDB.AddUser("VISCREAT1", "Creator Clerk", creatorOffice, creatorOffice)
            EmbeddedDB.AddUser("VISTARG1", "Target Clerk", routedOffice, routedOffice)
            Dim unrelatedOffice = If(creatorOffice = SectionNames.Finance OrElse routedOffice = SectionNames.Finance, SectionNames.Legislative, SectionNames.Finance)
            If unrelatedOffice = creatorOffice OrElse unrelatedOffice = routedOffice Then unrelatedOffice = SectionNames.Records
            EmbeddedDB.AddUser("VISUNREL1", "Unrelated Clerk", unrelatedOffice, unrelatedOffice)
            Dim docId As Integer = 0
            Try
                Dim creatorUser = EmbeddedDB.AuthenticateRFID("VISCREAT1")
                Dim targetUser = EmbeddedDB.AuthenticateRFID("VISTARG1")
                Dim unrelatedUser = EmbeddedDB.AuthenticateRFID("VISUNREL1")
                Dim creatorId = CInt(creatorUser("UserID"))

                docId = EmbeddedDB.AddDocument("VIS-CREATOR-" & Guid.NewGuid().ToString("N").Substring(0, 6), category,
                                               "Cross-section creator visibility probe", "Applicant", "Recipient",
                                               "CAB-1", "S-1", "BOX-1", "", "FOR_REVIEW", "Creator Clerk",
                                               "INCOMING", routedOffice, createdByUserId:=creatorId, createdByOffice:=creatorOffice)

                Assert.IsTrue(EmbeddedDB.GetVisibleDocuments(creatorUser).Cast(Of DataRowView)().Any(Function(r) CInt(r("DocumentID")) = docId),
                              "Creating office must retain visibility on documents it registered.")
                Assert.IsTrue(EmbeddedDB.GetVisibleDocuments(creatorUser, creatorOffice).Cast(Of DataRowView)().Any(Function(r) CInt(r("DocumentID")) = docId),
                              "Pinned dashboard section filter for the creating office must still show its registered document.")
                Assert.IsTrue(EmbeddedDB.GetVisibleDocuments(targetUser).Cast(Of DataRowView)().Any(Function(r) CInt(r("DocumentID")) = docId),
                              "Assigned target office must still receive visibility.")
                Assert.IsFalse(EmbeddedDB.GetVisibleDocuments(unrelatedUser).Cast(Of DataRowView)().Any(Function(r) CInt(r("DocumentID")) = docId),
                               "Unrelated section must remain isolated.")
            Finally
                For Each tableName In {"Documents", "RoutingLogs", "Movements"}
                    For Each r As DataRow In EmbeddedDB.DataSet.Tables(tableName).Select("DocumentID = " & docId)
                        r.Delete()
                    Next
                Next
                For Each r As DataRow In EmbeddedDB.DataSet.Tables("Users").Select("FullName IN ('Creator Clerk', 'Target Clerk', 'Unrelated Clerk')")
                    r.Delete()
                Next
                EmbeddedDB.Save()
            End Try
        End Sub
    End Class
End Namespace
