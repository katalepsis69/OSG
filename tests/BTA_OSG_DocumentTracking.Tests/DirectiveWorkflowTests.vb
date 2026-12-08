Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Threading.Tasks
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class DirectiveWorkflowTests
        <TestMethod>
        Public Sub DocumentService_AutoRoutesCategoryToResponsibleSection()
            Assert.AreEqual("Secretariat", DocumentService.GetDefaultSectionForCategory("REG_COMM"))
            Assert.AreEqual("Secretariat", DocumentService.GetDefaultSectionForCategory("COMM"))
            Assert.AreEqual("Legislative Section", DocumentService.GetDefaultSectionForCategory("LEG"))
            Assert.AreEqual("Finance Section", DocumentService.GetDefaultSectionForCategory("FIN"))
            Assert.AreEqual("Secretariat", DocumentService.GetDefaultSectionForCategory("TRAVEL"))
            Assert.AreEqual("Regular Communication", DocumentService.CategoryDisplayName("COMM"))
            Assert.AreEqual("Legislative", DocumentService.CategoryDisplayName("LEG"))
            Assert.AreEqual("Finance", DocumentService.CategoryDisplayName("FIN"))
            Assert.AreEqual("Regular Communication", DocumentService.CategoryDisplayName("TO"))
        End Sub

        <TestMethod>
        Public Sub EmbeddedDB_GetVisibleDocuments_CategoryFilter_AcceptsPortalCodes()
            ' Offline portal imports have historically stored the raw portal category code
            ' (COMM/LEG/FIN/TO) while the dashboard filter carries the display name. An
            ' exact DocType comparison hid those rows under every category filter.
            EmbeddedDB.Initialize()
            EmbeddedDB.AddUser("TESTCATALIAS1", "Category Alias Probe", "Secretary-General", "Office of the Secretary-General")
            Dim user = EmbeddedDB.AuthenticateRFID("TESTCATALIAS1")
            Assert.IsNotNull(user)

            Dim stamp = Guid.NewGuid().ToString("N").Substring(0, 8)
            Dim cases As (Code As String, Display As String, Title As String)() = {
                ("COMM", "Regular Communication", "Portal COMM alias " & stamp),
                ("LEG", "Legislative", "Portal LEG alias " & stamp),
                ("FIN", "Finance", "Portal FIN alias " & stamp)
            }
            For Each item In cases
                EmbeddedDB.AddDocument("ALIAS-" & item.Code & "-" & stamp, item.Code, item.Title, "Public Portal Intake", SectionNames.SGOffice,
                                       "UNFILED", "", "", "", "RECEIVED", "Category Alias Probe", "INCOMING", SectionNames.Secretariat, isOffline:=True)
            Next
            EmbeddedDB.AddDocument("ALIAS-TO-" & stamp, "TO", "Portal TO alias " & stamp, "Public Portal Intake", SectionNames.SGOffice,
                                   "UNFILED", "", "", "", "RECEIVED", "Category Alias Probe", "INCOMING", SectionNames.Secretariat, isOffline:=True)

            For Each item In cases
                Dim filtered = EmbeddedDB.GetVisibleDocuments(user, "", item.Display)
                Assert.IsTrue(filtered.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = item.Title),
                              "The " & item.Display & " filter must include rows stored with portal code " & item.Code & ".")
                For Each other In cases
                    If other.Code = item.Code Then Continue For
                    Assert.IsFalse(filtered.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = other.Title),
                                   "The " & item.Display & " filter must not include " & other.Code & " rows.")
                Next
            Next
            Dim commFiltered = EmbeddedDB.GetVisibleDocuments(user, "", "Regular Communication")
            Assert.IsTrue(commFiltered.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = "Portal TO alias " & stamp))
        End Sub

        <TestMethod>
        Public Sub DefaultSectionForCategory_AlwaysReturnsAListedDesk()
            ' The mapper, the filter combos, and the analytics seeding share
            ' SectionNames.DeskNames; a new desk must be added there, not just here.
            Dim codes As String() = {"REG_COMM", "COMMUNICATION", "REGULAR COMMUNICATION", "LEG", "LEGISLATIVE", "FIN", "FINANCE", "TRAVEL", "TRAVEL ORDER", "TO", "", Nothing, "SOMETHING NEW"}
            For Each code In codes
                Dim section = DocumentService.GetDefaultSectionForCategory(code)
                Assert.IsTrue(Array.IndexOf(SectionNames.DeskNames, section) >= 0,
                              "Category """ & If(code, "<null>") & """ must land on a listed desk, got """ & section & """.")
            Next
        End Sub

        <TestMethod>
        Public Sub DirectiveDisplayNames_EveryEntryMapsExceptImmediate()
            For Each name In DesktopDataCoordinator.DirectiveDisplayNames
                Dim code = DesktopDataCoordinator.DirectiveCodeFor(name)
                If name = DesktopDataCoordinator.DirectiveNameImmediate Then
                    Assert.AreEqual("IMMEDIATE_ACTION", code, "The immediate entry maps to the no-side-effect type.")
                Else
                    Assert.AreNotEqual("IMMEDIATE_ACTION", code, "Every other canonical name must map to its seeded type, not the fallback.")
                End If
            Next
        End Sub

        <TestMethod>
        Public Sub EmbeddedDB_FullRevisionLoop_TransitionsCorrectly()
            EmbeddedDB.Initialize()
            Dim docCode = EmbeddedDB.GenerateDocCode("Regular Communication")
            Dim docId = EmbeddedDB.AddDocument(docCode, "Regular Communication", "Test Communication Flow", "Ministry of Transportation", "Office of the Secretary-General", "CAB-A", "S-1", "BOX-01", "", "FOR_REVIEW", "Amina T. Macacua", "INCOMING", "Secretariat")

            Dim dt = EmbeddedDB.DataSet.Tables("Documents")
            Dim rows = dt.Select("DocumentID = " & docId)
            Assert.AreEqual(1, rows.Length)
            Assert.AreEqual("FOR_REVIEW", rows(0)("CurrentStatus").ToString())
            Assert.AreEqual("Secretariat", rows(0)("AssignedSection").ToString())

            ' Sec Gen requests revision
            EmbeddedDB.RequestRevision(docId, "Please append Section 4 Annex B documentation.", "Secretariat", "Prof. Ali B. Pangalian")
            rows = dt.Select("DocumentID = " & docId)
            Assert.AreEqual("FOR_REVISION", rows(0)("CurrentStatus").ToString())
            Assert.AreEqual("Secretariat", rows(0)("AssignedSection").ToString())
            Assert.IsTrue(rows(0)("RevisionPunchlist").ToString().Contains("Section 4 Annex B"))

            ' Secretariat resubmits
            EmbeddedDB.ResubmitDocument(docId, "Amina T. Macacua", "Annex B appended as requested.")
            rows = dt.Select("DocumentID = " & docId)
            Assert.AreEqual("FOR_REVIEW", rows(0)("CurrentStatus").ToString())
            Assert.AreEqual(SectionNames.SGOffice, rows(0)("AssignedSection").ToString())

            ' Sec Gen approves
            EmbeddedDB.ApproveDocument(docId, "Prof. Ali B. Pangalian", "Approved for official release.")
            rows = dt.Select("DocumentID = " & docId)
            Assert.AreEqual("APPROVED", rows(0)("CurrentStatus").ToString())
            Assert.AreEqual("Records Section", rows(0)("AssignedSection").ToString())

            ' Records starts processing before release can close the request.
            EmbeddedDB.AddRoutingLog(docId, "Records Section", "Records Section", "Sittie K. Amin", "IN_PROGRESS", "Processing started.")

            ' Records Section releases
            EmbeddedDB.ReleaseDocument(docId, "Sittie K. Amin", "Transmitted to recipient office.")
            rows = dt.Select("DocumentID = " & docId)
            Assert.AreEqual("RELEASED", rows(0)("CurrentStatus").ToString())
            Assert.AreEqual(SectionNames.Records, rows(0)("AssignedSection").ToString())
        End Sub

        <TestMethod>
        Public Sub EmbeddedDB_GetVisibleDocuments_FiltersBySectionAndCategory()
            ' The store starts empty, so this test enrols its own two officers and one document
            ' each: a visibility filter needs a row it must include and a row it must exclude.
            EmbeddedDB.Initialize()
            EmbeddedDB.AddUser("TESTSEC001", "Test Secretariat Officer", "Secretariat", "Secretariat")
            EmbeddedDB.AddUser("TESTSG0001", "Test Secretary-General", "Secretary-General", "Office of the Secretary-General")

            Dim userSec = EmbeddedDB.AuthenticateRFID("TESTSEC001")
            Assert.IsNotNull(userSec)

            EmbeddedDB.AddDocument("SEC-VIS-001", "Regular Communication", "Secretariat desk probe", "Ministry of Interior", "Office of the Secretary-General", "CAB-A", "S-1", "BOX-01", "", "FOR_REVIEW", "Test Secretariat Officer", "INCOMING", "Secretariat")
            EmbeddedDB.AddDocument("FIN-VIS-001", "Finance", "Other desk probe", "Finance Division", "Finance Section", "CAB-C", "S-2", "BOX-02", "", "RECEIVED", "Unrelated Officer", "INCOMING", "Finance Section")

            Dim secretariatDocs = EmbeddedDB.GetVisibleDocuments(userSec)
            Assert.IsTrue(secretariatDocs.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = "Secretariat desk probe"), "the desk sees its own section's document")
            Assert.IsFalse(secretariatDocs.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = "Other desk probe"), "the desk does not see another section's document")
            For Each row As System.Data.DataRowView In secretariatDocs
                Dim sec = row("AssignedSection").ToString()
                Dim staff = row("AssignedStaff").ToString()
                Assert.IsTrue(sec = "Secretariat" OrElse staff = "Test Secretariat Officer" OrElse String.IsNullOrEmpty(staff))
            Next

            Dim userSG = EmbeddedDB.AuthenticateRFID("TESTSG0001")
            Assert.IsNotNull(userSG)

            Dim finOnly = EmbeddedDB.GetVisibleDocuments(userSG, "", "Finance")
            Assert.IsTrue(finOnly.Cast(Of System.Data.DataRowView)().Any(Function(r) r("Title").ToString() = "Other desk probe"), "the category filter has a matching row to return")
            For Each row As System.Data.DataRowView In finOnly
                Assert.AreEqual("Finance", row("DocType").ToString())
            Next
        End Sub

        <TestMethod>
        Public Sub EmbeddedDB_SupportsConcurrentReadsAndWrites()
            EmbeddedDB.Initialize()
            Dim exceptions As New System.Collections.Concurrent.ConcurrentBag(Of Exception)()

            Dim tasks As New List(Of Task)()
            For i As Integer = 1 To 10
                Dim idx = i
                tasks.Add(Task.Run(Sub()
                                       Try
                                           If idx Mod 2 = 0 Then
                                               EmbeddedDB.AddDocument("CONC-" & idx, "Regular Communication", "Concurrent " & idx, "Origin", "Dest", "CAB-A", "S-1", "BOX-1", "", "FOR_REVIEW", "Staff", "INCOMING", "Secretariat")
                                           Else
                                               Dim docs = EmbeddedDB.GetVisibleDocuments(Nothing)
                                               Assert.IsNotNull(docs)
                                           End If
                                       Catch ex As Exception
                                           exceptions.Add(ex)
                                       End Try
                                   End Sub))
            Next

            Task.WaitAll(tasks.ToArray())
            Assert.AreEqual(0, exceptions.Count, "Concurrent operations on EmbeddedDB threw exceptions.")
        End Sub

        <TestMethod>
        Public Sub DesktopDataCoordinator_DispatchesToEmbeddedWhenOffline()
            EmbeddedDB.Initialize()
            Dim isConnected = False ' Simulate offline mode
            Dim coordinator As New DesktopDataCoordinator(isConnected)

            Dim docCode = EmbeddedDB.GenerateDocCode("Regular Communication")
            Dim registeredCode = coordinator.RegisterDocument(docCode, "Regular Communication", "Test Dual Dispatch", "Ministry", "OSG", "CAB-1", "S-1", "B-1", "", "FOR_REVIEW", "Staff", "INCOMING", "Secretariat", DateTime.Now.AddDays(3).ToString("yyyy-MM-dd HH:mm:ss"), "", "Registered", "Test User", 1)

            Assert.IsFalse(String.IsNullOrWhiteSpace(registeredCode))
            Dim dt = EmbeddedDB.DataSet.Tables("Documents")
            Dim rows = dt.Select("DocCode = '" & registeredCode.Replace("'", "''") & "'")
            Assert.AreEqual(1, rows.Length)
            Assert.AreEqual("Test Dual Dispatch", rows(0)("Title").ToString())
        End Sub
    End Class
End Namespace
