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
            Assert.AreEqual("Secretary-General", DocRow(docId)("AssignedSection").ToString())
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
        Public Sub ArchiveDocument_FilesReleasedDocumentWithCustodyLog()
            Dim docId = AddOfflineDoc("RELEASED")
            EmbeddedDB.ArchiveDocument(docId, "Guard Clerk", "Filed after release.", 42)

            Assert.AreEqual("FILED", DocRow(docId)("CurrentStatus").ToString())
            Assert.AreEqual("Archived / Filed", DocRow(docId)("AssignedSection").ToString())
            Dim logs = EmbeddedDB.DataSet.Tables("RoutingLogs").Select("DocumentID = " & docId & " AND ActionTaken = 'FILED'")
            Assert.AreEqual(1, logs.Length, "The archival must leave one custody log entry.")
            Assert.AreEqual("Central Archival", logs(0)("ToOffice").ToString())
        End Sub

        <TestMethod>
        Public Sub MapToPublicStatus_CoversEveryWorkflowBucket()
            Assert.AreEqual("Received", DocumentService.MapToPublicStatus("RECEIVED"))
            Assert.AreEqual("Under Review", DocumentService.MapToPublicStatus("PENDING_SG"))
            Assert.AreEqual("For Processing", DocumentService.MapToPublicStatus("ROUTED"))
            Assert.AreEqual("Approved", DocumentService.MapToPublicStatus("APPROVED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("RELEASED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("COMPLETED"))
            Assert.AreEqual("Ready for Release", DocumentService.MapToPublicStatus("ARCHIVED"))
            Assert.AreEqual("Rejected", DocumentService.MapToPublicStatus("CANCELLED"))
        End Sub

        <TestMethod>
        Public Sub SanitizePublicReleaseUrl_AcceptsOnlyVerifiedPortalLinksAndGoogleHttps()
            Dim signed = "download.php?cn=COMM-2026-0001-ABCD&f=COMM-2026-0001-ABCD_abc123.pdf&sig=" & New String("a"c, 64)
            Assert.AreEqual(signed, DocumentService.SanitizePublicReleaseUrl(signed),
                            "A signed portal download link passes verbatim.")

            Assert.AreEqual("", DocumentService.SanitizePublicReleaseUrl("download.php?cn=X&f=Y.pdf"),
                            "A relative link without a signature is refused.")
            Assert.AreEqual("", DocumentService.SanitizePublicReleaseUrl("http://drive.google.com/file/d/x/view"),
                            "Plain-HTTP Google links are refused.")
            Assert.AreEqual("", DocumentService.SanitizePublicReleaseUrl("https://untrusted-site.com/doc.pdf"),
                            "Non-Google HTTPS links are refused.")
            Assert.AreEqual("", DocumentService.SanitizePublicReleaseUrl(""),
                            "Empty input sanitizes to empty.")
        End Sub
    End Class
End Namespace
