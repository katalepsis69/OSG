Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    ''' <summary>
    ''' Regressions for the dashboard visibility failure: a document sync error must reach
    ''' the operator, and setup must not call a schema ready when the document mirror's
    ''' required columns are missing.
    ''' </summary>
    <TestClass>
    Public Class VisibilityRegressionTests

        <TestMethod>
        Public Sub MirrorFailureNotice_ReportsOncePerDistinctFailure_AndSurfacesDocumentSync()
            Dim previousSink = Program.OperatorWarningSink
            Dim previousError = Program.LastDatabaseError
            Dim warnings As New List(Of String)()
            Dim firstFailure As New InvalidOperationException("Invalid column name 'RequesterName'.")
            Try
                Program.OperatorWarningSink = Sub(message) warnings.Add(message)
                DesktopDataCoordinator.ClearMirrorTableFailure("Documents")

                DesktopDataCoordinator.ReportMirrorTableFailure("Documents", firstFailure)
                DesktopDataCoordinator.ReportMirrorTableFailure("Documents", firstFailure)
                Assert.AreEqual(1, warnings.Count, "A repeated identical sync failure must not repeat the banner every tick.")
                StringAssert.Contains(Program.LastDatabaseError, "Document sync failed", "A failed document pull must be visible in the DB status tooltip.")

                DesktopDataCoordinator.ReportMirrorTableFailure("Documents", New InvalidOperationException("Invalid column name 'Description'."))
                Assert.AreEqual(2, warnings.Count, "A different failure must be announced.")

                DesktopDataCoordinator.ClearMirrorTableFailure("Documents")
                DesktopDataCoordinator.ReportMirrorTableFailure("Documents", firstFailure)
                Assert.AreEqual(3, warnings.Count, "A failure after a successful pull must be announced again.")
            Finally
                DesktopDataCoordinator.ClearMirrorTableFailure("Documents")
                Program.OperatorWarningSink = previousSink
                Program.LastDatabaseError = previousError
            End Try
        End Sub

        <TestMethod>
        Public Sub SchemaReadinessQuery_CoversPortalSnapshotColumnsRequiredByDocumentMirror()
            Dim requiredColumns = {
                "RequesterGender", "RequesterName", "RequesterEmail", "RequesterPhone",
                "SubmitterType", "OrganizationName", "Subcategory", "Description"
            }
            For Each columnName In requiredColumns
                StringAssert.Contains(FormConnect.SchemaReadinessQuery, "'" & columnName & "'",
                                      "Setup must verify " & columnName & " before declaring the schema ready.")
            Next
        End Sub
    End Class
End Namespace
