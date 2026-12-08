Option Explicit On
Option Strict On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class RoutingWorkflowTests
        <TestMethod>
        Public Sub AddRoutingLog_SecretariatCannotSkipExecutiveReview()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim docId = AddCommunicationAtSecretariat(stamp)

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.AddRoutingLog(
                    docId,
                    SectionNames.Secretariat,
                    SectionNames.Finance,
                    "Route Policy Probe",
                    "FOR_REVIEW",
                    "Skip-stage probe",
                    isOffline:=True,
                    enforceRoutingPolicy:=True))
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_NextDeskHop_PreservesOriginAndFinalDestination()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_SECRETARIAT, SectionNames.Secretariat, canRoute:=False)
            Dim finalDestination = "Ministry of Interior"
            Dim docId = EmbeddedDB.AddDocument(
                "COMM-HOP-" & stamp,
                "Regular Communication",
                "Internal route probe " & stamp,
                "Public Portal Intake",
                finalDestination,
                "UNFILED",
                "",
                "",
                "",
                "FOR_REVIEW",
                "Route Policy Probe",
                "INCOMING",
                SectionNames.Secretariat,
                isOffline:=True)

            EmbeddedDB.AddRoutingLog(
                docId,
                SectionNames.Secretariat,
                SectionNames.SGOffice,
                "Route Policy Probe",
                "FOR_REVIEW",
                "Normal next-stage handoff",
                isOffline:=True,
                routedByUserId:=actorId,
                enforceRoutingPolicy:=True)

            Dim routed = EmbeddedDB.GetDocumentByID(docId)
            Assert.AreEqual("Public Portal Intake", routed.OriginOffice)
            Assert.AreEqual(finalDestination, routed.DestinationOffice)
            Assert.IsTrue(RoutingStepService.SameOffice(SectionNames.SGOffice, routed.AssignedSection),
                          "The internal hop must move the desk to the Secretary-General.")
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_OnlyAssignedOfficeCanAdvanceDocument()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_FINANCE, SectionNames.Finance, canRoute:=True)
            Dim docId = AddCommunicationAtSecretariat(stamp)

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.AddRoutingLog(
                    docId,
                    SectionNames.Secretariat,
                    SectionNames.SGOffice,
                    "Finance route probe",
                    "FOR_REVIEW",
                    "Actor office mismatch",
                    isOffline:=True,
                    routedByUserId:=actorId,
                    actorOffice:=SectionNames.Finance,
                    enforceRoutingPolicy:=True))
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_ExceptionRouteRequiresCrossSectionPermission()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_SECRETARIAT, SectionNames.Secretariat, canRoute:=False)
            Dim docId = AddCommunicationAtSecretariat(stamp)

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.AddRoutingLog(
                    docId,
                    SectionNames.Secretariat,
                    SectionNames.Finance,
                    "Secretariat route probe",
                    "EXCEPTION_ROUTE",
                    "Urgent finance review",
                    isOffline:=True,
                    routedByUserId:=actorId,
                    actorOffice:=SectionNames.Secretariat,
                    canRouteAcrossSections:=False,
                    enforceRoutingPolicy:=True))
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_ExceptionRouteRequiresReason()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_SECRETARIAT, SectionNames.Secretariat, canRoute:=True)
            Dim docId = AddCommunicationAtSecretariat(stamp)

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.AddRoutingLog(
                    docId,
                    SectionNames.Secretariat,
                    SectionNames.Finance,
                    "Secretariat route probe",
                    "EXCEPTION_ROUTE",
                    " ",
                    isOffline:=True,
                    routedByUserId:=actorId,
                    actorOffice:=SectionNames.Secretariat,
                    canRouteAcrossSections:=True,
                    enforceRoutingPolicy:=True))
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_ExceptionRouteKeepsWorkflowAndFinalDestination()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_SECRETARIAT, SectionNames.Secretariat, canRoute:=True)
            Dim docId = AddCommunicationAtSecretariat(stamp)

            EmbeddedDB.AddRoutingLog(
                docId,
                SectionNames.Secretariat,
                SectionNames.Finance,
                "Secretariat route probe",
                "EXCEPTION_ROUTE",
                "Finance must correct the attached estimate.",
                isOffline:=True,
                routedByUserId:=actorId,
                actorOffice:=SectionNames.Secretariat,
                canRouteAcrossSections:=True,
                enforceRoutingPolicy:=True)

            Dim routed = EmbeddedDB.GetDocumentByID(docId)
            Assert.AreEqual(2, routed.StatusID, "An exception route must not change the workflow status.")
            Assert.AreEqual(SectionNames.Finance, routed.AssignedSection)
            Assert.AreEqual("Public Portal Intake", routed.OriginOffice)
            Assert.AreEqual("Ministry of Interior", routed.DestinationOffice)
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_ExceptionRouteDoesNotAdvanceRoadmap()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim actorId = AddRouteUser(stamp, RbacPolicy.ROLE_SECRETARIAT, SectionNames.Secretariat, canRoute:=True)
            Dim docId = AddCommunicationAtSecretariat(stamp)

            EmbeddedDB.AddRoutingLog(
                docId,
                SectionNames.Secretariat,
                SectionNames.SGOffice,
                "Secretariat route probe",
                "EXCEPTION_ROUTE",
                "Executive review requested before normal endorsement.",
                isOffline:=True,
                routedByUserId:=actorId,
                actorOffice:=SectionNames.Secretariat,
                canRouteAcrossSections:=True,
                enforceRoutingPolicy:=True)

            Dim routed = EmbeddedDB.GetDocumentByID(docId)
            Dim steps = RoutingStepService.GetStepsForDocument(routed, EmbeddedDB.GetRoutingLogsForDocument(docId))
            Assert.AreEqual(2, RoutingStepService.GetCurrentStation(steps).StepNumber)
        End Sub

        <TestMethod>
        Public Sub AddRoutingLog_SkipsRefusedAtIntake()
            EmbeddedDB.Initialize()
            Dim stamp = Guid.NewGuid().ToString("N")
            Dim docId = EmbeddedDB.AddDocument(
                "COMM-INTAKE-" & stamp,
                "Regular Communication",
                "Intake route probe " & stamp,
                "Public Portal Intake",
                "Ministry of Interior",
                "UNFILED",
                "",
                "",
                "",
                "RECEIVED",
                "Route Policy Probe",
                "INCOMING",
                SectionNames.Records,
                isOffline:=True)

            Assert.ThrowsException(Of InvalidOperationException)(
                Sub() EmbeddedDB.AddRoutingLog(
                    docId,
                    SectionNames.Records,
                    SectionNames.SGOffice,
                    "Records Officer",
                    "FOR_REVIEW",
                    "Skip the desk",
                    isOffline:=True,
                    enforceRoutingPolicy:=True),
                "Records must forward intake to the category desk, not straight to the Secretary-General.")
        End Sub

        Private Shared Function AddCommunicationAtSecretariat(stamp As String) As Integer
            Return EmbeddedDB.AddDocument(
                "COMM-ROUTE-" & stamp,
                "Regular Communication",
                "Route policy probe " & stamp,
                "Public Portal Intake",
                "Ministry of Interior",
                "UNFILED",
                "",
                "",
                "",
                "FOR_REVIEW",
                "Route Policy Probe",
                "INCOMING",
                SectionNames.Secretariat,
                isOffline:=True)
        End Function

        Private Shared Function AddRouteUser(stamp As String, role As String, office As String, canRoute As Boolean) As Integer
            Dim cardUid = "ROUTE-" & stamp
            EmbeddedDB.AddUser(cardUid, "Route Policy Probe " & stamp, role, office)
            Dim user = EmbeddedDB.AuthenticateRFID(cardUid)
            Assert.IsNotNull(user)
            Dim userId = CInt(user("UserID"))
            EmbeddedDB.DataSet.Tables("Users").Select("UserID = " & userId.ToString())(0)("CanRoute") = canRoute
            Return userId
        End Function
    End Class
End Namespace
