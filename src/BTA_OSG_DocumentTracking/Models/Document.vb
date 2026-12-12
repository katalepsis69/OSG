Option Explicit On
Option Strict On

Imports System

Namespace BTA_OSG
    Public Class Document
        Public Property DocumentID As Integer
        Public Property DocCode As String
        Public Property Title As String
        Public Property DocumentTypeID As Integer
        Public Property DocTypeName As String
        Public Property OriginOffice As String
        Public Property DestinationOffice As String
        Public Property StatusID As Integer
        Public Property CurrentStatusCode As String
        Public Property RegisteredByUserID As Integer
        Public Property CreatedByOffice As String
        Public Property RegisteredAtUTC As DateTime
        Public Property ReceivedDate As Date?
        Public Property CurrentStorageLocationID As Integer?
        Public Property CabinetID As String
        Public Property ShelfNo As String
        Public Property BoxCode As String
        Public Property GoogleDriveUrl As String
        Public Property Remarks As String
        Public Property IsDeleted As Boolean
        Public Property FlowDirection As String = "INCOMING"
        Public Property AssignedSection As String
        Public Property TargetDeadlineUTC As DateTime?
        Public Property RevisionPunchlist As String
        Public Property LastActionTaken As String
        Public Property ExternalControlNumber As String
        Public Property RequesterGender As String
        Public Property RequesterName As String
        Public Property RequesterEmail As String
        Public Property RequesterPhone As String
        Public Property SubmitterType As String
        Public Property OrganizationName As String
        Public Property Subcategory As String
        Public Property Description As String
        Public Property IsRestricted As Boolean
        Public Property RestrictionReason As String
        Public Property VerifiedByUserID As Integer?
        Public Property VerifiedByName As String
        Public Property VerifiedAtUTC As DateTime?
        Public Property VerificationNotes As String
    End Class
End Namespace
