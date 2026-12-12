Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Threading.Tasks

Namespace BTA_OSG
    ''' <summary>
    ''' Contract for interacting with the external public intake portal bridge API.
    ''' </summary>
    Public Interface IPortalBridge
        ''' <summary>
        ''' Retrieves the list of unimported public submissions from the external portal queue.
        ''' </summary>
        Function FetchExternalQueueAsync() As Task(Of List(Of PortalSubmission))

        ''' <summary>
        ''' Notifies the external portal that a submission was imported into the internal registry.
        ''' </summary>
        Function AcknowledgeImportAsync(controlNumber As String) As Task(Of Boolean)

        ''' <summary>
        ''' Notifies the external portal that a batch of submissions was imported into the internal registry.
        ''' </summary>
        Function AcknowledgeBatchImportAsync(controlNumbers As IEnumerable(Of String)) As Task(Of Boolean)

        ''' <summary>
        ''' Pushes a public status update and optional digital release URL to the external portal.
        ''' </summary>
        Function PushPublicStatusAsync(controlNumber As String, publicStatus As String, Optional releaseUrl As String = Nothing, Optional portalRevision As Long = 0, Optional previousPublicStatus As String = Nothing, Optional isRestricted As Boolean = False, Optional publicNotice As String = Nothing) As Task(Of Boolean)

        ''' <summary>
        ''' Uploads a signed/approved PDF copy directly to the public portal and returns its release download link.
        ''' </summary>
        Function UploadReleasePdfAsync(controlNumber As String, filePath As String) As Task(Of String)
    End Interface
End Namespace
