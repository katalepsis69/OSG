Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Diagnostics
Imports System.Net.Http
Imports System.Net.Http.Headers
Imports System.Text
Imports System.Text.Json
Imports System.Threading.Tasks
Imports System.Linq
Imports System.Globalization

Namespace BTA_OSG
    ''' <summary>
    ''' HTTP bridge client communicating with the external public intake portal.
    ''' Conforms to the isolation invariant: No portal outage or network failure
    ''' may ever crash, freeze, or block internal office document workflows.
    ''' </summary>
    Public Class PortalBridge
        Implements IPortalBridge

        Private ReadOnly _httpClient As HttpClient
        Private ReadOnly _settings As PortalSettings
        Private ReadOnly _auditService As AuditService

        Public Property LastQueueFetchSucceeded As Boolean = True
        Public Property LastQueueError As String = ""

        Public Sub New(Optional settings As PortalSettings = Nothing, Optional httpClient As HttpClient = Nothing, Optional auditService As AuditService = Nothing)
            _settings = If(settings, AppSettings.Instance.PortalSettings)
            If _settings Is Nothing Then
                _settings = New PortalSettings()
            End If

            If httpClient IsNot Nothing Then
                _httpClient = httpClient
            Else
                _httpClient = New HttpClient()
                _httpClient.Timeout = TimeSpan.FromSeconds(ResolveEffectiveTimeoutSeconds(_settings))
            End If

            _auditService = auditService
        End Sub

        ''' <summary>
        ''' Remote HTTPS hosts (e.g. AlwaysData) incur cross-region TLS renegotiation and cold
        ''' PHP/MySQL startup latency, so enforce a 25s floor even if an older local settings file
        ''' persisted TimeoutSeconds=10; loopback portals keep the shorter floor for fast offline fail.
        ''' </summary>
        Friend Shared Function ResolveEffectiveTimeoutSeconds(settings As PortalSettings) As Integer
            Dim configured = If(settings IsNot Nothing, settings.TimeoutSeconds, 25)
            Dim baseUrl = If(settings IsNot Nothing, settings.BaseUrl, "")
            Dim minFloor = If(Not String.IsNullOrWhiteSpace(baseUrl) AndAlso Not PortalServerManager.IsLoopbackBaseUrl(baseUrl), 25, 3)
            Return Math.Max(minFloor, configured)
        End Function

        Public Async Function FetchExternalQueueAsync() As Task(Of List(Of PortalSubmission)) Implements IPortalBridge.FetchExternalQueueAsync
            Dim list As New List(Of PortalSubmission)()

            If Not _settings.PortalEnabled OrElse String.IsNullOrWhiteSpace(_settings.BaseUrl) Then
                LastQueueFetchSucceeded = False
                LastQueueError = "Portal bridge disabled or BaseUrl missing."
                Return list
            End If

            Try
                Dim requestUrl = BuildEndpointUrl(_settings.BaseUrl, "/api/external_queue.php")
                Using request = New HttpRequestMessage(HttpMethod.Get, requestUrl)
                    AttachHeaders(request)

                    Using response = Await _httpClient.SendAsync(request).ConfigureAwait(False)
                        If Not response.IsSuccessStatusCode Then
                            LastQueueFetchSucceeded = False
                            LastQueueError = $"HTTP {CInt(response.StatusCode)}"
                            LogWarning($"Portal queue query failed with HTTP {CInt(response.StatusCode)}.")
                            Return list
                        End If

                        Dim json = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                        Using doc = JsonDocument.Parse(json)
                            Dim root = doc.RootElement
                            If root.TryGetProperty("success", Nothing) AndAlso root.GetProperty("success").GetBoolean() Then
                                If root.TryGetProperty("items", Nothing) Then
                                    For Each item In root.GetProperty("items").EnumerateArray()
                                        Dim subItem As New PortalSubmission()

                                        If item.TryGetProperty("control_number", Nothing) Then
                                            subItem.ControlNumber = item.GetProperty("control_number").GetString()
                                        End If
                                        If item.TryGetProperty("category", Nothing) Then
                                            subItem.Category = item.GetProperty("category").GetString()
                                        End If
                                        If item.TryGetProperty("document_title", Nothing) Then
                                            subItem.DocumentTitle = item.GetProperty("document_title").GetString()
                                        End If
                                        If item.TryGetProperty("requester_name", Nothing) Then
                                            subItem.RequesterName = item.GetProperty("requester_name").GetString()
                                        End If
                                        If item.TryGetProperty("requester_email", Nothing) Then
                                            subItem.RequesterEmail = item.GetProperty("requester_email").GetString()
                                        End If
                                        If item.TryGetProperty("requester_phone", Nothing) Then
                                            subItem.RequesterPhone = item.GetProperty("requester_phone").GetString()
                                        End If
                                        If item.TryGetProperty("requester_gender", Nothing) Then
                                            subItem.RequesterGender = item.GetProperty("requester_gender").GetString()
                                        End If
                                        If item.TryGetProperty("submitter_type", Nothing) Then
                                            subItem.SubmitterType = item.GetProperty("submitter_type").GetString()
                                        End If
                                        If item.TryGetProperty("organization_name", Nothing) Then
                                            subItem.OrganizationName = item.GetProperty("organization_name").GetString()
                                        End If
                                        If item.TryGetProperty("subcategory", Nothing) Then
                                            subItem.Subcategory = item.GetProperty("subcategory").GetString()
                                        End If
                                        If item.TryGetProperty("description", Nothing) Then
                                            subItem.Description = item.GetProperty("description").GetString()
                                        End If
                                        If item.TryGetProperty("created_at", Nothing) Then
                                            subItem.CreatedAt = ParsePortalTimestamp(item.GetProperty("created_at").GetString())
                                        End If

                                        list.Add(subItem)
                                    Next
                                End If
                                LastQueueFetchSucceeded = True
                                LastQueueError = ""
                            Else
                                LastQueueFetchSucceeded = False
                                Dim errProp As JsonElement = Nothing
                                LastQueueError = If(root.TryGetProperty("error", errProp), If(errProp.GetString(), "Portal returned error."), "Portal returned success=false.")
                            End If
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                LastQueueFetchSucceeded = False
                LastQueueError = ex.Message
                LogWarning($"Exception fetching external queue from portal: {ex.Message}")
            End Try

            Return list
        End Function

        ''' <summary>
        ''' The portal stores created_at in UTC (lib/db.php forces the timezone).
        ''' Parse as UTC and hand back a local wall clock so the connected import
        ''' stamps the same basis the offline import does (DateTime.Now).
        ''' </summary>
        Friend Shared Function ParsePortalTimestamp(dateStr As String) As DateTime
            Dim parsed As DateTime
            If DateTime.TryParse(dateStr, CultureInfo.InvariantCulture,
                                 DateTimeStyles.AssumeUniversal Or DateTimeStyles.AdjustToUniversal, parsed) Then
                Return parsed.ToLocalTime()
            End If
            Return DateTime.Now
        End Function

        Public Async Function AcknowledgeImportAsync(controlNumber As String) As Task(Of Boolean) Implements IPortalBridge.AcknowledgeImportAsync
            If Not _settings.PortalEnabled OrElse String.IsNullOrWhiteSpace(_settings.BaseUrl) Then
                Return True
            End If

            If String.IsNullOrWhiteSpace(controlNumber) Then
                Return False
            End If

            Try
                Dim requestUrl = BuildEndpointUrl(_settings.BaseUrl, "/api/import_ack.php")
                Dim payload = JsonSerializer.Serialize(New Dictionary(Of String, String) From {
                    {"control_number", controlNumber}
                })
                Return Await PostJsonForSuccessAsync(requestUrl, payload, $"Import ack failed for {controlNumber}").ConfigureAwait(False)
            Catch ex As Exception
                LogWarning($"Exception acknowledging import for {controlNumber}: {ex.Message}")
                Return False
            End Try
        End Function

        Public Async Function AcknowledgeBatchImportAsync(controlNumbers As IEnumerable(Of String)) As Task(Of Boolean) Implements IPortalBridge.AcknowledgeBatchImportAsync
            If Not _settings.PortalEnabled OrElse String.IsNullOrWhiteSpace(_settings.BaseUrl) Then
                Return True
            End If

            If controlNumbers Is Nothing OrElse Not controlNumbers.Any() Then
                Return True
            End If

            Try
                Dim requestUrl = BuildEndpointUrl(_settings.BaseUrl, "/api/import_ack.php")
                Dim payload = JsonSerializer.Serialize(New Dictionary(Of String, Object) From {
                    {"control_numbers", controlNumbers.ToList()}
                })
                Return Await PostJsonForSuccessAsync(requestUrl, payload, "Batch import ack failed").ConfigureAwait(False)
            Catch ex As Exception
                LogWarning($"Exception acknowledging batch import: {ex.Message}")
                Return False
            End Try
        End Function

        Public Async Function PushPublicStatusAsync(controlNumber As String, publicStatus As String, Optional releaseUrl As String = Nothing, Optional portalRevision As Long = 0, Optional previousPublicStatus As String = Nothing, Optional isRestricted As Boolean = False, Optional publicNotice As String = Nothing) As Task(Of Boolean) Implements IPortalBridge.PushPublicStatusAsync
            If Not _settings.PortalEnabled OrElse String.IsNullOrWhiteSpace(_settings.BaseUrl) Then
                Return True
            End If

            If String.IsNullOrWhiteSpace(controlNumber) OrElse String.IsNullOrWhiteSpace(publicStatus) OrElse portalRevision <= 0 Then
                Return False
            End If

            Try
                Dim requestUrl = BuildEndpointUrl(_settings.BaseUrl, "/api/status.php")
                Dim body As New Dictionary(Of String, Object) From {
                    {"control_number", controlNumber},
                    {"public_status", publicStatus},
                    {"portal_revision", portalRevision}
                }
                If Not String.IsNullOrWhiteSpace(previousPublicStatus) Then
                    body("previous_status") = previousPublicStatus.Trim()
                End If
                If isRestricted Then
                    body("is_restricted") = True
                    body("public_notice") = If(String.IsNullOrWhiteSpace(publicNotice),
                                               EmbeddedDB.DefaultRestrictedPublicNotice,
                                               publicNotice.Trim())
                End If
                Dim payload = JsonSerializer.Serialize(body)
                Return Await PostJsonForSuccessAsync(requestUrl, payload, $"Status push failed for {controlNumber} ({publicStatus})").ConfigureAwait(False)
            Catch ex As Exception
                LogWarning($"Exception pushing public status for {controlNumber}: {ex.Message}")
                Return False
            End Try
        End Function

        Public Async Function UploadReleasePdfAsync(controlNumber As String, filePath As String) As Task(Of String) Implements IPortalBridge.UploadReleasePdfAsync
            If Not _settings.PortalEnabled OrElse String.IsNullOrWhiteSpace(_settings.BaseUrl) Then
                Return ""
            End If
            If String.IsNullOrWhiteSpace(controlNumber) OrElse String.IsNullOrWhiteSpace(filePath) OrElse Not System.IO.File.Exists(filePath) Then
                Return ""
            End If

            Try
                Dim requestUrl = BuildEndpointUrl(_settings.BaseUrl, "/api/upload.php")
                Using content = New MultipartFormDataContent()
                    content.Add(New StringContent(controlNumber.Trim(), Encoding.UTF8), "control_number")
                    Dim bytes = System.IO.File.ReadAllBytes(filePath)
                    Dim fileContent = New ByteArrayContent(bytes)
                    fileContent.Headers.ContentType = New MediaTypeHeaderValue("application/pdf")
                    content.Add(fileContent, "file", System.IO.Path.GetFileName(filePath))

                    Using request = New HttpRequestMessage(HttpMethod.Post, requestUrl)
                        AttachHeaders(request)
                        request.Content = content

                        Using response = Await _httpClient.SendAsync(request).ConfigureAwait(False)
                            If Not response.IsSuccessStatusCode Then
                                LogWarning($"PDF release upload failed for {controlNumber} with HTTP {CInt(response.StatusCode)}.")
                                Return ""
                            End If

                            Dim json = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                            Using doc = JsonDocument.Parse(json)
                                Dim root = doc.RootElement
                                If root.TryGetProperty("success", Nothing) AndAlso root.GetProperty("success").GetBoolean() Then
                                    Return "queued"
                                End If
                            End Using
                        End Using
                    End Using
                End Using
            Catch ex As Exception
                LogWarning($"Exception uploading PDF release for {controlNumber}: {ex.Message}")
            End Try
            Return ""
        End Function

        ''' <summary>
        ''' One POST-and-check shared by the ack/push verbs: sends the JSON payload, logs
        ''' failLog with the HTTP status on a non-success response, and reports whether the
        ''' portal answered with "success": true. Transport, status, and parse failures all
        ''' log and return False; nothing throws from here.
        ''' </summary>
        Private Async Function PostJsonForSuccessAsync(requestUrl As String, payload As String, failLog As String) As Task(Of Boolean)
            Using request = New HttpRequestMessage(HttpMethod.Post, requestUrl)
                AttachHeaders(request)
                request.Content = New StringContent(payload, Encoding.UTF8, "application/json")

                Using response = Await _httpClient.SendAsync(request).ConfigureAwait(False)
                    If Not response.IsSuccessStatusCode Then
                        LogWarning($"{failLog} with HTTP {CInt(response.StatusCode)}.")
                        Return False
                    End If

                    Dim json = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                    Using doc = JsonDocument.Parse(json)
                        Dim root = doc.RootElement
                        Return root.TryGetProperty("success", Nothing) AndAlso root.GetProperty("success").GetBoolean()
                    End Using
                End Using
            End Using
        End Function

        ''' <summary>
        ''' Maps localhost to 127.0.0.1 so .NET HttpClient hits the built-in PHP listener
        ''' (which binds IPv4 127.0.0.1) directly instead of racing IPv6 ::1.
        ''' </summary>
        Friend Shared Function BuildEndpointUrl(baseUrl As String, endpointPath As String) As String
            Dim trimmed = If(baseUrl, "").Trim().TrimEnd("/"c)
            Dim normalizedPath = If(endpointPath, "")
            If normalizedPath.Length > 0 AndAlso Not normalizedPath.StartsWith("/"c) Then
                normalizedPath = "/" & normalizedPath
            End If
            Dim parsed As Uri = Nothing
            If Uri.TryCreate(trimmed, UriKind.Absolute, parsed) AndAlso
               (parsed.Host.Equals("localhost", StringComparison.OrdinalIgnoreCase) OrElse parsed.Host = "::1") Then
                Dim ub As New UriBuilder(parsed) With {.Host = "127.0.0.1"}
                Return ub.Uri.ToString().TrimEnd("/"c) & normalizedPath
            End If
            Return trimmed & normalizedPath
        End Function

        Private Sub AttachHeaders(request As HttpRequestMessage)
            request.Headers.Accept.Clear()
            request.Headers.Accept.Add(New MediaTypeWithQualityHeaderValue("application/json"))

            If Not String.IsNullOrEmpty(_settings.BridgeKey) Then
                request.Headers.Add("X-Bridge-Key", _settings.BridgeKey)
            End If

            request.Headers.TryAddWithoutValidation("User-Agent", "BTA-OSG-PortalBridge/2.1")
        End Sub

        Private Sub LogWarning(message As String)
            Trace.TraceWarning($"[PortalBridge] {message}")
            If _auditService IsNot Nothing Then
                Try
                    _auditService.LogEvent("PORTAL_BRIDGE_WARNING", "PortalBridge", Nothing, Nothing, Nothing, Nothing, False, message)
                Catch
                    ' Never throw from audit logging
                End Try
            End If
        End Sub
    End Class
End Namespace
