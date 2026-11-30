Option Explicit On
Option Strict On

Imports System
Imports System.Diagnostics
Imports System.IO
Imports System.Net.Http
Imports System.Net.Sockets
Imports System.Threading.Tasks
Imports System.Windows.Forms

Namespace BTA_OSG
    ''' <summary>
    ''' Manages on-demand background execution of the local OSGPortal PHP server
    ''' using Laragon's PHP engine for this project, and launches the browser when requested.
    ''' </summary>
    Public Class PortalServerManager
        Private Shared _phpProcess As Process = Nothing
        Private Shared _cloudflaredProcess As Process = Nothing
        Private Shared _mysqlProcess As Process = Nothing
        Private Shared _activeTunnelUrl As String = Nothing
        Private Shared _lastTunnelError As String = Nothing
        Private Shared ReadOnly _syncLock As New Object()
        Private Shared _isHooked As Boolean = False

        ''' <summary>
        ''' Ensures the OSGPortal server (bundled MySQL + PHP) is running headlessly in the background.
        ''' Does not open the web browser.
        ''' </summary>
        Public Shared Async Function EnsureRunningAsync(Optional statusCallback As Action(Of String) = Nothing) As Task(Of Boolean)
            Dim baseUrl = NormalizedLoopbackBaseUrl()

            ' 1. Check if already responding
            Dim isRunning = Await CheckServerRespondingAsync(baseUrl).ConfigureAwait(False)
            If isRunning Then
                statusCallback?.Invoke($"OSGPortal: Active ({baseUrl})")
                Return True
            End If

            statusCallback?.Invoke("OSGPortal: Auto-starting local service...")
            EnsureMySqlRunning()
            Dim started = StartHeadlessServer()
            If started Then
                For i As Integer = 1 To 6
                    Await Task.Delay(500).ConfigureAwait(False)
                    isRunning = Await CheckServerRespondingAsync(baseUrl).ConfigureAwait(False)
                    If isRunning Then
                        statusCallback?.Invoke($"OSGPortal: Active ({baseUrl})")
                        Return True
                    End If
                Next
            End If

            statusCallback?.Invoke("OSGPortal: Standby (Offline)")
            Return False
        End Function

        ''' <summary>
        ''' Ensures the OSGPortal server is running (starting it headlessly if needed),
        ''' then opens the portal URL in the default web browser.
        ''' </summary>
        Public Shared Async Function EnsureRunningAndOpenAsync(Optional statusCallback As Action(Of String) = Nothing) As Task(Of Boolean)
            statusCallback?.Invoke("OSGPortal: Checking server status...")
            Dim isRunning = Await EnsureRunningAsync(statusCallback).ConfigureAwait(False)

            ' Open in user's default browser
            Try
                Process.Start(New ProcessStartInfo With {
                    .FileName = NormalizedLoopbackBaseUrl(),
                    .UseShellExecute = True
                })
                Return True
            Catch ex As Exception
                statusCallback?.Invoke("OSGPortal: Failed to open browser: " & ex.Message)
                Return False
            End Try
        End Function

        ''' <summary>
        ''' The desktop portal is a local service (the headless server binds 127.0.0.1): a
        ''' settings layer that still carries an external default must never make a probe
        ''' or a browser launch reach a stranger's server, so a non-loopback BaseUrl is
        ''' replaced outright. Both the probe and the Open-portal launch go through this.
        ''' </summary>
        Friend Shared Function NormalizedLoopbackBaseUrl() As String
            Dim baseUrl = AppSettings.Instance.PortalSettings.BaseUrl
            If String.IsNullOrWhiteSpace(baseUrl) OrElse Not IsLoopbackBaseUrl(baseUrl) Then
                Return "http://localhost:8085"
            End If
            Return baseUrl
        End Function

        ''' <summary>
        ''' True only for loopback hosts: the local portal posture never points at a
        ''' remote machine, so anything else is a stale or foreign setting.
        ''' </summary>
        Friend Shared Function ResolveLoopbackHostAndPort() As String
            Try
                Dim uri As New Uri(NormalizedLoopbackBaseUrl())
                If uri.Port > 0 Then
                    Return "127.0.0.1:" & uri.Port
                End If
            Catch
            End Try
            Return "127.0.0.1:8085"
        End Function

        Friend Shared Function BuildTunnelTargetUrl() As String
            Return "http://" & ResolveLoopbackHostAndPort()
        End Function

        Friend Shared Sub ApplyServerEnvironment(env As IDictionary(Of String, String), settings As PortalSettings, Optional localSecrets As IDictionary(Of String, String) = Nothing)
            Dim secrets = If(localSecrets, LoadLocalSecrets())
            env("PORTAL_DB_HOST") = "127.0.0.1"
            env("PORTAL_DB_PORT") = "3306"
            env("PORTAL_DB_NAME") = "osg"
            env("PORTAL_DB_USER") = "root"
            env("PORTAL_DB_PASS") = ""
            env("BRIDGE_SECRET_KEY") = ResolveSecretValue(If(settings IsNot Nothing, settings.BridgeKey, ""), "BRIDGE_SECRET_KEY", secrets, "")
            ' Allow config.php to learn the active trycloudflare.com or localhost HTTP_HOST
            ' instead of pinning PORTAL_BASE_URL to localhost in notification emails.
            env("PORTAL_ALLOW_DYNAMIC_BASE_URL") = "1"
            env.Remove("PORTAL_BASE_URL")
            env("BREVO_API_KEY") = ResolveSecretValue(If(settings IsNot Nothing, settings.BrevoApiKey, ""), "BREVO_API_KEY", secrets, "")
            env("BREVO_SENDER_EMAIL") = ResolveSecretValue(If(settings IsNot Nothing, settings.BrevoSenderEmail, ""), "BREVO_SENDER_EMAIL", secrets, "")
            env("BREVO_SENDER_NAME") = ResolveSecretValue(If(settings IsNot Nothing, settings.BrevoSenderName, ""), "BREVO_SENDER_NAME", secrets, "BTA OSG Records Section")
        End Sub

        Private Shared Function ResolveSecretValue(settingValue As String, secretKey As String, secrets As IDictionary(Of String, String), fallback As String) As String
            If Not String.IsNullOrWhiteSpace(settingValue) Then Return settingValue.Trim()
            If secrets IsNot Nothing AndAlso secrets.ContainsKey(secretKey) AndAlso Not String.IsNullOrWhiteSpace(secrets(secretKey)) Then
                Return secrets(secretKey).Trim()
            End If
            Return fallback
        End Function

        Friend Shared Function ResolvePortalSecretsPath() As String
            For Each cand As String In RuntimePathCandidates("portal", "config", "secrets.local")
                If File.Exists(cand) Then Return cand
            Next
            For Each cand As String In RuntimePathCandidates("portal", "config", "secrets.local")
                Dim dir = Path.GetDirectoryName(cand)
                If Not String.IsNullOrEmpty(dir) AndAlso Directory.Exists(dir) Then Return cand
            Next
            Return Nothing
        End Function

        Friend Shared Function LoadLocalSecrets(Optional secretsPath As String = Nothing) As Dictionary(Of String, String)
            Dim result As New Dictionary(Of String, String)(StringComparer.Ordinal)
            Dim pathToRead = If(Not String.IsNullOrWhiteSpace(secretsPath), secretsPath, ResolvePortalSecretsPath())
            If String.IsNullOrWhiteSpace(pathToRead) OrElse Not File.Exists(pathToRead) Then Return result
            Try
                For Each rawLine In File.ReadAllLines(pathToRead)
                    Dim trimmed = If(rawLine, "").Trim()
                    If trimmed.Length = 0 OrElse trimmed.StartsWith("#"c) Then Continue For
                    Dim eqIdx = trimmed.IndexOf("="c)
                    If eqIdx <= 0 Then Continue For
                    Dim key = trimmed.Substring(0, eqIdx).Trim()
                    Dim val = trimmed.Substring(eqIdx + 1).Trim()
                    If key.Length = 0 OrElse val.Length = 0 Then Continue For
                    If val.StartsWith("REPLACE_WITH_", StringComparison.OrdinalIgnoreCase) OrElse
                       val.StartsWith("xkeysib-REPLACE", StringComparison.OrdinalIgnoreCase) Then
                        Continue For
                    End If
                    result(key) = val
                Next
            Catch
            End Try
            Return result
        End Function

        Friend Shared Function SyncSecretsToLocalFile(settings As PortalSettings, Optional secretsPath As String = Nothing) As Boolean
            If settings Is Nothing Then Return False
            Dim targetPath = If(Not String.IsNullOrWhiteSpace(secretsPath), secretsPath, ResolvePortalSecretsPath())
            If String.IsNullOrWhiteSpace(targetPath) Then Return False
            Try
                Dim targetDir = Path.GetDirectoryName(targetPath)
                If Not String.IsNullOrEmpty(targetDir) AndAlso Not Directory.Exists(targetDir) Then
                    Directory.CreateDirectory(targetDir)
                End If

                Dim existing = LoadLocalSecrets(targetPath)
                Dim desired As New Dictionary(Of String, String)(StringComparer.Ordinal) From {
                    {"BRIDGE_SECRET_KEY", ResolveSecretValue(settings.BridgeKey, "BRIDGE_SECRET_KEY", existing, "")},
                    {"BREVO_API_KEY", ResolveSecretValue(settings.BrevoApiKey, "BREVO_API_KEY", existing, "")},
                    {"BREVO_SENDER_EMAIL", ResolveSecretValue(settings.BrevoSenderEmail, "BREVO_SENDER_EMAIL", existing, "")},
                    {"BREVO_SENDER_NAME", ResolveSecretValue(settings.BrevoSenderName, "BREVO_SENDER_NAME", existing, "BTA OSG Records Section")}
                }

                Dim lines As New List(Of String)()
                Dim writtenKeys As New HashSet(Of String)(StringComparer.Ordinal)
                If File.Exists(targetPath) Then
                    For Each rawLine In File.ReadAllLines(targetPath)
                        Dim trimmed = If(rawLine, "").Trim()
                        Dim replaced = False
                        If trimmed.Length > 0 AndAlso Not trimmed.StartsWith("#"c) Then
                            Dim eqIdx = trimmed.IndexOf("="c)
                            If eqIdx > 0 Then
                                Dim k = trimmed.Substring(0, eqIdx).Trim()
                                If desired.ContainsKey(k) Then
                                    If Not String.IsNullOrWhiteSpace(desired(k)) Then
                                        lines.Add(k & "=" & desired(k))
                                    End If
                                    writtenKeys.Add(k)
                                    replaced = True
                                End If
                            End If
                        End If
                        If Not replaced Then lines.Add(rawLine)
                    Next
                Else
                    lines.Add("# Workstation secrets synchronized between desktop Station Setup and bundled portal.")
                End If

                For Each kv In desired
                    If Not writtenKeys.Contains(kv.Key) AndAlso Not String.IsNullOrWhiteSpace(kv.Value) Then
                        lines.Add(kv.Key & "=" & kv.Value)
                    End If
                Next

                File.WriteAllLines(targetPath, lines, New System.Text.UTF8Encoding(False))
                Return True
            Catch
                Return False
            End Try
        End Function

        Friend Shared Function IsLoopbackBaseUrl(baseUrl As String) As Boolean
            Try
                Dim host = New Uri(baseUrl).Host.ToLowerInvariant()
                Return host = "localhost" OrElse host = "127.0.0.1" OrElse host = "::1"
            Catch
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Pings the base URL to see if it responds.
        ''' </summary>
        Public Shared Async Function CheckServerRespondingAsync(url As String) As Task(Of Boolean)
            Try
                Dim probeUrl = PortalBridge.BuildEndpointUrl(url, "/")
                Using client As New HttpClient() With {.Timeout = TimeSpan.FromSeconds(2)}
                    client.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", "BTA-OSG-PortalBridge/2.1")
                    Using response = Await client.GetAsync(probeUrl, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(False)
                        Return True
                    End Using
                End Using
            Catch
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Starts PHP built-in server in the background using Laragon's PHP binary for the portal folder only.
        ''' </summary>
        Public Shared Function StartHeadlessServer() As Boolean
            SyncLock _syncLock
                If _phpProcess IsNot Nothing AndAlso Not _phpProcess.HasExited Then
                    Return True
                End If

                Dim publicDir = ResolvePortalPublicDir()
                If String.IsNullOrEmpty(publicDir) OrElse Not Directory.Exists(publicDir) Then
                    Return False
                End If

                Dim phpExe = ResolvePhpExecutable()
                If String.IsNullOrEmpty(phpExe) OrElse Not File.Exists(phpExe) Then
                    Return False
                End If

                Dim targetHost = ResolveLoopbackHostAndPort()
                Dim psi As New ProcessStartInfo With {
                    .FileName = phpExe,
                    .Arguments = BuildPhpArguments(phpExe, targetHost, publicDir),
                    .CreateNoWindow = True,
                    .UseShellExecute = False,
                    .WindowStyle = ProcessWindowStyle.Hidden,
                    .WorkingDirectory = publicDir
                }

                ApplyServerEnvironment(psi.Environment, AppSettings.Instance.PortalSettings)

                Try
                    _phpProcess = Process.Start(psi)
                    If Not _isHooked Then
                        _isHooked = True
                        AddHandler AppDomain.CurrentDomain.ProcessExit, AddressOf OnProcessExit
                        AddHandler Application.ApplicationExit, AddressOf OnProcessExit
                    End If
                    Return True
                Catch ex As Exception
                    Trace.WriteLine("Failed to spawn headless OSGPortal PHP: " & ex.Message)
                    Return False
                End Try
            End SyncLock
        End Function

        ''' <summary>
        ''' The bundled runtime ships a minimal php.ini (expose_php off, display_errors off);
        ''' point the built-in server at it when present so compiled defaults never leak
        ''' version banners or error output.
        ''' </summary>
        Friend Shared Function BuildPhpArguments(phpExe As String, host As String, publicDir As String) As String
            Dim args = ""
            Dim phpDir = Path.GetDirectoryName(phpExe)
            If Not String.IsNullOrEmpty(phpDir) Then
                Dim iniPath = Path.Combine(phpDir, "php.ini")
                If File.Exists(iniPath) Then
                    args &= $"-c ""{iniPath}"" "
                End If
                Dim cacertPath = Path.Combine(phpDir, "cacert.pem")
                If File.Exists(cacertPath) Then
                    args &= $"-d curl.cainfo=""{cacertPath}"" -d openssl.cafile=""{cacertPath}"" "
                End If
            End If
            args &= $"-S {host} -t ""{publicDir}"""
            Return args
        End Function

        ''' <summary>
        ''' Stops the spawned background PHP server if running.
        ''' </summary>
        Public Shared Sub StopServer()
            SyncLock _syncLock
                If _phpProcess IsNot Nothing Then
                    Try
                        If Not _phpProcess.HasExited Then
                            _phpProcess.Kill(True)
                        End If
                    Catch
                    Finally
                        _phpProcess.Dispose()
                        _phpProcess = Nothing
                    End Try
                End If

                If _mysqlProcess IsNot Nothing Then
                    ' The bundled MySQL belongs to this app's portal data directory, so it
                    ' is ours to stop; a MySQL this process did not start is left alone.
                    Try
                        If Not _mysqlProcess.HasExited Then
                            _mysqlProcess.Kill(True)
                        End If
                    Catch
                    Finally
                        _mysqlProcess.Dispose()
                        _mysqlProcess = Nothing
                    End Try
                End If

                StopCloudflaredProcessLocked()
            End SyncLock
        End Sub

        ''' <summary>
        ''' Gets the active trycloudflare.com tunnel URL if running.
        ''' </summary>
        Public Shared ReadOnly Property ActiveTunnelUrl As String
            Get
                Return _activeTunnelUrl
            End Get
        End Property

        ''' <summary>
        ''' Gets the most recent tunnel startup or cloudflared error diagnostic.
        ''' </summary>
        Public Shared ReadOnly Property LastTunnelError As String
            Get
                Return _lastTunnelError
            End Get
        End Property

        ''' <summary>
        ''' Gets whether the Cloudflare tunnel process is currently running.
        ''' </summary>
        Public Shared ReadOnly Property IsTunnelRunning As Boolean
            Get
                SyncLock _syncLock
                    Return _cloudflaredProcess IsNot Nothing AndAlso Not _cloudflaredProcess.HasExited
                End SyncLock
            End Get
        End Property

        ''' <summary>
        ''' Stops the running Cloudflare tunnel process if active.
        ''' </summary>
        Public Shared Sub StopTunnel()
            SyncLock _syncLock
                StopCloudflaredProcessLocked()
            End SyncLock
        End Sub

        Private Shared Sub StopCloudflaredProcessLocked()
            If _cloudflaredProcess IsNot Nothing Then
                Try
                    If Not _cloudflaredProcess.HasExited Then
                        _cloudflaredProcess.Kill(True)
                    End If
                Catch
                Finally
                    _cloudflaredProcess.Dispose()
                    _cloudflaredProcess = Nothing
                    _activeTunnelUrl = Nothing
                End Try
            End If
            ClearTunnelUrlJs()
        End Sub

        Private Shared Function ResolveTunnelUrlJsPath() As String
            For Each cand As String In RuntimePathCandidates("portal", "runtime", "tunnel-url.js")
                Dim dir = Path.GetDirectoryName(cand)
                If Not String.IsNullOrEmpty(dir) AndAlso Directory.Exists(dir) Then Return cand
            Next
            Return Nothing
        End Function

        Private Shared Sub WriteTunnelUrlJs(url As String)
            If String.IsNullOrWhiteSpace(url) Then Return
            Dim pathToWrite = ResolveTunnelUrlJsPath()
            If String.IsNullOrEmpty(pathToWrite) Then Return
            Try
                Dim safe = url.Replace("\", "\\").Replace("""", "\""")
                File.WriteAllText(pathToWrite, $"window.__OSG_TUNNEL_URL__ = ""{safe}"";" & Environment.NewLine, New System.Text.UTF8Encoding(False))
            Catch
            End Try
        End Sub

        Private Shared Sub ClearTunnelUrlJs()
            Dim pathToClear = ResolveTunnelUrlJsPath()
            If String.IsNullOrEmpty(pathToClear) OrElse Not File.Exists(pathToClear) Then Return
            Try
                File.Delete(pathToClear)
            Catch
            End Try
        End Sub

        Private Shared Sub OnProcessExit(sender As Object, e As EventArgs)
            StopServer()
        End Sub

        Public Shared Function BuildCloudflaredArguments(targetUri As String) As String
            Return $"tunnel --metrics 127.0.0.1:20241 --url {targetUri}"
        End Function

        Public Shared Function ParseTunnelOutputLine(line As String, ByRef foundUrl As String, ByRef errorDetail As String) As Boolean
            foundUrl = Nothing
            errorDetail = Nothing
            If String.IsNullOrWhiteSpace(line) Then Return False
            Dim m = System.Text.RegularExpressions.Regex.Match(line, "https://[a-zA-Z0-9-]+\.trycloudflare\.com")
            If m.Success Then
                foundUrl = m.Value
                Return True
            End If
            If line.IndexOf("ERR", StringComparison.Ordinal) >= 0 OrElse
               line.IndexOf("FTL", StringComparison.Ordinal) >= 0 OrElse
               line.IndexOf("429", StringComparison.Ordinal) >= 0 OrElse
               line.IndexOf("failed", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
               line.IndexOf("error", StringComparison.OrdinalIgnoreCase) >= 0 Then
                errorDetail = line.Trim()
            End If
            Return False
        End Function

        Public Shared Function BuildTunnelFailureMessage(lastError As String) As String
            If Not String.IsNullOrWhiteSpace(lastError) Then
                If lastError.IndexOf("not found", StringComparison.OrdinalIgnoreCase) >= 0 Then
                    Return $"Could not start Cloudflare Tunnel: {lastError}"
                End If
                Return $"Could not start Cloudflare Tunnel ({lastError}). Check internet connectivity, firewall rules, or try again in a moment."
            End If
            Return "Could not retrieve a Cloudflare Tunnel link before timeout. Check internet connectivity or firewall access and try again."
        End Function

        Private Shared Sub CaptureTunnelUrlFromOutput(sender As Object, e As DataReceivedEventArgs)
            If String.IsNullOrEmpty(e.Data) Then Return
            Dim url As String = Nothing
            Dim err As String = Nothing
            If ParseTunnelOutputLine(e.Data, url, err) Then
                _activeTunnelUrl = url
            ElseIf Not String.IsNullOrWhiteSpace(err) Then
                _lastTunnelError = err
            End If
        End Sub

        ' The desktop can run from the repo's bin tree, a published dist folder, or beside the
        ' portal checkout; probe the same relative locations for each bundled artifact.
        Private Shared Function RuntimePathCandidates(ParamArray relativeParts As String()) As String()
            Dim relative = Path.Combine(relativeParts)
            Return New String() {
                Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", "..", "..", "..", relative)),
                Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", relative)),
                Path.GetFullPath(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, relative))
            }
        End Function

        Private Shared Sub EnsureMySqlRunning()
            If IsPortListening(3306) Then Return
            If TryStartBundledMySql() Then Return
            TryStartLaragonMySql()
        End Sub

        Private Shared Function TryStartBundledMySql() As Boolean
            For Each baseDir As String In RuntimePathCandidates("portal", "runtime")
                Dim mysqldExe = Path.Combine(baseDir, "mysql", "mysqld.exe")
                If Not File.Exists(mysqldExe) Then
                    mysqldExe = Path.Combine(baseDir, "mysql", "bin", "mysqld.exe")
                End If
                Dim myIni = Path.Combine(baseDir, "mysql", "my.ini")
                Dim dataDir = Path.Combine(baseDir, "data")
                Dim mysqlBase = Path.Combine(baseDir, "mysql")
                Dim shareDir = Path.Combine(baseDir, "mysql", "share")

                If File.Exists(mysqldExe) AndAlso Directory.Exists(dataDir) Then
                    Try
                        Dim args = $"--datadir=""{dataDir}"""
                        If File.Exists(myIni) Then
                            args = $"--defaults-file=""{myIni}"" " & args
                        End If
                        If Directory.Exists(mysqlBase) Then
                            args &= $" --basedir=""{mysqlBase}"""
                        End If
                        If Directory.Exists(shareDir) Then
                            args &= $" --lc-messages-dir=""{shareDir}"""
                        End If
                        _mysqlProcess = Process.Start(New ProcessStartInfo With {
                            .FileName = mysqldExe,
                            .Arguments = args,
                            .CreateNoWindow = True,
                            .UseShellExecute = False,
                            .WindowStyle = ProcessWindowStyle.Hidden
                        })
                        For waitIdx As Integer = 1 To 8
                            Threading.Thread.Sleep(500)
                            If IsPortListening(3306) Then Return True
                        Next
                    Catch
                    End Try
                End If
            Next
            Return False
        End Function

        Private Shared Sub TryStartLaragonMySql()
            Const laragonMysql = "C:\laragon\bin\mysql"
            If Directory.Exists(laragonMysql) Then
                For Each dirPath As String In Directory.GetDirectories(laragonMysql, "mysql-*")
                    Dim cand = Path.Combine(dirPath, "bin", "mysqld.exe")
                    If File.Exists(cand) Then
                        Try
                            ' Tracked like the bundled mysqld so StopServer can kill it; an
                            ' untracked spawn outlives the app and squats on port 3306.
                            _mysqlProcess = Process.Start(New ProcessStartInfo With {
                                .FileName = cand,
                                .CreateNoWindow = True,
                                .UseShellExecute = False,
                                .WindowStyle = ProcessWindowStyle.Hidden
                            })
                            Threading.Thread.Sleep(800)
                            Return
                        Catch
                        End Try
                    End If
                Next
            End If
        End Sub

        Private Shared Function IsPortListening(port As Integer) As Boolean
            Try
                Using client As New TcpClient()
                    Dim ar = client.BeginConnect("127.0.0.1", port, Nothing, Nothing)
                    Dim success = ar.AsyncWaitHandle.WaitOne(TimeSpan.FromMilliseconds(500))
                    If Not success Then Return False
                    client.EndConnect(ar)
                    Return True
                End Using
            Catch
                Return False
            End Try
        End Function

        Private Shared Function ResolvePortalPublicDir() As String
            Dim candidates As New List(Of String)(RuntimePathCandidates("portal", "public"))
            candidates.Add("C:\laragon\www\portal\public")

            For Each cand In candidates
                If Directory.Exists(cand) AndAlso File.Exists(Path.Combine(cand, "index.php")) Then
                    Return cand
                End If
            Next

            Return Nothing
        End Function

        Private Shared Function ResolvePhpExecutable() As String
            For Each cand As String In RuntimePathCandidates("portal", "runtime", "php", "php.exe")
                If File.Exists(cand) Then Return cand
            Next

            ' Fallback to Laragon PHP
            Const laragonPhpDir = "C:\laragon\bin\php"
            If Directory.Exists(laragonPhpDir) Then
                For Each dirPath As String In Directory.GetDirectories(laragonPhpDir, "php-*")
                    Dim cand = Path.Combine(dirPath, "php.exe")
                    If File.Exists(cand) Then Return cand
                Next
            End If

            ' 3. Fallback to XAMPP PHP
            Const xamppPhp = "C:\xampp\php\php.exe"
            If File.Exists(xamppPhp) Then Return xamppPhp

            ' 4. Fallback to system PATH
            Dim pathEnv = Environment.GetEnvironmentVariable("PATH")
            If Not String.IsNullOrEmpty(pathEnv) Then
                For Each p In pathEnv.Split(";"c)
                    If Not String.IsNullOrWhiteSpace(p) Then
                        Dim cand = Path.Combine(p.Trim(), "php.exe")
                        If File.Exists(cand) Then Return cand
                    End If
                Next
            End If

            Return Nothing
        End Function

        ''' <summary>
        ''' Locates the bundled cloudflared executable.
        ''' </summary>
        Public Shared Function ResolveCloudflaredExecutable() As String
            For Each fileName In {"cloudflared.exe", "cloudflared-windows-amd64.exe"}
                For Each cand In RuntimePathCandidates("portal", fileName)
                    If File.Exists(cand) Then Return cand
                Next
            Next

            Return Nothing
        End Function

        ''' <summary>
        ''' Starts Cloudflare Tunnel headlessly with ZERO popup windows, captures the public URL,
        ''' and stops cleanly on app exit.
        ''' </summary>
        Public Shared Async Function StartCloudflareTunnelHeadlessAsync(Optional statusCallback As Action(Of String) = Nothing) As Task(Of String)
            Try
                _lastTunnelError = Nothing
                If IsTunnelRunning AndAlso Not String.IsNullOrEmpty(_activeTunnelUrl) Then
                    statusCallback?.Invoke($"Cloudflare Live: {_activeTunnelUrl}")
                    Return _activeTunnelUrl
                End If

                statusCallback?.Invoke("Cloudflare: Starting local portal service...")
                Await Task.Run(Sub()
                                   EnsureMySqlRunning()
                                   StartHeadlessServer()
                               End Sub).ConfigureAwait(False)

                Dim exePath = ResolveCloudflaredExecutable()
                If String.IsNullOrEmpty(exePath) OrElse Not File.Exists(exePath) Then
                    _lastTunnelError = "cloudflared.exe was not found in portal folder."
                    statusCallback?.Invoke($"Cloudflare: {_lastTunnelError}")
                    Return Nothing
                End If

                SyncLock _syncLock
                    If _cloudflaredProcess IsNot Nothing AndAlso _cloudflaredProcess.HasExited Then
                        _cloudflaredProcess.Dispose()
                        _cloudflaredProcess = Nothing
                        _activeTunnelUrl = Nothing
                    End If
                    If _cloudflaredProcess Is Nothing Then
                        Dim uriStr = BuildTunnelTargetUrl()
                        Dim psi As New ProcessStartInfo With {
                            .FileName = exePath,
                            .Arguments = BuildCloudflaredArguments(uriStr),
                            .CreateNoWindow = True,
                            .UseShellExecute = False,
                            .WindowStyle = ProcessWindowStyle.Hidden,
                            .RedirectStandardError = True,
                            .RedirectStandardOutput = True,
                            .WorkingDirectory = Path.GetDirectoryName(exePath)
                        }

                        _cloudflaredProcess = New Process With {
                            .StartInfo = psi,
                            .EnableRaisingEvents = True
                        }

                        AddHandler _cloudflaredProcess.ErrorDataReceived, AddressOf CaptureTunnelUrlFromOutput
                        AddHandler _cloudflaredProcess.OutputDataReceived, AddressOf CaptureTunnelUrlFromOutput

                        _cloudflaredProcess.Start()
                        _cloudflaredProcess.BeginErrorReadLine()
                        _cloudflaredProcess.BeginOutputReadLine()
                    End If
                End SyncLock

                statusCallback?.Invoke("Cloudflare: Connecting secure tunnel...")

                ' Query the metrics server on http://127.0.0.1:20241/quicktunnel or wait for output regex
                Await PollTunnelUrlFromMetrics(statusCallback).ConfigureAwait(False)

                If Not String.IsNullOrEmpty(_activeTunnelUrl) Then
                    WriteTunnelUrlJs(_activeTunnelUrl)
                    statusCallback?.Invoke($"Cloudflare Live: {_activeTunnelUrl}")
                    Return _activeTunnelUrl
                Else
                    If String.IsNullOrWhiteSpace(_lastTunnelError) Then
                        _lastTunnelError = "Timed out waiting for trycloudflare.com public link."
                    End If
                    StopTunnel()
                    statusCallback?.Invoke($"Cloudflare: {_lastTunnelError}")
                    Return Nothing
                End If
            Catch ex As Exception
                _lastTunnelError = ex.Message
                statusCallback?.Invoke("Failed to launch Cloudflare Tunnel: " & ex.Message)
                Return Nothing
            End Try
        End Function

        ''' <summary>Waits for the public hostname to land: poll the local quicktunnel
        ''' metrics endpoint every 400 ms up to 45 tries (~18s), while the output regex handlers
        ''' race the same shared _activeTunnelUrl from the process pipe. Stops immediately if
        ''' cloudflared exits early so crashes/429s fail fast with real diagnostics.</summary>
        Private Shared Async Function PollTunnelUrlFromMetrics(Optional statusCallback As Action(Of String) = Nothing) As Task
            Using client As New HttpClient() With {.Timeout = TimeSpan.FromSeconds(2)}
                For i As Integer = 1 To 45
                    If Not String.IsNullOrEmpty(_activeTunnelUrl) Then
                        Exit For
                    End If

                    Dim exited As Boolean = False
                    Dim exitCode As Integer = 0
                    SyncLock _syncLock
                        If _cloudflaredProcess Is Nothing OrElse _cloudflaredProcess.HasExited Then
                            exited = True
                            If _cloudflaredProcess IsNot Nothing Then
                                Try
                                    exitCode = _cloudflaredProcess.ExitCode
                                Catch
                                End Try
                            End If
                        End If
                    End SyncLock
                    If exited Then
                        If String.IsNullOrWhiteSpace(_lastTunnelError) Then
                            _lastTunnelError = $"cloudflared exited with code {exitCode}."
                        End If
                        Exit For
                    End If

                    If i > 1 AndAlso (i Mod 5 = 0) Then
                        statusCallback?.Invoke($"Cloudflare: Waiting for public link ({(i * 400) \ 1000}s)...")
                    End If

                    Await Task.Delay(400).ConfigureAwait(False)

                    Try
                        Dim json = Await client.GetStringAsync("http://127.0.0.1:20241/quicktunnel").ConfigureAwait(False)
                        If Not String.IsNullOrWhiteSpace(json) AndAlso json.Contains("hostname") Then
                            Dim idx = json.IndexOf("""hostname"":""", StringComparison.OrdinalIgnoreCase)
                            If idx >= 0 Then
                                Dim startIdx = idx + 12
                                Dim endIdx = json.IndexOf(""""c, startIdx)
                                If endIdx > startIdx Then
                                    Dim host = json.Substring(startIdx, endIdx - startIdx)
                                    If Not String.IsNullOrWhiteSpace(host) Then
                                        _activeTunnelUrl = "https://" & host
                                        Exit For
                                    End If
                                End If
                            End If
                        End If
                    Catch
                    End Try
                Next
            End Using
        End Function
    End Class
End Namespace
