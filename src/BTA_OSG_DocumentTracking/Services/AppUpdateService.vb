Option Explicit On
Option Strict On

Imports System
Imports System.Diagnostics
Imports System.Globalization
Imports System.IO
Imports System.IO.Compression
Imports System.Net.Http
Imports System.Net.Http.Headers
Imports System.Reflection
Imports System.Text.Json
Imports System.Threading.Tasks
Imports System.Windows.Forms

Namespace BTA_OSG
    Public Class UpdateInfo
        Public Property Success As Boolean
        Public Property HasUpdate As Boolean
        Public Property IsRepublish As Boolean
        Public Property LatestVersion As String = ""
        Public Property DownloadUrl As String = ""
        Public Property ReleaseNotes As String = ""
        Public Property ErrorMessage As String = ""
        Public Property PublishedAt As DateTime = DateTime.MinValue
    End Class

    ''' <summary>Download progress for the updater: Percent is -1 while the size is unknown,
    ''' and Label is a ready-to-show line for the update button.</summary>
    Public Class DownloadProgressInfo
        Public Property Percent As Integer = -1
        Public Property Label As String = ""
    End Class

    ''' <summary>
    ''' Minimal 1-click self-updater using native .NET stdlib and GitHub Releases.
    ''' </summary>
    Public Module AppUpdateService
        Private Const GitHubRepo As String = "katalepsis69/OSG"
        ' API calls fail fast on an offline LAN (10s budget); the exe download streams for
        ' minutes, so it gets its own client with no overall timeout and reports progress
        ' instead. One shared client would mean either a hung metadata check or an update
        ' that can never finish.
        Private ReadOnly Http As New HttpClient() With {.Timeout = TimeSpan.FromSeconds(10)}
        Private ReadOnly DownloadHttp As New HttpClient() With {.Timeout = System.Threading.Timeout.InfiniteTimeSpan}

        Public Async Function CheckUpdateInfoAsync() As Task(Of UpdateInfo)
            Dim info As New UpdateInfo()
            Try
                Http.DefaultRequestHeaders.UserAgent.Clear()
                Http.DefaultRequestHeaders.UserAgent.Add(New ProductInfoHeaderValue("BTA_OSG_Updater", "1.0"))

                Dim token = Environment.GetEnvironmentVariable("GITHUB_TOKEN")
                If Not String.IsNullOrEmpty(token) Then
                    Http.DefaultRequestHeaders.Authorization = New AuthenticationHeaderValue("Bearer", token)
                End If

                Dim url = $"https://api.github.com/repos/{GitHubRepo}/releases/latest"
                Dim response = Await Http.GetAsync(url).ConfigureAwait(False)

                If Not response.IsSuccessStatusCode Then
                    info.Success = False
                    info.ErrorMessage = $"GitHub Releases returned HTTP {response.StatusCode}."
                    Return info
                End If

                Dim json = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
                Using doc = JsonDocument.Parse(json)
                    Dim root = doc.RootElement
                    If Not root.TryGetProperty("tag_name", Nothing) Then
                        info.Success = False
                        info.ErrorMessage = "Release tag name not found."
                        Return info
                    End If

                    Dim tagName = root.GetProperty("tag_name").GetString()
                    If String.IsNullOrWhiteSpace(tagName) Then
                        info.Success = False
                        info.ErrorMessage = "Empty release tag name."
                        Return info
                    End If

                    info.LatestVersion = tagName

                    If root.TryGetProperty("published_at", Nothing) Then
                        info.PublishedAt = ParseUtcStamp(root.GetProperty("published_at").GetString())
                    End If

                    If root.TryGetProperty("body", Nothing) Then
                        info.ReleaseNotes = root.GetProperty("body").GetString()
                    End If

                    Dim cleanTag = tagName.TrimStart("v"c, "V"c)
                    Dim currentVer = Assembly.GetExecutingAssembly().GetName().Version
                    If currentVer Is Nothing Then currentVer = New Version(1, 0, 0)

                    Dim latestVer As Version = Nothing
                    If Not Version.TryParse(cleanTag, latestVer) Then
                        Version.TryParse(cleanTag & ".0", latestVer)
                    End If

                    ' Same-version republish detection. Every publish stamps the build with a UTC
                    ' timestamp (InformationalVersion "2.1.6+<stamp>") and appends the same stamp
                    ' to the release body. A release whose stamp is newer than this build's own
                    ' stamp is a republish under the same version, and the update must be offered.
                    Dim localBuildStamp = GetLocalBuildStamp()
                    Dim releaseBuildStamp = ParseBuildStamp(info.ReleaseNotes)

                    ' Locate our release asset by name: prefer the unified BTA_OSG*.zip bundle
                    ' (desktop exe + Resources + portal), falling back to legacy BTA_OSG*.exe assets.
                    Dim downloadUrl As String = ""
                    If root.TryGetProperty("assets", Nothing) Then
                        downloadUrl = SelectReleaseAssetUrl(root.GetProperty("assets"))
                    End If
                    info.DownloadUrl = downloadUrl

                    info.Success = True
                    PopulateUpdateFlags(info, latestVer, currentVer, releaseBuildStamp, localBuildStamp)
                    Return info
                End Using
            Catch ex As Exception
                info.Success = False
                info.ErrorMessage = ex.Message
                Return info
            End Try
        End Function

        Public Class ReleaseHistoryEntry
        Public Property TagName As String = ""
        Public Property Body As String = ""
        Public Property PublishedAt As DateTime = DateTime.MinValue
    End Class

    ''' <summary>
    ''' Past releases, newest first. The GitHub releases list is the changelog's single
    ''' source of truth; the dialog's local curated history is only the offline fallback
    ''' and the pre-2.1.0 era that predates publishing releases.
    ''' </summary>
    Public Async Function GetRecentReleasesAsync() As Task(Of List(Of ReleaseHistoryEntry))
        Dim entries As New List(Of ReleaseHistoryEntry)()
        Try
            Http.DefaultRequestHeaders.UserAgent.Clear()
            Http.DefaultRequestHeaders.UserAgent.Add(New ProductInfoHeaderValue("BTA_OSG_Updater", "1.0"))

            Dim response = Await Http.GetAsync($"https://api.github.com/repos/{GitHubRepo}/releases").ConfigureAwait(False)
            If Not response.IsSuccessStatusCode Then Return entries

            Dim json = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)
            Using doc = JsonDocument.Parse(json)
                For Each rel In doc.RootElement.EnumerateArray()
                    Dim tag = ""
                    If rel.TryGetProperty("tag_name", Nothing) Then tag = rel.GetProperty("tag_name").GetString()
                    If String.IsNullOrWhiteSpace(tag) Then Continue For

                    Dim body = ""
                    If rel.TryGetProperty("body", Nothing) AndAlso rel.GetProperty("body").ValueKind = JsonValueKind.String Then
                        body = rel.GetProperty("body").GetString()
                    End If
                    Dim pubAt As DateTime = DateTime.MinValue
                    If rel.TryGetProperty("published_at", Nothing) Then
                        pubAt = ParseUtcStamp(rel.GetProperty("published_at").GetString())
                    End If
                    entries.Add(New ReleaseHistoryEntry With {.TagName = tag, .Body = If(body, ""), .PublishedAt = pubAt})
                Next
            End Using
        Catch ex As Exception
            ' Offline or rate-limited: an empty list simply tells the dialog to fall back
            ' to its local curated history, which covers every version including 2.1.4.
        End Try
        Return entries
    End Function

    ''' <summary>
    ''' True when a release tag and an installed assembly version describe the same release
    ''' despite different part counts ("2.2" vs "2.2.0.0"); missing parts read as zero.
    ''' </summary>
    Friend Function IsSameVersion(releaseVer As Version, currentVer As Version) As Boolean
        If releaseVer Is Nothing OrElse currentVer Is Nothing Then Return False
        Return releaseVer.Major = currentVer.Major AndAlso
               Math.Max(releaseVer.Minor, 0) = Math.Max(currentVer.Minor, 0) AndAlso
               Math.Max(releaseVer.Build, 0) = Math.Max(currentVer.Build, 0) AndAlso
               Math.Max(releaseVer.Revision, 0) = Math.Max(currentVer.Revision, 0)
    End Function

    ''' <summary>
    ''' Version as the office reads it: two parts when patch is zero ("3.4.0.0" -> "3.4"),
    ''' or three parts when a patch number is present ("3.4.1.0" -> "3.4.1").
    ''' </summary>
    Friend Function FormatVersion(v As Version) As String
        If v Is Nothing Then Return ""
        If v.Build > 0 Then
            Return v.Major & "." & v.Minor & "." & v.Build
        End If
        Return v.Major & "." & v.Minor
    End Function

    ''' <summary>
    ''' Release tag as the office reads it: "v3.4.1" stays "v3.4.1", while "v3.4.0" and "v3.4"
    ''' both read "v3.4". Unparsable tags pass through untouched.
    ''' </summary>
    Friend Function FormatTagLabel(tagName As String) As String
        Dim parsed As Version = Nothing
        If Version.TryParse(If(tagName, "").Trim().TrimStart("v"c, "V"c), parsed) Then
            Return "v" & FormatVersion(parsed)
        End If
        Return If(tagName, "")
    End Function

    Friend Sub PopulateUpdateFlags(info As UpdateInfo, latestVer As Version, currentVer As Version, releaseBuildStamp As DateTime, localBuildStamp As DateTime)
        Dim versionDelta = (latestVer IsNot Nothing AndAlso latestVer > currentVer)
        Dim sameVersion = IsSameVersion(latestVer, currentVer)
        Dim republish = (sameVersion AndAlso IsRepublishNewer(releaseBuildStamp, localBuildStamp))
        info.HasUpdate = (versionDelta OrElse republish) AndAlso Not String.IsNullOrEmpty(info.DownloadUrl)
        info.IsRepublish = info.HasUpdate AndAlso republish
    End Sub

    ''' <summary>
    ''' True when a same-version release stamped releaseStamp must still be treated as an
    ''' update over an installed build carrying localStamp (the release is a republish).
    ''' Either stamp missing keeps the plain version comparison.
    ''' </summary>
    Friend Function IsRepublishNewer(releaseStamp As DateTime, localStamp As DateTime) As Boolean
        Return releaseStamp <> DateTime.MinValue AndAlso localStamp <> DateTime.MinValue AndAlso releaseStamp > localStamp
    End Function

    ''' <summary>
    ''' Parse a timestamp string ("2026-10-03T14:22:11Z" or GitHub's ISO form) as UTC,
    ''' or MinValue when absent or unparsable.
    ''' </summary>
    Friend Function ParseUtcStamp(text As String) As DateTime
        Dim stamp As DateTime
        If DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, stamp) Then Return stamp
        Return DateTime.MinValue
    End Function

    ''' <summary>
    ''' The stamp inside an InformationalVersion string, the part after '+' up to the SDK's
    ''' "." source-revision suffix ("2.1.6+2026-10-03T14:22:11Z.d196c72"). MinValue when the
    ''' build carries no stamp.
    ''' </summary>
    Friend Function ParseInformationalStamp(infoVer As String) As DateTime
        If String.IsNullOrEmpty(infoVer) Then Return DateTime.MinValue
        Dim plus = infoVer.IndexOf("+"c)
        If plus < 0 Then Return DateTime.MinValue

        Dim suffix = infoVer.Substring(plus + 1)
        Dim dot = suffix.IndexOf("."c)
        If dot >= 0 Then suffix = suffix.Substring(0, dot)
        Return ParseUtcStamp(suffix)
    End Function

    ''' <summary>
    ''' The stamp of the running build: InformationalVersion build metadata when present
    ''' ("2.1.6+2026-10-03T14:22:11Z"), else the exe file's write time so copies installed
    ''' before stamping existed can still detect a republish.
    ''' </summary>
    Friend Function GetLocalBuildStamp() As DateTime
        Dim attr = Assembly.GetExecutingAssembly().GetCustomAttribute(Of AssemblyInformationalVersionAttribute)()
        Dim stamp = ParseInformationalStamp(If(attr IsNot Nothing, attr.InformationalVersion, ""))
        If stamp <> DateTime.MinValue Then Return stamp

        Try
            Dim exePath = Environment.ProcessPath
            If Not String.IsNullOrEmpty(exePath) AndAlso File.Exists(exePath) Then
                Return File.GetLastWriteTimeUtc(exePath)
            End If
        Catch
            ' Best-effort fallback; without a stamp the same-version republish check is skipped.
        End Try
        Return DateTime.MinValue
    End Function

    ''' <summary>
    ''' The build stamp publish-release.ps1 writes into the release body as an HTML comment,
    ''' or MinValue for releases that predate stamping.
    ''' </summary>
    Friend Function SelectReleaseAssetUrl(assetsElement As JsonElement) As String
        If assetsElement.ValueKind <> JsonValueKind.Array Then Return ""
        Dim fallbackExeUrl As String = ""
        For Each asset In assetsElement.EnumerateArray()
            Dim nameProp As JsonElement = Nothing
            Dim urlProp As JsonElement = Nothing
            If Not asset.TryGetProperty("name", nameProp) OrElse Not asset.TryGetProperty("browser_download_url", urlProp) Then Continue For
            Dim name = nameProp.GetString()
            Dim url = urlProp.GetString()
            If String.IsNullOrWhiteSpace(name) OrElse String.IsNullOrWhiteSpace(url) Then Continue For
            If name.StartsWith("BTA_OSG", StringComparison.OrdinalIgnoreCase) Then
                If name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) Then
                    ' The "-Download" archive wraps everything in one folder for manual installs;
                    ' the updater wants the flat bundle with the exe at the zip root.
                    If name.EndsWith("-Download.zip", StringComparison.OrdinalIgnoreCase) Then Continue For
                    Return url
                ElseIf fallbackExeUrl.Length = 0 AndAlso name.EndsWith(".exe", StringComparison.OrdinalIgnoreCase) Then
                    fallbackExeUrl = url
                End If
            End If
        Next
        Return fallbackExeUrl
    End Function

    ''' <summary>The folder holding BTA_OSG_DocumentTracking.exe: the extraction root for flat
    ''' bundles, or its single top-level subfolder for a folder-wrapped archive. Falls back to
    ''' the root so the caller's missing-exe error still fires.</summary>
    Friend Function FindPackageRoot(extractedDir As String) As String
        If File.Exists(Path.Combine(extractedDir, "BTA_OSG_DocumentTracking.exe")) Then Return extractedDir
        For Each childDir In Directory.GetDirectories(extractedDir)
            If File.Exists(Path.Combine(childDir, "BTA_OSG_DocumentTracking.exe")) Then Return childDir
        Next
        Return extractedDir
    End Function

    Friend Function IsZipPackageUrl(downloadUrl As String) As Boolean
        If String.IsNullOrWhiteSpace(downloadUrl) Then Return False
        Dim parsed As Uri = Nothing
        If Uri.TryCreate(downloadUrl.Trim(), UriKind.Absolute, parsed) Then
            Return parsed.AbsolutePath.EndsWith(".zip", StringComparison.OrdinalIgnoreCase)
        End If
        Return downloadUrl.Trim().EndsWith(".zip", StringComparison.OrdinalIgnoreCase)
    End Function

    Friend Function ParseBuildStamp(body As String) As DateTime
        Const marker As String = "<!-- build:"
        If String.IsNullOrEmpty(body) Then Return DateTime.MinValue

        Dim start = body.IndexOf(marker, StringComparison.Ordinal)
        If start < 0 Then Return DateTime.MinValue

        Dim finish = body.IndexOf("-->", start + marker.Length, StringComparison.Ordinal)
        If finish < 0 Then Return DateTime.MinValue

        Return ParseUtcStamp(body.Substring(start + marker.Length, finish - start - marker.Length).Trim())
    End Function

        ''' <param name="cancelToken">Wire the download's no-overall-timeout decision to a
        ''' cancel affordance: the caller owns the token and can abort a stalled stream,
        ''' which is the visible-and-cancellable contract for an unbounded read loop.</param>
        ''' <returns>True when the apply script was started and the caller must exit so
        ''' it can swap the exe; False on cancel or failure. The exit decision lives in
        ''' the caller (which awaits on the UI thread) because every Await below resumes
        ''' on a worker thread via ConfigureAwait(False).</returns>
        Public Async Function DownloadAndApplyAsync(downloadUrl As String, ownerForm As Form, Optional progress As IProgress(Of DownloadProgressInfo) = Nothing, Optional cancelToken As System.Threading.CancellationToken = Nothing) As Task(Of Boolean)
            Try
                If String.IsNullOrWhiteSpace(downloadUrl) Then
                    Throw New InvalidOperationException("Download URL is empty.")
                End If

                Dim tempDir = Path.Combine(Path.GetTempPath(), "BTA_OSG_Update")
                If Directory.Exists(tempDir) Then
                    Try
                        Directory.Delete(tempDir, True)
                    Catch
                    End Try
                End If
                Directory.CreateDirectory(tempDir)

                If IsZipPackageUrl(downloadUrl) Then
                    Dim tempZip = Path.Combine(tempDir, "BTA_OSG_DocumentTracking.zip")
                    Dim extractedDir = Path.Combine(tempDir, "extracted")

                    progress?.Report(New DownloadProgressInfo With {.Percent = -1, .Label = "Connecting to release server..."})
                    Await StreamDownloadToAsync(downloadUrl, tempZip, progress, cancelToken)
                    If progress IsNot Nothing Then
                        progress.Report(New DownloadProgressInfo With {.Percent = 100, .Label = "Extracting package..."})
                    End If
                    ZipFile.ExtractToDirectory(tempZip, extractedDir, True)

                    ' Flat bundles keep the exe at the root; a folder-wrapped archive keeps it one level down.
                    Dim packageRoot = FindPackageRoot(extractedDir)
                    Dim extractedExe = Path.Combine(packageRoot, "BTA_OSG_DocumentTracking.exe")
                    If Not File.Exists(extractedExe) Then
                        Throw New InvalidOperationException("Downloaded archive does not contain BTA_OSG_DocumentTracking.exe.")
                    End If

                    ' Release any running bundled PHP/MySQL/tunnel locks before replacing portal files.
                    PortalServerManager.StopServer()
                    ArmApplyScript(tempDir, extractedExe, packageRoot)
                Else
                    Dim tempExe = Path.Combine(tempDir, "BTA_OSG_DocumentTracking.exe")
                    progress?.Report(New DownloadProgressInfo With {.Percent = -1, .Label = "Connecting to release server..."})
                    Await StreamDownloadToAsync(downloadUrl, tempExe, progress, cancelToken)
                    PortalServerManager.StopServer()
                    ArmApplyScript(tempDir, tempExe, Nothing)
                End If

                ' The caller exits on the UI thread once it sees True; a worker-thread
                ' Application.Exit here violated the UI-thread rule for no gain.
                Return True
            Catch cancelEx As OperationCanceledException
                ' User-initiated cancel, not a failure: remove temporary update files and
                ' leave the previous build untouched. The caller restores its own UI.
                Try
                    Dim updateRoot = Path.Combine(Path.GetTempPath(), "BTA_OSG_Update")
                    If Directory.Exists(updateRoot) Then Directory.Delete(updateRoot, True)
                Catch
                End Try
                If progress IsNot Nothing Then
                    progress.Report(New DownloadProgressInfo With {.Percent = -1, .Label = "Download canceled."})
                End If
                Return False
            Catch ex As Exception
                ' Every Await above resumed on a worker thread (ConfigureAwait(False)),
                ' so report through the caller-owned progress line and marshal the
                ' dialog onto the owner's UI thread instead of showing it cross-thread.
                If progress IsNot Nothing Then
                    progress.Report(New DownloadProgressInfo With {.Percent = -1, .Label = "Update failed: " & ex.Message})
                End If
                If ownerForm IsNot Nothing AndAlso ownerForm.IsHandleCreated AndAlso Not ownerForm.IsDisposed Then
                    ownerForm.Invoke(Sub()
                                         MessageBox.Show(ownerForm, "Failed to download and apply update: " & ex.Message, "Update Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
                                     End Sub)
                End If
                Return False
            End Try
        End Function

        ''' <summary>Streams the update straight to disk with real progress. The old code
        ''' buffered the whole exe in one invisible call, so the window sat frozen on
        ''' "Downloading..." for the entire transfer and looked hung. Every Await here
        ''' resumes on a worker thread (ConfigureAwait(False)); the caller owns the UI.</summary>
        Private Async Function StreamDownloadToAsync(downloadUrl As String, tempExe As String, progress As IProgress(Of DownloadProgressInfo), cancelToken As System.Threading.CancellationToken) As Task
            DownloadHttp.DefaultRequestHeaders.UserAgent.Clear()
            DownloadHttp.DefaultRequestHeaders.UserAgent.Add(New ProductInfoHeaderValue("BTA_OSG_Updater", "1.0"))
            Using response = Await DownloadHttp.GetAsync(downloadUrl, HttpCompletionOption.ResponseHeadersRead, cancelToken).ConfigureAwait(False)
                response.EnsureSuccessStatusCode()
                Dim total As Long = If(response.Content.Headers.ContentLength.HasValue, response.Content.Headers.ContentLength.Value, -1)
                If progress IsNot Nothing Then
                    If total > 0 Then
                        progress.Report(New DownloadProgressInfo With {
                            .Percent = 0,
                            .Label = String.Format("Downloading 0.0 of {0:0.0} MB (0%)", total / 1048576.0)})
                    Else
                        progress.Report(New DownloadProgressInfo With {
                            .Percent = -1,
                            .Label = "Downloading update package..."})
                    End If
                End If
                Using source = Await response.Content.ReadAsStreamAsync().ConfigureAwait(False)
                    Using target As New FileStream(tempExe, FileMode.Create, FileAccess.Write)
                        Dim buffer(81919) As Byte
                        Dim written As Long = 0
                        Dim lastMark As Long = -1
                        While True
                            Dim read = Await source.ReadAsync(buffer, 0, buffer.Length, cancelToken).ConfigureAwait(False)
                            If read = 0 Then Exit While
                            target.Write(buffer, 0, read)
                            written += read
                            If progress IsNot Nothing Then
                                If total > 0 Then
                                    Dim percent = CInt(written * 100 \ total)
                                    If percent <> lastMark Then
                                        lastMark = percent
                                        progress.Report(New DownloadProgressInfo With {
                                            .Percent = percent,
                                            .Label = String.Format("Downloading {0:0.0} of {1:0.0} MB ({2}%)", written / 1048576.0, total / 1048576.0, percent)})
                                    End If
                                ElseIf written \ 4194304L <> lastMark Then
                                    ' Server sent no length: report every ~4 MB, marquee bar.
                                    lastMark = written \ 4194304L
                                    progress.Report(New DownloadProgressInfo With {
                                        .Percent = -1,
                                        .Label = String.Format("Downloading {0:0.0} MB", written / 1048576.0)})
                                End If
                            End If
                        End While
                    End Using
                End Using
            End Using
        End Function

        ''' <summary>Writes the swap script (wait for this process to exit, copy the new
        ''' exe and optional Resources/portal package over the install folder while preserving
        ''' workstation-local configs and MySQL data, unblock, restart) and launches it.</summary>
        Private Sub ArmApplyScript(tempDir As String, tempExe As String, Optional packageRootDir As String = Nothing)
            Dim currentExe = Environment.ProcessPath
            If String.IsNullOrEmpty(currentExe) Then
                currentExe = Application.ExecutablePath
            End If
            Dim currentPid = Environment.ProcessId
            Dim scriptPath = Path.Combine(tempDir, "apply_update.cmd")
            Dim script = BuildApplyScriptContent(currentExe, currentPid, tempExe, packageRootDir)

            File.WriteAllText(scriptPath, script)

            Process.Start(New ProcessStartInfo With {
                .FileName = "cmd.exe",
                .Arguments = $"/c ""{scriptPath}""",
                .CreateNoWindow = True,
                .UseShellExecute = False
            })
        End Sub

        Friend Function BuildApplyScriptContent(currentExe As String, currentPid As Integer, tempExe As String, Optional packageRootDir As String = Nothing) As String
            Dim safeCurrentExe = currentExe.Replace("'", "''")
            Dim appDir = Path.GetDirectoryName(currentExe)
            Dim lines As New System.Text.StringBuilder()
            lines.AppendLine("@echo off")
            lines.AppendLine(":wait")
            lines.AppendLine($"tasklist /fi ""PID eq {currentPid}"" | findstr ""{currentPid}"" >nul")
            lines.AppendLine("if not errorlevel 1 (timeout /t 1 /nobreak >nul & goto wait)")
            lines.AppendLine("timeout /t 1 /nobreak >nul")
            lines.AppendLine(":copyloop")
            lines.AppendLine($"copy /y ""{tempExe}"" ""{currentExe}"" >nul")
            lines.AppendLine("if errorlevel 1 (")
            lines.AppendLine("    timeout /t 1 /nobreak >nul")
            lines.AppendLine("    goto copyloop")
            lines.AppendLine(")")

            If Not String.IsNullOrWhiteSpace(packageRootDir) AndAlso Not String.IsNullOrWhiteSpace(appDir) Then
                Dim pkgRes = Path.Combine(packageRootDir, "Resources")
                Dim dstRes = Path.Combine(appDir, "Resources")
                lines.AppendLine($"if exist ""{pkgRes}"" (")
                lines.AppendLine($"    robocopy ""{pkgRes}"" ""{dstRes}"" /E /XF ""appsettings.local.json"" ""*.local.json"" /R:3 /W:1 >nul")
                lines.AppendLine(")")

                Dim pkgPortal = Path.Combine(packageRootDir, "portal")
                Dim pkgPortalData = Path.Combine(pkgPortal, "runtime", "data")
                Dim dstPortal = Path.Combine(appDir, "portal")
                Dim dstPortalData = Path.Combine(dstPortal, "runtime", "data")
                Dim dstSecrets = Path.Combine(dstPortal, "config", "secrets.local")
                lines.AppendLine($"if exist ""{pkgPortal}"" (")
                lines.AppendLine($"    if exist ""{dstPortalData}"" (")
                lines.AppendLine($"        if exist ""{dstSecrets}"" (")
                lines.AppendLine($"            robocopy ""{pkgPortal}"" ""{dstPortal}"" /E /XD ""{pkgPortalData}"" /XF ""secrets.local"" ""*.log"" ""*.pid"" ""*.err"" ""tunnel-url.js"" /R:3 /W:1 >nul")
                lines.AppendLine("        ) else (")
                lines.AppendLine($"            robocopy ""{pkgPortal}"" ""{dstPortal}"" /E /XD ""{pkgPortalData}"" /XF ""*.log"" ""*.pid"" ""*.err"" ""tunnel-url.js"" /R:3 /W:1 >nul")
                lines.AppendLine("        )")
                lines.AppendLine("    ) else (")
                lines.AppendLine($"        if exist ""{dstSecrets}"" (")
                lines.AppendLine($"            robocopy ""{pkgPortal}"" ""{dstPortal}"" /E /XF ""secrets.local"" ""*.log"" ""*.pid"" ""*.err"" ""tunnel-url.js"" /R:3 /W:1 >nul")
                lines.AppendLine("        ) else (")
                lines.AppendLine($"            robocopy ""{pkgPortal}"" ""{dstPortal}"" /E /XF ""*.log"" ""*.pid"" ""*.err"" ""tunnel-url.js"" /R:3 /W:1 >nul")
                lines.AppendLine("        )")
                lines.AppendLine("    )")
                lines.AppendLine(")")
            End If

            lines.AppendLine($"powershell -NoProfile -Command ""Unblock-File '{safeCurrentExe}'"" >nul 2>&1")
            lines.AppendLine($"start """" ""{currentExe}""")
            lines.Append("(goto) 2>nul & del ""%~f0""")
            Return lines.ToString()
        End Function

        Public Async Function CheckAndApplyUpdateAsync(ownerForm As Form, Optional onChecked As Action = Nothing, Optional onUpdateResult As Action(Of UpdateInfo) = Nothing) As Task
            Dim info = Await CheckUpdateInfoAsync().ConfigureAwait(True)
            If onChecked IsNot Nothing Then onChecked()
            If onUpdateResult IsNot Nothing Then onUpdateResult(info)
            Using dlg As New FormWhatsNew(info.HasUpdate, info.LatestVersion, info.DownloadUrl, info.ReleaseNotes, info.PublishedAt, alreadyChecked:=True, checkSucceeded:=info.Success, isRepublish:=info.IsRepublish)
                dlg.ShowDialog(ownerForm)
            End Using
        End Function
    End Module
End Namespace
