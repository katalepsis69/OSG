Option Explicit On
Option Strict On

Imports System
Imports System.Drawing
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class ReleasePlumbingTests

        <TestMethod>
        Public Sub ParseBuildStamp_ReadsStampFromReleaseBody()
            Dim body = "### What's New in v2.1.6" & vbCrLf & vbCrLf & "- Fixed a thing" & vbCrLf & vbCrLf & "<!-- build:2026-10-03T14:22:11Z -->"
            Assert.AreEqual(New DateTime(2026, 10, 3, 14, 22, 11, DateTimeKind.Utc), AppUpdateService.ParseBuildStamp(body))
        End Sub

        <TestMethod>
        Public Sub ParseBuildStamp_UnstampedBodyYieldsMinValue()
            Assert.AreEqual(DateTime.MinValue, AppUpdateService.ParseBuildStamp("notes without a stamp"))
            Assert.AreEqual(DateTime.MinValue, AppUpdateService.ParseBuildStamp(Nothing))
        End Sub

        <TestMethod>
        Public Sub ParseInformationalStamp_StripsSdkSourceRevisionSuffix()
            Dim expected = New DateTime(2026, 10, 3, 14, 22, 11, DateTimeKind.Utc)
            Assert.AreEqual(expected, AppUpdateService.ParseInformationalStamp("2.1.6+2026-10-03T14:22:11Z.d196c725"))
            Assert.AreEqual(DateTime.MinValue, AppUpdateService.ParseInformationalStamp("2.1.6"))
        End Sub

        <TestMethod>
        Public Sub IsRepublishNewer_OnlyANewerStampCounts()
            Dim newer = New DateTime(2026, 10, 3, 14, 22, 11, DateTimeKind.Utc)
            Dim older = newer.AddMinutes(-1)
            Assert.IsTrue(AppUpdateService.IsRepublishNewer(newer, older))
            Assert.IsFalse(AppUpdateService.IsRepublishNewer(older, newer))
            Assert.IsFalse(AppUpdateService.IsRepublishNewer(DateTime.MinValue, older))
        End Sub

        <TestMethod>
        Public Sub IsSameVersion_NormalizesTwoPartTags()
            Assert.IsTrue(AppUpdateService.IsSameVersion(New Version(2, 2), New Version(2, 2, 0, 0)))
            Assert.IsTrue(AppUpdateService.IsSameVersion(New Version(2, 1, 6), New Version(2, 1, 6, 0)))
            Assert.IsFalse(AppUpdateService.IsSameVersion(New Version(2, 2), New Version(2, 1, 6, 0)))
        End Sub

        <TestMethod>
        Public Sub FormatVersion_AlwaysTwoParts()
            Assert.AreEqual("2.2", AppUpdateService.FormatVersion(New Version(2, 2, 0, 0)))
            Assert.AreEqual("2.1", AppUpdateService.FormatVersion(New Version(2, 1, 6, 0)))
        End Sub

        <TestMethod>
        Public Sub FormatTagLabel_ReducesToTwoParts()
            Assert.AreEqual("v2.1", AppUpdateService.FormatTagLabel("v2.1.5"))
            Assert.AreEqual("v2.2", AppUpdateService.FormatTagLabel("v2.2"))
            Assert.AreEqual("weird-tag", AppUpdateService.FormatTagLabel("weird-tag"))
        End Sub

        <TestMethod>
        Public Sub NormalizeVersion_MatchesTwoPartTagsAgainstCuratedEntries()
            Assert.AreEqual(FormWhatsNew.NormalizeVersion("v2.1"), FormWhatsNew.NormalizeVersion("2.1.0.0"))
            Assert.AreNotEqual(FormWhatsNew.NormalizeVersion("v2.1"), FormWhatsNew.NormalizeVersion("v2.1.6"))
        End Sub

        <TestMethod>
        Public Sub AppendMarkdownBody_JoinsWrappedBulletsAndPreservesSubheaders()
            Dim md = "### What's New in v3.2" & vbLf & vbLf &
                     "#### Keyboard" & vbLf &
                     "- Alt+C closes the What's New window again. Download stop button renamed Stop Download," & vbLf &
                     "  shortcut Alt+S (old Cancel button fought Close for the same shortcut)." & vbLf &
                     "- Enter and Escape close the What's New window." & vbLf & vbLf &
                     "#### Fixes" & vbLf &
                     "- Closing the What's New window during an update download now stops the download." & vbLf & vbLf &
                     "<!-- build:2026-11-08T23:01:39Z -->"

            Using rtb As New RichTextBox()
                Dim h = rtb.Handle
                FormWhatsNew.AppendMarkdownBody(rtb, md)
                Dim rendered = rtb.Text

                Assert.IsFalse(rendered.Contains("What's New in v3.2"), "Top release heading is already shown in the section header")
                Assert.IsFalse(rendered.Contains("build:"), "Build stamp comment must not appear in rendered text")
                Assert.IsTrue(rendered.Contains("Keyboard"), "Category subheader Keyboard must be rendered")
                Assert.IsTrue(rendered.Contains("Fixes"), "Category subheader Fixes must be rendered")
                Assert.IsTrue(rendered.Contains("Stop Download, shortcut Alt+S"), "Hard-wrapped bullet lines must join into one paragraph")

                ' Subheader after bullets must not inherit the bullet's hanging indent.
                Dim fixesIdx = rendered.IndexOf("Fixes", StringComparison.Ordinal)
                rtb.Select(fixesIdx, 5)
                Assert.AreEqual(0, rtb.SelectionHangingIndent, "Subheader must not inherit bullet hanging indent")
                Assert.IsTrue(rtb.SelectionFont.Bold, "Subheader must be bold")
            End Using
        End Sub

        <TestMethod>
        Public Sub SelectReleaseAssetUrl_PrefersUnifiedZipOverExeFallback()
            Dim withBoth = "{""assets"":[{""name"":""other.zip"",""browser_download_url"":""https://example.com/other.zip""},{""name"":""BTA_OSG_DocumentTracking.exe"",""browser_download_url"":""https://example.com/app.exe""},{""name"":""BTA_OSG_DocumentTracking-v3.3.zip"",""browser_download_url"":""https://example.com/bundle.zip""}]}"
            Using doc = System.Text.Json.JsonDocument.Parse(withBoth)
                Assert.AreEqual("https://example.com/bundle.zip", AppUpdateService.SelectReleaseAssetUrl(doc.RootElement.GetProperty("assets")))
            End Using

            Dim exeOnly = "{""assets"":[{""name"":""BTA_OSG_DocumentTracking.exe"",""browser_download_url"":""https://example.com/app.exe""}]}"
            Using doc = System.Text.Json.JsonDocument.Parse(exeOnly)
                Assert.AreEqual("https://example.com/app.exe", AppUpdateService.SelectReleaseAssetUrl(doc.RootElement.GetProperty("assets")))
            End Using
        End Sub

        <TestMethod>
        Public Sub SelectReleaseAssetUrl_SkipsFolderWrappedDownloadZip()
            Dim json = "{""assets"":[{""name"":""BTA_OSG_DocumentTracking-v3.3-Download.zip"",""browser_download_url"":""https://example.com/wrapped.zip""},{""name"":""BTA_OSG_DocumentTracking-v3.3.zip"",""browser_download_url"":""https://example.com/flat.zip""}]}"
            Using doc = System.Text.Json.JsonDocument.Parse(json)
                Assert.AreEqual("https://example.com/flat.zip", AppUpdateService.SelectReleaseAssetUrl(doc.RootElement.GetProperty("assets")), "Updater must take the flat bundle even when the wrapped archive is listed first")
            End Using
        End Sub

        <TestMethod>
        Public Sub FindPackageRoot_HandlesFlatAndFolderWrappedExtraction()
            Dim root = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "BTA_OSG_PkgRoot_" & Guid.NewGuid().ToString("N"))
            Dim flat = System.IO.Path.Combine(root, "flat")
            Dim wrapped = System.IO.Path.Combine(root, "wrapped")
            Dim inner = System.IO.Path.Combine(wrapped, "BTA_OSG_DocumentTracking-v3.3")
            System.IO.Directory.CreateDirectory(flat)
            System.IO.Directory.CreateDirectory(inner)
            Try
                System.IO.File.WriteAllText(System.IO.Path.Combine(flat, "BTA_OSG_DocumentTracking.exe"), "x")
                System.IO.File.WriteAllText(System.IO.Path.Combine(inner, "BTA_OSG_DocumentTracking.exe"), "x")
                Assert.AreEqual(flat, AppUpdateService.FindPackageRoot(flat))
                Assert.AreEqual(inner, AppUpdateService.FindPackageRoot(wrapped))
            Finally
                System.IO.Directory.Delete(root, True)
            End Try
        End Sub

        <TestMethod>
        Public Sub IsZipPackageUrl_RecognizesZipAssetsWithOrWithoutQuery()
            Assert.IsTrue(AppUpdateService.IsZipPackageUrl("https://github.com/katalepsis69/OSG/releases/download/v3.3/BTA_OSG_DocumentTracking-v3.3.zip?raw=1"))
            Assert.IsFalse(AppUpdateService.IsZipPackageUrl("https://github.com/katalepsis69/OSG/releases/download/v3.2/BTA_OSG_DocumentTracking.exe"))
        End Sub

        <TestMethod>
        Public Sub BuildApplyScriptContent_WithPackageRoot_UpdatesPortalPreservingExistingSecretsAndData()
            Dim script = AppUpdateService.BuildApplyScriptContent("C:\Apps\OSG\BTA_OSG_DocumentTracking.exe", 1234, "C:\Temp\extracted\BTA_OSG_DocumentTracking.exe", "C:\Temp\extracted")
            Assert.IsTrue(script.Contains("robocopy ""C:\Temp\extracted\Resources"" ""C:\Apps\OSG\Resources"""), "Package update must sync Resources.")
            Assert.IsTrue(script.Contains("robocopy ""C:\Temp\extracted\portal"" ""C:\Apps\OSG\portal"""), "Package update must sync portal.")
            Assert.IsTrue(script.Contains("if exist ""C:\Apps\OSG\portal\config\secrets.local"""), "Package update must preserve existing workstation secrets.local while allowing fresh install when missing.")
            Assert.IsTrue(script.Contains("appsettings.local.json"), "Package update must preserve workstation SQL config.")
        End Sub
    End Class
End Namespace
