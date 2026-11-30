Option Explicit On
Option Strict On

Imports System
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    ''' <summary>
    ''' The bundled portal is a loopback-only service. A stale or foreign BaseUrl in
    ''' settings must never reach a probe or a browser launch, so every consumer goes
    ''' through NormalizedLoopbackBaseUrl.
    ''' </summary>
    <TestClass>
    Public Class PortalServerManagerTests
        <TestMethod>
        Public Sub NormalizedLoopbackBaseUrl_ReplacesNonLoopbackBaseUrl()
            Dim original = AppSettings.Instance.PortalSettings.BaseUrl
            Try
                AppSettings.Instance.PortalSettings.BaseUrl = "http://portal.example.com:8085"
                Assert.AreEqual("http://localhost:8085", PortalServerManager.NormalizedLoopbackBaseUrl(),
                                "A non-loopback BaseUrl must be replaced for probes and browser launches.")
            Finally
                AppSettings.Instance.PortalSettings.BaseUrl = original
            End Try
        End Sub

        <TestMethod>
        Public Sub NormalizedLoopbackBaseUrl_KeepsLoopbackBaseUrl()
            Dim original = AppSettings.Instance.PortalSettings.BaseUrl
            Try
                AppSettings.Instance.PortalSettings.BaseUrl = "http://127.0.0.1:9090"
                Assert.AreEqual("http://127.0.0.1:9090", PortalServerManager.NormalizedLoopbackBaseUrl(),
                                "A loopback BaseUrl the operator typed must be kept as is.")
                Assert.AreEqual("http://127.0.0.1:9090", PortalServerManager.BuildTunnelTargetUrl(),
                                "Headless Cloudflare tunnel must target the configured loopback port, not hardcoded 8085.")
            Finally
                AppSettings.Instance.PortalSettings.BaseUrl = original
            End Try
        End Sub

        <TestMethod>
        Public Sub ApplyServerEnvironment_EnablesDynamicHostAndDropsPinnedBaseUrl()
            Dim env As New System.Collections.Generic.Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase) From {
                {"PORTAL_BASE_URL", "http://localhost:8085"}
            }
            Dim settings As New PortalSettings With {
                .BridgeKey = "test-key",
                .BrevoApiKey = "xkeysib-test",
                .BrevoSenderEmail = "sender@example.com",
                .BrevoSenderName = "OSG"
            }

            PortalServerManager.ApplyServerEnvironment(env, settings, New System.Collections.Generic.Dictionary(Of String, String)())

            Assert.AreEqual("1", env("PORTAL_ALLOW_DYNAMIC_BASE_URL"))
            Assert.IsFalse(env.ContainsKey("PORTAL_BASE_URL"), "PORTAL_BASE_URL must not stay set or config.php ignores dynamic tunnel host.")
        End Sub

        <TestMethod>
        Public Sub ApplyServerEnvironment_FallsBackToSecretsLocalWhenSettingsBlank()
            Dim env As New System.Collections.Generic.Dictionary(Of String, String)(StringComparer.OrdinalIgnoreCase)
            Dim settings As New PortalSettings With {
                .BridgeKey = "",
                .BrevoApiKey = "",
                .BrevoSenderEmail = "",
                .BrevoSenderName = ""
            }
            Dim secrets As New System.Collections.Generic.Dictionary(Of String, String)(StringComparer.Ordinal) From {
                {"BRIDGE_SECRET_KEY", "abc123bridge"},
                {"BREVO_API_KEY", "xkeysib-real-key"},
                {"BREVO_SENDER_EMAIL", "osg@example.gov.ph"},
                {"BREVO_SENDER_NAME", "OSG Desk"}
            }

            PortalServerManager.ApplyServerEnvironment(env, settings, secrets)

            Assert.AreEqual("abc123bridge", env("BRIDGE_SECRET_KEY"))
            Assert.AreEqual("xkeysib-real-key", env("BREVO_API_KEY"))
            Assert.AreEqual("osg@example.gov.ph", env("BREVO_SENDER_EMAIL"))
            Assert.AreEqual("OSG Desk", env("BREVO_SENDER_NAME"))
        End Sub

        <TestMethod>
        Public Sub SyncAndLoadLocalSecrets_RoundTripsDesktopAndPortalKeys()
            Dim dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "bta_secrets_" & Guid.NewGuid().ToString("N"))
            System.IO.Directory.CreateDirectory(dir)
            Dim filePath = System.IO.Path.Combine(dir, "secrets.local")
            Try
                System.IO.File.WriteAllText(filePath, "# header comment" & Environment.NewLine & "CUSTOM_FLAG=keep_me" & Environment.NewLine & "BRIDGE_SECRET_KEY=REPLACE_WITH_64HEX_KEY" & Environment.NewLine)
                Dim settings As New PortalSettings With {
                    .BridgeKey = "0123456789abcdef",
                    .BrevoApiKey = "xkeysib-testkey-1234567890",
                    .BrevoSenderEmail = "records@bta-osg.gov.ph",
                    .BrevoSenderName = "BTA OSG Records Section"
                }

                Assert.IsTrue(PortalServerManager.SyncSecretsToLocalFile(settings, filePath))
                Dim loaded = PortalServerManager.LoadLocalSecrets(filePath)

                Assert.AreEqual("0123456789abcdef", loaded("BRIDGE_SECRET_KEY"))
                Assert.AreEqual("xkeysib-testkey-1234567890", loaded("BREVO_API_KEY"))
                Assert.AreEqual("records@bta-osg.gov.ph", loaded("BREVO_SENDER_EMAIL"))
                Assert.AreEqual("BTA OSG Records Section", loaded("BREVO_SENDER_NAME"))
                Assert.AreEqual("keep_me", loaded("CUSTOM_FLAG"))
            Finally
                If System.IO.Directory.Exists(dir) Then System.IO.Directory.Delete(dir, True)
            End Try
        End Sub

        <TestMethod>
        Public Sub BuildPhpArguments_IncludesPortableCaBundleWhenPresent()
            Dim dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "bta_php_" & Guid.NewGuid().ToString("N"))
            System.IO.Directory.CreateDirectory(dir)
            Dim phpExe = System.IO.Path.Combine(dir, "php.exe")
            Dim iniPath = System.IO.Path.Combine(dir, "php.ini")
            Dim cacert = System.IO.Path.Combine(dir, "cacert.pem")
            Try
                System.IO.File.WriteAllText(phpExe, "")
                System.IO.File.WriteAllText(iniPath, "")
                System.IO.File.WriteAllText(cacert, "")

                Dim args = PortalServerManager.BuildPhpArguments(phpExe, "127.0.0.1:8085", "C:\App\portal\public")

                Assert.IsTrue(args.Contains($"-c ""{iniPath}"""))
                Assert.IsTrue(args.Contains($"-d curl.cainfo=""{cacert}"""))
                Assert.IsTrue(args.Contains($"-d openssl.cafile=""{cacert}"""))
            Finally
                If System.IO.Directory.Exists(dir) Then System.IO.Directory.Delete(dir, True)
            End Try
        End Sub

        <TestMethod>
        Public Sub BuildCloudflaredArguments_PinsIpv4MetricsAddress()
            Dim args = PortalServerManager.BuildCloudflaredArguments("http://127.0.0.1:8085")
            Assert.IsTrue(args.Contains("--metrics 127.0.0.1:20241"), "Metrics listener must bind 127.0.0.1 so IPv4 HttpClient polling does not miss IPv6 localhost.")
            Assert.IsTrue(args.Contains("--url http://127.0.0.1:8085"))
        End Sub

        <TestMethod>
        Public Sub ParseTunnelOutputLine_ExtractsUrlAndErrorDiagnostics()
            Dim url As String = Nothing
            Dim err As String = Nothing
            Assert.IsTrue(PortalServerManager.ParseTunnelOutputLine("2026-11-30T10:00:00Z INF +--- https://demo-box-test.trycloudflare.com ---+", url, err))
            Assert.AreEqual("https://demo-box-test.trycloudflare.com", url)

            url = Nothing
            err = Nothing
            Assert.IsFalse(PortalServerManager.ParseTunnelOutputLine("2026-11-30T10:00:01Z ERR failed to request quick Tunnel: 429 Too Many Requests", url, err))
            Assert.IsNotNull(err)
            Assert.IsTrue(err.Contains("429 Too Many Requests"), "Cloudflared ERR line must be preserved for operator feedback.")
        End Sub

        <TestMethod>
        Public Sub BuildTunnelFailureMessage_ReportsRealReasonInsteadOfMissingExeGuess()
            Dim msg = PortalServerManager.BuildTunnelFailureMessage("failed to request quick Tunnel: 429 Too Many Requests")
            Assert.IsTrue(msg.Contains("429 Too Many Requests"))
            Assert.IsFalse(msg.Contains("Verify portal\cloudflared.exe exists"), "Must not blame missing cloudflared.exe when cloudflared ran and reported an error.")
        End Sub
    End Class
End Namespace
