Option Explicit On
Option Strict On

Imports System
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG

    ' The Deadline & SLA Compliance card: its layout block, ratio-bar painter, and
    ' summary updater, split from FormMain.Analytics.vb so the analytics file keeps
    ' one responsibility per partial.
    Partial Public Class FormMain

        Private pnlSlaHealth As Panel
        Private lblSlaSummary As Label
        Private lblSlaOnTrack As Label
        Private lblSlaDueSoon As Label
        Private lblSlaOverdue As Label
        Private pnlSlaRatioBar As Panel

        Private _slaOnTrackRatio As Single = 0.0F
        Private _slaDueSoonRatio As Single = 0.0F
        Private _slaOverdueRatio As Single = 0.0F

        Private Sub BuildSlaHealthCard(parent As TableLayoutPanel)
            pnlSlaHealth = New Panel With {
                .Dock = DockStyle.Fill,
                .Margin = New Padding(0),
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(14),
                .MinimumSize = New Size(CInt(Dpi(280.0F)), CInt(Dpi(210.0F)))
            }
            ApplyCardBorder(pnlSlaHealth)

            Dim pnlSlaTopBar As New Panel With {
                .Dock = DockStyle.Top,
                .Height = 4,
                .BackColor = CivicCalmTheme.ColorBadgeReceivedBg
            }

            Dim lblSlaHeader As New Label With {
                .Text = "DEADLINE & SLA COMPLIANCE",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 26,
                .Padding = New Padding(0, 6, 0, 0)
            }

            Dim lblSlaSub As New Label With {
                .Text = "Active document deadlines tracked against 24-hour warning threshold",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .Dock = DockStyle.Top,
                .Height = 20
            }

            lblSlaSummary = New Label With {
                .Text = "Total Period Documents: 0",
                .Font = CivicCalmTheme.FontFieldLabel,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .Height = 26,
                .Padding = New Padding(0, 6, 0, 0)
            }

            pnlSlaRatioBar = New Panel With {
                .Dock = DockStyle.Top,
                .Height = 24,
                .Margin = New Padding(0, 10, 0, 10),
                .BackColor = CivicCalmTheme.ColorWell
            }
            AddHandler pnlSlaRatioBar.Paint, AddressOf OnPaintSlaRatioBar
            AddHandler pnlSlaRatioBar.Resize, Sub() pnlSlaRatioBar.Invalidate()

            lblSlaOnTrack = New Label With {
                .Text = "On-Time / Completed: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgeApprovedBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblSlaOnTrack, CivicCalmTheme.ColorBadgeApprovedBg)

            lblSlaDueSoon = New Label With {
                .Text = "Due Within 24h: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgeReceivedBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblSlaDueSoon, CivicCalmTheme.ColorBadgeReceivedBg)

            lblSlaOverdue = New Label With {
                .Text = "Overdue: 0 (0.0%)",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorBadgeRevisionBg,
                .Dock = DockStyle.Top,
                .Height = 24
            }
            AttachLegendSwatch(lblSlaOverdue, CivicCalmTheme.ColorBadgeRevisionBg)

            pnlSlaHealth.Controls.AddRange(New Control() {
                lblSlaOverdue,
                lblSlaDueSoon,
                lblSlaOnTrack,
                pnlSlaRatioBar,
                lblSlaSummary,
                lblSlaSub,
                lblSlaHeader,
                pnlSlaTopBar
            })

            parent.Controls.Add(pnlSlaHealth, 0, 1)
        End Sub

        Private Sub OnPaintSlaRatioBar(sender As Object, e As PaintEventArgs)
            PaintRatioBar(e.Graphics, pnlSlaRatioBar.ClientRectangle,
                          _slaOnTrackRatio, CivicCalmTheme.ColorBadgeApprovedBg,
                          _slaDueSoonRatio, CivicCalmTheme.ColorBadgeReceivedBg,
                          _slaOverdueRatio, CivicCalmTheme.ColorBadgeRevisionBg)
        End Sub

        Private Sub UpdateSlaCompliance(results As AnalyticsSummary)
            If pnlSlaHealth Is Nothing Then Return

            Dim total = results.SlaOnTrackCount + results.SlaDueSoonCount + results.SlaOverdueCount
            lblSlaSummary.Text = "Total Period Documents: " & total.ToString("N0")
            If total > 0 Then
                Dim onPct = (results.SlaOnTrackCount / CDbl(total)) * 100.0
                Dim duePct = (results.SlaDueSoonCount / CDbl(total)) * 100.0
                Dim overPct = (results.SlaOverdueCount / CDbl(total)) * 100.0

                lblSlaOnTrack.Text = $"On-Time / Completed: {results.SlaOnTrackCount} ({onPct:F1}%)"
                lblSlaDueSoon.Text = $"Due Within 24h: {results.SlaDueSoonCount} ({duePct:F1}%)"
                lblSlaOverdue.Text = $"Overdue: {results.SlaOverdueCount} ({overPct:F1}%)"

                _slaOnTrackRatio = CSng(results.SlaOnTrackCount / CDbl(total))
                _slaDueSoonRatio = CSng(results.SlaDueSoonCount / CDbl(total))
                _slaOverdueRatio = CSng(results.SlaOverdueCount / CDbl(total))
            Else
                lblSlaOnTrack.Text = "On-Time / Completed: 0 (0.0%)"
                lblSlaDueSoon.Text = "Due Within 24h: 0 (0.0%)"
                lblSlaOverdue.Text = "Overdue: 0 (0.0%)"
                _slaOnTrackRatio = 0.0F
                _slaDueSoonRatio = 0.0F
                _slaOverdueRatio = 0.0F
            End If
            pnlSlaRatioBar.Invalidate()
        End Sub
    End Class
End Namespace
