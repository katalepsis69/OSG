Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        ''' <summary>
        ''' Diff the "documents assigned to me" set against the previous sync tick. New ids
        ''' this seat did not create itself raise the Document Registry nav badge, one
        ''' chime, and a status line; opening the Dashboard or Registry clears the badge.
        ''' </summary>
        Private Sub NotifyNewDocumentsForMe()
            If CurrentUser Is Nothing OrElse Me.IsDisposed Then
                _lastMyDocIds = Nothing
                Return
            End If
            Dim myName = CurrentUser("FullName").ToString()
            Dim currentIds As New HashSet(Of Integer)()
            SyncLock EmbeddedDB.SyncRoot
                Dim dt = EmbeddedDB.DataSet.Tables("Documents")
                If dt Is Nothing OrElse Not dt.Columns.Contains("AssignedStaff") Then Return
                For Each row As DataRow In dt.Rows
                    If Not IsDBNull(row("AssignedStaff")) AndAlso
                       String.Equals(row("AssignedStaff").ToString(), myName, StringComparison.OrdinalIgnoreCase) Then
                        currentIds.Add(Convert.ToInt32(row("DocumentID")))
                    End If
                Next
            End SyncLock

            If _lastMyDocIds IsNot Nothing Then
                Dim freshCount As Integer = 0
                For Each id In currentIds
                    If Not _lastMyDocIds.Contains(id) AndAlso Not _ownDocIds.Contains(id) Then freshCount += 1
                Next
                If freshCount > 0 Then
                    _pendingNewForMe += freshCount
                    UpdateRegistryNavBadge()
                    ReportStatus(String.Format("{0} new document(s) routed to you. Open the Document Registry to see them.", freshCount))
                    System.Media.SystemSounds.Asterisk.Play()
                End If
            End If
            _lastMyDocIds = currentIds
        End Sub

        Private Sub UpdateRegistryNavBadge()
            If navButtons Is Nothing OrElse navButtons.Count <= 2 Then Return
            Dim btn = navButtons(2)
            Dim nextText = If(_sidebarCollapsed, "", If(_pendingNewForMe > 0, String.Format("Registry ({0} new)", _pendingNewForMe), "Document Registry"))
            Dim nextTip = If(_pendingNewForMe > 0, String.Format("Document Registry ({0} new document(s) routed to you)", _pendingNewForMe), If(_sidebarCollapsed, "Document Registry", Nothing))
            If btn.Text <> nextText Then btn.Text = nextText
            If Not String.Equals(tipNav.GetToolTip(btn), If(nextTip, ""), StringComparison.Ordinal) Then
                tipNav.SetToolTip(btn, nextTip)
            End If
        End Sub

        Private Sub NotifySectionApprovedDocuments()
            If CurrentUser Is Nothing OrElse Me.IsDisposed Then Return
            Dim role = If(CurrentUser.Table.Columns.Contains("Role") AndAlso Not IsDBNull(CurrentUser("Role")), CurrentUser("Role").ToString(), "")
            Dim office = If(CurrentUser.Table.Columns.Contains("Office") AndAlso Not IsDBNull(CurrentUser("Office")), CurrentUser("Office").ToString(), "")
            Dim userSection = RoutingStepService.NormalizeOffice(If(Not String.IsNullOrWhiteSpace(office), office, role))
            If String.IsNullOrWhiteSpace(userSection) OrElse RoutingStepService.SameOffice(userSection, SectionNames.SGOffice) Then Return

            Dim freshAlerts As List(Of SectionApprovalAlert)
            SyncLock EmbeddedDB.SyncRoot
                freshAlerts = SectionApprovalNotifier.FindNewlyApprovedForSection(EmbeddedDB.DataSet.Tables("Documents"), userSection, _notifiedSectionApprovedIds)
            End SyncLock
            If freshAlerts.Count = 0 Then Return

            For Each alert In freshAlerts
                _notifiedSectionApprovedIds.Add(alert.DocumentID)
                _pendingApprovedAlerts.Add(alert)
            Next

            Dim bannerMsg = SectionApprovalNotifier.FormatBannerMessage(userSection, _pendingApprovedAlerts)
            If lblApprovalBannerText IsNot Nothing Then lblApprovalBannerText.Text = bannerMsg
            If pnlApprovalBanner IsNot Nothing Then pnlApprovalBanner.Visible = True
            UpdateDashboardApprovalNavBadge()
            ReportStatus(bannerMsg)

            If Not SuppressAudioAndTrayForTests AndAlso Me.IsHandleCreated Then
                Try
                    System.Media.SystemSounds.Exclamation.Play()
                Catch
                End Try
                ShowWindowsApprovalToast(SectionApprovalNotifier.FormatToastMessage(userSection, freshAlerts))
            End If
        End Sub

        Private Sub ShowWindowsApprovalToast(toastMessage As String)
            If Me.IsDisposed OrElse String.IsNullOrWhiteSpace(toastMessage) Then Return
            Try
                If _trayNotifier Is Nothing Then
                    _trayNotifier = New NotifyIcon With {
                        .Icon = If(Me.Icon, SystemIcons.Information),
                        .Text = "BTA OPSEC Document Tracking",
                        .Visible = True
                    }
                    Dim onTrayActivate = Sub(s As Object, ev As EventArgs)
                                             If Me.IsDisposed Then Return
                                             Dim restoreAndOpen = Sub()
                                                                      If Me.WindowState = FormWindowState.Minimized Then Me.WindowState = FormWindowState.Normal
                                                                      Me.Activate()
                                                                      OpenApprovedSectionAlerts()
                                                                  End Sub
                                             If Me.InvokeRequired Then
                                                 Me.BeginInvoke(restoreAndOpen)
                                             Else
                                                 restoreAndOpen()
                                             End If
                                         End Sub
                    AddHandler _trayNotifier.BalloonTipClicked, onTrayActivate
                    AddHandler _trayNotifier.Click, onTrayActivate
                Else
                    _trayNotifier.Visible = True
                End If
                _trayNotifier.ShowBalloonTip(6000, "BTA OPSEC - Secretary-General Approval", toastMessage, ToolTipIcon.Info)
            Catch
            End Try
        End Sub

        Private Sub UpdateDashboardApprovalNavBadge()
            If navButtons Is Nothing OrElse navButtons.Count = 0 Then Return
            Dim btn = navButtons(0)
            Dim isSecGen = CurrentUser IsNot Nothing AndAlso SessionManager.ActorIsSecretaryGeneral(CurrentStaffUserId())
            Dim baseName = If(isSecGen, "Executive Home", If(navNames IsNot Nothing AndAlso navNames.Count > 0, navNames(0), "Dashboard"))
            Dim count = If(isSecGen, 0, _pendingApprovedAlerts.Count)
            Dim nextText = If(_sidebarCollapsed, "", If(count > 0, String.Format("{0} ({1} approved)", baseName, count), baseName))
            Dim nextTip = If(count > 0, String.Format("{0} ({1} newly approved document(s) for your section)", baseName, count), If(_sidebarCollapsed, baseName, Nothing))
            If btn.Text <> nextText Then btn.Text = nextText
            If tipNav IsNot Nothing AndAlso Not String.Equals(tipNav.GetToolTip(btn), If(nextTip, ""), StringComparison.Ordinal) Then
                tipNav.SetToolTip(btn, nextTip)
            End If
        End Sub

        Private Sub OpenApprovedSectionAlerts()
            DismissSectionApprovalAlerts()
            If activeNavIndex <> 0 AndAlso CurrentUser IsNot Nothing Then SwitchNavView(0)
            FilterDashboardByStatus("Approved")
        End Sub

        Private Sub DismissSectionApprovalAlerts()
            _pendingApprovedAlerts.Clear()
            If pnlApprovalBanner IsNot Nothing Then pnlApprovalBanner.Visible = False
            If _trayNotifier IsNot Nothing Then _trayNotifier.Visible = False
            UpdateDashboardApprovalNavBadge()
        End Sub

        Private Sub ResetSectionApprovalAlerts()
            _notifiedSectionApprovedIds.Clear()
            DismissSectionApprovalAlerts()
        End Sub

        Private Sub MarkDocumentAsOwn(docCode As String)
            If String.IsNullOrWhiteSpace(docCode) Then Return
            SyncLock EmbeddedDB.SyncRoot
                Dim rows = EmbeddedDB.DataSet.Tables("Documents").Select(String.Format("DocCode = '{0}'", docCode.Replace("'", "''")))
                If rows.Length > 0 Then _ownDocIds.Add(Convert.ToInt32(rows(0)("DocumentID")))
            End SyncLock
        End Sub
    End Class
End Namespace
