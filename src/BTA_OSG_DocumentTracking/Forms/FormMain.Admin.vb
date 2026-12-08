Option Explicit On
Option Strict On

Imports System
Imports System.Data
Imports System.Drawing
Imports System.Windows.Forms

Namespace BTA_OSG
    Partial Public Class FormMain
        Private Sub SetupAdminView()
            viewAdmin = New Panel With {.Dock = DockStyle.Fill, .BackColor = CivicCalmTheme.ColorCanvas}

            Dim tblMain As New TableLayoutPanel With {
                .Dock = DockStyle.Fill,
                .ColumnCount = 2,
                .RowCount = 2
            }
            tblMain.ColumnStyles.Add(New ColumnStyle(SizeType.Absolute, Dpi(380.0F)))
            tblMain.ColumnStyles.Add(New ColumnStyle(SizeType.Percent, 100.0F))
            tblMain.RowStyles.Add(New RowStyle(SizeType.Percent, 58.0F))
            tblMain.RowStyles.Add(New RowStyle(SizeType.Percent, 42.0F))

            Dim pnlFormCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(16),
                .Margin = New Padding(0, 0, 16, 0)
            }
            ApplyCardBorder(pnlFormCard)

            Dim pnlFormFlow As New FlowLayoutPanel With {
                .Dock = DockStyle.Fill,
                .FlowDirection = FlowDirection.TopDown,
                .WrapContents = False,
                .AutoScroll = True,
                .BackColor = CivicCalmTheme.ColorSurface
            }

            Dim lblHeader As New Label With {
                .Text = "REGISTER USER & RFID BADGE",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Margin = New Padding(0, 0, 0, 12)
            }

            txtNewUserName = New TextBox With {.Width = CInt(Dpi(300.0F)), .Height = CInt(Dpi(28.0F)), .Text = "", .PlaceholderText = "Enter staff full name", .TabIndex = 1, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            cmbNewUserRole = New ComboBox With {.Width = CInt(Dpi(320.0F)), .Height = CInt(Dpi(28.0F)), .TabIndex = 2, .DropDownStyle = ComboBoxStyle.DropDownList, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            AddHandler cmbNewUserRole.SelectedIndexChanged, AddressOf OnRoleSelectionChanged

            lblSectionNotice = New Label With {
                .Width = CInt(Dpi(320.0F)),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = False,
                .Height = CInt(Dpi(30.0F)),
                .AutoEllipsis = True,
                .UseMnemonic = False,
                .Margin = New Padding(0, 2, 0, 4)
            }

            txtNewUserUID = New TextBox With {.Width = CInt(Dpi(300.0F)), .Height = CInt(Dpi(28.0F)), .Text = "", .PlaceholderText = "Tap RFID badge or enter hex UID", .TabIndex = 3, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}
            RefreshAdminRoleOptions()

            Dim fullBtnW = CInt(Dpi(320.0F))
            Dim halfBtnW = CInt(Dpi(156.0F))

            btnAddUser = CivicCalmTheme.CreateIconButton("Sa&ve User && RFID Smart Card", "floppy-disk", 18, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 12, 0, 0), tabIndex:=4)
            btnAddUser.AutoSize = False
            btnAddUser.Size = New Size(fullBtnW, CInt(Dpi(36.0F)))
            AddHandler btnAddUser.Click, AddressOf OnAddUser

            ' The in-app unlock the office docs describe: a badge that failed its tap
            ' threshold stays locked in tbl_Users across restarts, so without this the
            ' remedy is hand-editing SQL on the server.
            btnUnlockUser = CivicCalmTheme.CreateIconButton("&Unlock Account", "lock-key", margin:=New Padding(0, 0, 8, 0), tabIndex:=5)
            btnUnlockUser.AutoSize = False
            btnUnlockUser.Size = New Size(halfBtnW, CInt(Dpi(34.0F)))
            AddHandler btnUnlockUser.Click, AddressOf OnUnlockSelectedUser

            ' Lost-badge recovery: revocation used to exist only as a service method with no
            ' UI, so a badge reported lost stayed valid everywhere until someone edited SQL.
            btnRevokeCard = CivicCalmTheme.CreateIconButton("Revoke &Badge", "x", margin:=New Padding(0), tabIndex:=6)
            btnRevokeCard.AutoSize = False
            btnRevokeCard.Size = New Size(halfBtnW, CInt(Dpi(34.0F)))
            AddHandler btnRevokeCard.Click, AddressOf OnRevokeSelectedCard

            Dim flwAccountActions As New FlowLayoutPanel With {
                .Width = fullBtnW,
                .AutoSize = True,
                .AutoSizeMode = AutoSizeMode.GrowAndShrink,
                .FlowDirection = FlowDirection.LeftToRight,
                .WrapContents = False,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Margin = New Padding(0, 8, 0, 0)
            }
            flwAccountActions.Controls.AddRange(New Control() {btnUnlockUser, btnRevokeCard})

            pnlFormFlow.Controls.Add(lblHeader)
            pnlFormFlow.Controls.Add(New Label With {.Text = "&Full Name:", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 6, 0, 2)})
            pnlFormFlow.Controls.Add(txtNewUserName)
            pnlFormFlow.Controls.Add(New Label With {.Text = "Syste&m Role:", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 6, 0, 2)})
            pnlFormFlow.Controls.Add(cmbNewUserRole)
            pnlFormFlow.Controls.Add(lblSectionNotice)
            pnlFormFlow.Controls.Add(New Label With {.Text = "&RFID Smart Card UID (Hex):", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 6, 0, 2)})
            pnlFormFlow.Controls.Add(txtNewUserUID)
            pnlFormFlow.Controls.Add(btnAddUser)
            pnlFormFlow.Controls.Add(flwAccountActions)

            Dim btnSetupWizard = CivicCalmTheme.CreateIconButton("R&econfigure Station Setup...", "gear", 16, minHeight:=36, margin:=New Padding(0, 10, 0, 0), tabIndex:=7)
            btnSetupWizard.AutoSize = False
            btnSetupWizard.Size = New Size(fullBtnW, CInt(Dpi(36.0F)))
            AddHandler btnSetupWizard.Click, Async Sub()
                                                If Not FormConnect.AuthorizeConfiguredChange() Then Return
                                                Using connect As New FormConnect()
                                                    If connect.ShowDialog(Me) <> DialogResult.OK Then Return
                                                    ' FormConnect already confirmed what changed; a second
                                                    ' dialog here only repeats it. The reload has to happen in
                                                    ' this session or the station reads one server and writes
                                                    ' another.
                                                    Program.ApplyStationSetup()
                                                    SyncFeatureNavVisibility()
                                                    If AppSettings.Instance.PortalSettings.PortalEnabled Then
                                                        If PortalServerManager.IsLoopbackBaseUrl(AppSettings.Instance.PortalSettings.BaseUrl) Then
                                                            _portalStartupTask = Task.Run(Async Function()
                                                                                              Return Await PortalServerManager.EnsureRunningAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(False)
                                                                                          End Function)
                                                        End If
                                                        OnPortalPollTick()
                                                    End If
                                                    Await RunSqlSyncAsync()
                                                    RefreshActiveTabGrid()
                                                    lblStatusMessage.Text = If(Program.IsDatabaseConnected,
                                                        "Station setup applied: office mode, reading and writing the office database.",
                                                        "Station setup applied: demo mode, working from the local cache.")
                                                End Using
                                            End Sub
            pnlFormFlow.Controls.Add(btnSetupWizard)

            pnlFormCard.Controls.Add(pnlFormFlow)

            Dim pnlGridCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12),
                .Margin = New Padding(0, 0, 0, 12)
            }
            ApplyCardBorder(pnlGridCard)

            Dim lblUsersHeader As New Label With {
                .Text = "REGISTERED USERS & RFID BADGES",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .Padding = New Padding(0, 0, 0, 8)
            }

            dgvUsers = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvUsers)
            dgvUsers.BorderStyle = BorderStyle.None
            AddHandler dgvUsers.CellClick, AddressOf OnUserGridRowClick

            lblUsersWatermark = CreateGridWatermark(pnlGridCard)

            pnlGridCard.Controls.Add(dgvUsers)
            pnlGridCard.Controls.Add(lblUsersHeader)

            Dim pnlSeatsCard As New Panel With {
                .Dock = DockStyle.Fill,
                .BackColor = CivicCalmTheme.ColorSurface,
                .Padding = New Padding(12),
                .Margin = New Padding(0)
            }
            ApplyCardBorder(pnlSeatsCard)

            Dim lblSeatsHeader As New Label With {
                .Text = "WORKSTATION SYNC STATUS",
                .UseMnemonic = False,
                .Font = CivicCalmTheme.FontSectionHeader,
                .ForeColor = CivicCalmTheme.ColorInk,
                .Dock = DockStyle.Top,
                .AutoSize = True,
                .Padding = New Padding(0, 0, 0, 8)
            }

            dgvSeats = New DataGridView With {
                .Dock = DockStyle.Fill,
                .ReadOnly = True,
                .AllowUserToAddRows = False
            }
            DataGridStyler.ApplyCivicStyle(dgvSeats)
            dgvSeats.BorderStyle = BorderStyle.None

            lblSeatsWatermark = CreateGridWatermark(pnlSeatsCard)

            pnlSeatsCard.Controls.Add(dgvSeats)
            pnlSeatsCard.Controls.Add(lblSeatsHeader)

            tblMain.Controls.Add(pnlFormCard, 0, 0)
            tblMain.SetRowSpan(pnlFormCard, 2)
            tblMain.Controls.Add(pnlGridCard, 1, 0)
            tblMain.Controls.Add(pnlSeatsCard, 1, 1)
            viewAdmin.Controls.Add(tblMain)
        End Sub

        Private Sub OnUserGridRowClick(sender As Object, e As DataGridViewCellEventArgs)
            If e.RowIndex < 0 OrElse dgvUsers.Rows(e.RowIndex).DataBoundItem Is Nothing Then Return
            Dim row = DirectCast(dgvUsers.Rows(e.RowIndex).DataBoundItem, DataRowView).Row
            epValidation.Clear()

            Dim fullName = If(row.Table.Columns.Contains("FullName") AndAlso Not IsDBNull(row("FullName")), row("FullName").ToString(), "")
            Dim roleVal = If(row.Table.Columns.Contains("Role") AndAlso Not IsDBNull(row("Role")), row("Role").ToString(), "")
            Dim uidMask = If(row.Table.Columns.Contains("RFID_UID") AndAlso Not IsDBNull(row("RFID_UID")), row("RFID_UID").ToString(), "")

            txtNewUserName.Text = fullName

            Dim normalizedRole = NormalizeRoleComboText(roleVal)
            Dim roleIdx = cmbNewUserRole.Items.IndexOf(normalizedRole)
            If roleIdx >= 0 Then
                cmbNewUserRole.SelectedIndex = roleIdx
            Else
                ' Claimed Secretary-General accounts are excluded from new role selection so a grid click
                ' for unlock or badge revocation does not silently appear as a section role.
                cmbNewUserRole.SelectedIndex = -1
                lblSectionNotice.Text = If(RbacPolicy.IsAdminRole(roleVal),
                    "Executive Leadership & Admin: Claimed account (use Unlock Account or Revoke Badge above).",
                    "Legacy role: select one of the four active section roles below to reassign.")
            End If

            txtNewUserUID.Text = ""
            txtNewUserUID.PlaceholderText = If(String.IsNullOrWhiteSpace(uidMask),
                "Tap RFID badge or enter hex UID",
                "Tap badge to update (" & uidMask & ")")
            ReportStatus("Loaded " & fullName & " for editing. Tap or enter the badge UID to save changes.")
        End Sub

        Private Shared Function NormalizeRoleComboText(rawRole As String) As String
            Select Case If(rawRole, "").Trim().ToUpperInvariant()
                Case RbacPolicy.ROLE_SG : Return "Secretary-General"
                Case RbacPolicy.ROLE_SYSADMIN : Return "System Administrator"
                Case RbacPolicy.ROLE_OSG_CHIEF : Return "OSG Chief"
                Case RbacPolicy.ROLE_RECORDS : Return SectionNames.Records
                Case RbacPolicy.ROLE_SECRETARIAT : Return SectionNames.Secretariat
                Case RbacPolicy.ROLE_LEGISLATIVE : Return SectionNames.Legislative
                Case RbacPolicy.ROLE_FINANCE : Return SectionNames.Finance
                Case RbacPolicy.ROLE_ADMIN_STAFF : Return "Administrative Staff"
                Case Else : Return rawRole
            End Select
        End Function

        ''' <summary>
        ''' Populates System Role options for user enrolment. Once a Secretary-General
        ''' account has been claimed, only the four section roles remain available.
        ''' </summary>
        Private Sub RefreshAdminRoleOptions()
            If cmbNewUserRole Is Nothing Then Return
            Dim desired As New List(Of String)()
            If Not Program.AdministratorExists() Then
                desired.Add("Secretary-General")
            End If
            desired.AddRange(New String() {
                SectionNames.Records,
                SectionNames.Secretariat,
                SectionNames.Legislative,
                SectionNames.Finance
            })

            Dim sameItems As Boolean = (cmbNewUserRole.Items.Count = desired.Count)
            If sameItems Then
                For i As Integer = 0 To desired.Count - 1
                    If Not String.Equals(cmbNewUserRole.Items(i).ToString(), desired(i), StringComparison.Ordinal) Then
                        sameItems = False
                        Exit For
                    End If
                Next
            End If
            If sameItems Then
                If cmbNewUserRole.SelectedIndex = -1 AndAlso cmbNewUserRole.Items.Count > 0 AndAlso String.IsNullOrWhiteSpace(txtNewUserName?.Text) Then
                    cmbNewUserRole.SelectedIndex = 0
                End If
                Return
            End If

            Dim previousSelection = TryCast(cmbNewUserRole.SelectedItem, String)
            cmbNewUserRole.BeginUpdate()
            Try
                cmbNewUserRole.Items.Clear()
                For Each roleOption In desired
                    cmbNewUserRole.Items.Add(roleOption)
                Next
                Dim restoredIdx = If(previousSelection IsNot Nothing, cmbNewUserRole.Items.IndexOf(previousSelection), -1)
                If restoredIdx >= 0 Then
                    cmbNewUserRole.SelectedIndex = restoredIdx
                ElseIf cmbNewUserRole.Items.Count > 0 Then
                    cmbNewUserRole.SelectedIndex = 0
                End If
            Finally
                cmbNewUserRole.EndUpdate()
            End Try
        End Sub

        Private Sub OnRoleSelectionChanged(sender As Object, e As EventArgs)
            If cmbNewUserRole.SelectedItem Is Nothing Then Return
            Dim selectedRole = cmbNewUserRole.SelectedItem.ToString()

            Select Case selectedRole
                Case "Secretary-General"
                    lblSectionNotice.Text = "Executive Leadership & Admin: Global visibility, directives, user/RFID management, and station setup."

                Case SectionNames.Records
                    lblSectionNotice.Text = "Records Desk Head: Authorized for intake, indexing, and official release."

                Case SectionNames.Secretariat
                    lblSectionNotice.Text = "Secretariat Head: Regular communications intake and executive review."

                Case SectionNames.Legislative
                    lblSectionNotice.Text = "Legislative Desk Head: Committee reports, bill drafts, and resolution tracking."

                Case SectionNames.Finance
                    lblSectionNotice.Text = "Finance Desk Head: Operational budgets, disbursement vouchers, and audit compliance."
            End Select
        End Sub

        Private Function IsSystemAdminUser() As Boolean
            If CurrentUser Is Nothing OrElse Not CurrentUser.Table.Columns.Contains("Role") OrElse IsDBNull(CurrentUser("Role")) Then Return False
            Return RbacPolicy.IsAdminRole(CurrentUser("Role").ToString())
        End Function

        Private Sub OnAddUser(sender As Object, e As EventArgs)
            epValidation.Clear()
            If Not IsSystemAdminUser() Then
                ReportRefusal("Access Denied: Secretary-General privileges required.")
                MessageBox.Show("Secretary-General Privileges Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                Return
            End If

            Dim cleanName = txtNewUserName.Text.Trim()
            ' The Admin box accepts pasted reader dumps, so it goes through the same
            ' control-character sanitizer as the login and claim paths: a UID stored with a
            ' trailing control character enrols fine but can never authenticate.
            Dim cleanUid = EmbeddedDB.SanitizeCardUid(txtNewUserUID.Text)

            If String.IsNullOrWhiteSpace(cleanName) Then
                epValidation.SetError(txtNewUserName, "Please enter Full Name.")
                ReportRefusal("Validation Error: Full Name is required.")
                txtNewUserName.Focus()
                Return
            End If

            If String.IsNullOrWhiteSpace(cleanUid) Then
                epValidation.SetError(txtNewUserUID, "Please enter RFID Card UID.")
                ReportRefusal("Validation Error: RFID Card UID is required.")
                txtNewUserUID.Focus()
                Return
            End If

            If cmbNewUserRole.SelectedItem Is Nothing Then
                epValidation.SetError(cmbNewUserRole, "Please select a System Role.")
                ReportRefusal("Validation Error: Select one of the active section roles.")
                cmbNewUserRole.Focus()
                Return
            End If

            Dim selectedRole = cmbNewUserRole.SelectedItem.ToString()
            Dim savedRole = selectedRole
            Dim savedOffice = If(selectedRole = "Secretary-General", SectionNames.SGOffice, selectedRole)

            Dim maskedUid = If(cleanUid.Length > 4, "****" & cleanUid.Substring(cleanUid.Length - 4), cleanUid)
            Dim savedToSql As Boolean = False
            If Program.Coordinator IsNot Nothing Then
                ' Connected enrolment lands in tbl_Users, tbl_RfidCards, and tbl_UserRoles, so
                ' the badge works on every workstation, not just this one.
                Dim enrolledBy = CurrentUser("FullName").ToString()
                Dim enrolledById As Integer = CurrentStaffUserId()
                savedToSql = Program.Coordinator.RegisterUser(cleanName, savedRole, savedOffice, cleanUid, True, True, True, enrolledBy, enrolledById)
            Else
                ' pendingSync:=True: the coordinator-less fallback must still replay, like
                ' every other offline mutator.
                EmbeddedDB.AddUser(cleanUid, cleanName, savedRole, savedOffice, True, True, True, pendingSync:=True)
                EmbeddedDB.LogAudit(CurrentUser("FullName").ToString(), String.Format("Registered/Updated User [{0}] Role: {1} (Desk: {2}) RFID: {3}", cleanName, savedRole, savedOffice, maskedUid), userId:=CurrentStaffUserId(), actionType:="USER_REGISTERED")
            End If

            If Program.Coordinator IsNot Nothing AndAlso Not savedToSql Then
                ' A role change that only reached the local queue must not be announced as
                ' applied on the server; that is how a promoted account keeps its old access.
                lblStatusMessage.Text = String.Format("User saved on this workstation and queued for server sync: {0} [{1} - {2}]", cleanName, savedRole, savedOffice)
                lblStatusMessage.ForeColor = CivicCalmTheme.ColorWarning
            Else
                lblStatusMessage.Text = String.Format("User Registered: {0} [{1} - {2}]", cleanName, savedRole, savedOffice)
                lblStatusMessage.ForeColor = CivicCalmTheme.ColorInk
            End If
            txtNewUserName.Text = ""
            txtNewUserUID.Text = ""
            txtNewUserUID.PlaceholderText = "Tap RFID badge or enter hex UID"
            RefreshAdminRoleOptions()
            PopulateStaffDropdowns()
            RefreshActiveTabGrid()
        End Sub

        ''' <summary>
        ''' Clears FailedTapCount and IsLocked for the account selected in the grid. The
        ''' per-user lock persists in tbl_Users across restarts; without this action the
        ''' documented recovery is hand-editing SQL on the server.
        ''' </summary>
        Private Sub OnUnlockSelectedUser(sender As Object, e As EventArgs)
            If Not IsSystemAdminUser() Then
                ReportRefusal("Access Denied: Secretary-General privileges required.")
                Return
            End If
            If dgvUsers.CurrentRow Is Nothing OrElse dgvUsers.CurrentRow.DataBoundItem Is Nothing Then
                lblStatusMessage.Text = "Select the locked account in the grid first."
                Return
            End If
            Dim row = DirectCast(dgvUsers.CurrentRow.DataBoundItem, DataRowView).Row
            Dim userId As Integer = 0
            If row.Table.Columns.Contains("UserID") AndAlso Not IsDBNull(row("UserID")) Then userId = Convert.ToInt32(row("UserID"))
            Dim fullName = If(row.Table.Columns.Contains("FullName"), row("FullName").ToString(), "")
            If userId <= 0 Then
                lblStatusMessage.Text = "This account has no server record to unlock."
                Return
            End If
            If MessageBox.Show("Unlock " & fullName & " and clear its failed badge-tap counter?", "Confirm Unlock", MessageBoxButtons.YesNo, MessageBoxIcon.Question) <> DialogResult.Yes Then Return
            If Not Program.IsDatabaseConnected OrElse AppStartup.UserRepo Is Nothing Then
                lblStatusMessage.Text = "The unlock needs the office server connection."
                Return
            End If
            Try
                AppStartup.UserRepo.ResetFailedTaps(userId)
            Catch ex As Exception
                lblStatusMessage.Text = "Unlock failed: " & ex.Message
                Return
            End Try
            EmbeddedDB.LogAudit(CurrentUser("FullName").ToString(), "Unlocked user account " & fullName & " and reset its failed-tap counter.", userId:=CurrentStaffUserId(), actionType:="USER_UNLOCKED")
            lblStatusMessage.Text = "Account unlocked: " & fullName
            If Program.Coordinator IsNot Nothing Then Program.Coordinator.RefreshFromServer("Users")
            RefreshActiveTabGrid()
        End Sub

        ''' <summary>
        ''' Revokes every active badge of the account selected in the grid. The badge stops
        ''' authenticating everywhere at the next Users pull, because the mirror projection
        ''' only carries cards whose RevokedAtUTC is still NULL.
        ''' </summary>
        Private Sub OnRevokeSelectedCard(sender As Object, e As EventArgs)
            If Not IsSystemAdminUser() Then
                ReportRefusal("Access Denied: Secretary-General privileges required.")
                Return
            End If
            If dgvUsers.CurrentRow Is Nothing OrElse dgvUsers.CurrentRow.DataBoundItem Is Nothing Then
                lblStatusMessage.Text = "Select the account whose badge is lost in the grid first."
                Return
            End If
            Dim row = DirectCast(dgvUsers.CurrentRow.DataBoundItem, DataRowView).Row
            Dim userId As Integer = 0
            If row.Table.Columns.Contains("UserID") AndAlso Not IsDBNull(row("UserID")) Then userId = Convert.ToInt32(row("UserID"))
            Dim fullName = If(row.Table.Columns.Contains("FullName"), row("FullName").ToString(), "")
            If userId <= 0 Then
                lblStatusMessage.Text = "This account has no server record; its badge only lives on this workstation's offline store."
                Return
            End If
            If MessageBox.Show("Revoke every active badge of " & fullName & "? The badge stops working on all workstations at the next sync.", "Confirm Badge Revocation", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) <> DialogResult.Yes Then Return
            If Not Program.IsDatabaseConnected OrElse AppStartup.CardService Is Nothing Then
                lblStatusMessage.Text = "Badge revocation needs the office server connection."
                Return
            End If
            Try
                Dim revoked = AppStartup.CardService.RevokeActiveCardsForUser(userId, If(CurrentUser.Table.Columns.Contains("UserID") AndAlso Not IsDBNull(CurrentUser("UserID")), Convert.ToInt32(CurrentUser("UserID")), 0), "Reported lost: revoked from User & RFID Admin")
                If revoked = 0 Then
                    lblStatusMessage.Text = "No active badge found for " & fullName & "."
                    Return
                End If
                EmbeddedDB.LogAudit(CurrentUser("FullName").ToString(), "Revoked " & revoked.ToString() & " active badge(s) of " & fullName & ".", userId:=CurrentStaffUserId(), actionType:="RFID_REVOKED")
                lblStatusMessage.Text = "Badge revoked: " & fullName & " (" & revoked.ToString() & " card(s))."
            Catch ex As Exception
                lblStatusMessage.Text = "Revocation failed: " & ex.Message
                Return
            End Try
            If Program.Coordinator IsNot Nothing Then Program.Coordinator.RefreshFromServer("Users")
            RefreshActiveTabGrid()
        End Sub
    End Class
End Namespace
