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

            txtNewUserName = New TextBox With {.Width = CInt(Dpi(320.0F)), .Height = CInt(Dpi(28.0F)), .Text = "", .PlaceholderText = "Enter staff full name", .TabIndex = 1, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            cmbNewUserRole = New ComboBox With {.Width = CInt(Dpi(320.0F)), .Height = CInt(Dpi(28.0F)), .TabIndex = 2, .DropDownStyle = ComboBoxStyle.DropDownList, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbNewUserRole.Items.AddRange(New Object() {
                "Administrative Staff",
                "Section Officer / Clerk",
                SectionNames.Records,
                SectionNames.Secretariat,
                SectionNames.Legislative,
                SectionNames.Finance,
                SectionNames.Travel,
                "Secretary-General",
                "OSG Chief",
                "System Administrator"
            })
            cmbNewUserRole.SelectedIndex = 0
            AddHandler cmbNewUserRole.SelectedIndexChanged, AddressOf OnRoleSelectionChanged

            cmbNewUserSection = New ComboBox With {.Width = CInt(Dpi(320.0F)), .Height = CInt(Dpi(28.0F)), .TabIndex = 3, .DropDownStyle = ComboBoxStyle.DropDownList, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk}
            cmbNewUserSection.Items.AddRange(New Object() {
                SectionNames.Records,
                SectionNames.Secretariat,
                SectionNames.Legislative,
                SectionNames.Finance,
                SectionNames.Travel,
                "General Operations / Front Desk",
                SectionNames.SGOffice,
                "ICT / Systems Administration"
            })
            cmbNewUserSection.SelectedIndex = 0
            AddHandler cmbNewUserSection.SelectedIndexChanged, Sub() UpdateSectionNotice()

            lblSectionNotice = New Label With {
                .Width = CInt(Dpi(320.0F)),
                .Font = CivicCalmTheme.FontMicrocopy,
                .ForeColor = CivicCalmTheme.ColorInkMuted,
                .AutoSize = False,
                .Height = CInt(Dpi(30.0F)),
                .AutoEllipsis = True,
                .Margin = New Padding(0, 2, 0, 4),
                .Text = "Stationed at Records: Handles receiving, digitizing intake, and digital release."
            }

            txtNewUserUID = New TextBox With {.Width = CInt(Dpi(320.0F)), .Height = CInt(Dpi(28.0F)), .Text = "", .PlaceholderText = "Tap RFID badge or enter hex UID", .TabIndex = 4, .BackColor = CivicCalmTheme.ColorSurface, .ForeColor = CivicCalmTheme.ColorInk, .BorderStyle = BorderStyle.FixedSingle}

            chkCanRoute = New CheckBox With {
                .Text = "Allow &Cross-Section Routing",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Checked = False,
                .TabIndex = 5,
                .Margin = New Padding(0, 2, 0, 2)
            }

            chkCanMove = New CheckBox With {
                .Text = "Allow Storage Landmark Tra&nsfers",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Checked = True,
                .TabIndex = 6,
                .Margin = New Padding(0, 2, 0, 2)
            }

            chkCanSoftCopy = New CheckBox With {
                .Text = "Allow S&oft Copy Document Access",
                .Font = CivicCalmTheme.FontBody,
                .ForeColor = CivicCalmTheme.ColorInk,
                .AutoSize = True,
                .Checked = True,
                .TabIndex = 7,
                .Margin = New Padding(0, 2, 0, 2)
            }

            Dim fullBtnW = CInt(Dpi(320.0F))
            Dim halfBtnW = CInt(Dpi(156.0F))

            btnAddUser = CivicCalmTheme.CreateIconButton("Sa&ve User && RFID Smart Card", "floppy-disk", 18, backColor:=CivicCalmTheme.ColorPrimary, margin:=New Padding(0, 12, 0, 0), tabIndex:=8)
            btnAddUser.AutoSize = False
            btnAddUser.Size = New Size(fullBtnW, CInt(Dpi(36.0F)))
            AddHandler btnAddUser.Click, AddressOf OnAddUser

            ' The in-app unlock the office docs describe: a badge that failed its tap
            ' threshold stays locked in tbl_Users across restarts, so without this the
            ' remedy is hand-editing SQL on the server.
            btnUnlockUser = CivicCalmTheme.CreateIconButton("&Unlock Account", "lock-key", margin:=New Padding(0, 0, 8, 0), tabIndex:=9)
            btnUnlockUser.AutoSize = False
            btnUnlockUser.Size = New Size(halfBtnW, CInt(Dpi(34.0F)))
            AddHandler btnUnlockUser.Click, AddressOf OnUnlockSelectedUser

            ' Lost-badge recovery: revocation used to exist only as a service method with no
            ' UI, so a badge reported lost stayed valid everywhere until someone edited SQL.
            btnRevokeCard = CivicCalmTheme.CreateIconButton("Revoke &Badge", "x", margin:=New Padding(0), tabIndex:=10)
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
            pnlFormFlow.Controls.Add(New Label With {.Text = "Assigned &Section Desk / Department:", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 6, 0, 2)})
            pnlFormFlow.Controls.Add(cmbNewUserSection)
            pnlFormFlow.Controls.Add(lblSectionNotice)
            pnlFormFlow.Controls.Add(New Label With {.Text = "&RFID Smart Card UID (Hex):", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 6, 0, 2)})
            pnlFormFlow.Controls.Add(txtNewUserUID)
            pnlFormFlow.Controls.Add(New Label With {.Text = "Staff Operational Privileges:", .Font = CivicCalmTheme.FontFieldLabel, .ForeColor = CivicCalmTheme.ColorInkMuted, .AutoSize = True, .Margin = New Padding(0, 8, 0, 2)})
            pnlFormFlow.Controls.Add(chkCanRoute)
            pnlFormFlow.Controls.Add(chkCanMove)
            pnlFormFlow.Controls.Add(chkCanSoftCopy)
            pnlFormFlow.Controls.Add(btnAddUser)
            pnlFormFlow.Controls.Add(flwAccountActions)

            Dim btnSetupWizard = CivicCalmTheme.CreateIconButton("R&econfigure Station Setup...", "gear", 16, minHeight:=36, margin:=New Padding(0, 10, 0, 0), tabIndex:=11)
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
                                                        _portalStartupTask = Task.Run(Async Function()
                                                                                          Return Await PortalServerManager.EnsureRunningAsync(AddressOf SetPortalStatusThreadSafe).ConfigureAwait(False)
                                                                                      End Function)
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
            Dim officeVal = If(row.Table.Columns.Contains("Office") AndAlso Not IsDBNull(row("Office")), row("Office").ToString(), "")
            Dim uidMask = If(row.Table.Columns.Contains("RFID_UID") AndAlso Not IsDBNull(row("RFID_UID")), row("RFID_UID").ToString(), "")

            txtNewUserName.Text = fullName

            Dim normalizedRole = NormalizeRoleComboText(roleVal)
            Dim roleIdx = cmbNewUserRole.Items.IndexOf(normalizedRole)
            If roleIdx >= 0 Then cmbNewUserRole.SelectedIndex = roleIdx

            If cmbNewUserSection.Enabled AndAlso Not String.IsNullOrWhiteSpace(officeVal) Then
                Dim secIdx = cmbNewUserSection.Items.IndexOf(officeVal)
                If secIdx >= 0 Then cmbNewUserSection.SelectedIndex = secIdx
            End If

            ' Apply the saved flags after OnRoleSelectionChanged so role presets never overwrite stored permissions.
            If row.Table.Columns.Contains("CanRoute") AndAlso Not IsDBNull(row("CanRoute")) Then chkCanRoute.Checked = Convert.ToBoolean(row("CanRoute"))
            If row.Table.Columns.Contains("CanMove") AndAlso Not IsDBNull(row("CanMove")) Then chkCanMove.Checked = Convert.ToBoolean(row("CanMove"))
            If row.Table.Columns.Contains("CanSoftCopy") AndAlso Not IsDBNull(row("CanSoftCopy")) Then chkCanSoftCopy.Checked = Convert.ToBoolean(row("CanSoftCopy"))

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
                Case RbacPolicy.ROLE_TRAVEL : Return SectionNames.Travel
                Case RbacPolicy.ROLE_ADMIN_STAFF : Return "Administrative Staff"
                Case Else : Return rawRole
            End Select
        End Function

        Private Sub OnRoleSelectionChanged(sender As Object, e As EventArgs)
            If cmbNewUserRole.SelectedItem Is Nothing Then Return
            Dim selectedRole = cmbNewUserRole.SelectedItem.ToString()

            Select Case selectedRole
                Case "Administrative Staff"
                    ApplyRolePreset("", "", canRoute:=False, isSectionFixed:=False)

                Case "Section Officer / Clerk"
                    ApplyRolePreset("", "", canRoute:=True, isSectionFixed:=False)

                Case SectionNames.Records
                    ApplyRolePreset(SectionNames.Records, "Records Desk Officer: Authorized for intake, indexing, and official release.", canRoute:=True)

                Case SectionNames.Secretariat
                    ApplyRolePreset(SectionNames.Secretariat, "Secretariat Officer: Regular communications intake and executive review.", canRoute:=True)

                Case SectionNames.Legislative
                    ApplyRolePreset(SectionNames.Legislative, "Legislative Desk Officer: Committee reports, bill drafts, and resolution tracking.", canRoute:=True)

                Case SectionNames.Finance
                    ApplyRolePreset(SectionNames.Finance, "Finance Desk Officer: Operational budgets, disbursement vouchers, and audit compliance.", canRoute:=True)

                Case SectionNames.Travel
                    ApplyRolePreset(SectionNames.Travel, "Travel Desk Officer: Official mission travel orders, itineraries, and allowances.", canRoute:=True)

                Case "Secretary-General", "OSG Chief"
                    ApplyRolePreset(SectionNames.SGOffice, "Executive Leadership: Global document visibility, directives, and approvals.", canRoute:=True)

                Case "System Administrator"
                    ApplyRolePreset("ICT / Systems Administration", "System Administrator: User management, RFID provisioning, and audit logs.", canRoute:=True)
            End Select
        End Sub

        Private Sub ApplyRolePreset(sectionName As String, noticeText As String, canRoute As Boolean, Optional isSectionFixed As Boolean = True)
            If isSectionFixed AndAlso Not String.IsNullOrEmpty(sectionName) Then
                Dim idx = cmbNewUserSection.Items.IndexOf(sectionName)
                If idx >= 0 Then cmbNewUserSection.SelectedIndex = idx
                cmbNewUserSection.Enabled = False
                lblSectionNotice.Text = noticeText
            Else
                cmbNewUserSection.Enabled = True
                UpdateSectionNotice()
            End If

            chkCanRoute.Checked = canRoute
            chkCanMove.Checked = True
            chkCanSoftCopy.Checked = True
        End Sub

        Private Sub UpdateSectionNotice()
            If cmbNewUserSection.SelectedItem Is Nothing Then Return
            Dim sec = cmbNewUserSection.SelectedItem.ToString()
            Select Case sec
                Case SectionNames.Records
                    lblSectionNotice.Text = "Stationed at Records: Handles receiving, digitizing intake, and digital release."
                Case SectionNames.Secretariat
                    lblSectionNotice.Text = "Stationed at Secretariat: Reviews regular communications and executive endorsements."
                Case SectionNames.Legislative
                    lblSectionNotice.Text = "Stationed at Legislative: Manages Parliament bills, resolutions, and committee reports."
                Case SectionNames.Finance
                    lblSectionNotice.Text = "Stationed at Finance: Processes budget allocations, vouchers, and cash flow tracking."
                Case SectionNames.Travel
                    lblSectionNotice.Text = "Stationed at Travel: Coordinates official mission orders and travel authorizations."
                Case "General Operations / Front Desk"
                    lblSectionNotice.Text = "Stationed at Front Desk: General administrative support and visitor intake."
                Case SectionNames.SGOffice
                    lblSectionNotice.Text = "Stationed at OSG Executive Office: Direct executive assistance."
                Case "ICT / Systems Administration"
                    lblSectionNotice.Text = "Stationed at ICT / SysAdmin: Technical systems and database administration."
            End Select
        End Sub

        Private Function IsSystemAdminUser() As Boolean
            If CurrentUser Is Nothing OrElse Not CurrentUser.Table.Columns.Contains("Role") OrElse IsDBNull(CurrentUser("Role")) Then Return False
            Dim role = CurrentUser("Role").ToString()
            Return role = "System Administrator" OrElse role = "SYSADMIN"
        End Function

        Private Sub OnAddUser(sender As Object, e As EventArgs)
            epValidation.Clear()
            If Not IsSystemAdminUser() Then
                ReportRefusal("Access Denied: System Administrator privileges required.")
                MessageBox.Show("System Administrator Privileges Required.", "Access Denied", MessageBoxButtons.OK, MessageBoxIcon.Warning)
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

            Dim selectedRole = If(cmbNewUserRole.SelectedItem IsNot Nothing, cmbNewUserRole.SelectedItem.ToString(), "Administrative Staff")
            Dim selectedSection = If(cmbNewUserSection.SelectedItem IsNot Nothing, cmbNewUserSection.SelectedItem.ToString(), SectionNames.Records)

            Dim savedRole As String
            Dim savedOffice As String

            If selectedRole = "Administrative Staff" Then
                savedRole = "Administrative Staff"
                savedOffice = selectedSection
            ElseIf selectedRole = "Section Officer / Clerk" Then
                savedRole = selectedSection
                savedOffice = selectedSection
            Else
                savedRole = selectedRole
                savedOffice = selectedSection
            End If

            Dim maskedUid = If(cleanUid.Length > 4, "****" & cleanUid.Substring(cleanUid.Length - 4), cleanUid)
            If Program.Coordinator IsNot Nothing Then
                ' Connected enrolment lands in tbl_Users, tbl_RfidCards, and tbl_UserRoles, so
                ' the badge works on every workstation, not just this one.
                Dim enrolledBy = CurrentUser("FullName").ToString()
                Dim enrolledById As Integer = CurrentStaffUserId()
                Program.Coordinator.RegisterUser(cleanName, savedRole, savedOffice, cleanUid, chkCanRoute.Checked, chkCanMove.Checked, chkCanSoftCopy.Checked, enrolledBy, enrolledById)
            Else
                ' pendingSync:=True: the coordinator-less fallback must still replay, like
                ' every other offline mutator.
                EmbeddedDB.AddUser(cleanUid, cleanName, savedRole, savedOffice, chkCanRoute.Checked, chkCanMove.Checked, chkCanSoftCopy.Checked, pendingSync:=True)
                EmbeddedDB.LogAudit(CurrentUser("FullName").ToString(), String.Format("Registered/Updated User [{0}] Role: {1} (Desk: {2}) Privileges: [Route:{3}, Move:{4}, SoftCopy:{5}] RFID: {6}", cleanName, savedRole, savedOffice, chkCanRoute.Checked, chkCanMove.Checked, chkCanSoftCopy.Checked, maskedUid), userId:=CurrentStaffUserId(), actionType:="USER_REGISTERED")
            End If

            lblStatusMessage.Text = String.Format("User Registered: {0} [{1} - {2}]", cleanName, savedRole, savedOffice)
            txtNewUserName.Text = ""
            txtNewUserUID.Text = ""
            txtNewUserUID.PlaceholderText = "Tap RFID badge or enter hex UID"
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
                ReportRefusal("Access Denied: System Administrator privileges required.")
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
                ReportRefusal("Access Denied: System Administrator privileges required.")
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
