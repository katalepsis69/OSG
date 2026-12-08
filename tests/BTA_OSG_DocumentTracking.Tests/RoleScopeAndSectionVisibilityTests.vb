Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.Drawing
Imports System.Linq
Imports System.Reflection
Imports System.Windows.Forms
Imports Microsoft.VisualStudio.TestTools.UnitTesting
Imports BTA_OSG

Namespace BTA_OSG.Tests
    <TestClass>
    Public Class RoleScopeAndSectionVisibilityTests
        <TestMethod>
        Public Sub SecretaryGeneral_IsOverseerAndAdmin_AndBlockedFromRegisterRouteMoveArchiveAndPortalImport()
            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevCoordinator = Program.Coordinator
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)

                Using main As New FormMain()
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SGOVERSEER01", "Secretary-General Overseer", "Secretary-General", SectionNames.SGOffice)
                    Dim docInReview = EmbeddedDB.AddDocument("COMM-SG-REV", "Regular Communication", "For SG executive review",
                        "Ministry of Finance", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.SGOffice, isOffline:=True)
                    Dim docSecHeld = EmbeddedDB.AddDocument("COMM-SG-SEC", "Regular Communication", "Secretariat held draft",
                        "Ministry of Health", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    Dim docReleased = EmbeddedDB.AddDocument("COMM-SG-REL", "Regular Communication", "Released draft",
                        "Ministry of Trade", "Final recipient", "UNFILED", "", "", "", "RELEASED", "", "INCOMING", SectionNames.Records, isOffline:=True)

                    main.Size = New Size(1380, 850)
                    main.AuthenticateUser("SGOVERSEER01")
                    Dim sgId = main.CurrentStaffUserId()

                    Assert.IsTrue(SessionManager.ActorIsSecretaryGeneral(sgId))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOC_CREATE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOC_EDIT))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOC_ROUTE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.STORAGE_MANAGE))
                    Assert.IsFalse(SessionManager.HasPermission(RbacPolicy.DOC_ARCHIVE))

                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOC_VIEW))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DASHBOARD_VIEW))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.PDF_OPEN))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOC_DIRECTIVE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.USER_MANAGE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.RFID_MANAGE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.ROLE_MANAGE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.REFERENCE_MANAGE))
                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.SYS_CONFIG))

                    Dim btnRegister = FieldVal(Of Button)(main, "btnRegister")
                    Assert.IsFalse(btnRegister.Enabled, "Registry submit button must stay disabled for Secretary-General.")

                    Dim items As New List(Of PortalSubmission) From {
                        New PortalSubmission With {
                            .ControlNumber = "COMM-2026-0111-SG01",
                            .Category = "COMM",
                            .Subcategory = "COMM_MEMORANDUM",
                            .DocumentTitle = "Public memorandum",
                            .RequesterName = "Requester",
                            .RequesterEmail = "requester@example.com",
                            .RequesterPhone = "09171234567",
                            .RequesterGender = "Female",
                            .CreatedAt = DateTime.Now
                        }
                    }
                    main.UpdatePortalIntakeBadgeAndQueue(items)
                    Assert.IsFalse(FieldVal(Of Button)(main, "btnPortalImportSelected").Enabled,
                                   "Secretary-General must not import portal intake submissions.")

                    Assert.ThrowsException(Of GuardRefusedException)(
                        Sub() Program.Coordinator.RouteDocument(docSecHeld, SectionNames.Secretariat, SectionNames.SGOffice, "FOR_REVIEW", "Bypass", "SG", sgId))
                    Assert.ThrowsException(Of GuardRefusedException)(
                        Sub() Program.Coordinator.MoveStorage(docSecHeld, "UNFILED", "CAB|1|1", "Move", "SG", sgId))
                    Assert.ThrowsException(Of GuardRefusedException)(
                        Sub() Program.Coordinator.ArchiveDocument(docReleased, "SG", "Archive", sgId))

                    Program.Coordinator.ApproveDocument(docInReview, "Secretary-General Overseer", "Approved by SG", sgId)
                    Assert.AreEqual("APPROVED", EmbeddedDB.GetDocumentByID(docInReview).CurrentStatusCode)
                    Assert.AreEqual(SectionNames.Records, EmbeddedDB.GetDocumentByID(docInReview).AssignedSection)

                    Program.Coordinator.ReopenForReview(docReleased, "Needs SG second look", "Secretary-General Overseer", sgId)
                    Assert.AreEqual("FOR_REVIEW", EmbeddedDB.GetDocumentByID(docReleased).CurrentStatusCode)
                    Assert.AreEqual(SectionNames.SGOffice, EmbeddedDB.GetDocumentByID(docReleased).AssignedSection)
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                Program.Coordinator = prevCoordinator
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        <TestMethod>
        <DataRow(SectionNames.Records)>
        <DataRow(SectionNames.Secretariat)>
        <DataRow(SectionNames.Legislative)>
        <DataRow(SectionNames.Finance)>
        Public Sub FourSectionRoles_CanAllRegisterDocumentsAndAdminOmitsTravel(sectionRole As String)
            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevCoordinator = Program.Coordinator
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)

                Dim uid = "CREATOR_" & sectionRole.Replace(" ", "_").ToUpperInvariant()

                Using main As New FormMain()
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser(uid, "Officer " & sectionRole, sectionRole, sectionRole)
                    main.Size = New Size(1380, 850)
                    main.AuthenticateUser(uid)

                    Assert.IsTrue(SessionManager.HasPermission(RbacPolicy.DOC_CREATE))
                    Assert.IsTrue(FieldVal(Of Button)(main, "btnRegister").Enabled)

                    Dim cmbDocType = FieldVal(Of ComboBox)(main, "cmbDocType")
                    Dim categories = cmbDocType.Items.Cast(Of Object)().Select(Function(x) x.ToString()).ToArray()
                    CollectionAssert.AreEqual({"Regular Communication", "Legislative", "Finance"}, categories)

                    Dim cmbRole = FieldVal(Of ComboBox)(main, "cmbNewUserRole")
                    Dim adminRoles = cmbRole.Items.Cast(Of Object)().Select(Function(x) x.ToString()).ToArray()
                    Dim expectedAdminRoles = If(Program.AdministratorExists(),
                        New String() {SectionNames.Records, SectionNames.Secretariat, SectionNames.Legislative, SectionNames.Finance},
                        New String() {"Secretary-General", SectionNames.Records, SectionNames.Secretariat, SectionNames.Legislative, SectionNames.Finance})
                    CollectionAssert.AreEqual(expectedAdminRoles, adminRoles)

                    cmbDocType.SelectedItem = "Finance"
                    FieldVal(Of TextBox)(main, "txtTitle").Text = "Budget proposal from " & sectionRole
                    InvokePrivate(main, "RegisterDocumentCore")

                    Dim created = EmbeddedDB.DataSet.Tables("Documents").Select("Title = 'Budget proposal from " & sectionRole & "'")
                    Assert.AreEqual(1, created.Length)
                    Assert.AreEqual("FOR_REVIEW", created(0)("CurrentStatus").ToString(), "Finance registrations must start in FOR_REVIEW consistently.")
                    Assert.AreEqual(SectionNames.Finance, created(0)("AssignedSection").ToString())
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                Program.Coordinator = prevCoordinator
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        <TestMethod>
        Public Sub RegistrySubcategories_BundleRequestForTravelInCommAndKeepJournalsInBoth()
            Dim commSubs = DocumentService.SubcategoriesForCategory("Regular Communication")
            Assert.AreEqual(9, commSubs.Count)
            CollectionAssert.Contains(commSubs, "Request for Travel")
            CollectionAssert.Contains(commSubs, "Journals")
            CollectionAssert.Contains(commSubs, "Regular Communication (thru email)")
            CollectionAssert.Contains(commSubs, "Request for Signature")

            Dim legSubs = DocumentService.SubcategoriesForCategory("Legislative")
            Assert.AreEqual(5, legSubs.Count)
            CollectionAssert.Contains(legSubs, "Bangsamoro Autonomy Act")
            CollectionAssert.Contains(legSubs, "Journals")

            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevCoordinator = Program.Coordinator
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False
                Program.Coordinator = New DesktopDataCoordinator(False)

                Using main As New FormMain()
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SUBCATSEC01", "Secretariat Clerk", SectionNames.Secretariat, SectionNames.Secretariat)
                    main.Size = New Size(1380, 850)
                    main.AuthenticateUser("SUBCATSEC01")

                    Dim cmbDocType = FieldVal(Of ComboBox)(main, "cmbDocType")
                    Dim cmbSubcategory = FieldVal(Of ComboBox)(main, "cmbSubcategory")
                    cmbDocType.SelectedItem = "Regular Communication"
                    Assert.AreEqual(9, cmbSubcategory.Items.Count)

                    cmbSubcategory.SelectedItem = "Request for Travel"
                    FieldVal(Of TextBox)(main, "txtTitle").Text = "Official duty travel to Manila"
                    InvokePrivate(main, "RegisterDocumentCore")

                    Dim rows = EmbeddedDB.DataSet.Tables("Documents").Select("Title = 'Official duty travel to Manila'")
                    Assert.AreEqual(1, rows.Length)
                    Assert.IsTrue(rows(0)("DocCode").ToString().StartsWith("COMM-", StringComparison.Ordinal))
                    Assert.AreEqual("Request for Travel", rows(0)("Subcategory").ToString())
                    Assert.AreEqual(SectionNames.Secretariat, rows(0)("AssignedSection").ToString())

                    cmbDocType.SelectedItem = "Legislative"
                    Assert.AreEqual(5, cmbSubcategory.Items.Count)
                    CollectionAssert.Contains(cmbSubcategory.Items.Cast(Of Object)().Select(Function(x) x.ToString()).ToArray(), "Bangsamoro Autonomy Act")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                Program.Coordinator = prevCoordinator
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        <TestMethod>
        Public Sub AssignedSection_IsProminentInGridIncludedInSearchAndMappedOnPortalQueue()
            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False

                Using main As New FormMain()
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SEARCHSG01", "Search SG Viewer", "Secretary-General", SectionNames.SGOffice)
                    Dim legId = EmbeddedDB.AddDocument("LEG-VIS-900", "Legislative", "Generic Proposal Title A",
                        "Parliament", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.Legislative, isOffline:=True)
                    Dim secId = EmbeddedDB.AddDocument("COMM-VIS-901", "Regular Communication", "Generic Proposal Title B",
                        "Office", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.Secretariat, isOffline:=True)

                    main.Size = New Size(1380, 850)
                    main.AuthenticateUser("SEARCHSG01")

                    Dim dgvDash = FieldVal(Of DataGridView)(main, "dgvDashRecent")
                    Assert.IsTrue(dgvDash.Columns("AssignedSection").Visible)
                    Assert.IsTrue(dgvDash.Columns("AssignedSection").MinimumWidth >= 110)
                    Assert.IsTrue(dgvDash.Columns("AssignedSection").DisplayIndex < dgvDash.Columns("CurrentStatus").DisplayIndex,
                                  "Assigned Section must appear in the primary columns before Status.")

                    FieldVal(Of TextBox)(main, "txtSearchKey").Text = "Legislative Section"
                    InvokePrivate(main, "OnSearch", main, EventArgs.Empty)

                    Dim searchView = TryCast(FieldVal(Of DataGridView)(main, "dgvSearch").DataSource, DataView)
                    Assert.IsNotNull(searchView)
                    Dim visibleIds = searchView.Cast(Of DataRowView)().Select(Function(r) CInt(r("DocumentID"))).ToArray()
                    CollectionAssert.Contains(visibleIds, legId)
                    CollectionAssert.DoesNotContain(visibleIds, secId)
                End Using

                Assert.AreEqual(SectionNames.Secretariat, (New PortalSubmission With {.Category = "COMM"}).TargetSection)
                Assert.AreEqual(SectionNames.Legislative, (New PortalSubmission With {.Category = "LEG"}).TargetSection)
                Assert.AreEqual(SectionNames.Finance, (New PortalSubmission With {.Category = "FIN"}).TargetSection)
                Assert.AreEqual(SectionNames.Secretariat, (New PortalSubmission With {.Category = "TO"}).TargetSection)
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        <TestMethod>
        Public Sub SecretaryGeneral_ExecutiveHome_HidesClerkTabs_ShowsThreeCharts_AndDefaultsToAwaitingQueue()
            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = True
                Program.IsDatabaseConnected = False

                Using main As New FormMain()
                    main.Size = New Size(1100, 720)
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SGEXECUI01", "SG Executive", "Secretary-General", SectionNames.SGOffice)
                    EmbeddedDB.AddUser("SECUI01", "Secretariat Officer", SectionNames.Secretariat, SectionNames.Secretariat)

                    Dim sgPendingId = EmbeddedDB.AddDocument("COMM-SG-WAIT", "Regular Communication", "Needs SG review",
                        "Office A", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.SGOffice, isOffline:=True)
                    Dim secHeldId = EmbeddedDB.AddDocument("COMM-SEC-HELD", "Regular Communication", "At Secretariat desk",
                        "Office B", "Final recipient", "UNFILED", "", "", "", "FOR_REVIEW", "", "INCOMING", SectionNames.Secretariat, isOffline:=True)
                    Dim releasedId = EmbeddedDB.AddDocument("FIN-REL-100", "Finance", "Released budget",
                        "Office C", "Final recipient", "UNFILED", "", "", "", "RELEASED", "", "INCOMING", SectionNames.Records, isOffline:=True)

                    main.AuthenticateUser("SGEXECUI01")
                    main.PerformLayout()

                    Dim navButtons = FieldVal(Of List(Of Button))(main, "navButtons")
                    Assert.AreEqual("Executive Home", navButtons(0).Text)
                    Assert.IsFalse(IsSelfVisible(navButtons(2)), "Document Registry nav button must be hidden for Secretary-General.")
                    Assert.IsFalse(IsSelfVisible(navButtons(3)), "SG Directives nav button must stay hidden for Secretary-General.")
                    Assert.IsTrue(IsSelfVisible(navButtons(5)), "User & RFID Admin nav button must remain visible for Secretary-General.")
                    Assert.IsTrue(IsSelfVisible(navButtons(6)), "Audit Trail nav button must remain visible for Secretary-General.")
                    Assert.IsFalse(IsSelfVisible(navButtons(7)), "Portal Intake nav button must be hidden for Secretary-General.")

                    Dim chartRow = FieldVal(Of TableLayoutPanel)(main, "pnlSgChartsRow")
                    Dim cSection = FieldVal(Of Panel)(main, "pnlSgChartSection")
                    Dim cStatus = FieldVal(Of Panel)(main, "pnlSgChartStatus")
                    Dim cCategory = FieldVal(Of Panel)(main, "pnlSgChartCategory")
                    Assert.IsTrue(IsSelfVisible(chartRow), "SG Executive charts strip must be visible.")
                    Assert.IsTrue(IsSelfVisible(cSection) AndAlso IsSelfVisible(cStatus) AndAlso IsSelfVisible(cCategory))
                    Assert.IsTrue(cSection.Width > 200 AndAlso cStatus.Width > 200 AndAlso cCategory.Width > 200,
                                  "Three executive chart cards must have usable width at 1100px window width.")

                    Using bmp As New Bitmap(400, 180)
                        Using g = Graphics.FromImage(bmp)
                            InvokePrivate(cSection, "OnPaint", New PaintEventArgs(g, cSection.ClientRectangle))
                            InvokePrivate(cStatus, "OnPaint", New PaintEventArgs(g, cStatus.ClientRectangle))
                            InvokePrivate(cCategory, "OnPaint", New PaintEventArgs(g, cCategory.ClientRectangle))
                        End Using
                    End Using

                    Dim initialIds = DirectCast(FieldVal(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView).
                        Cast(Of DataRowView)().Select(Function(r) CInt(r("DocumentID"))).ToArray()
                    CollectionAssert.Contains(initialIds, sgPendingId)
                    CollectionAssert.DoesNotContain(initialIds, secHeldId)
                    CollectionAssert.DoesNotContain(initialIds, releasedId)

                    Dim btnAll = FieldVal(Of Button)(main, "btnSgQueueAll")
                    Dim btnAwaiting = FieldVal(Of Button)(main, "btnSgQueueAwaiting")
                    RaiseClick(btnAll)

                    Dim allIds = DirectCast(FieldVal(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView).
                        Cast(Of DataRowView)().Select(Function(r) CInt(r("DocumentID"))).ToArray()
                    CollectionAssert.Contains(allIds, sgPendingId)
                    CollectionAssert.Contains(allIds, secHeldId)
                    CollectionAssert.Contains(allIds, releasedId)

                    RaiseClick(btnAwaiting)
                    Dim backToAwaitingIds = DirectCast(FieldVal(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView).
                        Cast(Of DataRowView)().Select(Function(r) CInt(r("DocumentID"))).ToArray()
                    CollectionAssert.AreEquivalent(New Integer() {sgPendingId}, backToAwaitingIds)

                    FieldVal(Of ComboBox)(main, "cmbDashSection").SelectedItem = SectionNames.Secretariat
                    Dim secFilterIds = DirectCast(FieldVal(Of DataGridView)(main, "dgvDashRecent").DataSource, DataView).
                        Cast(Of DataRowView)().Select(Function(r) CInt(r("DocumentID"))).ToArray()
                    CollectionAssert.Contains(secFilterIds, secHeldId)
                    CollectionAssert.DoesNotContain(secFilterIds, sgPendingId)

                    main.AuthenticateUser("SECUI01")
                    Assert.AreEqual("Dashboard", navButtons(0).Text)
                    Assert.IsTrue(IsSelfVisible(navButtons(2)), "Document Registry nav button must reappear for section staff.")
                    Assert.IsFalse(IsSelfVisible(navButtons(3)), "SG Directives nav button must stay hidden for section staff.")
                    Assert.IsFalse(IsSelfVisible(navButtons(5)), "User & RFID Admin nav button must stay hidden for section staff.")
                    Assert.IsFalse(IsSelfVisible(navButtons(6)), "Audit Trail nav button must stay hidden for section staff.")
                    Assert.IsFalse(IsSelfVisible(chartRow), "SG Executive charts strip must hide for section staff.")
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        <TestMethod>
        Public Sub SecretaryGeneral_ExecutiveCharts_HandleEmptyStoreSafely()
            Dim prevMode = AppSettings.Instance.DatabaseSettings.UseSqlServer
            Dim prevPortal = AppSettings.Instance.PortalSettings.PortalEnabled
            Dim prevConnected = Program.IsDatabaseConnected
            Dim prevSession = SessionManager.CurrentSession
            Try
                AppSettings.Instance.DatabaseSettings.UseSqlServer = False
                AppSettings.Instance.PortalSettings.PortalEnabled = False
                Program.IsDatabaseConnected = False

                Using main As New FormMain()
                    EmbeddedDB.DataSet.Tables("Documents").Clear()
                    EmbeddedDB.ResetTerminalLockout()
                    EmbeddedDB.AddUser("SGEMPTY01", "SG Empty Store", "Secretary-General", SectionNames.SGOffice)
                    main.AuthenticateUser("SGEMPTY01")

                    Assert.IsTrue(IsSelfVisible(FieldVal(Of TableLayoutPanel)(main, "pnlSgChartsRow")))
                    Assert.AreEqual(0, FieldVal(Of DataGridView)(main, "dgvDashRecent").Rows.Count)
                    Dim cSection = FieldVal(Of Panel)(main, "pnlSgChartSection")
                    Using bmp As New Bitmap(400, 180)
                        Using g = Graphics.FromImage(bmp)
                            InvokePrivate(cSection, "OnPaint", New PaintEventArgs(g, New Rectangle(0, 0, 400, 180)))
                        End Using
                    End Using
                End Using
            Finally
                AppSettings.Instance.DatabaseSettings.UseSqlServer = prevMode
                AppSettings.Instance.PortalSettings.PortalEnabled = prevPortal
                Program.IsDatabaseConnected = prevConnected
                SessionManager.CurrentSession = prevSession
            End Try
        End Sub

        Private Shared Sub RaiseClick(btn As Button)
            Dim mi = GetType(Control).GetMethod("OnClick", BindingFlags.NonPublic Or BindingFlags.Instance)
            mi.Invoke(btn, New Object() {EventArgs.Empty})
        End Sub

        Private Shared Function IsSelfVisible(ctrl As Control) As Boolean
            Dim mi = GetType(Control).GetMethod("GetState", BindingFlags.NonPublic Or BindingFlags.Instance)
            Return CBool(mi.Invoke(ctrl, New Object() {2}))
        End Function

        Private Shared Function FieldVal(Of T)(instance As Object, fieldName As String) As T
            Dim field = instance.GetType().GetField(fieldName, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public)
            Assert.IsNotNull(field, "Missing field: " & fieldName)
            Return DirectCast(field.GetValue(instance), T)
        End Function

        Private Shared Sub InvokePrivate(instance As Object, methodName As String, ParamArray args As Object())
            Dim method = instance.GetType().GetMethod(methodName, BindingFlags.Instance Or BindingFlags.NonPublic Or BindingFlags.Public)
            Assert.IsNotNull(method, "Missing method: " & methodName)
            method.Invoke(instance, args)
        End Sub
    End Class
End Namespace
