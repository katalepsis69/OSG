Option Explicit On
Option Strict On

Imports System
Imports System.Collections.Generic
Imports System.Data
Imports System.IO

Namespace BTA_OSG
    ''' <summary>
    ''' Embedded Relational Database Engine (DataSet + XML Persistence).
    ''' Provides zero-configuration local storage and offline/demo fallback per Path A specification.
    ''' </summary>
    Partial Public Class EmbeddedDB
        ' Friend so the test assembly can point the store at a scratch file; production
        ' always uses the exe folder.
        Friend Shared DbPath As String = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "bta_osg_db.xml")
        Public Shared DataSet As New DataSet("BTA_OSG_DB")

        ' Set when WriteXml fails (disk full, file locked): callers that only fire-and-forget
        ' mutations can surface it instead of the offline work silently stopping persisting.
        Public Shared LastPersistenceError As String = ""

        ' Set when the cache could not be read. FormMain surfaces this once the status banner
        ' exists; the unreadable file itself is kept aside for recovery.
        Public Shared LastLoadError As String = ""

        Public Shared Event PersistenceFailed(message As String)

        Public Shared Sub Initialize()
            LastLoadError = ""
            If TryLoadCache(DbPath) Then Return

            ' The main file is unreadable. Keep it for recovery instead of letting the first
            ' Save() overwrite the only copy of the seat's offline work. A first run has no
            ' file to quarantine and must stay silent.
            Dim hadUnreadableMain = File.Exists(DbPath)
            Dim quarantinePath As String = Nothing
            If hadUnreadableMain Then quarantinePath = QuarantineUnreadableCache()

            If TryLoadCache(DbPath & ".bak") Then
                If hadUnreadableMain Then
                    LastLoadError = BuildLoadWarning(quarantinePath) & " The previous saved copy was restored."
                End If
                Save()
                Return
            End If

            If hadUnreadableMain Then
                LastLoadError = BuildLoadWarning(quarantinePath) & " This seat is starting with an empty cache."
            End If
            Save()
        End Sub

        Private Shared Function TryLoadCache(path As String) As Boolean
            ' A failed ReadXml leaves partially loaded rows behind, so every attempt starts
            ' from the current schema rather than inheriting the previous attempt's debris.
            DataSet.Clear()
            DataSet.Tables.Clear()
            CreateTables()

            If Not File.Exists(path) Then Return False
            Try
                ' IgnoreSchema loads the persisted rows into the freshly created (current)
                ' schema: columns the file predates take their defaults, columns the file
                ' has that the code dropped are ignored. This is what makes offline work
                ' survive a restart instead of the cache being write-only.
                DataSet.ReadXml(path, XmlReadMode.IgnoreSchema)
                ResyncAutoIncrementCounters()
                Return True
            Catch ex As Exception
                System.Diagnostics.Trace.TraceError("EmbeddedDB cache load failed (" & path & "): " & ex.Message)
                DataSet.Clear()
                DataSet.Tables.Clear()
                CreateTables()
                Return False
            End Try
        End Function

        Private Shared Function QuarantineUnreadableCache() As String
            Dim stamp = DateTime.Now.ToString("yyyyMMdd-HHmmss")
            Dim target = DbPath & ".corrupt-" & stamp
            Dim bump As Integer = 1
            While File.Exists(target)
                target = DbPath & ".corrupt-" & stamp & "-" & bump.ToString()
                bump += 1
            End While
            Try
                File.Move(DbPath, target)
                Return target
            Catch ex As Exception
                System.Diagnostics.Trace.TraceError("EmbeddedDB could not move the unreadable cache aside: " & ex.Message)
                Return Nothing
            End Try
        End Function

        Private Shared Function BuildLoadWarning(quarantinePath As String) As String
            If String.IsNullOrEmpty(quarantinePath) Then
                Return "The local cache could not be read and could not be moved aside; it may be overwritten."
            End If
            Return "The local cache could not be read. The unreadable file was kept as " & Path.GetFileName(quarantinePath) & "."
        End Function

        ' ReadXml loads explicit PK values without advancing the AutoIncrement counters, so a
        ' fresh row could collide with a loaded one. Point each identity column past the max.
        Private Shared Sub ResyncAutoIncrementCounters()
            For Each table As DataTable In DataSet.Tables
                For Each pk As DataColumn In table.PrimaryKey
                    If Not pk.AutoIncrement Then Continue For
                    Dim maxValue As Long = 0
                    For Each row As DataRow In table.Rows
                        If Not IsDBNull(row(pk)) Then
                            Dim v = Convert.ToInt64(row(pk))
                            If v > maxValue Then maxValue = v
                        End If
                    Next
                    pk.AutoIncrementSeed = maxValue + pk.AutoIncrementStep
                Next
            Next
        End Sub

        Public Shared Sub EnsureInitialized()
            If DataSet.Tables.Count = 0 Then
                Initialize()
            End If
        End Sub

        Public Shared ReadOnly Property SyncRoot As Object
            Get
                Return _syncLock
            End Get
        End Property

        Private Shared ReadOnly _syncLock As New Object()
        Private Shared ReadOnly _flushLock As New Object()
        Private Shared ReadOnly _saveLock As New Object()
        Private Shared _flushTimer As System.Threading.Timer
        Private Const FlushDelayMs As Integer = 1500

        ''' <summary>
        ''' Immediate, synchronous persistence. Reserved for explicit durability points
        ''' (first-run seeding, app exit, self-check); routine mutations use MarkDirty so a
        ''' multi-step action pays one disk write instead of one write per table touched.
        ''' </summary>
        Public Shared Sub Save()
            CancelPendingFlush()
            Dim persistCopy As DataSet
            SyncLock _syncLock
                ' Serialize a copy instead of the live set: WriteXml of a large cache is slow
                ' I/O, and holding _syncLock across it would stall the UI thread's mirror
                ' merge for the whole write.
                persistCopy = DataSet.Copy()
            End SyncLock
            ' Write-then-replace: a crash or power cut mid-write must not truncate the live
            ' cache. The previous generation is kept as .bak so a corrupt main file still
            ' has one recoverable copy on the next start.
            Dim tmpPath = DbPath & ".tmp"
            Try
                SyncLock _saveLock
                    persistCopy.WriteXml(tmpPath, XmlWriteMode.WriteSchema)
                    If File.Exists(DbPath) Then
                        File.Replace(tmpPath, DbPath, DbPath & ".bak")
                    Else
                        File.Move(tmpPath, DbPath)
                    End If
                End SyncLock
                LastPersistenceError = ""
            Catch ex As Exception
                Try
                    If File.Exists(tmpPath) Then File.Delete(tmpPath)
                Catch
                End Try
                ' A silently lost flush would strand PendingSync rows in the outbox with
                ' no evidence anywhere, so the failure must reach the trace log AND the
                ' operator surface (FormMain listens for PersistenceFailed).
                LastPersistenceError = ex.Message
                System.Diagnostics.Trace.TraceError("EmbeddedDB.Save failed: " & ex.Message)
                RaiseEvent PersistenceFailed(ex.Message)
            End Try
        End Sub

        ''' <summary>
        ''' Merges one SQL Server snapshot into its cache table. SQL Server is the source of
        ''' truth whenever it is reachable. Rows are updated in place rather than cleared and reloaded.
        ''' Rows marked with PendingSync = True are strictly preserved so offline work is never wiped.
        ''' Returns True only when a row was added, removed, or actually differs, so callers can
        ''' skip UI refreshes for mirror ticks that carried no changes.
        ''' </summary>
        Public Shared Function ApplySnapshot(tableName As String, snapshot As DataTable, Optional persist As Boolean = True) As Boolean
            If snapshot Is Nothing OrElse snapshot.Rows.Count = 0 Then Return False
            SyncLock _syncLock
                EnsureInitialized()
                If Not DataSet.Tables.Contains(tableName) Then Return False
                Dim target = DataSet.Tables(tableName)
                If target.PrimaryKey Is Nothing OrElse target.PrimaryKey.Length <> 1 Then Return False
                Dim pk = target.PrimaryKey(0)
                If Not snapshot.Columns.Contains(pk.ColumnName) Then Return False

                Dim incoming As New HashSet(Of Object)()
                For Each source As DataRow In snapshot.Rows
                    incoming.Add(source(pk.ColumnName))
                Next

                ' Two mirror phases: merge the incoming rows in (offline work preserved),
                ' then prune rows the server no longer has. Both mutate under the caller's
                ' SyncLock above.
                Dim changed = MergeSnapshotRows(target, pk, snapshot)
                If incoming.Count > 0 AndAlso RemoveRowsMissingFromSnapshot(tableName, target, pk, incoming) Then
                    changed = True
                End If

                If persist AndAlso changed Then MarkDirty()
                Return changed
            End SyncLock
        End Function

        ''' <summary>Merge row by row instead of Load(OverwriteChanges): a PK match on a
        ''' PendingSync row must keep the offline data, not be overwritten by the mirrored
        ''' SQL row that happens to carry the same local id. Returns True when a row was
        ''' added or actually differs.</summary>
        Private Shared Function MergeSnapshotRows(target As DataTable, pk As DataColumn, snapshot As DataTable) As Boolean
            Dim changed As Boolean = False
            For Each source As DataRow In snapshot.Rows
                Dim existing = target.Rows.Find(source(pk.ColumnName))
                If existing IsNot Nothing AndAlso IsPendingRow(target, existing) Then Continue For
                If existing Is Nothing Then
                    Dim added = target.NewRow()
                    CopySnapshotValues(source, added, target)
                    target.Rows.Add(added)
                    changed = True
                ElseIf CopySnapshotValues(source, existing, target) Then
                    changed = True
                End If
            Next
            Return changed
        End Function

        ''' <summary>Deletes mirror rows the snapshot no longer carries. Returns True when
        ''' anything was removed.</summary>
        Private Shared Function RemoveRowsMissingFromSnapshot(tableName As String, target As DataTable, pk As DataColumn, incoming As HashSet(Of Object)) As Boolean
            Dim doomed As New List(Of DataRow)()
            For Each row As DataRow In target.Rows
                If Not IsPendingRow(target, row) AndAlso Not incoming.Contains(row(pk)) Then
                    ' Protect initial seeded local documents (IDs 1-4) from deletion if
                    ' incoming is a partial set. A mirrored row carries RowVersion; a
                    ' seeded local row does not, so a real voided document with an early
                    ' identity is not immortalised on the seat.
                    If tableName.Equals("Documents", StringComparison.OrdinalIgnoreCase) Then
                        Dim idVal = If(pk.ColumnName = "DocumentID", Convert.ToInt32(row(pk)), 0)
                        Dim neverMirrored = row.Table.Columns.Contains("RowVersion") AndAlso IsDBNull(row("RowVersion"))
                        If idVal <= 4 AndAlso Not incoming.Contains(row(pk)) AndAlso neverMirrored Then Continue For
                    End If
                    doomed.Add(row)
                End If
            Next
            For Each row As DataRow In doomed
                target.Rows.Remove(row)
            Next
            Return doomed.Count > 0
        End Function

        Private Shared Function IsPendingRow(table As DataTable, row As DataRow) As Boolean
            If Not table.Columns.Contains("PendingSync") Then Return False
            If IsDBNull(row("PendingSync")) Then Return False
            Return CBool(row("PendingSync"))
        End Function

        Private Shared Function CopySnapshotValues(source As DataRow, targetRow As DataRow, target As DataTable) As Boolean
            Dim changed As Boolean = False
            For Each col As DataColumn In target.Columns
                If Not source.Table.Columns.Contains(col.ColumnName) Then Continue For
                Dim incoming = source(col.ColumnName)
                ' Write only real differences: a value-identical mirror tick must not fire a
                ' list-change event per cell, or every bound grid repaints on every sync.
                If SnapshotValueEquals(targetRow(col), incoming) Then Continue For
                targetRow(col) = incoming
                changed = True
            Next
            Return changed
        End Function

        Private Shared Function SnapshotValueEquals(a As Object, b As Object) As Boolean
            If Object.Equals(a, b) Then Return True
            ' RowVersion arrives as Byte(), which Object.Equals compares by reference.
            Dim ba = TryCast(a, Byte())
            Dim bb = TryCast(b, Byte())
            If ba Is Nothing OrElse bb Is Nothing Then Return False
            If ba.Length <> bb.Length Then Return False
            For i As Integer = 0 To ba.Length - 1
                If ba(i) <> bb(i) Then Return False
            Next
            Return True
        End Function

        ''' <summary>Applies each snapshot and returns the names of tables that changed.</summary>
        Public Shared Function ApplySnapshots(snapshots As Dictionary(Of String, DataTable), Optional persist As Boolean = True) As HashSet(Of String)
            Dim changed As New HashSet(Of String)(StringComparer.Ordinal)
            If snapshots Is Nothing OrElse snapshots.Count = 0 Then Return changed
            For Each pair In snapshots
                If ApplySnapshot(pair.Key, pair.Value, persist) Then changed.Add(pair.Key)
            Next
            Return changed
        End Function

        ''' <summary>
        ''' Schedules a batched write after a short idle window. Safe to call on every mutation;
        ''' the timer keeps sliding while changes keep coming, and app exit flushes via Save().
        ''' Never holds _flushLock and _syncLock at the same time, so no lock-order inversion.
        ''' </summary>
        Private Shared Sub MarkDirty()
            SyncLock _flushLock
                If _flushTimer Is Nothing Then
                    _flushTimer = New System.Threading.Timer(AddressOf FlushTimerTick, Nothing, FlushDelayMs, System.Threading.Timeout.Infinite)
                Else
                    _flushTimer.Change(FlushDelayMs, System.Threading.Timeout.Infinite)
                End If
            End SyncLock
        End Sub

        Private Shared Sub CancelPendingFlush()
            SyncLock _flushLock
                If _flushTimer IsNot Nothing Then
                    _flushTimer.Change(System.Threading.Timeout.Infinite, System.Threading.Timeout.Infinite)
                End If
            End SyncLock
        End Sub

        Private Shared Sub FlushTimerTick(state As Object)
            Save()
        End Sub

        Private Shared Sub CreateTables()
            ' tbl_Users
            Dim dtUsers As New DataTable("Users")
            dtUsers.Columns.Add("UserID", GetType(Integer)).AutoIncrement = True
            dtUsers.Columns("UserID").AutoIncrementSeed = 1
            dtUsers.Columns("UserID").AutoIncrementStep = 1
            dtUsers.Columns.Add("RFID_UID", GetType(String))
            dtUsers.Columns.Add("FullName", GetType(String))
            dtUsers.Columns.Add("Role", GetType(String))
            dtUsers.Columns.Add("Office", GetType(String))
            dtUsers.Columns.Add("CanRoute", GetType(Boolean))
            dtUsers.Columns.Add("CanMove", GetType(Boolean))
            dtUsers.Columns.Add("CanSoftCopy", GetType(Boolean))
            dtUsers.Columns.Add("IsActive", GetType(Boolean))
            dtUsers.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            ' Auth matches a SHA-256 digest, never the raw credential: this XML file sits on
            ' a workstation disk. The mirror carries a masked display value and the hash;
            ' RFID_UID_RAW exists only so an unsynced offline enrolment can still replay its
            ' real card number to SQL, and is cleared once the row is mirrored.
            dtUsers.Columns.Add("RFID_UID_HASH", GetType(String))
            dtUsers.Columns.Add("RFID_UID_RAW", GetType(String))
            dtUsers.Columns.Add("IsLocked", GetType(Boolean)).DefaultValue = False
            dtUsers.Columns.Add("PermissionCodes", GetType(String)).DefaultValue = ""
            dtUsers.PrimaryKey = New DataColumn() {dtUsers.Columns("UserID")}
            DataSet.Tables.Add(dtUsers)

            ' tbl_Documents
            Dim dtDocs As New DataTable("Documents")
            dtDocs.Columns.Add("DocumentID", GetType(Integer)).AutoIncrement = True
            dtDocs.Columns("DocumentID").AutoIncrementSeed = 1
            dtDocs.Columns("DocumentID").AutoIncrementStep = 1
            dtDocs.Columns.Add("DocCode", GetType(String))
            dtDocs.Columns.Add("DocType", GetType(String))
            dtDocs.Columns.Add("Title", GetType(String))
            dtDocs.Columns.Add("OriginatingOffice", GetType(String))
            dtDocs.Columns.Add("DestinationOffice", GetType(String))
            dtDocs.Columns.Add("CabinetID", GetType(String))
            dtDocs.Columns.Add("ShelfNo", GetType(String))
            dtDocs.Columns.Add("BoxCode", GetType(String))
            dtDocs.Columns.Add("GDriveURL", GetType(String))
            dtDocs.Columns.Add("CurrentStatus", GetType(String))
            dtDocs.Columns.Add("AssignedStaff", GetType(String))
            dtDocs.Columns.Add("DateReceived", GetType(String))
            dtDocs.Columns.Add("FlowDirection", GetType(String))
            dtDocs.Columns.Add("AssignedSection", GetType(String))
            dtDocs.Columns.Add("TargetDeadlineUTC", GetType(String))
            dtDocs.Columns.Add("RevisionPunchlist", GetType(String))
            dtDocs.Columns.Add("LastActionTaken", GetType(String))
            dtDocs.Columns.Add("ExternalControlNumber", GetType(String))
            dtDocs.Columns.Add("RequesterGender", GetType(String))
            dtDocs.Columns.Add("RequesterName", GetType(String))
            dtDocs.Columns.Add("RequesterEmail", GetType(String))
            dtDocs.Columns.Add("RequesterPhone", GetType(String))
            dtDocs.Columns.Add("SubmitterType", GetType(String))
            dtDocs.Columns.Add("OrganizationName", GetType(String))
            dtDocs.Columns.Add("Subcategory", GetType(String))
            dtDocs.Columns.Add("Description", GetType(String))
            dtDocs.Columns.Add("IsRestricted", GetType(Boolean)).DefaultValue = False
            dtDocs.Columns.Add("RestrictionReason", GetType(String)).DefaultValue = ""
            dtDocs.Columns.Add("VerifiedByUserID", GetType(Integer))
            dtDocs.Columns.Add("VerifiedByName", GetType(String)).DefaultValue = ""
            dtDocs.Columns.Add("VerifiedAtUTC", GetType(String)).DefaultValue = ""
            dtDocs.Columns.Add("VerificationNotes", GetType(String)).DefaultValue = ""
            dtDocs.Columns.Add("CreatedByUserID", GetType(Integer)).DefaultValue = 1
            dtDocs.Columns.Add("CreatedByOffice", GetType(String))
            dtDocs.Columns.Add("ModifiedByUserID", GetType(Integer)).DefaultValue = 1
            dtDocs.Columns.Add("IsNewOfflineRecord", GetType(Boolean)).DefaultValue = False
            dtDocs.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtDocs.Columns.Add("PortalRevision", GetType(Long)).DefaultValue = 0L
            ' The SQL rowversion mirrored with each pull; the offline replay's optimistic
            ' guard compares it so a document another seat already moved is not overwritten.
            dtDocs.Columns.Add("RowVersion", GetType(Byte()))
            dtDocs.PrimaryKey = New DataColumn() {dtDocs.Columns("DocumentID")}
            DataSet.Tables.Add(dtDocs)

            ' tbl_ActionDirectives
            Dim dtDirectives As New DataTable("Directives")
            dtDirectives.Columns.Add("DirectiveID", GetType(Integer)).AutoIncrement = True
            dtDirectives.Columns("DirectiveID").AutoIncrementSeed = 1
            dtDirectives.Columns("DirectiveID").AutoIncrementStep = 1
            dtDirectives.Columns.Add("DocumentID", GetType(Integer))
            dtDirectives.Columns.Add("SGDirective", GetType(String))
            dtDirectives.Columns.Add("AssignedTo", GetType(String))
            dtDirectives.Columns.Add("Notes", GetType(String))
            dtDirectives.Columns.Add("LogUser", GetType(String))
            dtDirectives.Columns.Add("Timestamp", GetType(String))
            dtDirectives.Columns.Add("DirectiveCode", GetType(String))
            dtDirectives.Columns.Add("IssuedByUserID", GetType(Integer)).DefaultValue = 1
            dtDirectives.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtDirectives.PrimaryKey = New DataColumn() {dtDirectives.Columns("DirectiveID")}
            DataSet.Tables.Add(dtDirectives)

            ' tbl_RoutingLogs
            Dim dtRouting As New DataTable("RoutingLogs")
            dtRouting.Columns.Add("RoutingID", GetType(Integer)).AutoIncrement = True
            dtRouting.Columns("RoutingID").AutoIncrementSeed = 1
            dtRouting.Columns("RoutingID").AutoIncrementStep = 1
            dtRouting.Columns.Add("DocumentID", GetType(Integer))
            dtRouting.Columns.Add("FromOffice", GetType(String))
            dtRouting.Columns.Add("ToOffice", GetType(String))
            dtRouting.Columns.Add("RoutedBy", GetType(String))
            dtRouting.Columns.Add("ActionTaken", GetType(String))
            dtRouting.Columns.Add("Remarks", GetType(String))
            dtRouting.Columns.Add("Timestamp", GetType(String))
            dtRouting.Columns.Add("RoutedByUserID", GetType(Integer)).DefaultValue = 1
            dtRouting.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtRouting.PrimaryKey = New DataColumn() {dtRouting.Columns("RoutingID")}
            DataSet.Tables.Add(dtRouting)

            ' tbl_DocumentMovements
            Dim dtMovements As New DataTable("Movements")
            dtMovements.Columns.Add("MovementID", GetType(Integer)).AutoIncrement = True
            dtMovements.Columns("MovementID").AutoIncrementSeed = 1
            dtMovements.Columns("MovementID").AutoIncrementStep = 1
            dtMovements.Columns.Add("DocumentID", GetType(Integer))
            dtMovements.Columns.Add("FromLocation", GetType(String))
            dtMovements.Columns.Add("ToLocation", GetType(String))
            dtMovements.Columns.Add("MovedBy", GetType(String))
            dtMovements.Columns.Add("Reason", GetType(String))
            dtMovements.Columns.Add("Timestamp", GetType(String))
            dtMovements.Columns.Add("MovedByUserID", GetType(Integer)).DefaultValue = 1
            dtMovements.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtMovements.PrimaryKey = New DataColumn() {dtMovements.Columns("MovementID")}
            DataSet.Tables.Add(dtMovements)

            ' tbl_AuditTrail
            Dim dtAudit As New DataTable("AuditTrail")
            dtAudit.Columns.Add("AuditID", GetType(Integer)).AutoIncrement = True
            dtAudit.Columns("AuditID").AutoIncrementSeed = 1
            dtAudit.Columns("AuditID").AutoIncrementStep = 1
            dtAudit.Columns.Add("UserName", GetType(String))
            dtAudit.Columns.Add("ActionDescription", GetType(String))
            dtAudit.Columns.Add("Timestamp", GetType(String))
            dtAudit.Columns.Add("ActionType", GetType(String))
            dtAudit.Columns.Add("UserID", GetType(Integer)).DefaultValue = 1
            dtAudit.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtAudit.PrimaryKey = New DataColumn() {dtAudit.Columns("AuditID")}
            DataSet.Tables.Add(dtAudit)

            ' Workstation heartbeat mirror (tbl_WorkstationHeartbeat), read by the Admin
            ' tab's Workstation Sync Status grid. Keyed by machine name, not identity.
            Dim dtHeartbeat As New DataTable("Heartbeat")
            dtHeartbeat.Columns.Add("MachineName", GetType(String))
            dtHeartbeat.Columns.Add("LastSyncUTC", GetType(String))
            dtHeartbeat.Columns.Add("AppVersion", GetType(String))
            dtHeartbeat.Columns.Add("PendingOutbox", GetType(Integer))
            dtHeartbeat.Columns.Add("LastError", GetType(String))
            dtHeartbeat.Columns.Add("PendingSync", GetType(Boolean)).DefaultValue = False
            dtHeartbeat.PrimaryKey = New DataColumn() {dtHeartbeat.Columns("MachineName")}
            DataSet.Tables.Add(dtHeartbeat)

            ' Demo-mode portal status outbox: mirrors tbl_PortalStatusOutbox when
            ' UseSqlServer = False so status transitions push in order without SQL Server.
            Dim dtPortalOutbox As New DataTable("PortalOutbox")
            dtPortalOutbox.Columns.Add("OutboxID", GetType(Long)).AutoIncrement = True
            dtPortalOutbox.Columns("OutboxID").AutoIncrementSeed = 1
            dtPortalOutbox.Columns("OutboxID").AutoIncrementStep = 1
            dtPortalOutbox.Columns.Add("DocumentID", GetType(Integer))
            dtPortalOutbox.Columns.Add("ControlNumber", GetType(String))
            dtPortalOutbox.Columns.Add("PreviousPublicStatus", GetType(String))
            dtPortalOutbox.Columns.Add("PublicStatus", GetType(String))
            dtPortalOutbox.Columns.Add("Revision", GetType(Long)).DefaultValue = 0L
            dtPortalOutbox.Columns.Add("IsRestricted", GetType(Boolean)).DefaultValue = False
            dtPortalOutbox.Columns.Add("PublicNotice", GetType(String)).DefaultValue = ""
            dtPortalOutbox.Columns.Add("DeliveredAtUTC", GetType(String)).DefaultValue = ""
            dtPortalOutbox.Columns.Add("LastError", GetType(String)).DefaultValue = ""
            dtPortalOutbox.PrimaryKey = New DataColumn() {dtPortalOutbox.Columns("OutboxID")}
            DataSet.Tables.Add(dtPortalOutbox)
        End Sub

        Public Shared Sub AddUser(uid As String, name As String, role As String, Optional office As String = "", Optional canRoute As Boolean = True, Optional canMove As Boolean = True, Optional canSoftCopy As Boolean = True, Optional pendingSync As Boolean = False)
            ' canSoftCopy defaults True: the Admin enrolment checkbox starts checked, so
            ' soft-copy access is an explicit enrolment choice recorded per user. The
            ' consumption sites still deny on a NULL or missing flag.
            Dim dt = DataSet.Tables("Users")
            Dim cleanUid = uid.Trim().ToUpperInvariant()
            Dim effOffice = If(String.IsNullOrWhiteSpace(office), role, office)
            Dim uidHash = If(cleanUid.Length > 0, Sha256Hex(cleanUid), "")
            Dim uidMask = If(cleanUid.Length > 0, MaskUid(cleanUid), "")
            Dim rawForReplay = If(pendingSync AndAlso cleanUid.Length > 0, cleanUid, Nothing)
            ' Match on any of the three carrier columns so rows from caches written before
            ' the hash column existed still resolve.
            Dim existing = dt.Select(String.Format("RFID_UID_HASH = '{0}' OR RFID_UID = '{1}' OR RFID_UID_RAW = '{1}'", uidHash.Replace("'", "''"), cleanUid.Replace("'", "''")))
            If existing.Length > 0 Then
                ApplyUserFields(existing(0), dt, uidMask, uidHash, rawForReplay, name, role, effOffice, canRoute, canMove, canSoftCopy)
                ' A pending row survives snapshot pulls; without the flag an offline
                ' enrolment or edit would be wiped by the next Users pull as unknown.
                ' Never un-pend: the update branch only ever sets the flag.
                If pendingSync AndAlso dt.Columns.Contains("PendingSync") Then existing(0)("PendingSync") = True
            Else
                Dim r = dt.NewRow()
                ApplyUserFields(r, dt, uidMask, uidHash, rawForReplay, name, role, effOffice, canRoute, canMove, canSoftCopy)
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = pendingSync
                dt.Rows.Add(r)
            End If
            MarkDirty()
        End Sub

        ''' <summary>The shared user-row field block for both AddUser branches: the badge
        ''' carrier columns, the identity fields, the three permissions (column-guarded
        ''' so caches predating a column still load), and the active flag.</summary>
        Private Shared Sub ApplyUserFields(row As DataRow, dt As DataTable, uidMask As String, uidHash As String, rawForReplay As String, name As String, role As String, effOffice As String, canRoute As Boolean, canMove As Boolean, canSoftCopy As Boolean)
            row("RFID_UID") = uidMask
            row("RFID_UID_HASH") = uidHash
            row("RFID_UID_RAW") = rawForReplay
            row("FullName") = name
            row("Role") = role
            If dt.Columns.Contains("Office") Then row("Office") = effOffice
            If dt.Columns.Contains("CanRoute") Then row("CanRoute") = canRoute
            If dt.Columns.Contains("CanMove") Then row("CanMove") = canMove
            If dt.Columns.Contains("CanSoftCopy") Then row("CanSoftCopy") = canSoftCopy
            row("IsActive") = True
        End Sub

        Public Shared Function GenerateDocCode(docType As String) As String
            EnsureInitialized()
            Dim prefix As String = "DOC"
            Select Case docType.Trim().ToLower()
                Case "regular communication", "comm", "regular_comm", "reg_comm", "request for travel", "travel order", "travel", "to" : prefix = "COMM"
                Case "legislative", "leg" : prefix = "LEG"
                Case "finance", "fin" : prefix = "FIN"
                Case "resolution" : prefix = "RES"
                Case "parliament bill" : prefix = "BLL"
                Case "committee report" : prefix = "REP"
                Case "executive communication" : prefix = "EXC"
                Case "memorandum" : prefix = "MEM"
                Case "endorsement" : prefix = "END"
                Case "journal entry" : prefix = "JRN"
            End Select

            Dim yearStr As String = DateTime.Now.Year.ToString()
            ' Max of the codes on file, not row count: mirror reconciliation and SQL-side
            ' deletes remove rows, and a count-based mint would then reuse a printed number.
            Dim nextSeq As Integer = 1
            SyncLock _syncLock
                Dim matchingRows = DataSet.Tables("Documents").Select(String.Format("DocCode LIKE '{0}-{1}-%'", prefix.Replace("'", "''"), yearStr))
                For Each r As DataRow In matchingRows
                    Dim code = r("DocCode").ToString()
                    Dim lastDash = code.LastIndexOf("-"c)
                    Dim seq As Integer
                    If lastDash >= 0 AndAlso Integer.TryParse(code.Substring(lastDash + 1), seq) AndAlso seq >= nextSeq Then
                        nextSeq = seq + 1
                    End If
                Next
            End SyncLock
            Return String.Format("{0}-{1}-{2:D3}", prefix, yearStr, nextSeq)
        End Function

        Public Shared Function ValidateGDriveURL(url As String, ByRef errMessage As String) As Boolean
            errMessage = ""
            If String.IsNullOrWhiteSpace(url) Then Return True
            Dim trimmed = url.Trim()
            If System.IO.File.Exists(trimmed) Then
                Dim ext = System.IO.Path.GetExtension(trimmed).ToLowerInvariant()
                If ext <> ".pdf" Then
                    errMessage = "Security restriction: Only PDF files (.pdf) may be linked or opened as scans."
                    Return False
                End If
                Return True
            End If
            If Not trimmed.StartsWith("https://", StringComparison.OrdinalIgnoreCase) Then
                errMessage = "URL must use secure 'https://' protocol or reference an accessible local .pdf file."
                Return False
            End If
            Try
                Dim uri As New Uri(trimmed)
                Dim host = uri.Host.ToLowerInvariant()
                If host <> "drive.google.com" AndAlso host <> "docs.google.com" AndAlso Not host.EndsWith(".google.com") Then
                    errMessage = "Allowed domain hosts are restricted to 'drive.google.com' or 'docs.google.com'."
                    Return False
                End If
                Return True
            Catch ex As Exception
                errMessage = "Malformed URL format."
                Return False
            End Try
        End Function

        Public Shared Function AddDocument(code As String, docType As String, title As String, origin As String, dest As String, cab As String, shelf As String, box As String, url As String, status As String, assigned As String, Optional flowDirection As String = "INCOMING", Optional assignedSection As String = "", Optional targetDeadline As String = "", Optional punchlist As String = "", Optional lastAction As String = "", Optional externalControlNumber As String = "", Optional isOffline As Boolean = True, Optional createdByUserId As Integer = 1, Optional requesterGender As String = "", Optional requesterName As String = "", Optional requesterEmail As String = "", Optional requesterPhone As String = "", Optional submitterType As String = "", Optional organizationName As String = "", Optional subcategory As String = "", Optional description As String = "", Optional createdByOffice As String = "") As Integer
            SyncLock _syncLock
                EnsureInitialized()
                Dim dt = DataSet.Tables("Documents")
                Dim r = dt.NewRow()
                r("DocCode") = code
                r("DocType") = docType
                r("Title") = title
                r("OriginatingOffice") = origin
                r("DestinationOffice") = dest
                r("CabinetID") = cab
                r("ShelfNo") = shelf
                r("BoxCode") = box
                r("GDriveURL") = url
                r("CurrentStatus") = status
                r("AssignedStaff") = assigned
                r("DateReceived") = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss")
                r("FlowDirection") = If(String.IsNullOrEmpty(flowDirection), "INCOMING", flowDirection)
                r("AssignedSection") = If(String.IsNullOrEmpty(assignedSection), DocumentService.GetDefaultSectionForCategory(docType), assignedSection)
                r("TargetDeadlineUTC") = targetDeadline
                r("RevisionPunchlist") = punchlist
                r("LastActionTaken") = If(String.IsNullOrEmpty(lastAction), "Registered and routed to " & r("AssignedSection").ToString(), lastAction)
                r("ExternalControlNumber") = If(externalControlNumber, "")
                If dt.Columns.Contains("RequesterGender") Then r("RequesterGender") = If(requesterGender, "")
                If dt.Columns.Contains("RequesterName") Then r("RequesterName") = If(requesterName, "")
                If dt.Columns.Contains("RequesterEmail") Then r("RequesterEmail") = If(requesterEmail, "")
                If dt.Columns.Contains("RequesterPhone") Then r("RequesterPhone") = If(requesterPhone, "")
                If dt.Columns.Contains("SubmitterType") Then r("SubmitterType") = If(submitterType, "")
                If dt.Columns.Contains("OrganizationName") Then r("OrganizationName") = If(organizationName, "")
                If dt.Columns.Contains("Subcategory") Then r("Subcategory") = If(subcategory, "")
                If dt.Columns.Contains("Description") Then r("Description") = If(description, "")
                If dt.Columns.Contains("CreatedByUserID") Then r("CreatedByUserID") = createdByUserId
                If dt.Columns.Contains("CreatedByOffice") Then r("CreatedByOffice") = If(createdByOffice, "").Trim()
                If dt.Columns.Contains("ModifiedByUserID") Then r("ModifiedByUserID") = createdByUserId
                If dt.Columns.Contains("IsNewOfflineRecord") Then r("IsNewOfflineRecord") = isOffline
                If dt.Columns.Contains("PendingSync") Then r("PendingSync") = isOffline
                dt.Rows.Add(r)
                MarkDirty()

                Dim docId = CInt(r("DocumentID"))
                AddRoutingLog(docId, origin, dest, assigned, "REGISTERED", "Document registered in OPSEC System.", isOffline, createdByUserId)
                AddMovementLog(docId, "INCOMING", String.Format("{0}/{1}/{2}", cab, shelf, box), assigned, "Initial storage assignment.", isOffline, createdByUserId, updateLastAction:=False)
                Return docId
            End SyncLock
        End Function

        ''' <summary>
        ''' Returns a live DataView over the Documents table instead of a copied table, so
        ''' refresh-heavy screens bind without an O(rows x columns) deep copy per call.
        ''' </summary>
        ''' <param name="assignedStaff">When set, only documents with this staff officer on the desk (the "assigned to me" checkbox).</param>
        ''' <param name="statusCode">When set, only documents in this exact status code (the dashboard status filter).</param>
        Public Shared Function GetVisibleDocuments(user As DataRow, Optional sectionFilter As String = "", Optional categoryFilter As String = "", Optional assignedStaff As String = "", Optional statusCode As String = "") As DataView
            SyncLock _syncLock
                EnsureInitialized()
                Dim dt = DataSet.Tables("Documents")
                ' No session, no documents: a logged-out desk must not browse the registry,
                ' and section isolation has no anonymous case.
                If user Is Nothing Then Return New DataView(dt.Clone())

                Dim role As String = user("Role").ToString()
                Dim office As String = If(user.Table.Columns.Contains("Office") AndAlso Not IsDBNull(user("Office")), user("Office").ToString(), "")
                Dim effectiveDesk As String = If(Not String.IsNullOrWhiteSpace(office), office, role)
                Dim isManager As Boolean = (role = "Secretary-General" OrElse role = "System Administrator" OrElse role = "OSG Chief")
                Dim effectiveSection As String = sectionFilter.Trim()

                Dim filters As New List(Of String)()

                If Not isManager Then filters.Add(AssignedOfficeFilter(effectiveDesk, includeCreator:=True))

                If Not String.IsNullOrEmpty(effectiveSection) AndAlso Not effectiveSection.Equals(SectionNames.All, StringComparison.OrdinalIgnoreCase) Then
                    filters.Add(AssignedOfficeFilter(effectiveSection, includeCreator:=(Not isManager AndAlso RoutingStepService.SameOffice(effectiveSection, effectiveDesk))))
                End If

                If Not String.IsNullOrEmpty(categoryFilter) AndAlso Not categoryFilter.Equals("All Categories", StringComparison.OrdinalIgnoreCase) AndAlso Not categoryFilter.Equals("All", StringComparison.OrdinalIgnoreCase) Then
                    Dim categoryValues As New List(Of String)()
                    For Each value In DocumentService.CategoryFilterValues(categoryFilter)
                        categoryValues.Add("'" & value.Replace("'", "''") & "'")
                    Next
                    filters.Add(String.Format("DocType IN ({0})", String.Join(", ", categoryValues)))
                End If

                If Not String.IsNullOrWhiteSpace(assignedStaff) Then
                    filters.Add(String.Format("AssignedStaff = '{0}'", assignedStaff.Replace("'", "''")))
                End If

                If Not String.IsNullOrWhiteSpace(statusCode) Then
                    filters.Add(String.Format("CurrentStatus = '{0}'", statusCode.Replace("'", "''")))
                End If

                Dim dv As New DataView(dt)
                If filters.Count > 0 Then
                    dv.RowFilter = String.Join(" AND ", filters)
                End If
                Return dv
            End SyncLock
        End Function

        Private Shared Function AssignedOfficeFilter(office As String, Optional includeCreator As Boolean = False) As String
            If String.IsNullOrWhiteSpace(office) Then Return "1 = 0"
            Dim values As New List(Of String)()
            For Each name In RoutingStepService.EquivalentOfficeNames(office)
                values.Add("'" & name.Replace("'", "''") & "'")
            Next
            Dim joinedValues = String.Join(", ", values)
            Dim clauses As New List(Of String) From {
                "TRIM(AssignedSection) IN (" & joinedValues & ")"
            }
            If includeCreator Then
                clauses.Add("TRIM(ISNULL(CreatedByOffice, '')) IN (" & joinedValues & ")")
            End If
            Dim filingCategories As New List(Of String)()
            Dim categories = {"Regular Communication", "Legislative", "Finance"}
            For Each catName In categories
                If RoutingStepService.SameOffice(office, RoutingStepService.GetFilingOffice(New Document With {.DocTypeName = catName})) Then
                    For Each category In DocumentService.CategoryFilterValues(catName)
                        filingCategories.Add("'" & category.Replace("'", "''") & "'")
                    Next
                End If
            Next
            If filingCategories.Count > 0 Then
                clauses.Add("(CurrentStatus = 'RELEASED' AND AssignedSection = 'Archived / Released' AND DocType IN (" &
                            String.Join(", ", filingCategories) & "))")
            End If
            If clauses.Count = 1 Then Return clauses(0)
            Return "(" & String.Join(" OR ", clauses) & ")"
        End Function

        Public Shared Function MapRowToDocument(row As DataRow) As Document
            If row Is Nothing Then Return Nothing
            Dim docObj As New Document With {
                .DocumentID = RowInt(row, "DocumentID"),
                .DocCode = RowString(row, "DocCode"),
                .Title = RowString(row, "Title"),
                .OriginOffice = RowString(row, "OriginatingOffice"),
                .DestinationOffice = RowString(row, "DestinationOffice"),
                .FlowDirection = RowString(row, "FlowDirection", "INCOMING"),
                .AssignedSection = RowString(row, "AssignedSection"),
                .RegisteredByUserID = RowInt(row, "CreatedByUserID"),
                .CreatedByOffice = RowString(row, "CreatedByOffice"),
                .RevisionPunchlist = RowString(row, "RevisionPunchlist"),
                .LastActionTaken = RowString(row, "LastActionTaken"),
                .RequesterGender = RowStringOrNull(row, "RequesterGender"),
                .RequesterName = RowStringOrNull(row, "RequesterName"),
                .RequesterEmail = RowStringOrNull(row, "RequesterEmail"),
                .RequesterPhone = RowStringOrNull(row, "RequesterPhone"),
                .SubmitterType = RowStringOrNull(row, "SubmitterType"),
                .OrganizationName = RowStringOrNull(row, "OrganizationName"),
                .Subcategory = RowStringOrNull(row, "Subcategory"),
                .Description = RowStringOrNull(row, "Description"),
                .IsRestricted = RowBool(row, "IsRestricted"),
                .RestrictionReason = RowStringOrNull(row, "RestrictionReason"),
                .VerifiedByUserID = RowIntOrNull(row, "VerifiedByUserID"),
                .VerifiedByName = RowStringOrNull(row, "VerifiedByName"),
                .VerifiedAtUTC = RowDateTimeOrNull(row, "VerifiedAtUTC"),
                .VerificationNotes = RowStringOrNull(row, "VerificationNotes")
            }

            docObj.Remarks = RowStringOrNull(row, "Remarks")

            Dim typeStr = RowString(row, "DocType").ToUpperInvariant()
            docObj.DocTypeName = RowString(row, "DocType")
            Select Case typeStr
                Case "FINANCE", "FIN": docObj.DocumentTypeID = 3
                Case "LEGISLATIVE", "LEG": docObj.DocumentTypeID = 2
                Case Else: docObj.DocumentTypeID = 1
            End Select

            Dim statusStr = RowString(row, "CurrentStatus").ToUpperInvariant()
            docObj.CurrentStatusCode = statusStr
            Select Case statusStr
                ' Route targets from DocumentStatus.RouteTargetStatusCodes: ROUTED/IN_PROGRESS
                ' stay at the desk stage and COMPLETED is terminal. The route dialog offers
                ' them, so they must not fall into the fallback below and read as RECEIVED on
                ' the step roadmap; a new code joining the canonical list needs a Case here.
                Case "RECEIVED", "LOGGED", "ROUTED", "IN_PROGRESS": docObj.StatusID = 1
                Case "FOR_REVIEW": docObj.StatusID = 2
                Case "FOR_REVISION": docObj.StatusID = 3
                Case "APPROVED": docObj.StatusID = 6
                Case "RELEASED": docObj.StatusID = 7
                Case "FILED", "ARCHIVED", "COMPLETED": docObj.StatusID = 8
                ' CANCELLED is terminal as well: the roadmap has no void vocabulary yet, and an
                ' active desk stage is the worse lie on a voided document. A real VOID state
                ' belongs to the audited void action, if it ever lands.
                Case "CANCELLED": docObj.StatusID = 8
                Case Else: docObj.StatusID = 1
            End Select

            ' The routing slip prints this as "Date Registered", so it must come from the row,
            ' not from the moment the mapping runs; fall back only when the column is absent.
            docObj.RegisteredAtUTC = If(RowDateTimeOrNull(row, "DateReceived"), DateTime.UtcNow)

            docObj.TargetDeadlineUTC = RowDateTimeOrNull(row, "TargetDeadlineUTC")
            docObj.CurrentStorageLocationID = RowIntOrNull(row, "CurrentStorageLocationID")

            docObj.CabinetID = RowStringOrNull(row, "CabinetID")
            docObj.ShelfNo = RowStringOrNull(row, "ShelfNo")
            docObj.BoxCode = RowStringOrNull(row, "BoxCode")
            docObj.ExternalControlNumber = RowStringOrNull(row, "ExternalControlNumber")

            Return docObj
        End Function

        ' Cache rows come from two writers (embedded XML and SQL mirrors) at different schema
        ' generations, so every column read must tolerate the column being absent entirely.
        Private Shared Function RowStringOrNull(row As DataRow, columnName As String) As String
            If Not row.Table.Columns.Contains(columnName) OrElse IsDBNull(row(columnName)) Then Return Nothing
            Return row(columnName).ToString()
        End Function

        Private Shared Function RowString(row As DataRow, columnName As String, Optional fallback As String = "") As String
            Return If(RowStringOrNull(row, columnName), fallback)
        End Function

        Private Shared Function RowBool(row As DataRow, columnName As String) As Boolean
            If Not row.Table.Columns.Contains(columnName) OrElse IsDBNull(row(columnName)) Then Return False
            Dim parsed As Boolean
            If Boolean.TryParse(row(columnName).ToString(), parsed) Then Return parsed
            Return row(columnName).ToString().Trim() = "1"
        End Function

        Private Shared Function RowIntOrNull(row As DataRow, columnName As String) As Integer?
            If Not row.Table.Columns.Contains(columnName) OrElse IsDBNull(row(columnName)) Then Return Nothing
            Dim parsed As Integer
            If Integer.TryParse(row(columnName).ToString(), parsed) Then Return parsed
            Return Nothing
        End Function

        Private Shared Function RowInt(row As DataRow, columnName As String) As Integer
            Dim parsed = RowIntOrNull(row, columnName)
            Return If(parsed.HasValue, parsed.Value, 0)
        End Function

        Private Shared Function RowDateTimeOrNull(row As DataRow, columnName As String) As DateTime?
            If Not row.Table.Columns.Contains(columnName) OrElse IsDBNull(row(columnName)) Then Return Nothing
            Dim parsed As DateTime
            If DateTime.TryParse(row(columnName).ToString(), parsed) Then Return parsed
            Return Nothing
        End Function

        Public Shared Function GetDocumentByID(docId As Integer) As Document
            SyncLock _syncLock
                Dim doc = FindDocumentRow(docId)
                If doc Is Nothing Then Return Nothing
                Return MapRowToDocument(doc)
            End SyncLock
        End Function

        Public Shared Function GetRoutingLogsForDocument(docId As Integer) As List(Of RoutingLog)
            SyncLock _syncLock
                EnsureInitialized()
                Dim list As New List(Of RoutingLog)()
                Dim dt = DataSet.Tables("RoutingLogs")
                If dt Is Nothing Then Return list

                Dim rows = dt.Select("DocumentID = " & docId, "RoutingID ASC")
                For Each r In rows
                    Dim logEntry As New RoutingLog With {
                        .RoutingLogID = Convert.ToInt32(r("RoutingID")),
                        .DocumentID = docId,
                        .ActionTaken = If(r.Table.Columns.Contains("ActionTaken"), r("ActionTaken").ToString(), ""),
                        .FromOffice = r("FromOffice").ToString(),
                        .ToOffice = r("ToOffice").ToString(),
                        .RoutingRemarks = r("Remarks").ToString(),
                        .RoutedAtUTC = DateTime.UtcNow
                    }
                    Dim routedAt = RowDateTimeOrNull(r, "Timestamp")
                    If routedAt.HasValue Then logEntry.RoutedAtUTC = routedAt.Value
                    list.Add(logEntry)
                Next
                Return list
            End SyncLock
        End Function

        Public Shared Function GetDirectivesForDocument(docId As Integer) As List(Of ActionDirective)
            SyncLock _syncLock
                EnsureInitialized()
                Dim list As New List(Of ActionDirective)()
                Dim dt = DataSet.Tables("Directives")
                If dt Is Nothing Then Return list

                Dim rows = dt.Select("DocumentID = " & docId, "DirectiveID ASC")
                For Each r In rows
                    Dim dirEntry As New ActionDirective With {
                        .DirectiveID = Convert.ToInt32(r("DirectiveID")),
                        .DocumentID = docId,
                        .DirectiveText = r("SGDirective").ToString() & " : " & r("Notes").ToString(),
                        .Remarks = r("Notes").ToString(),
                        .IssuedAtUTC = DateTime.UtcNow
                    }
                    Dim issuedAt = RowDateTimeOrNull(r, "Timestamp")
                    If issuedAt.HasValue Then dirEntry.IssuedAtUTC = issuedAt.Value
                    list.Add(dirEntry)
                Next
                Return list
            End SyncLock
        End Function
    End Class
End Namespace
