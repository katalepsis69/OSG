Option Explicit On
Option Strict On

Imports System.Collections.Generic
Imports System.Data
Imports Microsoft.Data.SqlClient

Namespace BTA_OSG
    Public Class DocumentRepository
        Private ReadOnly _connectionFactory As SqlConnectionFactory

        Public Sub New(connectionFactory As SqlConnectionFactory)
            _connectionFactory = connectionFactory
        End Sub

        Public ReadOnly Property ConnectionFactory As SqlConnectionFactory
            Get
                Return _connectionFactory
            End Get
        End Property

        Private Const DOC_COLS As String = "d.DocumentID, d.DocCode, d.Title, d.DocumentTypeID, ISNULL(dt.TypeName, '') AS DocTypeName, d.OriginOffice, d.DestinationOffice, d.StatusID, d.ReceivedDate, d.CurrentStorageLocationID, d.Remarks, d.IsDeleted, d.FlowDirection, d.AssignedSection, d.TargetDeadlineUTC, d.RevisionPunchlist, d.LastActionTaken, d.ExternalControlNumber, d.GoogleDriveUrl, d.RequesterGender, d.RequesterName, d.RequesterEmail, d.RequesterPhone, d.SubmitterType, d.OrganizationName, d.Subcategory, d.Description, ISNULL(d.IsRestricted, 0) AS IsRestricted, d.RestrictionReason, d.VerifiedByUserID, d.VerifiedByName, d.VerifiedAtUTC, d.VerificationNotes"
        Public Function GetById(docId As Integer) As Document
            Using conn = _connectionFactory.CreateConnection()
                Dim sql = "SELECT " & DOC_COLS & " FROM tbl_Documents d LEFT JOIN dbo.tbl_DocumentTypes dt ON dt.DocumentTypeID = d.DocumentTypeID WHERE d.DocumentID = @id"
                Using cmd = New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@id", docId)
                    Using reader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapDocument(reader)
                        End If
                    End Using
                End Using
            End Using
            Return Nothing
        End Function

        ' When a transaction is supplied its connection is already open and the command
        ' joins it; otherwise the method owns a short-lived connection, as before.
        Public Function Insert(doc As Document, Optional transaction As SqlTransaction = Nothing) As Integer
            Dim sql = "INSERT INTO tbl_Documents (DocCode, Title, DocumentTypeID, StatusID, OriginOffice, DestinationOffice, CurrentStorageLocationID, ReceivedDate, Remarks, CreatedByUserID, FlowDirection, AssignedSection, TargetDeadlineUTC, RevisionPunchlist, LastActionTaken, ExternalControlNumber, GoogleDriveUrl, RequesterGender, RequesterName, RequesterEmail, RequesterPhone, SubmitterType, OrganizationName, Subcategory, Description) " &
                       "OUTPUT INSERTED.DocumentID " &
                       "VALUES (@DocCode, @Title, @DocumentTypeID, @StatusID, @OriginOffice, @DestinationOffice, @CurrentStorageLocationID, @ReceivedDate, @Remarks, @CreatedByUserID, @FlowDirection, @AssignedSection, @TargetDeadlineUTC, @RevisionPunchlist, @LastActionTaken, @ExternalControlNumber, @GoogleDriveUrl, @RequesterGender, @RequesterName, @RequesterEmail, @RequesterPhone, @SubmitterType, @OrganizationName, @Subcategory, @Description)"
            Dim conn As SqlConnection = If(transaction IsNot Nothing, transaction.Connection, _connectionFactory.CreateConnection())
            Try
                Using cmd = New SqlCommand(sql, conn, transaction)
                    cmd.Parameters.AddWithValue("@DocCode", doc.DocCode)
                    cmd.Parameters.AddWithValue("@Title", doc.Title)
                    cmd.Parameters.AddWithValue("@DocumentTypeID", doc.DocumentTypeID)
                    cmd.Parameters.AddWithValue("@StatusID", doc.StatusID)
                    cmd.Parameters.AddWithValue("@OriginOffice", If(doc.OriginOffice IsNot Nothing, CType(doc.OriginOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@DestinationOffice", If(doc.DestinationOffice IsNot Nothing, CType(doc.DestinationOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@CurrentStorageLocationID", If(doc.CurrentStorageLocationID.HasValue, CType(doc.CurrentStorageLocationID.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@ReceivedDate", If(doc.ReceivedDate.HasValue, CType(doc.ReceivedDate.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@Remarks", If(doc.Remarks IsNot Nothing, CType(doc.Remarks, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@CreatedByUserID", doc.RegisteredByUserID)
                    cmd.Parameters.AddWithValue("@FlowDirection", If(doc.FlowDirection IsNot Nothing, CType(doc.FlowDirection, Object), "INCOMING"))
                    cmd.Parameters.AddWithValue("@AssignedSection", If(doc.AssignedSection IsNot Nothing, CType(doc.AssignedSection, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@TargetDeadlineUTC", If(doc.TargetDeadlineUTC.HasValue, CType(doc.TargetDeadlineUTC.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@RevisionPunchlist", If(doc.RevisionPunchlist IsNot Nothing, CType(doc.RevisionPunchlist, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@LastActionTaken", If(doc.LastActionTaken IsNot Nothing, CType(doc.LastActionTaken, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@ExternalControlNumber", ExternalControlNumberParam(doc.ExternalControlNumber))
                    cmd.Parameters.AddWithValue("@GoogleDriveUrl", EmptyToDbNull(doc.GoogleDriveUrl))
                    cmd.Parameters.AddWithValue("@RequesterGender", EmptyToDbNull(doc.RequesterGender))
                    cmd.Parameters.AddWithValue("@RequesterName", EmptyToDbNull(doc.RequesterName))
                    cmd.Parameters.AddWithValue("@RequesterEmail", EmptyToDbNull(doc.RequesterEmail))
                    cmd.Parameters.AddWithValue("@RequesterPhone", EmptyToDbNull(doc.RequesterPhone))
                    cmd.Parameters.AddWithValue("@SubmitterType", EmptyToDbNull(doc.SubmitterType))
                    cmd.Parameters.AddWithValue("@OrganizationName", EmptyToDbNull(doc.OrganizationName))
                    cmd.Parameters.AddWithValue("@Subcategory", EmptyToDbNull(doc.Subcategory))
                    cmd.Parameters.AddWithValue("@Description", EmptyToDbNull(doc.Description))
                    Return Convert.ToInt32(cmd.ExecuteScalar())
                End Using
            Finally
                If transaction Is Nothing Then conn.Dispose()
            End Try
        End Function

        Public Sub Update(doc As Document, modifiedBy As Integer?, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "UPDATE tbl_Documents SET Title = @Title, DocumentTypeID = @DocumentTypeID, StatusID = @StatusID, " &
                       "OriginOffice = @OriginOffice, DestinationOffice = @DestinationOffice, CurrentStorageLocationID = @CurrentStorageLocationID, " &
                       "ReceivedDate = @ReceivedDate, Remarks = @Remarks, FlowDirection = @FlowDirection, AssignedSection = @AssignedSection, " &
                       "TargetDeadlineUTC = @TargetDeadlineUTC, RevisionPunchlist = @RevisionPunchlist, LastActionTaken = @LastActionTaken, " &
                       "ExternalControlNumber = @ExternalControlNumber, GoogleDriveUrl = @GoogleDriveUrl, RequesterGender = @RequesterGender, " &
                       "RequesterName = @RequesterName, RequesterEmail = @RequesterEmail, RequesterPhone = @RequesterPhone, SubmitterType = @SubmitterType, OrganizationName = @OrganizationName, Subcategory = @Subcategory, Description = @Description, " &
                       "ModifiedByUserID=@ModifiedByUserID, ModifiedAtUTC=SYSUTCDATETIME() " &
                       "WHERE DocumentID = @id"
            Dim executeUpdate = Sub(cmd As SqlCommand)
                                    cmd.Parameters.AddWithValue("@Title", doc.Title)
                                    cmd.Parameters.AddWithValue("@DocumentTypeID", doc.DocumentTypeID)
                                    cmd.Parameters.AddWithValue("@StatusID", doc.StatusID)
                                    cmd.Parameters.AddWithValue("@OriginOffice", If(doc.OriginOffice IsNot Nothing, CType(doc.OriginOffice, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@DestinationOffice", If(doc.DestinationOffice IsNot Nothing, CType(doc.DestinationOffice, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@CurrentStorageLocationID", If(doc.CurrentStorageLocationID.HasValue, CType(doc.CurrentStorageLocationID.Value, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@ReceivedDate", If(doc.ReceivedDate.HasValue, CType(doc.ReceivedDate.Value, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@Remarks", If(doc.Remarks IsNot Nothing, CType(doc.Remarks, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@FlowDirection", If(doc.FlowDirection IsNot Nothing, CType(doc.FlowDirection, Object), "INCOMING"))
                                    cmd.Parameters.AddWithValue("@AssignedSection", If(doc.AssignedSection IsNot Nothing, CType(doc.AssignedSection, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@TargetDeadlineUTC", If(doc.TargetDeadlineUTC.HasValue, CType(doc.TargetDeadlineUTC.Value, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@RevisionPunchlist", If(doc.RevisionPunchlist IsNot Nothing, CType(doc.RevisionPunchlist, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@LastActionTaken", If(doc.LastActionTaken IsNot Nothing, CType(doc.LastActionTaken, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@ExternalControlNumber", ExternalControlNumberParam(doc.ExternalControlNumber))
                                    cmd.Parameters.AddWithValue("@GoogleDriveUrl", EmptyToDbNull(doc.GoogleDriveUrl))
                                    cmd.Parameters.AddWithValue("@RequesterGender", EmptyToDbNull(doc.RequesterGender))
                                    cmd.Parameters.AddWithValue("@RequesterName", EmptyToDbNull(doc.RequesterName))
                                    cmd.Parameters.AddWithValue("@RequesterEmail", EmptyToDbNull(doc.RequesterEmail))
                                    cmd.Parameters.AddWithValue("@RequesterPhone", EmptyToDbNull(doc.RequesterPhone))
                                    cmd.Parameters.AddWithValue("@SubmitterType", EmptyToDbNull(doc.SubmitterType))
                                    cmd.Parameters.AddWithValue("@OrganizationName", EmptyToDbNull(doc.OrganizationName))
                                    cmd.Parameters.AddWithValue("@Subcategory", EmptyToDbNull(doc.Subcategory))
                                    cmd.Parameters.AddWithValue("@Description", EmptyToDbNull(doc.Description))
                                    cmd.Parameters.AddWithValue("@ModifiedByUserID", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                                    cmd.Parameters.AddWithValue("@id", doc.DocumentID)
                                    cmd.ExecuteNonQuery()
                                End Sub
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    executeUpdate(cmd)
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        executeUpdate(cmd)
                    End Using
                End Using
            End If
        End Sub

        Public Sub UpdateEditableMetadata(docId As Integer, title As String, flowDirection As String, subcategory As String, gDriveUrl As String, remarks As String, modifiedBy As Integer?, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "UPDATE tbl_Documents SET Title = @Title, FlowDirection = @FlowDirection, Subcategory = @Subcategory, " &
                      "GoogleDriveUrl = @GoogleDriveUrl, Remarks = @Remarks, ModifiedByUserID = @ModifiedByUserID, ModifiedAtUTC = SYSUTCDATETIME() " &
                      "WHERE DocumentID = @id"
            Dim executeMeta = Sub(cmd As SqlCommand)
                                  cmd.Parameters.AddWithValue("@Title", If(title, "").Trim())
                                  cmd.Parameters.AddWithValue("@FlowDirection", If(String.IsNullOrWhiteSpace(flowDirection), "INCOMING", flowDirection.Trim().ToUpperInvariant()))
                                  cmd.Parameters.AddWithValue("@Subcategory", EmptyToDbNull(subcategory))
                                  cmd.Parameters.AddWithValue("@GoogleDriveUrl", EmptyToDbNull(gDriveUrl))
                                  cmd.Parameters.AddWithValue("@Remarks", EmptyToDbNull(remarks))
                                  cmd.Parameters.AddWithValue("@ModifiedByUserID", If(modifiedBy.HasValue AndAlso modifiedBy.Value > 0, CType(modifiedBy.Value, Object), DBNull.Value))
                                  cmd.Parameters.AddWithValue("@id", docId)
                                  cmd.ExecuteNonQuery()
                              End Sub
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    executeMeta(cmd)
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        executeMeta(cmd)
                    End Using
                End Using
            End If
        End Sub

        Public Sub UpdateWorkflowState(docId As Integer, statusId As Integer, assignedSection As String, punchlist As String, lastAction As String, modifiedBy As Integer?, Optional transaction As SqlTransaction = Nothing, Optional destinationOffice As String = Nothing, Optional originOffice As String = Nothing)
            Dim sql = "UPDATE tbl_Documents SET StatusID = @statusId, " &
                       "AssignedSection = COALESCE(@assignedSection, AssignedSection), " &
                       "RevisionPunchlist = COALESCE(@punchlist, RevisionPunchlist), " &
                       "LastActionTaken = COALESCE(@lastAction, LastActionTaken), " &
                       "DestinationOffice = COALESCE(@destinationOffice, DestinationOffice), " &
                       "OriginOffice = COALESCE(@originOffice, OriginOffice), " &
                       "ModifiedByUserID = @modifiedBy, ModifiedAtUTC = SYSUTCDATETIME() " &
                       "WHERE DocumentID = @id"
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    cmd.Parameters.AddWithValue("@statusId", statusId)
                    cmd.Parameters.AddWithValue("@assignedSection", If(assignedSection IsNot Nothing, CType(assignedSection, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@punchlist", If(punchlist IsNot Nothing, CType(punchlist, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@lastAction", If(lastAction IsNot Nothing, CType(lastAction, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@destinationOffice", If(destinationOffice IsNot Nothing, CType(destinationOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@originOffice", If(originOffice IsNot Nothing, CType(originOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@id", docId)
                    cmd.ExecuteNonQuery()
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@statusId", statusId)
                        cmd.Parameters.AddWithValue("@assignedSection", If(assignedSection IsNot Nothing, CType(assignedSection, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@punchlist", If(punchlist IsNot Nothing, CType(punchlist, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@lastAction", If(lastAction IsNot Nothing, CType(lastAction, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@destinationOffice", If(destinationOffice IsNot Nothing, CType(destinationOffice, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@originOffice", If(originOffice IsNot Nothing, CType(originOffice, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@id", docId)
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        End Sub

        ''' <summary>
        ''' From-status guard for the connected workflow actions: the update lands only when
        ''' the server row still carries the status the operator's form was showing, so a
        ''' document another seat already approved, released, or archived cannot be pushed
        ''' through the same transition again. Returns the rows affected; 0 means the state
        ''' moved and the caller must surface that instead of writing a duplicate.
        ''' </summary>
        Public Function UpdateWorkflowStateFromStatus(docId As Integer, expectedFromStatusId As Integer, statusId As Integer, assignedSection As String, punchlist As String, lastAction As String, modifiedBy As Integer?, Optional transaction As SqlTransaction = Nothing, Optional destinationOffice As String = Nothing, Optional originOffice As String = Nothing, Optional expectedAssignedSection As String = Nothing) As Integer
            Dim sql = "UPDATE tbl_Documents SET StatusID = @statusId, " &
                       "AssignedSection = COALESCE(@assignedSection, AssignedSection), " &
                       "RevisionPunchlist = COALESCE(@punchlist, RevisionPunchlist), " &
                       "LastActionTaken = COALESCE(@lastAction, LastActionTaken), " &
                       "DestinationOffice = COALESCE(@destinationOffice, DestinationOffice), " &
                       "OriginOffice = COALESCE(@originOffice, OriginOffice), " &
                       "ModifiedByUserID = @modifiedBy, ModifiedAtUTC = SYSUTCDATETIME() " &
                        "WHERE DocumentID = @id AND StatusID = @expectedFrom " &
                        "AND (@expectedSection IS NULL OR AssignedSection = @expectedSection)"
            Dim Execute = Sub(cmd As SqlCommand)
                              cmd.Parameters.AddWithValue("@statusId", statusId)
                              cmd.Parameters.AddWithValue("@assignedSection", If(assignedSection IsNot Nothing, CType(assignedSection, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@punchlist", If(punchlist IsNot Nothing, CType(punchlist, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@lastAction", If(lastAction IsNot Nothing, CType(lastAction, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@destinationOffice", If(destinationOffice IsNot Nothing, CType(destinationOffice, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@originOffice", If(originOffice IsNot Nothing, CType(originOffice, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                              cmd.Parameters.AddWithValue("@id", docId)
                               cmd.Parameters.AddWithValue("@expectedFrom", expectedFromStatusId)
                               cmd.Parameters.AddWithValue("@expectedSection", If(expectedAssignedSection IsNot Nothing, CType(expectedAssignedSection, Object), DBNull.Value))
                          End Sub
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    Execute(cmd)
                    Return cmd.ExecuteNonQuery()
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        Execute(cmd)
                        Return cmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        End Function

        ''' <summary>
        ''' Optimistic-concurrency variant for the offline replay: the update lands only when
        ''' the server row still carries the rowversion this seat mirrored before going
        ''' offline. Returns the rows affected, so 0 means another seat already moved the
        ''' document past that version and the caller must not stomp the newer truth.
        ''' </summary>
        Public Function UpdateWorkflowStateChecked(docId As Integer, expectedRowVersion As Byte(), statusId As Integer, assignedSection As String, punchlist As String, lastAction As String, modifiedBy As Integer?, Optional destinationOffice As String = Nothing, Optional originOffice As String = Nothing, Optional transaction As SqlTransaction = Nothing) As Integer
            Dim sql = "UPDATE tbl_Documents SET StatusID = @statusId, " &
                       "AssignedSection = COALESCE(@assignedSection, AssignedSection), " &
                       "RevisionPunchlist = COALESCE(@punchlist, RevisionPunchlist), " &
                       "LastActionTaken = COALESCE(@lastAction, LastActionTaken), " &
                       "DestinationOffice = COALESCE(@destinationOffice, DestinationOffice), " &
                       "OriginOffice = COALESCE(@originOffice, OriginOffice), " &
                       "ModifiedByUserID = @modifiedBy, ModifiedAtUTC = SYSUTCDATETIME() " &
                       "WHERE DocumentID = @id AND RowVersion = @rv"
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    cmd.Parameters.AddWithValue("@statusId", statusId)
                    cmd.Parameters.AddWithValue("@assignedSection", If(assignedSection IsNot Nothing, CType(assignedSection, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@punchlist", If(punchlist IsNot Nothing, CType(punchlist, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@lastAction", If(lastAction IsNot Nothing, CType(lastAction, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@destinationOffice", If(destinationOffice IsNot Nothing, CType(destinationOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@originOffice", If(originOffice IsNot Nothing, CType(originOffice, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@id", docId)
                    cmd.Parameters.AddWithValue("@rv", expectedRowVersion)
                    Return cmd.ExecuteNonQuery()
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@statusId", statusId)
                        cmd.Parameters.AddWithValue("@assignedSection", If(assignedSection IsNot Nothing, CType(assignedSection, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@punchlist", If(punchlist IsNot Nothing, CType(punchlist, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@lastAction", If(lastAction IsNot Nothing, CType(lastAction, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@destinationOffice", If(destinationOffice IsNot Nothing, CType(destinationOffice, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@originOffice", If(originOffice IsNot Nothing, CType(originOffice, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                        cmd.Parameters.AddWithValue("@id", docId)
                        cmd.Parameters.AddWithValue("@rv", expectedRowVersion)
                        Return cmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        End Function

        Public Sub UpdateStorageLocation(docId As Integer, storageLocationId As Integer, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "UPDATE tbl_Documents SET CurrentStorageLocationID = @storageId, ModifiedAtUTC = SYSUTCDATETIME() WHERE DocumentID = @id"
            If transaction IsNot Nothing Then
                Using cmd = New SqlCommand(sql, transaction.Connection, transaction)
                    cmd.Parameters.AddWithValue("@storageId", storageLocationId)
                    cmd.Parameters.AddWithValue("@id", docId)
                    cmd.ExecuteNonQuery()
                End Using
            Else
                Using conn = _connectionFactory.CreateConnection()
                    Using cmd = New SqlCommand(sql, conn)
                        cmd.Parameters.AddWithValue("@storageId", storageLocationId)
                        cmd.Parameters.AddWithValue("@id", docId)
                        cmd.ExecuteNonQuery()
                    End Using
                End Using
            End If
        End Sub

        Public Function SoftDelete(docId As Integer, deletedBy As Integer, reason As String, Optional transaction As Microsoft.Data.SqlClient.SqlTransaction = Nothing) As Integer
            If transaction IsNot Nothing Then
                Return ExecuteSoftDelete(transaction.Connection, transaction, docId, deletedBy, reason)
            End If
            Using conn = _connectionFactory.CreateConnection()
                Return ExecuteSoftDelete(conn, Nothing, docId, deletedBy, reason)
            End Using
        End Function

        Private Shared Function ExecuteSoftDelete(conn As Microsoft.Data.SqlClient.SqlConnection, tx As Microsoft.Data.SqlClient.SqlTransaction, docId As Integer, deletedBy As Integer, reason As String) As Integer
            ' IsDeleted = 0 makes a repeated void a no-op instead of restamping the audit time.
            Dim sql = "UPDATE tbl_Documents SET IsDeleted = 1, DeletedByUserID = @deletedBy, DeletedAtUTC = SYSUTCDATETIME(), DeletionReason = @reason WHERE DocumentID = @id AND IsDeleted = 0"
            Using cmd = New SqlCommand(sql, conn)
                cmd.Transaction = tx
                cmd.Parameters.AddWithValue("@deletedBy", deletedBy)
                cmd.Parameters.AddWithValue("@reason", If(reason IsNot Nothing, CType(reason, Object), DBNull.Value))
                cmd.Parameters.AddWithValue("@id", docId)
                Return cmd.ExecuteNonQuery()
            End Using
        End Function

        Public Sub AddAssignment(assignment As DocumentAssignment, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "INSERT INTO tbl_DocumentAssignments (DocumentID, AssignedUserID, AssignedByUserID, AssignedAtUTC, Remarks) " &
                       "VALUES (@DocumentID, @AssignedUserID, @AssignedByUserID, @AssignedAtUTC, @Remarks)"
            Dim conn As SqlConnection = If(transaction IsNot Nothing, transaction.Connection, _connectionFactory.CreateConnection())
            Try
                Using cmd = New SqlCommand(sql, conn, transaction)
                    cmd.Parameters.AddWithValue("@DocumentID", assignment.DocumentID)
                    cmd.Parameters.AddWithValue("@AssignedUserID", assignment.AssignedUserID)
                    cmd.Parameters.AddWithValue("@AssignedByUserID", assignment.AssignedByUserID)
                    cmd.Parameters.AddWithValue("@AssignedAtUTC", assignment.AssignedAtUTC)
                    cmd.Parameters.AddWithValue("@Remarks", If(assignment.Remarks IsNot Nothing, CType(assignment.Remarks, Object), DBNull.Value))
                    cmd.ExecuteNonQuery()
                End Using
            Finally
                If transaction Is Nothing Then conn.Dispose()
            End Try
        End Sub

        Private Function MapDocument(reader As IDataReader) As Document
            Return New Document With {
                .DocumentID = Convert.ToInt32(reader("DocumentID")),
                .DocCode = Convert.ToString(reader("DocCode")),
                .Title = Convert.ToString(reader("Title")),
                .DocumentTypeID = Convert.ToInt32(reader("DocumentTypeID")),
                .DocTypeName = If(IsDBNull(reader("DocTypeName")), Nothing, Convert.ToString(reader("DocTypeName"))),
                .StatusID = Convert.ToInt32(reader("StatusID")),
                .OriginOffice = If(IsDBNull(reader("OriginOffice")), Nothing, Convert.ToString(reader("OriginOffice"))),
                .DestinationOffice = If(IsDBNull(reader("DestinationOffice")), Nothing, Convert.ToString(reader("DestinationOffice"))),
                .CurrentStorageLocationID = If(IsDBNull(reader("CurrentStorageLocationID")), CType(Nothing, Integer?), Convert.ToInt32(reader("CurrentStorageLocationID"))),
                .ReceivedDate = If(IsDBNull(reader("ReceivedDate")), CType(Nothing, Date?), Convert.ToDateTime(reader("ReceivedDate"))),
                .Remarks = If(IsDBNull(reader("Remarks")), Nothing, Convert.ToString(reader("Remarks"))),
                .IsDeleted = If(IsDBNull(reader("IsDeleted")), False, Convert.ToBoolean(reader("IsDeleted"))),
                .FlowDirection = If(IsDBNull(reader("FlowDirection")), "INCOMING", Convert.ToString(reader("FlowDirection"))),
                .AssignedSection = If(IsDBNull(reader("AssignedSection")), Nothing, Convert.ToString(reader("AssignedSection"))),
                .TargetDeadlineUTC = If(IsDBNull(reader("TargetDeadlineUTC")), CType(Nothing, DateTime?), Convert.ToDateTime(reader("TargetDeadlineUTC"))),
                .RevisionPunchlist = If(IsDBNull(reader("RevisionPunchlist")), Nothing, Convert.ToString(reader("RevisionPunchlist"))),
                .LastActionTaken = If(IsDBNull(reader("LastActionTaken")), Nothing, Convert.ToString(reader("LastActionTaken"))),
                .ExternalControlNumber = If(IsDBNull(reader("ExternalControlNumber")), Nothing, Convert.ToString(reader("ExternalControlNumber"))),
                .GoogleDriveUrl = If(IsDBNull(reader("GoogleDriveUrl")), Nothing, Convert.ToString(reader("GoogleDriveUrl"))),
                .RequesterGender = If(IsDBNull(reader("RequesterGender")), Nothing, Convert.ToString(reader("RequesterGender"))),
                .RequesterName = If(IsDBNull(reader("RequesterName")), Nothing, Convert.ToString(reader("RequesterName"))),
                .RequesterEmail = If(IsDBNull(reader("RequesterEmail")), Nothing, Convert.ToString(reader("RequesterEmail"))),
                .RequesterPhone = If(IsDBNull(reader("RequesterPhone")), Nothing, Convert.ToString(reader("RequesterPhone"))),
                .SubmitterType = If(IsDBNull(reader("SubmitterType")), Nothing, Convert.ToString(reader("SubmitterType"))),
                .OrganizationName = If(IsDBNull(reader("OrganizationName")), Nothing, Convert.ToString(reader("OrganizationName"))),
                .Subcategory = If(IsDBNull(reader("Subcategory")), Nothing, Convert.ToString(reader("Subcategory"))),
                .Description = If(IsDBNull(reader("Description")), Nothing, Convert.ToString(reader("Description"))),
                .IsRestricted = If(IsDBNull(reader("IsRestricted")), False, Convert.ToBoolean(reader("IsRestricted"))),
                .RestrictionReason = If(IsDBNull(reader("RestrictionReason")), Nothing, Convert.ToString(reader("RestrictionReason"))),
                .VerifiedByUserID = If(IsDBNull(reader("VerifiedByUserID")), CType(Nothing, Integer?), Convert.ToInt32(reader("VerifiedByUserID"))),
                .VerifiedByName = If(IsDBNull(reader("VerifiedByName")), Nothing, Convert.ToString(reader("VerifiedByName"))),
                .VerifiedAtUTC = If(IsDBNull(reader("VerifiedAtUTC")), CType(Nothing, DateTime?), Convert.ToDateTime(reader("VerifiedAtUTC"))),
                .VerificationNotes = If(IsDBNull(reader("VerificationNotes")), Nothing, Convert.ToString(reader("VerificationNotes")))
            }
        End Function

        Public Sub UpdateRestriction(docId As Integer, isRestricted As Boolean, restrictionReason As String, modifiedBy As Integer?, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "UPDATE tbl_Documents SET IsRestricted = @restricted, RestrictionReason = @reason, ModifiedByUserID = @modifiedBy, ModifiedAtUTC = SYSUTCDATETIME() WHERE DocumentID = @id"
            Dim conn As SqlConnection = If(transaction IsNot Nothing, transaction.Connection, _connectionFactory.CreateConnection())
            Try
                Using cmd = New SqlCommand(sql, conn, transaction)
                    cmd.Parameters.AddWithValue("@restricted", isRestricted)
                    cmd.Parameters.AddWithValue("@reason", EmptyToDbNull(restrictionReason))
                    cmd.Parameters.AddWithValue("@modifiedBy", If(modifiedBy.HasValue, CType(modifiedBy.Value, Object), DBNull.Value))
                    cmd.Parameters.AddWithValue("@id", docId)
                    cmd.ExecuteNonQuery()
                End Using
            Finally
                If transaction Is Nothing Then conn.Dispose()
            End Try
        End Sub

        Public Sub UpdateVerification(docId As Integer, verifiedByUserId As Integer, verifiedByName As String, verificationNotes As String, isRestricted As Boolean, restrictionReason As String, Optional transaction As SqlTransaction = Nothing)
            Dim sql = "UPDATE tbl_Documents SET VerifiedByUserID = @uid, VerifiedByName = @name, VerifiedAtUTC = SYSUTCDATETIME(), VerificationNotes = @notes, IsRestricted = @restricted, RestrictionReason = @reason, ModifiedByUserID = @uid, ModifiedAtUTC = SYSUTCDATETIME() WHERE DocumentID = @id"
            Dim conn As SqlConnection = If(transaction IsNot Nothing, transaction.Connection, _connectionFactory.CreateConnection())
            Try
                Using cmd = New SqlCommand(sql, conn, transaction)
                    cmd.Parameters.AddWithValue("@uid", verifiedByUserId)
                    cmd.Parameters.AddWithValue("@name", EmptyToDbNull(verifiedByName))
                    cmd.Parameters.AddWithValue("@notes", EmptyToDbNull(verificationNotes))
                    cmd.Parameters.AddWithValue("@restricted", isRestricted)
                    cmd.Parameters.AddWithValue("@reason", EmptyToDbNull(restrictionReason))
                    cmd.Parameters.AddWithValue("@id", docId)
                    cmd.ExecuteNonQuery()
                End Using
            Finally
                If transaction Is Nothing Then conn.Dispose()
            End Try
        End Sub

        ' The filtered unique index on ExternalControlNumber excludes only NULL, so an
        ' absent control number must be stored as NULL: an empty string would collide
        ' across every non-portal document in the registry.
        Private Shared Function ExternalControlNumberParam(value As String) As Object
            If String.IsNullOrWhiteSpace(value) Then Return DBNull.Value
            Return CType(value, Object)
        End Function

        ' GoogleDriveUrl and RequesterGender have no unique index, but NULL still reads
        ' better than '' for rows that never carried the field.
        Private Shared Function EmptyToDbNull(value As String) As Object
            If String.IsNullOrWhiteSpace(value) Then Return DBNull.Value
            Return CType(value, Object)
        End Function

        Public Function GetByExternalControlNumber(externalCn As String) As Document
            Using conn = _connectionFactory.CreateConnection()
                Dim sql = "SELECT " & DOC_COLS & " FROM tbl_Documents d LEFT JOIN dbo.tbl_DocumentTypes dt ON dt.DocumentTypeID = d.DocumentTypeID WHERE d.ExternalControlNumber = @ecn AND d.IsDeleted = 0"
                Using cmd = New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@ecn", externalCn)
                    Using reader = cmd.ExecuteReader()
                        If reader.Read() Then
                            Return MapDocument(reader)
                        End If
                    End Using
                End Using
            End Using
            Return Nothing
        End Function
    End Class
End Namespace
