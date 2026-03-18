Imports System.Data.SqlClient

Public Class DatabaseHelper
    ' PASTE YOUR CONNECTION STRING HERE (from Step 1.8)
    Private connectionString As String = "Data Source=(localdb)\MSSQLLocalDB;Initial Catalog=C:\YourPath\KCAResultDatabase.mdf;Integrated Security=True"

    ' Test database connection
    Public Function TestConnection() As Boolean
        Try
            Using conn As New SqlConnection(connectionString)
                conn.Open()
                Return True
            End Using
        Catch ex As Exception
            Return False
        End Try
    End Function

    ' Execute SELECT queries and return data
    Public Function ExecuteQuery(query As String) As DataTable
        Dim dataTable As New DataTable()
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(query, conn)
                    Using adapter As New SqlDataAdapter(cmd)
                        conn.Open()
                        adapter.Fill(dataTable)
                    End Using
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Database Error: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
        Return dataTable
    End Function

    ' Execute INSERT, UPDATE, DELETE queries with parameters (prevents SQL injection) [citation:2][citation:3]
    Public Function ExecuteNonQuery(query As String, parameters As Dictionary(Of String, Object)) As Integer
        Dim rowsAffected As Integer = 0
        Try
            Using conn As New SqlConnection(connectionString)
                Using cmd As New SqlCommand(query, conn)
                    If parameters IsNot Nothing Then
                        For Each param In parameters
                            cmd.Parameters.AddWithValue("@" & param.Key, param.Value)
                        Next
                    End If
                    conn.Open()
                    rowsAffected = cmd.ExecuteNonQuery()
                End Using
            End Using
        Catch ex As Exception
            MessageBox.Show("Database Error: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
        Return rowsAffected
    End Function
End Class