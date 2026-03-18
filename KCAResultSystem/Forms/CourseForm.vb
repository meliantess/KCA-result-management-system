Public Class CourseForm
    Private dbHelper As New DatabaseHelper()
    Private currentCourseID As Integer = -1

    Private Sub CourseForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadCourses()
        ClearFields()
    End Sub

    Private Sub LoadCourses()
        Dim query As String = "SELECT CourseID, CourseCode, CourseName, CreditHours FROM Courses ORDER BY CourseCode"
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        dgvCourses.DataSource = dataTable

        If dgvCourses.Columns.Count > 0 Then
            With dgvCourses
                .Columns("CourseID").Visible = False
                .Columns("CourseCode").HeaderText = "Course Code"
                .Columns("CourseCode").Width = 100
                .Columns("CourseName").HeaderText = "Course Name"
                .Columns("CourseName").Width = 250
                .Columns("CreditHours").HeaderText = "Credit Hours"
                .Columns("CreditHours").Width = 80
            End With
        End If
    End Sub

    Private Sub ClearFields()
        txtCourseCode.Text = ""
        txtCourseName.Text = ""
        nudCreditHours.Value = 3
        currentCourseID = -1
        btnSave.Text = "Save"
        btnDelete.Enabled = False
    End Sub

    Private Function ValidateInputs() As Boolean
        If String.IsNullOrWhiteSpace(txtCourseCode.Text) Then
            MessageBox.Show("Course Code is required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            txtCourseCode.Focus()
            Return False
        End If
        If String.IsNullOrWhiteSpace(txtCourseName.Text) Then
            MessageBox.Show("Course Name is required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            txtCourseName.Focus()
            Return False
        End If
        Return True
    End Function

    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        If Not ValidateInputs() Then Exit Sub

        Try
            Dim query As String
            Dim parameters As New Dictionary(Of String, Object)

            parameters.Add("CourseCode", txtCourseCode.Text.Trim().ToUpper())
            parameters.Add("CourseName", txtCourseName.Text.Trim())
            parameters.Add("CreditHours", nudCreditHours.Value)

            If currentCourseID = -1 Then
                query = "INSERT INTO Courses (CourseCode, CourseName, CreditHours) " &
                        "VALUES (@CourseCode, @CourseName, @CreditHours)"
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Course added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
            Else
                query = "UPDATE Courses SET CourseCode=@CourseCode, CourseName=@CourseName, " &
                        "CreditHours=@CreditHours WHERE CourseID=@CourseID"
                parameters.Add("CourseID", currentCourseID)
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Course updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

            LoadCourses()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error saving course: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dgvCourses_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        Handles dgvCourses.CellClick
        If e.RowIndex >= 0 Then
            Dim row As DataGridViewRow = dgvCourses.Rows(e.RowIndex)
            currentCourseID = Convert.ToInt32(row.Cells("CourseID").Value)
            txtCourseCode.Text = row.Cells("CourseCode").Value.ToString()
            txtCourseName.Text = row.Cells("CourseName").Value.ToString()
            nudCreditHours.Value = Convert.ToInt32(row.Cells("CreditHours").Value)
            btnSave.Text = "Update"
            btnDelete.Enabled = True
        End If
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs) Handles btnDelete.Click
        If currentCourseID = -1 Then
            MessageBox.Show("Please select a course to delete!", "Information",
                          MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        If MessageBox.Show("Are you sure you want to delete this course?", "Confirm Delete",
                          MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Dim query As String = "DELETE FROM Courses WHERE CourseID=@CourseID"
                Dim parameters As New Dictionary(Of String, Object)
                parameters.Add("CourseID", currentCourseID)
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Course deleted successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadCourses()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting course: " & ex.Message, "Error",
                              MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub btnClear_Click(sender As Object, e As EventArgs) Handles btnClear.Click
        ClearFields()
    End Sub
End Class