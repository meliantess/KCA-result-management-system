Public Class StudentForm
    Private dbHelper As New DatabaseHelper()
    Private currentStudentID As Integer = -1

    Private Sub StudentForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadStudents()
        ClearFields()
    End Sub

    Private Sub LoadStudents()
        Dim query As String = "SELECT StudentID, RegistrationNumber, FullName, Course, Semester, PhoneNumber, Email FROM Students ORDER BY RegistrationNumber"
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        dgvStudents.DataSource = dataTable

        ' Configure DataGridView columns
        If dgvStudents.Columns.Count > 0 Then
            With dgvStudents
                .Columns("StudentID").Visible = False
                .Columns("RegistrationNumber").HeaderText = "Reg No."
                .Columns("RegistrationNumber").Width = 100
                .Columns("FullName").HeaderText = "Full Name"
                .Columns("FullName").Width = 200
                .Columns("Course").HeaderText = "Course"
                .Columns("Course").Width = 150
                .Columns("Semester").HeaderText = "Sem"
                .Columns("Semester").Width = 50
                .Columns("PhoneNumber").HeaderText = "Phone"
                .Columns("PhoneNumber").Width = 120
                .Columns("Email").HeaderText = "Email"
                .Columns("Email").Width = 150
            End With
        End If
    End Sub

    Private Sub ClearFields()
        txtRegNumber.Text = ""
        txtFullName.Text = ""
        txtCourse.Text = ""
        nudSemester.Value = 1
        txtPhone.Text = ""
        txtEmail.Text = ""
        currentStudentID = -1
        btnSave.Text = "Save"
        btnDelete.Enabled = False
    End Sub

    Private Function ValidateInputs() As Boolean
        If String.IsNullOrWhiteSpace(txtRegNumber.Text) Then
            MessageBox.Show("Registration Number is required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            txtRegNumber.Focus()
            Return False
        End If
        If String.IsNullOrWhiteSpace(txtFullName.Text) Then
            MessageBox.Show("Full Name is required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            txtFullName.Focus()
            Return False
        End If
        If String.IsNullOrWhiteSpace(txtCourse.Text) Then
            MessageBox.Show("Course is required!", "Validation Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            txtCourse.Focus()
            Return False
        End If
        Return True
    End Function

    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        If Not ValidateInputs() Then Exit Sub

        Try
            Dim query As String
            Dim parameters As New Dictionary(Of String, Object)

            parameters.Add("RegNumber", txtRegNumber.Text.Trim())
            parameters.Add("FullName", txtFullName.Text.Trim())
            parameters.Add("Course", txtCourse.Text.Trim())
            parameters.Add("Semester", nudSemester.Value)
            parameters.Add("Phone", If(txtPhone.Text = "(   )    -", "", txtPhone.Text.Trim()))
            parameters.Add("Email", txtEmail.Text.Trim())

            If currentStudentID = -1 Then
                ' Insert new student
                query = "INSERT INTO Students (RegistrationNumber, FullName, Course, Semester, PhoneNumber, Email) " &
                        "VALUES (@RegNumber, @FullName, @Course, @Semester, @Phone, @Email)"
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Student added successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
            Else
                ' Update existing student
                query = "UPDATE Students SET RegistrationNumber=@RegNumber, FullName=@FullName, Course=@Course, " &
                        "Semester=@Semester, PhoneNumber=@Phone, Email=@Email WHERE StudentID=@StudentID"
                parameters.Add("StudentID", currentStudentID)
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Student updated successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
            End If

            LoadStudents()
            ClearFields()
        Catch ex As Exception
            MessageBox.Show("Error saving student: " & ex.Message, "Error",
                          MessageBoxButtons.OK, MessageBoxIcon.Error)
        End Try
    End Sub

    Private Sub dgvStudents_CellClick(sender As Object, e As DataGridViewCellEventArgs)
        Handles dgvStudents.CellClick
        If e.RowIndex >= 0 Then
            Dim row As DataGridViewRow = dgvStudents.Rows(e.RowIndex)
            currentStudentID = Convert.ToInt32(row.Cells("StudentID").Value)
            txtRegNumber.Text = row.Cells("RegistrationNumber").Value.ToString()
            txtFullName.Text = row.Cells("FullName").Value.ToString()
            txtCourse.Text = row.Cells("Course").Value.ToString()
            nudSemester.Value = Convert.ToInt32(row.Cells("Semester").Value)
            txtPhone.Text = If(row.Cells("PhoneNumber").Value IsNot Nothing,
                              row.Cells("PhoneNumber").Value.ToString(), "")
            txtEmail.Text = If(row.Cells("Email").Value IsNot Nothing,
                              row.Cells("Email").Value.ToString(), "")
            btnSave.Text = "Update"
            btnDelete.Enabled = True
        End If
    End Sub

    Private Sub btnDelete_Click(sender As Object, e As EventArgs) Handles btnDelete.Click
        If currentStudentID = -1 Then
            MessageBox.Show("Please select a student to delete!", "Information",
                          MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If

        If MessageBox.Show("Are you sure you want to delete this student? This will also delete all their results.",
                          "Confirm Delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.Yes Then
            Try
                Dim query As String = "DELETE FROM Students WHERE StudentID=@StudentID"
                Dim parameters As New Dictionary(Of String, Object)
                parameters.Add("StudentID", currentStudentID)
                dbHelper.ExecuteNonQuery(query, parameters)
                MessageBox.Show("Student deleted successfully!", "Success",
                              MessageBoxButtons.OK, MessageBoxIcon.Information)
                LoadStudents()
                ClearFields()
            Catch ex As Exception
                MessageBox.Show("Error deleting student: " & ex.Message, "Error",
                              MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub btnClear_Click(sender As Object, e As EventArgs) Handles btnClear.Click
        ClearFields()
    End Sub
End Class