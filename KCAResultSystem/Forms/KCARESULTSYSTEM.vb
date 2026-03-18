Public Class ResultEntryForm
    Private dbHelper As New DatabaseHelper()
    
    Private Sub ResultEntryForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        LoadStudents()
        LoadCourses()
        LoadMonths()
        LoadAllResults()
        
        AddHandler nudCAT1.ValueChanged, AddressOf CalculateTotal
        AddHandler nudCAT2.ValueChanged, AddressOf CalculateTotal
        AddHandler nudExam.ValueChanged, AddressOf CalculateTotal
    End Sub
    
    Private Sub LoadStudents()
        Dim query As String = "SELECT StudentID, RegistrationNumber + ' - ' + FullName AS DisplayName FROM Students ORDER BY RegistrationNumber"
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        
        cboStudents.DataSource = dataTable
        cboStudents.DisplayMember = "DisplayName"
        cboStudents.ValueMember = "StudentID"
        cboStudents.SelectedIndex = -1
    End Sub
    
    Private Sub LoadCourses()
        Dim query As String = "SELECT CourseID, CourseCode + ' - ' + CourseName AS DisplayName FROM Courses ORDER BY CourseCode"
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        
        cboCourses.DataSource = dataTable
        cboCourses.DisplayMember = "DisplayName"
        cboCourses.ValueMember = "CourseID"
        cboCourses.SelectedIndex = -1
    End Sub
    
    Private Sub LoadMonths()
        Dim months() As String = {"January", "February", "March", "April", "May", "June", 
                                  "July", "August", "September", "October", "November", "December"}
        cboMonth.Items.AddRange(months)
        cboMonth.SelectedIndex = DateTime.Now.Month - 1
    End Sub
    
    Private Sub CalculateTotal()
        If nudCAT1.Value > 0 Or nudCAT2.Value > 0 Or nudExam.Value > 0 Then
            Dim cat1 As Decimal = nudCAT1.Value
            Dim cat2 As Decimal = nudCAT2.Value
            Dim exam As Decimal = nudExam.Value
            
            ' Calculate weighted total (15% CAT1, 15% CAT2, 70% Exam)
            Dim total As Decimal = (cat1 * 0.15) + (cat2 * 0.15) + (exam * 0.7)
            txtTotal.Text = total.ToString("F2")
            
            ' Calculate grade
            txtGrade.Text = CalculateGrade(total)
        Else
            txtTotal.Text = ""
            txtGrade.Text = ""
        End If
    End Sub
    
    Private Function CalculateGrade(total As Decimal) As String
        Select Case total
            Case >= 70 : Return "A"
            Case >= 60 : Return "B"
            Case >= 50 : Return "C"
            Case >= 40 : Return "D"
            Case >= 0 : Return "F"
            Case Else : Return ""
        End Select
    End Function
    
    Private Sub LoadAllResults()
        Dim query As String = "SELECT r.ResultID, s.RegistrationNumber, s.FullName, " &
                              "c.CourseCode, c.CourseName, r.Semester, " &
                              "r.CAT1, r.CAT2, r.MainExam, r.Total, r.Grade, " &
                              "r.ExamMonth + ' ' + CAST(r.ExamYear AS VARCHAR) AS ExamPeriod " &
                              "FROM Results r " &
                              "INNER JOIN Students s ON r.StudentID = s.StudentID " &
                              "INNER JOIN Courses c ON r.CourseID = c.CourseID " &
                              "ORDER BY r.ExamYear DESC, r.ExamMonth, s.RegistrationNumber"
        
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        dgvResults.DataSource = dataTable
        
        If dgvResults.Columns.Count > 0 Then
            With dgvResults
                .Columns("ResultID").Visible = False
                .Columns("RegistrationNumber").HeaderText = "Reg No."
                .Columns("FullName").HeaderText = "Student Name"
                .Columns("CourseCode").HeaderText = "Code"
                .Columns("CourseName").HeaderText = "Course"
                .Columns("Semester").HeaderText = "Sem"
                .Columns("CAT1").HeaderText = "CAT1"
                .Columns("CAT2").HeaderText = "CAT2"
                .Columns("MainExam").HeaderText = "Exam"
                .Columns("Total").HeaderText = "Total"
                .Columns("Grade").HeaderText = "Grade"
                .Columns("ExamPeriod").HeaderText = "Exam Period"
                .AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill
            End With
        End If
    End Sub
    
    Private Sub btnLoad_Click(sender As Object, e As EventArgs) Handles btnLoad.Click
        If cboStudents.SelectedValue Is Nothing Or cboCourses.SelectedValue Is Nothing Then
            MessageBox.Show("Please select both student and course!", "Information", 
                          MessageBoxButtons.OK, MessageBoxIcon.Information)
            Return
        End If
        
        Dim query As String = "SELECT CAT1, CAT2, MainExam FROM Results " &
                              "WHERE StudentID = @StudentID AND CourseID = @CourseID " &
                              "AND Semester = @Semester AND ExamYear = @Year AND ExamMonth = @Month"
        
        Dim parameters As New Dictionary(Of String, Object)
        parameters.Add("StudentID", Convert.ToInt32(cboStudents.SelectedValue))
        parameters.Add("CourseID", Convert.ToInt32(cboCourses.SelectedValue))
        parameters.Add("Semester", nudSemester.Value)
        parameters.Add("Year", nudYear.Value)
        parameters.Add("Month", cboMonth.Text)
        
        Dim dataTable As DataTable = dbHelper.ExecuteQuery(query)
        
        If dataTable.Rows.Count > 0 Then
            nudCAT1.Value = Convert.ToDecimal(dataTable.Rows(0)("CAT1"))
            nudCAT2.Value = Convert.ToDecimal(dataTable.Rows(0)("CAT2"))
            nudExam.Value = Convert.ToDecimal(dataTable.Rows(0)("MainExam"))
            MessageBox.Show("Existing results loaded!", "Success", 
                          MessageBoxButtons.OK, MessageBoxIcon.Information)
        Else
            MessageBox.Show("No existing results found for this selection!", "Information", 
                          MessageBoxButtons.OK, MessageBoxIcon.Information)
        End If
    End Sub
    
    Private Sub btnSave_Click(sender As Object, e As EventArgs) Handles btnSave.Click
        ' Validate selections
        If cboStudents.SelectedValue Is Nothing Then
            MessageBox.Show("Please select a student!", "Validation Error", 
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        
        If cboCourses.SelectedValue Is Nothing Then
            MessageBox.Show("Please select a course!", "Validation Error", 
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        
        If nudCAT1.Value = 0 And nudCAT2.Value = 0 And nudExam.Value = 0 Then
            MessageBox.Show("Please enter at least one mark!", "Validation Error", 
                          MessageBoxButtons.OK, MessageBoxIcon.Warning)
            Return
        End If
        
        Try
            Dim total As Decimal = Convert.ToDecimal(txtTotal.Text)
            Dim grade As String = txtGrade.Text
            
            Dim query As String = "IF EXISTS (SELECT 1 FROM Results WHERE StudentID = @StudentID " &
                                  "AND CourseID = @CourseID AND Semester = @Semester " &
                                  "AND ExamYear = @Year AND ExamMonth = @Month) " &
                                  "BEGIN " &
                                  "UPDATE Results SET CAT1 = @CAT1, CAT2 = @CAT2, MainExam = @Exam, " &
                                  "Total = @Total, Grade = @Grade " &
                                  "WHERE StudentID = @Student