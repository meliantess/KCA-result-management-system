Public Class MainForm
    Private Sub MainForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' Test database connection on startup
        Dim dbHelper As New DatabaseHelper()
        If Not dbHelper.TestConnection() Then
            MessageBox.Show("Cannot connect to database. Please check your connection string.",
                          "Database Error", MessageBoxButtons.OK, MessageBoxIcon.Warning)
        End If
    End Sub

    Private Sub StudentManagementToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles StudentManagementToolStripMenuItem.Click
        Dim studentForm As New StudentForm()
        studentForm.MdiParent = Me
        studentForm.Show()
    End Sub

    Private Sub CourseManagementToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles CourseManagementToolStripMenuItem.Click
        Dim courseForm As New CourseForm()
        courseForm.MdiParent = Me
        courseForm.Show()
    End Sub

    Private Sub ResultEntryToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles ResultEntryToolStripMenuItem.Click
        Dim resultForm As New ResultEntryForm()
        resultForm.MdiParent = Me
        resultForm.Show()
    End Sub

    Private Sub GenerateResultSlipToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles GenerateResultSlipToolStripMenuItem.Click
        Dim resultSlipForm As New ResultSlipForm()
        resultSlipForm.MdiParent = Me
        resultSlipForm.Show()
    End Sub

    Private Sub SearchResultsToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles SearchResultsToolStripMenuItem.Click
        Dim searchForm As New SearchResultsForm()
        searchForm.MdiParent = Me
        searchForm.Show()
    End Sub

    Private Sub ExitToolStripMenuItem_Click(sender As Object, e As EventArgs)
        Handles ExitToolStripMenuItem.Click
        Application.Exit()
    End Sub
End Class