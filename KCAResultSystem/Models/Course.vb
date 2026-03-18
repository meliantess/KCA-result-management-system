Public Class Course
    Public Property CourseID As Integer
    Public Property CourseCode As String
    Public Property CourseName As String
    Public Property CreditHours As Integer

    Public Overrides Function ToString() As String
        Return CourseCode & " - " & CourseName
    End Function
End Class
