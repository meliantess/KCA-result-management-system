Public Class Result
    Public Property ResultID As Integer
    Public Property StudentID As Integer
    Public Property CourseID As Integer
    Public Property Semester As Integer
    Public Property CAT1 As Decimal
    Public Property CAT2 As Decimal
    Public Property MainExam As Decimal
    Public Property Total As Decimal
    Public Property Grade As String
    Public Property ExamYear As Integer
    Public Property ExamMonth As String

    ' Calculated properties
    Public ReadOnly Property ExamPeriod As String
        Get
            Return ExamMonth & " " & ExamYear.ToString()
        End Get
    End Property
End Class