Public Class Student
    Public Property StudentID As Integer
    Public Property RegistrationNumber As String
    Public Property FullName As String
    Public Property Course As String
    Public Property Semester As Integer
    Public Property PhoneNumber As String
    Public Property Email As String

    Public Overrides Function ToString() As String
        Return RegistrationNumber & " - " & FullName
    End Function
End Class