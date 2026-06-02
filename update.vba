Private Sub updateRowbtn_Released()

    On Error GoTo ErrHandler

    Dim conn As ADODB.Connection
    Dim student As TagGroup
    Dim sql As String

    Set student = Application.CreateTagGroup(Me.AreaName)

    student.Add "student\name"
    student.Add "student\sub1mark"
    student.Add "student\sub2mark"
    student.Add "student\sub3mark"
    student.Add "student\sub4mark"
    student.Add "student\sub5mark"

    Set conn = New ADODB.Connection

    conn.Open _
        "Provider=MSOLEDBSQL;" & _
        "Data Source=AAPL-L170\SQLEXPRESS;" & _
        "Initial Catalog=VbaData;" & _
        "User ID=sa;" & _
        "Password=sa;" & _
        "TrustServerCertificate=yes;"

   

    sql = "UPDATE Student SET " & _
          "Sub1Mark = " & student.Item("student\sub1mark").Value & ", " & _
          "Sub2Mark = " & student.Item("student\sub2mark").Value & ", " & _
          "Sub3Mark = " & student.Item("student\sub3mark").Value & ", " & _
          "Sub4Mark = " & student.Item("student\sub4mark").Value & ", " & _
          "Sub5Mark = " & student.Item("student\sub5mark").Value & _
          " WHERE Name = '" & student.Item("student\name").Value & "'"

    conn.Execute sql

    MsgBox "Student updated successfully"

    conn.Close

    Exit Sub

ErrHandler:

    MsgBox "Update failed : " & Err.Description

End Sub
