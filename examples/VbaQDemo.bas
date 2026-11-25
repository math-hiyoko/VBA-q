Attribute VB_Name = "VbaQDemo"
Option Explicit

Public Sub VbaQSmokeTest()
    Dim qClient As Object
    Dim result As Variant
    Dim message As String

    On Error GoTo Fail

    Set qClient = CreateObject("VbaQ.Connection")
    qClient.Open "127.0.0.1", 5001

    result = qClient.Execute("2+40")
    MsgBox "q result: " & CStr(result), vbInformation, "VbaQ"

CleanUp:
    On Error Resume Next
    If Not qClient Is Nothing Then qClient.Close
    Set qClient = Nothing
    On Error GoTo 0
    Exit Sub

Fail:
    message = "VbaQ error " & CStr(Err.Number) & ": " & Err.Description
    MsgBox message, vbCritical, "VbaQ"
    Resume CleanUp
End Sub

Public Sub VbaQFunctionWithArguments()
    Dim qClient As Object
    Dim result As Variant

    On Error GoTo Fail

    Set qClient = CreateObject("VbaQ.Connection")
    qClient.Open "127.0.0.1", 5001

    result = qClient.Execute2("{[x;y] x+y}", 20, 22)
    Debug.Print result

CleanUp:
    On Error Resume Next
    If Not qClient Is Nothing Then qClient.Close
    Set qClient = Nothing
    On Error GoTo 0
    Exit Sub

Fail:
    MsgBox "VbaQ error " & CStr(Err.Number) & ": " & Err.Description, _
        vbCritical, "VbaQ"
    Resume CleanUp
End Sub

Public Sub VbaQTableToActiveSheet()
    Dim qClient As Object
    Dim result As Variant
    Dim rowCount As Long
    Dim columnCount As Long

    On Error GoTo Fail

    Set qClient = CreateObject("VbaQ.Connection")
    qClient.Open "127.0.0.1", 5001

    result = qClient.Execute("select from trade")
    rowCount = UBound(result, 1) - LBound(result, 1) + 1
    columnCount = UBound(result, 2) - LBound(result, 2) + 1
    ActiveSheet.Range("A1").Resize(rowCount, columnCount).Value = result

CleanUp:
    On Error Resume Next
    If Not qClient Is Nothing Then qClient.Close
    Set qClient = Nothing
    On Error GoTo 0
    Exit Sub

Fail:
    MsgBox "VbaQ error " & CStr(Err.Number) & ": " & Err.Description, _
        vbCritical, "VbaQ"
    Resume CleanUp
End Sub
