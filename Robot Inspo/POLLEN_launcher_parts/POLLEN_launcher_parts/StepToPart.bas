Attribute VB_Name = "StepToPart"
' Opens every STEP file in one folder and saves it beside itself as a SolidWorks part (.SLDPRT).
' In SolidWorks: Tools > Macro > New, save the macro, replace all the text with this, then press F5.
Option Explicit

Sub main()
    Dim swApp As Object, swModel As Object, importData As Object
    Dim folder As String, f As String, names As New Collection, n As Variant
    Dim target As String, errs As Long, done As Long, failed As String

    Set swApp = Application.SldWorks
    folder = InputBox("Folder with the STEP files:", "STEP to SLDPRT")
    If folder = "" Then Exit Sub
    If Right(folder, 1) <> "\" Then folder = folder & "\"

    f = Dir(folder & "*.step")
    Do While f <> ""
        names.Add f
        f = Dir
    Loop
    If names.Count = 0 Then
        MsgBox "No STEP files in " & folder
        Exit Sub
    End If

    For Each n In names
        target = folder & Left(n, InStrRev(n, ".") - 1) & ".SLDPRT"
        If Dir(target) <> "" Then
            failed = failed & vbCrLf & n & " (part already exists, left alone)"
        Else
            Set swModel = Nothing
            Set importData = swApp.GetImportFileData(folder & n)
            Set swModel = swApp.LoadFile4(folder & n, "r", importData, errs)
            If swModel Is Nothing Then
                failed = failed & vbCrLf & n
            ElseIf swModel.GetType <> 1 Then
                failed = failed & vbCrLf & n & " (opened as an assembly)"
                swApp.CloseDoc swModel.GetTitle
            Else
                If swModel.SaveAs3(target, 0, 1) = 0 Then done = done + 1 Else failed = failed & vbCrLf & n
                swApp.CloseDoc swModel.GetTitle
            End If
        End If
    Next n
    MsgBox done & " parts saved." & IIf(failed <> "", vbCrLf & "Not saved:" & failed, "")
End Sub
