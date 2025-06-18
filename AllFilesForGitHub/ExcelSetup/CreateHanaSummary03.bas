Attribute VB_Name = "CreateHanaSummary03"
Sub RunHanaSummaryScriptAndImportTesting03()
    Dim shell As Object
    Dim exePath As String
    Dim outputPath As String
    Dim tempWorkbook As Workbook
    Dim sourceSheet As Worksheet
    Dim destSheet As Worksheet
    Dim mainWorkbook As Workbook
    Dim exeFolder As String
    Dim username As String
    Dim baseName As String
    Dim i As Integer
    Dim newName As String

    ' === Reference original workbook early ===
    Set mainWorkbook = ActiveWorkbook

    ' === Define paths ===
    username = Environ("Username")
    ' pythonScript = "C:\Users\" & username & "\Documents\May19AutomationProject\Post Excel Functionality\Create_HANA_Summary.py"
    exePath = "C:\Users\AlexGillen\OneDrive - Anglepoint\Team - SAP - Documents\6_Tools\ExcelAutomation\Deployment\Executables\CreateHanaSummary\CreateHanaSummaryV2.exe"
    exeFolder = Left(exePath, InStrRev(exePath, "\") - 1)
    outputPath = exeFolder & "\vba_output\HANA Summary.xlsx"

    ' === Run Python script ===
    ' Show loading form
    HanaLoading.Show vbModeless
    DoEvents
    
    Set shell = CreateObject("WScript.Shell")
    shell.Run "cmd.exe /c """ & exePath & """", 0, True
    
    ' Close the form after EXE completes
    Unload HanaLoading

    ' === Exit if file not created ===
    If Dir(outputPath) = "" Then Exit Sub

    ' === Open output Excel file ===
    Application.EnableEvents = False
    Set tempWorkbook = Workbooks.Open(outputPath)
    Application.EnableEvents = True
    Set sourceSheet = tempWorkbook.Sheets(1)

    ' === Delete existing sheet in original workbook if it exists ===
    On Error Resume Next
    Application.DisplayAlerts = False
    mainWorkbook.Sheets("HANA Summary - Macro").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0

    ' === Create and name new sheet in original workbook ===
    baseName = "HANA Summary-DELETE LATER"
    i = 1

    Do
        newName = baseName & " " & Format(i, "00")
        On Error Resume Next
        Set destSheet = mainWorkbook.Sheets(newName)
        On Error GoTo 0
        If destSheet Is Nothing Then Exit Do
        Set destSheet = Nothing
        i = i + 1
    Loop

    Set destSheet = mainWorkbook.Sheets.Add(After:=mainWorkbook.Sheets(mainWorkbook.Sheets.Count))
    destSheet.Name = newName


    ' === Copy full data to new sheet ===
    sourceSheet.UsedRange.Copy
    destSheet.Range("A1").PasteSpecial Paste:=xlPasteValues
    destSheet.Range("A1").PasteSpecial Paste:=xlPasteFormats
    Application.CutCopyMode = False

    ' === Close and delete temp file ===
    tempWorkbook.Close False
    On Error Resume Next
    Kill outputPath
    On Error GoTo 0
End Sub

