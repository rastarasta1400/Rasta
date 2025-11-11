Attribute VB_Name = "modTalfigh_Optimized_Final"
'==============================================================================
' Module: modTalfigh_Optimized_Final
' Purpose: تلفیق هوشمند فایل‌های شعب با قابلیت‌های پیشرفته
' Compatible: Excel 2016+
' Version: 6.0 - Optimized & Enhanced
' Author: Optimized for Maximum Performance & Reliability
'==============================================================================

Option Explicit

'==============================================================================
' Constants - برای مدیریت بهتر و جلوگیری از خطا
'==============================================================================
Private Const MODULE_TITLE As String = "واحد بودجه ی اداره کل استان خوزستان"
Private Const SUCCESS_MSG As String = "همکار محترم" & vbCrLf & "عملیات تلفیق فایل های شعب با موفقیت به پایان رسید"
Private Const ERROR_MSG As String = "خطا در اجرای عملیات تلفیق"
Private Const SETTINGS_SHEET_FA As String = "تنظيمات"
Private Const SETTINGS_SHEET_EN As String = "Settings"
Private Const INFO_SHEET_FA As String = "اطلاعات"
Private Const INFO_SHEET_EN As String = "info"
Private Const DEFAULT_START_ROW As Long = 3
Private Const SETTINGS_START_ROW As Long = 7
Private Const MIN_CHECK_ROWS As Long = 10
Private Const ZERO_THRESHOLD As Double = 0.0000000001

'==============================================================================
' Type Definitions - برای سازماندهی بهتر داده‌ها
'==============================================================================
Private Type SheetSettings
    SheetName As String
    SheetKey As String
    TextColumns As Long
    StartRow As Long
    IsAppendMode As Boolean
    IsFullMode As Boolean
    IncludeColumns As Variant
End Type

Private Type ProcessingStats
    TotalBranches As Long
    ProcessedBranches As Long
    TotalSheets As Long
    ProcessedSheets As Long
    TotalRows As Long
    ErrorCount As Long
    StartTime As Double
End Type

'==============================================================================
' Module-level Variables
'==============================================================================
Private m_Stats As ProcessingStats
Private m_FSO As Object
Private m_ProgressForm As Object ' برای نمایش پیشرفت (اختیاری)

'==============================================================================
' Main Entry Point - نقطه ورود اصلی
'==============================================================================
Public Sub TalfighShobehHa_V6_Optimized()
    Dim wbTemplate As Workbook
    Dim mainFolder As String
    Dim templatePath As String
    Dim branchFilePaths As Object
    Dim sumsMap As Object
    Dim appendData As Object
    Dim sheetSettingsDict As Object
    Dim wsSettings As Worksheet
    
    On Error GoTo ErrorHandler
    
    ' Initialize
    InitializeEnvironment
    InitializeStats
    
    ' Get main folder from user
    mainFolder = GetFolderFromUser()
    If Len(mainFolder) = 0 Then GoTo Cleanup
    
    ' Initialize collections
    Set branchFilePaths = CreateDictionary()
    Set sumsMap = CreateDictionary()
    Set appendData = CreateDictionary()
    Set sheetSettingsDict = CreateDictionary()
    
    ' Load settings
    Set wsSettings = GetSettingsWorksheet()
    If wsSettings Is Nothing Then
        MsgBox "برگه تنظیمات یافت نشد!" & vbCrLf & "لطفا برگه 'تنظيمات' یا 'Settings' را ایجاد کنید.", vbCritical, MODULE_TITLE
        GoTo Cleanup
    End If
    
    ' Parse settings
    If Not LoadSheetSettings(wsSettings, sheetSettingsDict) Then
        MsgBox "خطا در خواندن تنظیمات!", vbCritical, MODULE_TITLE
        GoTo Cleanup
    End If
    
    ' Find branch files
    If Not FindBranchFiles(mainFolder, branchFilePaths) Then
        MsgBox "هیچ فایل شعبه‌ای یافت نشد!" & vbCrLf & "لطفا ساختار پوشه‌ها را بررسی کنید.", vbExclamation, MODULE_TITLE
        GoTo Cleanup
    End If
    
    m_Stats.TotalBranches = branchFilePaths.Count
    
    ' Process all branch files
    ProcessAllBranches branchFilePaths, sheetSettingsDict, sumsMap, appendData
    
    ' Find and open template
    templatePath = FindTemplateFile(mainFolder)
    If Len(templatePath) = 0 Then
        MsgBox "فایل قالب (talfigh) یافت نشد!", vbCritical, MODULE_TITLE
        GoTo Cleanup
    End If
    
    Set wbTemplate = OpenWorkbookSafe(templatePath, False)
    If wbTemplate Is Nothing Then
        MsgBox "خطا در باز کردن فایل قالب!", vbCritical, MODULE_TITLE
        GoTo Cleanup
    End If
    
    ' Apply results to template
    ApplyResultsToTemplate wbTemplate, sheetSettingsDict, sumsMap, appendData
    
    ' Save output file
    Dim outputPath As String
    outputPath = BuildOutputPath(mainFolder, templatePath)
    If SaveWorkbookAsXls(wbTemplate, outputPath) Then
        wbTemplate.Close SaveChanges:=False
        ShowSuccessDialog m_Stats
    Else
        MsgBox "خطا در ذخیره فایل خروجی!", vbCritical, MODULE_TITLE
    End If
    
Cleanup:
    CleanupEnvironment
    Exit Sub
    
ErrorHandler:
    m_Stats.ErrorCount = m_Stats.ErrorCount + 1
    MsgBox "خطای غیرمنتظره:" & vbCrLf & Err.Description & vbCrLf & "شماره خطا: " & Err.Number, _
           vbCritical, MODULE_TITLE
    Resume Cleanup
End Sub

'==============================================================================
' Environment Management - مدیریت محیط اکسل
'==============================================================================
Private Sub InitializeEnvironment()
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Cursor = xlWait
    Set m_FSO = CreateObject("Scripting.FileSystemObject")
End Sub

Private Sub CleanupEnvironment()
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.Cursor = xlDefault
    Set m_FSO = Nothing
End Sub

Private Sub InitializeStats()
    With m_Stats
        .TotalBranches = 0
        .ProcessedBranches = 0
        .TotalSheets = 0
        .ProcessedSheets = 0
        .TotalRows = 0
        .ErrorCount = 0
        .StartTime = Timer
    End With
End Sub

'==============================================================================
' User Interface Functions - توابع رابط کاربری
'==============================================================================
Private Function GetFolderFromUser() As String
    Dim shell As Object
    Dim folder As Object
    
    On Error Resume Next
    Set shell = CreateObject("Shell.Application")
    Set folder = shell.BrowseForFolder(0, _
        "لطفا پوشه اصلی پروژه را انتخاب کنید" & vbCrLf & _
        "(حاوی فایل talfigh و پوشه‌های شعب)", 0, 0)
    
    If Not folder Is Nothing Then
        GetFolderFromUser = folder.Self.Path
    Else
        GetFolderFromUser = ""
    End If
    On Error GoTo 0
End Function

Private Sub ShowSuccessDialog(stats As ProcessingStats)
    Dim msg As String
    Dim elapsed As Double
    
    elapsed = Timer - stats.StartTime
    
    msg = SUCCESS_MSG & vbCrLf & vbCrLf & _
          "آمار عملیات:" & vbCrLf & _
          "تعداد شعب پردازش شده: " & stats.ProcessedBranches & " از " & stats.TotalBranches & vbCrLf & _
          "تعداد برگه‌های پردازش شده: " & stats.ProcessedSheets & vbCrLf & _
          "تعداد ردیف‌های پردازش شده: " & stats.TotalRows & vbCrLf & _
          "زمان اجرا: " & Format(elapsed, "0.00") & " ثانیه"
    
    If stats.ErrorCount > 0 Then
        msg = msg & vbCrLf & "تعداد خطاها: " & stats.ErrorCount
    End If
    
    MsgBox msg, vbInformation + vbOKOnly, MODULE_TITLE
End Sub

'==============================================================================
' Settings Management - مدیریت تنظیمات
'==============================================================================
Private Function GetSettingsWorksheet() As Worksheet
    Dim ws As Worksheet
    
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET_FA)
    If ws Is Nothing Then Set ws = ThisWorkbook.Worksheets(SETTINGS_SHEET_EN)
    On Error GoTo 0
    
    Set GetSettingsWorksheet = ws
End Function

Private Function LoadSheetSettings(wsSettings As Worksheet, ByRef settingsDict As Object) As Boolean
    Dim i As Long
    Dim lastRow As Long
    Dim settings As SheetSettings
    Dim sheetNameRaw As Variant
    
    On Error GoTo ErrorHandler
    
    lastRow = GetLastUsedRow(wsSettings)
    If lastRow < SETTINGS_START_ROW Then
        LoadSheetSettings = False
        Exit Function
    End If
    
    For i = SETTINGS_START_ROW To lastRow
        sheetNameRaw = wsSettings.Cells(i, 1).Value
        If Len(Trim$(CStr(sheetNameRaw))) = 0 Then Exit For
        
        ' Initialize settings structure
        With settings
            .SheetName = Trim$(CStr(sheetNameRaw))
            .SheetKey = NormalizeText(.SheetName)
            .TextColumns = ParseLongValue(wsSettings.Cells(i, 2).Value, -1)
            .StartRow = ParseLongValue(wsSettings.Cells(i, 7).Value, DEFAULT_START_ROW)
            .IsAppendMode = ParseAppendMode(wsSettings.Cells(i, 5).Value)
            .IsFullMode = ParseFullMode(wsSettings.Cells(i, 4).Value)
            .IncludeColumns = ParseColumnList(wsSettings.Cells(i, 3).Value)
        End With
        
        ' Store in dictionary
        settingsDict(settings.SheetKey) = settings
    Next i
    
    LoadSheetSettings = (settingsDict.Count > 0)
    Exit Function
    
ErrorHandler:
    LoadSheetSettings = False
End Function

Private Function ParseAppendMode(ByVal value As Variant) As Boolean
    Dim txt As String
    txt = LCase$(Trim$(CStr(value)))
    ParseAppendMode = (InStr(txt, "append") > 0 Or InStr(txt, "full") > 0 Or _
                       txt = "جمع کامل" Or txt = "تجميع کامل")
End Function

Private Function ParseFullMode(ByVal value As Variant) As Boolean
    Dim txt As String
    txt = LCase$(Trim$(CStr(value)))
    ParseFullMode = (txt = "yes" Or txt = "y" Or txt = "1" Or txt = "بله")
End Function

Private Function ParseLongValue(ByVal value As Variant, ByVal defaultValue As Long) As Long
    If IsNumeric(value) Then
        ParseLongValue = CLng(value)
    Else
        ParseLongValue = defaultValue
    End If
End Function

'==============================================================================
' File Discovery - کشف فایل‌ها
'==============================================================================
Private Function FindBranchFiles(ByVal mainFolder As String, ByRef branchFiles As Object) As Boolean
    Dim folderObj As Object
    Dim subFolder As Object
    Dim fil As Object
    Dim fileName As String
    Dim branchCode As String
    
    On Error Resume Next
    
    If Not m_FSO.FolderExists(mainFolder) Then
        FindBranchFiles = False
        Exit Function
    End If
    
    Set folderObj = m_FSO.GetFolder(mainFolder)
    
    For Each subFolder In folderObj.SubFolders
        branchCode = subFolder.Name
        
        ' Check if folder name is numeric (branch code)
        If IsNumeric(branchCode) Then
            For Each fil In subFolder.Files
                fileName = fil.Name
                
                ' Look for files containing "shob"
                If InStr(1, fileName, "shob", vbTextCompare) > 0 Then
                    If IsExcelFile(fileName) Then
                        branchFiles(branchCode) = fil.Path
                        Exit For
                    End If
                End If
            Next fil
        End If
    Next subFolder
    
    FindBranchFiles = (branchFiles.Count > 0)
    On Error GoTo 0
End Function

Private Function FindTemplateFile(ByVal mainFolder As String) As String
    Dim folderObj As Object
    Dim fil As Object
    
    On Error Resume Next
    
    Set folderObj = m_FSO.GetFolder(mainFolder)
    
    For Each fil In folderObj.Files
        If InStr(1, fil.Name, "talfigh", vbTextCompare) > 0 Then
            If IsExcelFile(fil.Name) Then
                FindTemplateFile = fil.Path
                Exit Function
            End If
        End If
    Next fil
    
    FindTemplateFile = ""
    On Error GoTo 0
End Function

Private Function IsExcelFile(ByVal fileName As String) As Boolean
    Dim ext As String
    ext = LCase$(Right$(fileName, 4))
    IsExcelFile = (ext = ".xls" Or Right$(ext, 4) = "xlsx" Or Right$(ext, 4) = "xlsm")
End Function

'==============================================================================
' Branch Processing - پردازش شعب
'==============================================================================
Private Sub ProcessAllBranches(ByRef branchFiles As Object, _
                               ByRef settingsDict As Object, _
                               ByRef sumsMap As Object, _
                               ByRef appendData As Object)
    Dim branchKey As Variant
    Dim wbBranch As Workbook
    Dim filePath As String
    
    For Each branchKey In branchFiles.Keys
        filePath = branchFiles(branchKey)
        
        Set wbBranch = OpenWorkbookSafe(filePath, True)
        If Not wbBranch Is Nothing Then
            ProcessBranchWorkbook wbBranch, CStr(branchKey), settingsDict, sumsMap, appendData
            wbBranch.Close SaveChanges:=False
            Set wbBranch = Nothing
            m_Stats.ProcessedBranches = m_Stats.ProcessedBranches + 1
        End If
        
        DoEvents ' Allow UI updates
    Next branchKey
End Sub

Private Sub ProcessBranchWorkbook(ByRef wb As Workbook, _
                                  ByVal branchCode As String, _
                                  ByRef settingsDict As Object, _
                                  ByRef sumsMap As Object, _
                                  ByRef appendData As Object)
    Dim ws As Worksheet
    Dim sheetKey As String
    Dim settings As SheetSettings
    
    For Each ws In wb.Worksheets
        If ws.Visible = xlSheetVisible Then
            sheetKey = NormalizeText(ws.Name)
            
            ' Skip info sheets
            If IsInfoSheet(sheetKey) Then GoTo NextSheet
            
            ' Check if sheet is in settings
            If settingsDict.Exists(sheetKey) Then
                settings = settingsDict(sheetKey)
                
                If settings.IsAppendMode Then
                    ProcessSheetAppendMode ws, branchCode, settings, appendData
                Else
                    ProcessSheetSumMode ws, branchCode, settings, sumsMap
                End If
                
                m_Stats.ProcessedSheets = m_Stats.ProcessedSheets + 1
            End If
        End If
NextSheet:
    Next ws
End Sub

Private Sub ProcessSheetAppendMode(ByRef ws As Worksheet, _
                                   ByVal branchCode As String, _
                                   ByRef settings As SheetSettings, _
                                   ByRef appendData As Object)
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    
    lastRow = GetLastUsedRow(ws)
    lastCol = GetLastUsedCol(ws)
    
    If lastRow < settings.StartRow Or lastCol = 0 Then Exit Sub
    
    For r = settings.StartRow To lastRow
        If Not IsRowEmpty(ws, r, 1, lastCol) Then
            StoreRowForAppend appendData, settings.SheetKey, branchCode, ws, r, lastCol
            m_Stats.TotalRows = m_Stats.TotalRows + 1
        End If
    Next r
End Sub

Private Sub ProcessSheetSumMode(ByRef ws As Worksheet, _
                                ByVal branchCode As String, _
                                ByRef settings As SheetSettings, _
                                ByRef sumsMap As Object)
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim textCols As Long
    Dim cellAddr As String
    Dim cellValue As Variant
    Dim numValue As Double
    
    lastRow = GetLastUsedRow(ws)
    lastCol = GetLastUsedCol(ws)
    
    If lastRow < settings.StartRow Or lastCol = 0 Then Exit Sub
    
    ' Determine text columns
    textCols = settings.TextColumns
    If textCols < 0 Then textCols = DetectTextColumns(ws)
    
    ' Initialize sheet in sumsMap
    If Not sumsMap.Exists(settings.SheetKey) Then
        Set sumsMap(settings.SheetKey) = CreateDictionary()
    End If
    
    ' Process each row
    For r = settings.StartRow To lastRow
        If Not IsRowEmpty(ws, r, 1, lastCol) Then
            For c = 1 To lastCol
                ' Check if column should be summed
                If ShouldSumColumn(c, textCols, settings) Then
                    cellValue = ws.Cells(r, c).Value2
                    
                    ' Only sum numeric, non-date values
                    If IsNumeric(cellValue) And Not IsDateFormatted(ws.Cells(r, c)) Then
                        numValue = CDbl(cellValue)
                        cellAddr = ws.Cells(r, c).Address(False, False)
                        
                        If Not sumsMap(settings.SheetKey).Exists(cellAddr) Then
                            sumsMap(settings.SheetKey)(cellAddr) = 0#
                        End If
                        
                        sumsMap(settings.SheetKey)(cellAddr) = _
                            CDbl(sumsMap(settings.SheetKey)(cellAddr)) + numValue
                    End If
                End If
            Next c
            m_Stats.TotalRows = m_Stats.TotalRows + 1
        End If
    Next r
End Sub

Private Function ShouldSumColumn(ByVal colNum As Long, _
                                 ByVal textCols As Long, _
                                 ByRef settings As SheetSettings) As Boolean
    ' Full mode: sum all columns after text columns
    If settings.IsFullMode And colNum > textCols Then
        ShouldSumColumn = True
        Exit Function
    End If
    
    ' Specific columns mode
    If IsArray(settings.IncludeColumns) Then
        ShouldSumColumn = IsInArray(settings.IncludeColumns, colNum)
    Else
        ShouldSumColumn = False
    End If
End Function

'==============================================================================
' Template Update - به‌روزرسانی قالب
'==============================================================================
Private Sub ApplyResultsToTemplate(ByRef wbTemplate As Workbook, _
                                   ByRef settingsDict As Object, _
                                   ByRef sumsMap As Object, _
                                   ByRef appendData As Object)
    Dim ws As Worksheet
    Dim sheetKey As String
    Dim settings As SheetSettings
    
    For Each ws In wbTemplate.Worksheets
        If ws.Visible = xlSheetVisible Then
            sheetKey = NormalizeText(ws.Name)
            
            If IsInfoSheet(sheetKey) Then GoTo NextSheet
            
            If settingsDict.Exists(sheetKey) Then
                settings = settingsDict(sheetKey)
                
                If settings.IsAppendMode Then
                    ApplyAppendData ws, sheetKey, appendData
                Else
                    ApplySumData ws, sheetKey, sumsMap
                End If
            End If
        End If
NextSheet:
    Next ws
End Sub

Private Sub ApplyAppendData(ByRef ws As Worksheet, _
                            ByVal sheetKey As String, _
                            ByRef appendData As Object)
    Dim insertRow As Long
    Dim allKeys As Variant
    Dim k As Long
    Dim rowData As Object
    Dim maxCol As Long
    Dim c As Long
    Dim cellValue As Variant
    
    If Not appendData.Exists(sheetKey) Then Exit Sub
    
    allKeys = appendData(sheetKey).Keys
    insertRow = GetLastUsedRow(ws) + 1
    
    For k = LBound(allKeys) To UBound(allKeys)
        Set rowData = appendData(sheetKey)(allKeys(k))
        maxCol = rowData("MaxCol")
        
        For c = 1 To maxCol
            If rowData.Exists("C" & c) Then
                cellValue = rowData("C" & c)
                
                If IsEmpty(cellValue) Or Len(Trim$(CStr(cellValue))) = 0 Then
                    ws.Cells(insertRow, c).ClearContents
                ElseIf IsNumeric(cellValue) Then
                    ws.Cells(insertRow, c).NumberFormat = "General"
                    ws.Cells(insertRow, c).Value = CDbl(cellValue)
                Else
                    ws.Cells(insertRow, c).Value = cellValue
                End If
            End If
        Next c
        
        insertRow = insertRow + 1
    Next k
End Sub

Private Sub ApplySumData(ByRef ws As Worksheet, _
                         ByVal sheetKey As String, _
                         ByRef sumsMap As Object)
    Dim addrKey As Variant
    Dim total As Double
    
    If Not sumsMap.Exists(sheetKey) Then Exit Sub
    
    For Each addrKey In sumsMap(sheetKey).Keys
        total = CDbl(sumsMap(sheetKey)(addrKey))
        
        ' Only write non-zero values
        If Abs(total) > ZERO_THRESHOLD Then
            On Error Resume Next
            ws.Range(CStr(addrKey)).NumberFormat = "General"
            ws.Range(CStr(addrKey)).Value = total
            On Error GoTo 0
        End If
    Next addrKey
End Sub

'==============================================================================
' Data Storage - ذخیره‌سازی داده
'==============================================================================
Private Sub StoreRowForAppend(ByRef appendData As Object, _
                              ByVal sheetKey As String, _
                              ByVal branchCode As String, _
                              ByRef ws As Worksheet, _
                              ByVal rowNum As Long, _
                              ByVal lastCol As Long)
    Dim uniqueKey As String
    Dim rowData As Object
    Dim c As Long
    
    uniqueKey = branchCode & "_R" & CStr(rowNum)
    
    If Not appendData.Exists(sheetKey) Then
        Set appendData(sheetKey) = CreateDictionary()
    End If
    
    Set rowData = CreateDictionary()
    rowData("BranchCode") = branchCode
    rowData("OriginalRow") = rowNum
    rowData("MaxCol") = lastCol
    
    For c = 1 To lastCol
        rowData("C" & c) = ws.Cells(rowNum, c).Value2
    Next c
    
    appendData(sheetKey)(uniqueKey) = rowData
End Sub

'==============================================================================
' File Operations - عملیات فایل
'==============================================================================
Private Function OpenWorkbookSafe(ByVal filePath As String, _
                                  ByVal readOnly As Boolean) As Workbook
    Dim wb As Workbook
    
    On Error Resume Next
    Set wb = Workbooks.Open(Filename:=filePath, _
                           ReadOnly:=readOnly, _
                           UpdateLinks:=False, _
                           IgnoreReadOnlyRecommended:=True, _
                           Notify:=False)
    On Error GoTo 0
    
    Set OpenWorkbookSafe = wb
End Function

Private Function SaveWorkbookAsXls(ByRef wb As Workbook, ByVal outputPath As String) As Boolean
    On Error Resume Next
    
    ' Delete existing file if present
    If m_FSO.FileExists(outputPath) Then
        m_FSO.DeleteFile outputPath, True
    End If
    
    wb.SaveAs Filename:=outputPath, _
              FileFormat:=xlExcel8, _
              CreateBackup:=False, _
              ConflictResolution:=xlLocalSessionChanges
    
    SaveWorkbookAsXls = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Function BuildOutputPath(ByVal mainFolder As String, _
                                 ByVal templatePath As String) As String
    Dim baseName As String
    Dim dotPos As Long
    Dim timestamp As String
    
    dotPos = InStrRev(templatePath, ".")
    If dotPos > 0 Then
        baseName = Left$(templatePath, dotPos - 1)
    Else
        baseName = templatePath
    End If
    
    timestamp = Format$(Now, "yyyymmdd_hhnnss")
    BuildOutputPath = baseName & "_UPDATED_" & timestamp & ".xls"
End Function

'==============================================================================
' Worksheet Analysis - تحلیل برگه
'==============================================================================
Private Function DetectTextColumns(ByRef ws As Worksheet) As Long
    Dim lastRow As Long
    Dim lastCol As Long
    Dim r As Long
    Dim c As Long
    Dim textColCount As Long
    Dim minTextCols As Long
    Dim minSet As Boolean
    Dim cellValue As Variant
    Dim checkRows As Long
    
    lastCol = GetLastUsedCol(ws)
    If lastCol <= 0 Then
        DetectTextColumns = 0
        Exit Function
    End If
    
    lastRow = GetLastUsedRow(ws)
    checkRows = MinValue(MIN_CHECK_ROWS, lastRow)
    minSet = False
    
    For r = DEFAULT_START_ROW To checkRows
        textColCount = 0
        
        For c = 1 To lastCol
            cellValue = ws.Cells(r, c).Value2
            
            If Len(Trim$(CStr(cellValue))) > 0 Then
                If Not IsNumeric(cellValue) Then
                    textColCount = textColCount + 1
                Else
                    Exit For ' Stop at first numeric column
                End If
            End If
        Next c
        
        If textColCount > 0 Then
            If Not minSet Then
                minTextCols = textColCount
                minSet = True
            ElseIf textColCount < minTextCols Then
                minTextCols = textColCount
            End If
        End If
    Next r
    
    If minSet Then
        DetectTextColumns = minTextCols
    Else
        DetectTextColumns = 0
    End If
End Function

Private Function GetLastUsedRow(ByRef ws As Worksheet) As Long
    Dim c As Range
    
    On Error Resume Next
    Set c = ws.Cells.Find(What:="*", _
                         LookIn:=xlFormulas, _
                         LookAt:=xlPart, _
                         SearchOrder:=xlByRows, _
                         SearchDirection:=xlPrevious)
    
    If Not c Is Nothing Then
        GetLastUsedRow = c.Row
    Else
        GetLastUsedRow = 0
    End If
    On Error GoTo 0
End Function

Private Function GetLastUsedCol(ByRef ws As Worksheet) As Long
    Dim c As Range
    
    On Error Resume Next
    Set c = ws.Cells.Find(What:="*", _
                         LookIn:=xlFormulas, _
                         LookAt:=xlPart, _
                         SearchOrder:=xlByColumns, _
                         SearchDirection:=xlPrevious)
    
    If Not c Is Nothing Then
        GetLastUsedCol = c.Column
    Else
        GetLastUsedCol = 0
    End If
    On Error GoTo 0
End Function

Private Function IsRowEmpty(ByRef ws As Worksheet, _
                            ByVal rowNum As Long, _
                            ByVal startCol As Long, _
                            ByVal endCol As Long) As Boolean
    If startCol > endCol Then
        IsRowEmpty = True
        Exit Function
    End If
    
    On Error Resume Next
    IsRowEmpty = (Application.WorksheetFunction.CountA( _
        ws.Range(ws.Cells(rowNum, startCol), ws.Cells(rowNum, endCol))) = 0)
    On Error GoTo 0
End Function

Private Function IsDateFormatted(ByRef cell As Range) As Boolean
    Dim fmt As String
    fmt = LCase$(cell.NumberFormat)
    IsDateFormatted = (InStr(fmt, "yy") > 0 Or InStr(fmt, "dd") > 0 Or InStr(fmt, "mm") > 0)
End Function

Private Function IsInfoSheet(ByVal sheetKey As String) As Boolean
    Dim lowerKey As String
    lowerKey = LCase$(sheetKey)
    IsInfoSheet = (lowerKey = LCase$(INFO_SHEET_FA) Or lowerKey = LCase$(INFO_SHEET_EN))
End Function

'==============================================================================
' Text Processing - پردازش متن
'==============================================================================
Private Function NormalizeText(ByVal txt As String) As String
    Dim result As String
    result = Trim$(txt)
    
    ' Normalize Persian/Arabic characters
    result = Replace(result, "ي", "ی")  ' Arabic Yeh to Persian Yeh
    result = Replace(result, "ك", "ک")  ' Arabic Kaf to Persian Kaf
    result = Replace(result, "ى", "ی")  ' Alef Maksura to Persian Yeh
    
    NormalizeText = result
End Function

'==============================================================================
' Column Parsing - تجزیه ستون‌ها
'==============================================================================
Private Function ParseColumnList(ByVal colList As Variant) As Variant
    Dim parts As Variant
    Dim result() As Long
    Dim i As Long
    Dim cnt As Long
    Dim colNum As Long
    Dim part As String
    
    If IsEmpty(colList) Or Len(Trim$(CStr(colList))) = 0 Then
        ParseColumnList = Array()
        Exit Function
    End If
    
    parts = Split(CStr(colList), ",")
    ReDim result(0 To UBound(parts))
    cnt = 0
    
    For i = LBound(parts) To UBound(parts)
        part = Trim$(CStr(parts(i)))
        
        If Len(part) > 0 Then
            If IsNumeric(part) Then
                colNum = CLng(part)
            Else
                colNum = ColumnLetterToNumber(part)
            End If
            
            If colNum > 0 Then
                result(cnt) = colNum
                cnt = cnt + 1
            End If
        End If
    Next i
    
    If cnt = 0 Then
        ParseColumnList = Array()
    Else
        ReDim Preserve result(0 To cnt - 1)
        ParseColumnList = result
    End If
End Function

Private Function ColumnLetterToNumber(ByVal colLetter As String) As Long
    Dim i As Long
    Dim ch As String
    Dim result As Long
    
    colLetter = UCase$(Trim$(colLetter))
    result = 0
    
    For i = 1 To Len(colLetter)
        ch = Mid$(colLetter, i, 1)
        If ch < "A" Or ch > "Z" Then Exit For
        result = result * 26 + (Asc(ch) - 64)
    Next i
    
    ColumnLetterToNumber = result
End Function

'==============================================================================
' Utility Functions - توابع کمکی
'==============================================================================
Private Function CreateDictionary() As Object
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare ' Case-insensitive
    Set CreateDictionary = dict
End Function

Private Function MinValue(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinValue = a Else MinValue = b
End Function

Private Function MaxValue(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxValue = a Else MaxValue = b
End Function

Private Function IsInArray(arr As Variant, value As Long) As Boolean
    Dim element As Variant
    
    On Error GoTo NotFound
    
    If Not IsArray(arr) Then
        IsInArray = False
        Exit Function
    End If
    
    For Each element In arr
        If CLng(element) = value Then
            IsInArray = True
            Exit Function
        End If
    Next element
    
NotFound:
    IsInArray = False
End Function

'==============================================================================
' Debug & Testing Functions - توابع دیباگ و تست
'==============================================================================
#If DEBUG_MODE Then
Private Sub LogMessage(ByVal msg As String)
    Debug.Print Format$(Now, "hh:nn:ss") & " - " & msg
End Sub

Public Sub TestModule()
    ' Test functions here
    MsgBox "Module test completed!", vbInformation, MODULE_TITLE
End Sub
#End If
