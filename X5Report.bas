Attribute VB_Name = "X5Report"
'==============================================================================
'  X5 Dialog: сборщик отчёта на модели куба
'  Версия 0.2, месячный куб. Листы: Master (оглавление), 001 (обзор категорий),
'  002 (резюме), «Глоссарий» и «Проверка».
'
'  Как запустить
'    1. Откройте файл куба (X5_Cube_monthly.xlsx) и книгу со сборщиком.
'    2. Перейдите в файл куба и запустите макрос СобратьОтчёт (Вид > Макросы).
'
'  Что делает сборщик
'    - Добавляет в модель таблицы выбора «Окно», «Сравнение», «Единица» и таблицу
'      «Отчёт», к которой привязаны меры отчёта.
'    - Строит листы: срезы, плитки, графики, таблицу категорий, глоссарий и проверку.
'    - Ваши листы и меры не трогает. Повторный запуск пересобирает только своё.
'==============================================================================
Option Explicit

' ---- Настройки ---------------------------------------------------------------
Private Const CN As String = "ThisWorkbookDataModel"
Private Const OWN As String = "Маревен Фуд Сэнтрал"             ' свой производитель
Private Const COL_PROD As String = "Производитель (корректный)"  ' столбец производителя в «Продукты»
Private Const AUTHOR As String = "Баталов Р."                    ' строка «ИСПОЛНИЛ» на листе Master
Private Const T_REPORT As String = "Отчёт"                       ' таблица модели для мер отчёта
Private Const SH_SET As String = "Настройки отчёта"
Private Const SH_LOG As String = "Журнал сборки"
Private Const SH_MASTER As String = "Master"
Private Const SH_CAT As String = "001"
Private Const SH_SUM As String = "002"
Private Const SH_GLOS As String = "Глоссарий"
Private Const SH_CHK As String = "Проверка"
Private Const MARK As String = "x5report"                        ' метка листов сборщика
Private Const CACHES As String = "srPeriod srWindow srCompare srUnit srNet srFO srRegion srCat"
Private Const NAME_PFX As String = "отч_"                         ' имена служебных ячеек отчёта
Private Const N_CHECKS As Long = 7
Private Const N_CAT_ROWS As Long = 20                            ' строк категорий в таблице листа 001

' ---- Константы Excel: свои, чтобы не зависеть от библиотеки типов ------------
Private Const XL_EXTERNAL As Long = 2          ' xlExternal
Private Const XL_PT_V15 As Long = 5            ' xlPivotTableVersion15
Private Const XL_ROW_FIELD As Long = 1         ' xlRowField
Private Const XL_TABULAR As Long = 1           ' xlTabularRow
Private Const XL_SORT_SOURCE As Long = 1       ' xlSlicerSortDataSourceOrder
Private Const XL_SORT_DESC As Long = 3         ' xlSlicerSortDescending
Private Const XL_SRC_RANGE As Long = 1         ' xlSrcRange
Private Const XL_YES As Long = 1               ' xlYes
Private Const XL_CMD_EXCEL As Long = 7         ' xlCmdExcel
Private Const XL_LINE As Long = 4              ' xlLine
Private Const XL_LINE_MARKERS As Long = 65     ' xlLineMarkers
Private Const XL_BAR As Long = 57              ' xlBarClustered
Private Const XL_COL_STACKED As Long = 52      ' xlColumnStacked
Private Const XL_CATEGORY As Long = 1          ' xlCategory
Private Const XL_VALUE As Long = 2             ' xlValue
Private Const XL_LEFT As Long = -4131          ' xlLeft
Private Const XL_CENTER As Long = -4108        ' xlCenter
Private Const XL_TOP As Long = -4160           ' xlTop и xlLegendPositionTop
Private Const XL_BOTTOM As Long = -4107        ' xlBottom и xlLegendPositionBottom
Private Const XL_TICK_LOW As Long = -4134      ' xlTickLabelPositionLow
Private Const XL_LABEL_OUT As Long = 2         ' xlLabelPositionOutsideEnd
Private Const XL_LABEL_ABOVE As Long = 0       ' xlLabelPositionAbove
Private Const XL_MARKER_CIRCLE As Long = 8     ' xlMarkerStyleCircle
Private Const XL_SHEET_HIDDEN As Long = 0      ' xlSheetHidden
Private Const XL_SHEET_VISIBLE As Long = -1    ' xlSheetVisible
Private Const XL_EDGE_LEFT As Long = 7         ' xlEdgeLeft
Private Const XL_EDGE_TOP As Long = 8          ' xlEdgeTop
Private Const XL_EDGE_BOTTOM As Long = 9       ' xlEdgeBottom
Private Const XL_EDGE_RIGHT As Long = 10       ' xlEdgeRight
Private Const XL_CONTINUOUS As Long = 1        ' xlContinuous
Private Const XL_THIN As Long = 2              ' xlThin
Private Const XL_THICK As Long = 4             ' xlThick
Private Const XL_CELL_VALUE As Long = 1        ' xlCellValue
Private Const XL_EXPRESSION As Long = 2        ' xlExpression
Private Const XL_EQUAL As Long = 3             ' xlEqual
Private Const XL_NOT_EQUAL As Long = 4         ' xlNotEqual
Private Const XL_CALC_MANUAL As Long = -4135   ' xlCalculationManual
Private Const MSO_FALSE As Long = 0            ' msoFalse
Private Const MSO_DASH As Long = 4             ' msoLineDash

' ---- Состояние сборки ----------------------------------------------------------
Private wb As Object                ' книга куба, в которой строится отчёт
Private wsLog As Object
Private logRow As Long
Private warnCount As Long           ' замечания сборки (журнал остаётся на виду)
Private known As Object             ' имена мер, которые уже есть в модели
Private mName As Object             ' мера отчёта -> её имя в модели (если имя занято, добавляется « (отчёт)»)
Private gloss As Collection         ' строки глоссария: мера, что показывает, как считается, служебная
Private srOk As Object              ' срезы, которые удалось создать (имя кэша -> True)
Private scWay As Long               ' способ создания среза, который сработал
Private fDec0 As Object, fDec1 As Object, fDec2 As Object, fPct1 As Object, fInt As Object, fCode As Object, fGen As Object
Private Q As String
Private ALL_SR As String, TAB_SR As String, MKT_SR As String, TREND_SR As String, DEC_SR As String
Private F_SALES As String, F_TSALES As String, F_GROWTH As String, F_CHG As String, F_PCT As String
Private F_PP_GOOD As String, F_PP As String, F_T_PP_GOOD As String, F_PRICE As String, F_INT As String
Private F_DINT As String, F_IDX As String, F_DIDX As String, F_TDP As String, F_DTDP As String
Private F_CH_NUM As String, F_CH_DELTA As String, F_CH_PP As String
Private C_ACCENT As Long, C_OTHER As Long, C_WASH As Long, C_GOOD As Long, C_BAD As Long
Private C_INK As Long, C_INK2 As Long, C_MUTED As Long, C_GRID As Long, C_TILE As Long
Private C_S2 As Long, C_S3 As Long, C_S4 As Long, C_RED As Long

'==============================================================================
'  Макросы для запуска
'==============================================================================

' Собирает (или пересобирает) отчёт в активной книге куба
Public Sub СобратьОтчёт()
    Dim stepName As String, failMsg As String, ok As Boolean, msg As String, miss As String
    Dim n As Long, calcMode As Long
    If Not PickWorkbook() Then Exit Sub
    InitConsts
    calcMode = Application.Calculation
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.Calculation = XL_CALC_MANUAL
    stepName = "журнал": StartLog
    stepName = "проверка модели": CheckModel
    stepName = "удаление прошлой сборки": RemoveOldBuild
    stepName = "таблицы выбора": BuildSettings
    stepName = "меры": BuildMeasures
    stepName = "срезы": BuildSlicers
    stepName = "служебные ячейки": BuildControls
    stepName = "лист «" & SH_CAT & "»": BuildCategories
    stepName = "лист «" & SH_SUM & "»": BuildSummary
    stepName = "лист «" & SH_GLOS & "»": BuildGlossary
    stepName = "лист «" & SH_CHK & "»": BuildChecks
    stepName = "лист «" & SH_MASTER & "»": BuildMaster
    stepName = "порядок листов": OrderSheets
    stepName = "расчёт формул"
    WriteLog "Считаю формулы отчёта"
    Application.Calculation = calcMode
    Application.Calculate
    Application.CalculateUntilAsyncQueriesDone
    ok = True
Finish:
    On Error Resume Next
    Application.Calculation = calcMode
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If ok Then
        n = CountOk()
        miss = MissingSlicers()
        WriteLog "Готово. Проверки: " & n & " из " & N_CHECKS & " OK. Замечаний: " & warnCount & "."
        msg = "Отчёт собран. Проверки: " & n & " из " & N_CHECKS & " OK (лист «" & SH_CHK & "»)."
        If Len(miss) > 0 Then msg = msg & vbLf & vbLf & "Не создались срезы: " & miss & _
            ". Без них отчёт берёт значения по умолчанию: последний месяц, все месяцы в фильтре к YA, рубли, весь рынок."
        If warnCount > 0 Then
            msg = msg & vbLf & vbLf & "Замечаний при сборке: " & warnCount & ", они на листе «" & SH_LOG & "»."
        Else
            wsLog.Visible = XL_SHEET_HIDDEN
        End If
        wb.Worksheets(SH_MASTER).Activate
        MsgBox msg, IIf(n = N_CHECKS And warnCount = 0 And Len(miss) = 0, vbInformation, vbExclamation), "Сборка отчёта"
    Else
        WriteLog failMsg
        If Not wsLog Is Nothing Then
            wsLog.Visible = XL_SHEET_VISIBLE
            wsLog.Activate
        End If
        MsgBox failMsg & vbLf & vbLf & "Подробности на листе «" & SH_LOG & "».", vbCritical, "Сборка отчёта"
    End If
    Exit Sub
Fail:
    failMsg = "Сборка остановилась на шаге «" & stepName & "»: " & Err.Description
    Resume Finish
End Sub

' Обновляет модель и формулы отчёта, показывает итог проверки
Public Sub ОбновитьОтчёт()
    Dim n As Long
    If Not PickWorkbook() Then Exit Sub
    InitConsts
    Application.StatusBar = "Обновляю модель и отчёт..."
    wb.RefreshAll
    Application.Calculate
    Application.CalculateUntilAsyncQueriesDone
    Application.StatusBar = False
    On Error Resume Next
    wb.Worksheets(SH_MASTER).Range("B1").Value = Date
    On Error GoTo 0
    n = CountOk()
    MsgBox "Модель и отчёт обновлены. Проверки: " & n & " из " & N_CHECKS & " OK.", _
           IIf(n = N_CHECKS, vbInformation, vbExclamation), "Отчёт X5"
End Sub

' Убирает из книги всё, что добавил сборщик: листы, срезы, меры, имена и таблицы выбора
Public Sub УдалитьОтчёт()
    Dim nm As Variant, ws As Object
    If Not PickWorkbook() Then Exit Sub
    If MsgBox("Удалить из книги «" & wb.Name & "» листы, срезы, меры и таблицы выбора отчёта?", _
              vbQuestion + vbYesNo, "Отчёт X5") <> vbYes Then Exit Sub
    InitConsts
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    RemoveOldBuild
    On Error Resume Next
    For Each nm In Array("Окно", "Сравнение", "Единица", T_REPORT)
        wb.Connections("WorksheetConnection_" & nm).Delete
    Next
    For Each nm In Array(SH_SET, SH_LOG)
        Set ws = Nothing
        Set ws = wb.Worksheets(CStr(nm))
        If Not ws Is Nothing Then
            ws.Visible = XL_SHEET_VISIBLE
            ws.Delete
        End If
    Next
    On Error GoTo 0
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox "Отчёт удалён из книги.", vbInformation, "Отчёт X5"
End Sub

'==============================================================================
'  Подготовка
'==============================================================================

Private Function PickWorkbook() As Boolean
    Set wb = ActiveWorkbook
    If wb Is Nothing Then Exit Function
    If Not HasModelTable("Факт") Or Not HasModelTable("Календарь") Then
        MsgBox "Сделайте активным файл куба: в книге «" & wb.Name & "» нет модели с таблицами «Факт» и «Календарь».", _
               vbExclamation, "Отчёт X5"
        Exit Function
    End If
    If HasModelColumn("Календарь", "НеделяМетка") Or HasModelColumn("Календарь", "Неделя") Or _
       InStr(1, wb.Name, "weekly", vbTextCompare) > 0 Then
        MsgBox "Это недельный куб. Прототип пока собирается на месячном.", vbInformation, "Отчёт X5"
        Exit Function
    End If
    PickWorkbook = True
End Function

Private Sub InitConsts()
    Q = Chr(34)
    Set srOk = CreateObject("Scripting.Dictionary")
    Set mName = CreateObject("Scripting.Dictionary")
    mName.CompareMode = 1
    Set gloss = New Collection
    scWay = 0
    warnCount = 0
    ' какие срезы действуют на формулы: плитки, таблица категорий (без среза категории), тренд, факторы по месяцам
    ALL_SR = "srPeriod,srWindow,srCompare,srUnit,srNet,srFO,srRegion,srCat"
    TAB_SR = "srPeriod,srWindow,srCompare,srUnit,srNet,srFO,srRegion"
    MKT_SR = "srNet,srFO,srRegion,srCat"
    TREND_SR = "srUnit,srNet,srFO,srRegion,srCat"
    DEC_SR = "srWindow,srCompare,srNet,srFO,srRegion,srCat"
    ' форматы ячеек (английские коды для Range.NumberFormat): знак и цвет вместо стрелок
    F_SALES = "#,##0.0"
    F_TSALES = "[>=100]#,##0;#,##0.0"
    F_GROWTH = "[Color10]+0.0%;[Red]-0.0%;0.0%"
    F_CHG = "+0.0%;-0.0%;0.0%"
    F_PCT = "0.0%"
    F_PP_GOOD = "[Color10]+0.0" & Q & " п.п." & Q & ";[Red]-0.0" & Q & " п.п." & Q & ";0.0" & Q & " п.п." & Q
    F_PP = "+0.0" & Q & " п.п." & Q & ";-0.0" & Q & " п.п." & Q & ";0.0" & Q & " п.п." & Q
    F_T_PP_GOOD = "[Color10]+0.0;[Red]-0.0;0.0"
    F_PRICE = "#,##0.00"
    F_INT = "#,##0"
    F_DINT = "+#,##0;-#,##0;0"
    F_IDX = "0"
    F_DIDX = "+0.0;-0.0;0.0"
    F_TDP = "#,##0"
    F_DTDP = "+#,##0.0;-#,##0.0;0.0"
    ' исходные ячейки графиков: подписи и оси берут формат отсюда (связь с источником)
    F_CH_NUM = "#,##0"
    F_CH_DELTA = "+#,##0;-#,##0;0"
    F_CH_PP = "+0.0;-0.0;0.0"
    ' палитра дашборда
    C_ACCENT = RGB(42, 120, 214): C_OTHER = RGB(196, 194, 188): C_WASH = RGB(232, 241, 251)
    C_GOOD = RGB(0, 99, 0): C_BAD = RGB(208, 59, 59)
    C_INK = RGB(11, 11, 11): C_INK2 = RGB(82, 81, 78): C_MUTED = RGB(137, 135, 129)
    C_GRID = RGB(232, 231, 225): C_TILE = RGB(245, 245, 242)
    C_S2 = RGB(235, 104, 52): C_S3 = RGB(27, 175, 122): C_S4 = RGB(237, 161, 0)
    C_RED = RGB(192, 0, 0)        ' полоса оглавления в формате компании
End Sub

Private Function HasModelTable(ByVal nm As String) As Boolean
    Dim t As Object
    On Error GoTo NoTable
    For Each t In wb.Model.ModelTables
        If t.Name = nm Then HasModelTable = True: Exit Function
    Next
NoTable:
End Function

Private Function HasModelColumn(ByVal tbl As String, ByVal col As String) As Boolean
    Dim t As Object, c As Object
    On Error GoTo NoColumn
    For Each t In wb.Model.ModelTables
        If t.Name = tbl Then
            For Each c In t.ModelTableColumns
                If c.Name = col Then HasModelColumn = True: Exit Function
            Next
        End If
    Next
NoColumn:
End Function

Private Sub CheckModel()
    ' Проверяются только поля, которые нужны срезам и сводным: они должны быть видимыми.
    ' Скрытые столбцы (Факт, итоги категории, НачалоПериода) Excel здесь не показывает, но меры их видят.
    ' Если какого-то из них нет, сборка остановится на создании меры и покажет её формулу.
    Dim need As Variant, parts() As String, missing As String, i As Long
    need = Array("Календарь|Период", "Календарь|МесяцМетка", "Продукты|Категория", "Продукты|" & COL_PROD, _
                 "Регионы|ФО", "Регионы|СубъектРФ", "Сети|Сеть")
    For i = LBound(need) To UBound(need)
        parts = Split(need(i), "|")
        If Not HasModelColumn(parts(0), parts(1)) Then missing = missing & ", " & parts(0) & "[" & parts(1) & "]"
    Next
    If Len(missing) > 0 Then Err.Raise vbObjectError + 600, , "в модели нет видимых столбцов: " & Mid$(missing, 3) & _
        ". Если столбец скрыт в Power Pivot, покажите его: правый клик по столбцу > Показать в клиентских средствах"
    WriteLog "Модель на месте: поля для срезов и сводных найдены"
End Sub

Private Sub StartLog()
    Set wsLog = Nothing
    On Error Resume Next
    Set wsLog = wb.Worksheets(SH_LOG)
    On Error GoTo 0
    If wsLog Is Nothing Then
        Set wsLog = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsLog.Name = SH_LOG
        wsLog.CustomProperties.Add MARK, "log"
    End If
    wsLog.Visible = XL_SHEET_VISIBLE
    wsLog.Cells.Clear
    wsLog.Columns(1).ColumnWidth = 10
    wsLog.Columns(2).ColumnWidth = 150
    wsLog.Range("A1").Value = "Журнал сборки отчёта"
    wsLog.Range("A1").Font.Bold = True
    logRow = 2
    WriteLog "Книга: " & wb.Name
End Sub

Private Sub WriteLog(ByVal text As String)
    If wsLog Is Nothing Then Exit Sub
    logRow = logRow + 1
    wsLog.Cells(logRow, 1).Value = Format(Now, "hh:nn:ss")
    wsLog.Cells(logRow, 2).Value = "'" & text
    On Error Resume Next
    Application.StatusBar = Left$(Replace(Replace(text, vbCr, " "), vbLf, " "), 200)
    On Error GoTo 0
End Sub

' Замечание: сборка идёт дальше, но журнал останется на виду
Private Sub Warn(ByVal text As String)
    warnCount = warnCount + 1
    WriteLog "Замечание: " & text
End Sub

Private Sub Status(ByVal text As String)
    On Error Resume Next
    Application.StatusBar = Left$(text, 200)
    On Error GoTo 0
End Sub

Private Function CountOk() As Long
    On Error Resume Next
    CountOk = Application.WorksheetFunction.CountIf(wb.Worksheets(SH_CHK).Range("E6:E12"), "OK")
End Function

Private Function IsOurSheet(ByVal ws As Object) As Boolean
    Dim i As Long
    For i = 1 To ws.CustomProperties.Count
        If ws.CustomProperties(i).Name = MARK Then IsOurSheet = True: Exit Function
    Next
End Function

' Удаляет срезы, листы, меры и служебные имена прошлой сборки. Лист с таблицами выбора и журнал остаются.
Private Sub RemoveOldBuild()
    Dim i As Long, n As Long, ws As Object, xb As Excel.Workbook
    Set xb = wb
    For i = xb.SlicerCaches.Count To 1 Step -1
        If InStr(" " & CACHES & " ", " " & xb.SlicerCaches(i).Name & " ") > 0 Then xb.SlicerCaches(i).Delete
    Next
    For i = wb.Worksheets.Count To 1 Step -1
        Set ws = wb.Worksheets(i)
        If IsOurSheet(ws) And ws.Name <> SH_SET And ws.Name <> SH_LOG Then ws.Delete
    Next
    Set ws = Nothing
    On Error Resume Next
    Set ws = wb.Worksheets(SH_SET)
    On Error GoTo 0
    If Not ws Is Nothing Then
        ' якорь срезов и служебные ячейки прошлой сборки
        For i = ws.PivotTables.Count To 1 Step -1
            ws.PivotTables(CLng(i)).TableRange2.Clear
        Next
        ws.Range("L1:M40").Clear
    End If
    If HasModelTable(T_REPORT) Then
        For i = wb.Model.ModelMeasures.Count To 1 Step -1
            If wb.Model.ModelMeasures(i).AssociatedTable.Name = T_REPORT Then
                wb.Model.ModelMeasures(i).Delete
                n = n + 1
            End If
        Next
    End If
    For i = xb.Names.Count To 1 Step -1
        If Left$(xb.Names(i).Name, Len(NAME_PFX)) = NAME_PFX Then xb.Names(i).Delete
    Next
    WriteLog "Прошлая сборка убрана, удалено мер: " & n
End Sub

'==============================================================================
'  Таблицы выбора в модели
'==============================================================================

Private Sub BuildSettings()
    Dim ws As Object
    On Error Resume Next
    Set ws = wb.Worksheets(SH_SET)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = SH_SET
        ws.CustomProperties.Add MARK, "settings"
        ws.Range("A1").Value = "Таблицы выбора для срезов отчёта. Не переименовывайте и не удаляйте их: на них ссылаются меры."
    End If
    EnsureList ws, "Окно", "A3", Rows2(Array("Окно", "Порядок"), Array("Месяц", 1), Array("L3M", 2), _
                                     Array("YTD", 3), Array("MAT", 4))
    EnsureList ws, "Сравнение", "D3", Rows2(Array("Сравнение", "Порядок"), Array("YA", 1), Array("PP", 2))
    EnsureList ws, "Единица", "G3", Rows2(Array("Единица", "Порядок"), Array("руб", 1), Array("кг", 2), Array("шт", 3))
    EnsureList ws, T_REPORT, "J3", Rows2(Array("Меры отчёта"), Array("меры отчёта"))
    AddToModel ws, "Окно"
    AddToModel ws, "Сравнение"
    AddToModel ws, "Единица"
    AddToModel ws, T_REPORT
    ws.Visible = XL_SHEET_HIDDEN
End Sub

' Строки в двумерный массив для записи на лист
Private Function Rows2(ParamArray rowsIn() As Variant) As Variant
    Dim out() As Variant, r As Long, c As Long, nR As Long, nC As Long, first As Variant
    nR = UBound(rowsIn) - LBound(rowsIn) + 1
    first = rowsIn(LBound(rowsIn))
    nC = UBound(first) - LBound(first) + 1
    ReDim out(1 To nR, 1 To nC)
    For r = 1 To nR
        For c = 1 To nC
            out(r, c) = rowsIn(LBound(rowsIn) + r - 1)(LBound(first) + c - 1)
        Next
    Next
    Rows2 = out
End Function

Private Sub EnsureList(ByVal ws As Object, ByVal nm As String, ByVal anchor As String, ByVal data As Variant)
    Dim lo As Object, rng As Object
    On Error Resume Next
    Set lo = ws.ListObjects(nm)
    On Error GoTo 0
    If Not lo Is Nothing Then Exit Sub
    Set rng = ws.Range(anchor).Resize(UBound(data, 1), UBound(data, 2))
    rng.Value = data
    Set lo = ws.ListObjects.Add(XL_SRC_RANGE, rng, , XL_YES)
    lo.Name = nm
End Sub

Private Sub AddToModel(ByVal ws As Object, ByVal nm As String)
    Dim tries As Variant, i As Long, con As String, d As String
    If HasModelTable(nm) Then Exit Sub
    con = "WorksheetConnection_" & nm
    tries = Array(Array("WORKSHEET;" & wb.FullName, wb.Name & "!" & nm), _
                  Array("WORKSHEET;" & wb.Path & Application.PathSeparator & "[" & wb.Name & "]" & ws.Name, wb.Name & "!" & nm), _
                  Array("WORKSHEET;" & wb.FullName, nm))
    For i = 0 To UBound(tries)
        On Error Resume Next
        wb.Connections(con).Delete
        Err.Clear
        wb.Connections.Add2 con, "", tries(i)(0), tries(i)(1), XL_CMD_EXCEL, True, False
        d = Err.Description
        On Error GoTo 0
        If HasModelTable(nm) Then
            WriteLog "В модель добавлена таблица «" & nm & "»"
            Exit Sub
        End If
        WriteLog "Попытка " & (i + 1) & " добавить «" & nm & "» в модель не прошла: " & d
    Next
    On Error Resume Next
    wb.Connections(con).Delete
    On Error GoTo 0
    Err.Raise vbObjectError + 602, , "не удалось добавить таблицу «" & nm & "» в модель (" & d & "). " & _
        "Добавьте её вручную: покажите лист «" & SH_SET & "», щёлкните в таблицу «" & nm & _
        "», Power Pivot > Добавить в модель данных. Затем запустите сборку снова."
End Sub

'==============================================================================
'  Меры отчёта
'  Все меры сами считают окно и сравнение по срезам «Окно» и «Сравнение».
'  Без выбора окна мера считается за месяцы в фильтре, как обычная сумма по кубу,
'  поэтому в своей сводной таблице мера отчёта даёт те же цифры, что данные куба.
'==============================================================================

Private Sub BuildMeasures()
    Dim i As Long, uT As String, uP As String, uL As String, r As String, qty As String, k As String
    Dim pW As String, pC As String, sku As String, dec As String
    Set known = CreateObject("Scripting.Dictionary")
    known.CompareMode = 1
    For i = 1 To wb.Model.ModelMeasures.Count
        known(wb.Model.ModelMeasures(i).Name) = True
    Next
    Set fDec0 = wb.Model.ModelFormatDecimalNumber(True, 0)
    Set fDec1 = wb.Model.ModelFormatDecimalNumber(True, 1)
    Set fDec2 = wb.Model.ModelFormatDecimalNumber(True, 2)
    Set fPct1 = wb.Model.ModelFormatPercentageNumber(False, 1)
    Set fInt = wb.Model.ModelFormatWholeNumber(True)
    Set fCode = wb.Model.ModelFormatWholeNumber(False)
    Set fGen = wb.Model.ModelFormatGeneral

    uT = DUnit("TOTAL"): uP = DUnit("PROMO"): uL = DUnit("LOYAL")
    r = DS("TOTAL_Руб"): qty = DS("TOTAL_Шт"): k = DS("TOTAL_КгЛ")

    ' --- Продажи и прирост ---------------------------------------------------------
    AddM "Продажи", DM("", DWin(uT)), fDec0, _
         "Продажи за окно в выбранной единице: руб, кг или шт.", _
         "Сумма TOTAL_Руб за месяцы окна; при единице кг сумма TOTAL_КгЛ, при единице шт сумма TOTAL_Шт."
    AddM "Продажи, сравнение", DM("", DCmp(uT)), fDec0, _
         "Продажи за период сравнения (YA или PP) в выбранной единице.", _
         "Та же сумма за месяцы периода сравнения."
    AddM "Прирост, %", DM("VAR vA = " & DWin(uT) & " VAR vB = " & DCmp(uT), "IF(vB > 0, DIVIDE(vA, vB) - 1)"), fPct1, _
         "Изменение продаж к периоду сравнения.", _
         "Продажи / Продажи, сравнение - 1."

    ' --- Доли ---------------------------------------------------------------------------
    AddM "Доля в категории", DM("", "DIVIDE(" & DWin(uT) & ", " & DWin(DKat(uT)) & ")"), fPct1, _
         "Доля в продажах своей категории.", _
         "Продажи / продажи всей категории (все производители, бренды и SKU) в тех же сетях, регионах и месяцах."
    AddM "Изм. доли в категории, п.п.", DShareChg(uT, DKat(uT)), fDec1, _
         "Изменение доли в категории к периоду сравнения.", _
         "(Доля в категории - она же в периоде сравнения) * 100."
    AddM "Доля в ПБП", DM("", "DIVIDE(" & DWin(uT) & ", " & DWin(DPbp(uT)) & ")"), fPct1, _
         "Доля в продажах всей продукции быстрого приготовления.", _
         "Продажи / продажи всех категорий ПБП в тех же сетях, регионах и месяцах."
    AddM "Изм. доли в ПБП, п.п.", DShareChg(uT, DPbp(uT)), fDec1, _
         "Изменение доли в ПБП к периоду сравнения.", _
         "(Доля в ПБП - она же в периоде сравнения) * 100."

    ' --- Маревен -------------------------------------------------------------------------
    AddM "Продажи Маревен", DM("", DWin(DOwn(uT))), fDec0, _
         "Продажи " & OWN & " за окно в выбранной единице.", _
         "Продажи с фильтром Производитель = " & OWN & "."
    AddM "Прирост Маревен, %", DM("VAR vA = " & DWin(DOwn(uT)) & " VAR vB = " & DCmp(DOwn(uT)), _
                                  "IF(vB > 0, DIVIDE(vA, vB) - 1)"), fPct1, _
         "Изменение продаж Маревен к периоду сравнения.", _
         "Продажи Маревен / они же в периоде сравнения - 1."
    AddM "Доля Маревен в категории", DM("", "DIVIDE(" & DWin(DOwn(uT)) & ", " & DWin(DKat(uT)) & ")"), fPct1, _
         "Доля Маревен в продажах категории. Без выбора категории - в продажах всей ПБП.", _
         "Продажи Маревен / продажи всей категории в тех же сетях, регионах и месяцах."
    AddM "Изм. доли Маревен, п.п.", DShareChg(DOwn(uT), DKat(uT)), fDec1, _
         "Изменение доли Маревен к периоду сравнения.", _
         "(Доля Маревен - она же в периоде сравнения) * 100."

    ' --- Цены и индекс цены -----------------------------------------------------------
    AddM "Цена за шт", DM("", "DIVIDE(" & DWin(r) & ", " & DWin(qty) & ")"), fDec2, _
         "Средняя цена за штуку, руб.", _
         "Сумма TOTAL_Руб / сумма TOTAL_Шт за окно."
    AddM "Изм. цены за шт, %", DRatioChg(r, qty), fPct1, _
         "Изменение цены за штуку к периоду сравнения.", _
         "Цена за шт / цена за шт в периоде сравнения - 1."
    AddM "Цена за кг", DM("", "DIVIDE(" & DWin(r) & ", " & DWin(k) & ")"), fDec2, _
         "Средняя цена за кг, руб (для жидких продуктов за литр).", _
         "Сумма TOTAL_Руб / сумма TOTAL_КгЛ за окно."
    AddM "Изм. цены за кг, %", DRatioChg(r, k), fPct1, _
         "Изменение цены за кг к периоду сравнения.", _
         "Цена за кг / цена за кг в периоде сравнения - 1."
    ' цена для индекса: за штуку, а при единице «кг» за килограмм
    pW = "IF(vKg, DIVIDE(" & DWin(r) & ", " & DWin(k) & "), DIVIDE(" & DWin(r) & ", " & DWin(qty) & "))"
    pC = "IF(vKg, DIVIDE(" & DCmp(r) & ", " & DCmp(k) & "), DIVIDE(" & DCmp(r) & ", " & DCmp(qty) & "))"
    AddM "Индекс цены", DM("VAR vKg = vUnit = ""кг"" VAR vP = " & pW & " VAR vK = " & DKat(pW), _
                           "IF(vP > 0 && vK > 0, vP / vK * 100)"), fDec0, _
         "Цена относительно своей категории, категория = 100.", _
         "Цена за шт (при единице кг цена за кг) / та же цена всей категории * 100."
    AddM "Изм. индекса цены, п.", DM("VAR vKg = vUnit = ""кг"" VAR vP1 = " & pW & " VAR vK1 = " & DKat(pW) & _
                                     " VAR vP0 = " & pC & " VAR vK0 = " & DKat(pC) & _
                                     " VAR vA = IF(vP1 > 0 && vK1 > 0, vP1 / vK1 * 100)" & _
                                     " VAR vB = IF(vP0 > 0 && vK0 > 0, vP0 / vK0 * 100)", _
                                     "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), vA - vB)"), fDec1, _
         "Изменение индекса цены в пунктах.", _
         "Индекс цены - он же в периоде сравнения."
    AddM "Индекс цены Маревен", DM("VAR vKg = vUnit = ""кг"" VAR vP = " & DOwn(pW) & " VAR vK = " & DKat(pW), _
                                   "IF(vP > 0 && vK > 0, vP / vK * 100)"), fDec0, _
         "Цена Маревен относительно категории, категория = 100.", _
         "Цена Маревен / цена всей категории * 100, за шт или за кг, как в индексе цены."
    AddM "Изм. индекса цены Маревен, п.", DM("VAR vKg = vUnit = ""кг"" VAR vP1 = " & DOwn(pW) & " VAR vK1 = " & DKat(pW) & _
                                             " VAR vP0 = " & DOwn(pC) & " VAR vK0 = " & DKat(pC) & _
                                             " VAR vA = IF(vP1 > 0 && vK1 > 0, vP1 / vK1 * 100)" & _
                                             " VAR vB = IF(vP0 > 0 && vK0 > 0, vP0 / vK0 * 100)", _
                                             "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), vA - vB)"), fDec1, _
         "Изменение индекса цены Маревен в пунктах.", _
         "Индекс цены Маревен - он же в периоде сравнения."

    ' --- Промо и карты лояльности --------------------------------------------------
    AddM "Доля промо", DM("", "DIVIDE(" & DWin(uP) & ", " & DWin(uT) & ")"), fPct1, _
         "Доля продаж по промо.", _
         "Сумма PROMO / сумма TOTAL за окно в выбранной единице."
    AddM "Изм. доли промо, п.п.", DShareChg(uP, uT), fDec1, _
         "Изменение доли промо к периоду сравнения.", _
         "(Доля промо - она же в периоде сравнения) * 100."
    AddM "Доля промо Маревен", DM("", "DIVIDE(" & DWin(DOwn(uP)) & ", " & DWin(DOwn(uT)) & ")"), fPct1, _
         "Доля промо в продажах Маревен.", _
         "Промо Маревен / все продажи Маревен за окно."
    AddM "Изм. доли промо Маревен, п.п.", DShareChg(DOwn(uP), DOwn(uT)), fDec1, _
         "Изменение доли промо Маревен к периоду сравнения.", _
         "(Доля промо Маревен - она же в периоде сравнения) * 100."
    AddM "Доля по картам", DM("", "DIVIDE(" & DWin(uL) & ", " & DWin(uT) & ")"), fPct1, _
         "Доля продаж покупателям с картой лояльности X5.", _
         "Сумма LOYAL / сумма TOTAL за окно в выбранной единице."
    AddM "Изм. доли по картам, п.п.", DShareChg(uL, uT), fDec1, _
         "Изменение доли по картам к периоду сравнения.", _
         "(Доля по картам - она же в периоде сравнения) * 100."

    ' --- Ассортимент и полка -------------------------------------------------------------
    sku = "CALCULATE(DISTINCTCOUNT('Факт'[PLU]), 'Факт'[TOTAL_Шт] > 0)"
    AddM "SKU с продажами", DM("", DWin(sku)), fInt, _
         "Число SKU с продажами за окно.", _
         "Число PLU, у которых TOTAL_Шт больше нуля хотя бы в одном месяце окна."
    AddM "Изм. SKU с продажами", DM("VAR vA = " & DWin(sku) & " VAR vB = " & DCmp(sku), _
                                    "IF(NOT(ISBLANK(vB)), vA - vB)"), fInt, _
         "Изменение числа SKU с продажами к периоду сравнения, шт.", _
         "SKU с продажами - они же в периоде сравнения."
    AddM "TDP", DM("", DTdpWin() & " * 100"), fDec1, _
         "Пункты дистрибуции: сколько SKU в среднем продаётся в магазине, умноженное на 100.", _
         "Для каждого месяца: сумма магазинов с продажами SKU / магазины с продажами ПБП (таблица итогов X5). " & _
         "Среднее по месяцам окна, * 100."
    AddM "Изм. TDP, п.", DM("VAR vA = " & DTdpWin() & " VAR vB = " & DTdpCmp(), _
                            "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), (vA - vB) * 100)"), fDec1, _
         "Изменение TDP к периоду сравнения в пунктах.", _
         "TDP - TDP в периоде сравнения."

    ' --- Факторы изменения продаж в рублях: полка * спрос на точку * вес * цена за кг ----------
    ' Вклады считаются через логарифмическое среднее и в сумме дают ровно изменение продаж.
    dec = "VAR vR1 = " & DWin(r) & " VAR vR0 = " & DCmp(r) & " VAR vQ1 = " & DWin(qty) & " VAR vQ0 = " & DCmp(qty) & _
          " VAR vK1 = " & DWin(k) & " VAR vK0 = " & DCmp(k) & " VAR vT1 = " & DTdpWin() & " VAR vT0 = " & DTdpCmp() & _
          " VAR vL = IF(vR1 > 0 && vR0 > 0, IF(vR1 = vR0, vR1, (vR1 - vR0) / (LN(vR1) - LN(vR0))))" & _
          " VAR vOk = NOT(ISBLANK(vL)) && vQ1 > 0 && vQ0 > 0 && vK1 > 0 && vK0 > 0 && vT1 > 0 && vT0 > 0"
    AddM "Вклад полки, руб", DM(dec, "IF(vOk, vL * LN(vT1 / vT0))"), fDec0, _
         "Часть изменения продаж в рублях за счёт полки (TDP).", _
         "L * ln(TDP / TDP сравнения), где L - логарифмическое среднее продаж окна и сравнения."
    AddM "Вклад спроса, руб", DM(dec, "IF(vOk, vL * LN((vQ1 / vT1) / (vQ0 / vT0)))"), fDec0, _
         "Часть изменения продаж за счёт продаж в штуках на пункт TDP (спрос на точку).", _
         "L * ln((шт / TDP) / (шт / TDP) сравнения)."
    AddM "Вклад веса упаковки, руб", DM(dec, "IF(vOk, vL * LN((vK1 / vQ1) / (vK0 / vQ0)))"), fDec0, _
         "Часть изменения продаж за счёт среднего веса штуки.", _
         "L * ln((кг / шт) / (кг / шт) сравнения)."
    AddM "Вклад цены за кг, руб", DM(dec, "IF(vOk, vL * LN((vR1 / vK1) / (vR0 / vK0)))"), fDec0, _
         "Часть изменения продаж за счёт цены за кг.", _
         "L * ln(цена за кг / цена за кг сравнения)."
    AddM "Изменение продаж, руб", DM("VAR vR1 = " & DWin(r) & " VAR vR0 = " & DCmp(r), "IF(vR0 > 0, vR1 - vR0)"), fDec0, _
         "Изменение продаж в рублях к периоду сравнения.", _
         "Продажи в руб - продажи в руб сравнения. Равно сумме четырёх вкладов."

    ' --- Служебные меры: подписи отчёта берут из них выбранное в срезах ----------------------
    AddM "_Окно", "IF(HASONEVALUE('Окно'[Окно]), VALUES('Окно'[Окно]), """")", fGen, _
         "Выбранное окно; пусто, если не выбрано одно.", "", True
    AddM "_Сравнение", "IF(HASONEVALUE('Сравнение'[Сравнение]), VALUES('Сравнение'[Сравнение]), ""YA"")", fGen, _
         "Выбранное сравнение; без выбора YA.", "", True
    AddM "_Единица", "IF(HASONEVALUE('Единица'[Единица]), VALUES('Единица'[Единица]), ""руб"")", fGen, _
         "Выбранная единица; без выбора руб.", "", True
    AddM "_Начало окна", DM("", "YEAR(vStart) * 100 + MONTH(vStart)"), fCode, _
         "Первый месяц окна, ГГГГММ.", "", True
    AddM "_Конец окна", DM("", "YEAR(vEnd) * 100 + MONTH(vEnd)"), fCode, _
         "Последний месяц окна, ГГГГММ.", "", True
    AddM "_Начало сравнения", DM("VAR vD = EDATE(vStart, -vShift)", "YEAR(vD) * 100 + MONTH(vD)"), fCode, _
         "Первый месяц периода сравнения, ГГГГММ.", "", True
    AddM "_Конец сравнения", DM("VAR vD = EDATE(vEnd, -vShift)", "YEAR(vD) * 100 + MONTH(vD)"), fCode, _
         "Последний месяц периода сравнения, ГГГГММ.", "", True
    AddM "_Первый месяц данных", "VAR vD = CALCULATE(MIN('Календарь'[НачалоПериода]), ALL('Календарь')) " & _
                                 "RETURN YEAR(vD) * 100 + MONTH(vD)", fCode, _
         "Первый месяц в кубе, ГГГГММ.", "", True
    AddM "_Последний месяц данных", "VAR vD = CALCULATE(MAX('Календарь'[НачалоПериода]), ALL('Календарь')) " & _
                                    "RETURN YEAR(vD) * 100 + MONTH(vD)", fCode, _
         "Последний месяц в кубе, ГГГГММ.", "", True
    AddM "_Рынок", "VAR vNet = IF(HASONEVALUE('Сети'[Сеть]), VALUES('Сети'[Сеть]), " & _
                   "IF(COUNTROWS(VALUES('Сети'[Сеть])) < COUNTROWS(ALL('Сети'[Сеть])), ""выбранные сети"", ""все сети"")) " & _
                   "VAR vGeo = IF(HASONEVALUE('Регионы'[СубъектРФ]), VALUES('Регионы'[СубъектРФ]), " & _
                   "IF(HASONEVALUE('Регионы'[ФО]), VALUES('Регионы'[ФО]), " & _
                   "IF(COUNTROWS(VALUES('Регионы'[СубъектРФ])) < COUNTROWS(ALL('Регионы'[СубъектРФ])), " & _
                   """выбранные регионы"", ""все регионы""))) RETURN vNet & "", "" & vGeo", fGen, _
         "Выбранные сети и регионы текстом.", "", True
    AddM "_Категория", "IF(HASONEVALUE('Продукты'[Категория]), VALUES('Продукты'[Категория]), " & _
                       "IF(COUNTROWS(VALUES('Продукты'[Категория])) < COUNTROWS(ALL('Продукты'[Категория])), " & _
                       """выбранные категории"", ""вся ПБП""))", fGen, _
         "Выбранные категории текстом.", "", True

    WriteLog "Меры отчёта созданы: " & mName.Count & ". Всего мер в модели: " & wb.Model.ModelMeasures.Count
End Sub

' ---- Куски DAX -------------------------------------------------------------------
' Контекст окна. vWin: выбранное окно или пусто (тогда мера считается за месяцы в фильтре).
' vStart и vEnd: первый и последний месяц окна. vShift: на сколько месяцев сдвинут период сравнения.
Private Function DCtx() As String
    DCtx = "VAR vWin = IF(HASONEVALUE('Окно'[Окно]), VALUES('Окно'[Окно]), """") " & _
           "VAR vCmp = IF(HASONEVALUE('Сравнение'[Сравнение]), VALUES('Сравнение'[Сравнение]), ""YA"") " & _
           "VAR vUnit = IF(HASONEVALUE('Единица'[Единица]), VALUES('Единица'[Единица]), ""руб"") " & _
           "VAR vEnd = MAX('Календарь'[НачалоПериода]) " & _
           "VAR vStart = SWITCH(vWin, ""Месяц"", vEnd, ""L3M"", EDATE(vEnd, -2), ""YTD"", DATE(YEAR(vEnd), 1, 1), " & _
           """MAT"", EDATE(vEnd, -11), MIN('Календарь'[НачалоПериода])) " & _
           "VAR vShift = IF(vCmp = ""PP"", (YEAR(vEnd) - YEAR(vStart)) * 12 + MONTH(vEnd) - MONTH(vStart) + 1, 12) "
End Function

' Мера с контекстом окна: vars - свои VAR, ret - выражение после RETURN
Private Function DM(ByVal vars As String, ByVal ret As String) As String
    DM = DCtx() & vars & " RETURN " & ret
End Function

Private Function DWinF() As String
    DWinF = "FILTER(ALL('Календарь'), 'Календарь'[НачалоПериода] >= vStart && 'Календарь'[НачалоПериода] <= vEnd)"
End Function

Private Function DCmpF() As String
    DCmpF = "FILTER(ALL('Календарь'), 'Календарь'[НачалоПериода] >= EDATE(vStart, -vShift) && " & _
            "'Календарь'[НачалоПериода] <= EDATE(vEnd, -vShift))"
End Function

' Выражение за окно; без выбора окна - за месяцы в фильтре, как есть
Private Function DWin(ByVal x As String) As String
    DWin = "IF(vWin = """", " & x & ", CALCULATE(" & x & ", " & DWinF() & "))"
End Function

' Выражение за период сравнения
Private Function DCmp(ByVal x As String) As String
    DCmp = "CALCULATE(" & x & ", " & DCmpF() & ")"
End Function

Private Function DS(ByVal col As String) As String
    DS = "SUM('Факт'[" & col & "])"
End Function

' Сумма блока (TOTAL, PROMO, LOYAL) в выбранной единице
Private Function DUnit(ByVal block As String) As String
    DUnit = "SWITCH(vUnit, ""кг"", " & DS(block & "_КгЛ") & ", ""шт"", " & DS(block & "_Шт") & ", " & _
            DS(block & "_Руб") & ")"
End Function

' Вся категория: снимаются фильтры производителя, бренда, SKU, остаётся категория
Private Function DKat(ByVal x As String) As String
    DKat = "CALCULATE(" & x & ", ALLEXCEPT('Продукты', 'Продукты'[Категория]))"
End Function

Private Function DPbp(ByVal x As String) As String
    DPbp = "CALCULATE(" & x & ", ALL('Продукты'))"
End Function

Private Function DOwn(ByVal x As String) As String
    DOwn = "CALCULATE(" & x & ", 'Продукты'[" & COL_PROD & "] = """ & OWN & """)"
End Function

' TDP одного месяца как доля: магазины с продажами SKU / магазины с продажами ПБП из таблицы итогов X5
Private Function DTdpM() As String
    DTdpM = "IF(CALCULATE(SUM('Категория'[TOTAL_Магазины])) > 0, DIVIDE(CALCULATE(SUM('Факт'[TOTAL_Магазины])), " & _
            "CALCULATE(SUM('Категория'[TOTAL_Магазины]))) + 0)"
End Function

Private Function DTdpWin() As String
    DTdpWin = "IF(vWin = """", AVERAGEX(VALUES('Календарь'[НачалоПериода]), " & DTdpM() & "), " & _
              "AVERAGEX(" & DWinF() & ", " & DTdpM() & "))"
End Function

Private Function DTdpCmp() As String
    DTdpCmp = "AVERAGEX(" & DCmpF() & ", " & DTdpM() & ")"
End Function

' Изменение доли num/den в п.п.
Private Function DShareChg(ByVal num As String, ByVal den As String) As String
    DShareChg = DM("VAR vA = DIVIDE(" & DWin(num) & ", " & DWin(den) & ") VAR vB = DIVIDE(" & DCmp(num) & ", " & _
                   DCmp(den) & ")", "IF(NOT(ISBLANK(vB)), (vA - vB) * 100)")
End Function

' Изменение отношения num/den в % (цены)
Private Function DRatioChg(ByVal num As String, ByVal den As String) As String
    DRatioChg = DM("VAR vA = DIVIDE(" & DWin(num) & ", " & DWin(den) & ") VAR vB = DIVIDE(" & DCmp(num) & ", " & _
                   DCmp(den) & ")", "IF(vB > 0, DIVIDE(vA, vB) - 1)")
End Function

' Добавляет меру в таблицу «Отчёт». Если имя занято вашей мерой, к имени добавляется « (отчёт)».
Private Sub AddM(ByVal key As String, ByVal dax As String, ByVal fmt As Object, Optional ByVal what As String = "", _
                 Optional ByVal how As String = "", Optional ByVal service As Boolean = False)
    Dim nm As String, d As String
    nm = key
    If known.Exists(nm) Then nm = key & " (отчёт)"
    If known.Exists(nm) Then Err.Raise vbObjectError + 610, , "имена «" & key & "» и «" & nm & "» уже заняты мерами модели"
    On Error GoTo BadMeasure
    wb.Model.ModelMeasures.Add nm, wb.Model.ModelTables(T_REPORT), LocalDax(dax, ListSep()), fmt
    On Error GoTo 0
    known(nm) = True
    mName(key) = nm
    If nm <> key Then WriteLog "Имя «" & key & "» занято вашей мерой, мера отчёта называется «" & nm & "»"
    gloss.Add Array(key, what, how, service)
    Status "Создаю меры отчёта: " & mName.Count
    Exit Sub
BadMeasure:
    d = Err.Description
    WriteLog "Мера «" & nm & "» не создалась: " & d
    WriteLog "Её формула: " & LocalDax(dax, ListSep())
    Err.Raise vbObjectError + 611, , "мера «" & nm & "» не создалась, текст ошибки и формула на листе «" & SH_LOG & "»"
End Sub

' Имя меры отчёта в модели
Private Function MN(ByVal key As String) As String
    If Not mName.Exists(key) Then Err.Raise vbObjectError + 612, , "мера «" & key & "» не создана сборщиком"
    MN = mName(key)
End Function

Private Function ListSep() As String
    ListSep = CStr(Application.International(5))   ' xlListSeparator
    If Len(ListSep) = 0 Then ListSep = ","
End Function

' Power Pivot в русском Excel ждёт «;» между аргументами: запятые вне "строк", [имён] и 'таблиц' меняются
Private Function LocalDax(ByVal dax As String, ByVal sep As String) As String
    Dim i As Long, ch As String, inText As Boolean, inBr As Boolean, inName As Boolean, out As String
    If sep = "," Then LocalDax = dax: Exit Function
    For i = 1 To Len(dax)
        ch = Mid$(dax, i, 1)
        If ch = Chr(34) And Not inBr And Not inName Then
            inText = Not inText
        ElseIf ch = "[" And Not inText And Not inName Then
            inBr = True
        ElseIf ch = "]" And inBr Then
            inBr = False
        ElseIf ch = "'" And Not inText And Not inBr Then
            inName = Not inName
        ElseIf ch = "," And Not inText And Not inBr And Not inName Then
            ch = sep
        End If
        out = out & ch
    Next
    LocalDax = out
End Function

'==============================================================================
'  Срезы и служебные ячейки
'==============================================================================

Private Sub BuildSlicers()
    Dim ws As Object, pt As Object
    ' Якорь: пустая сводная на модели. От неё создаются срезы, если Excel не примет создание от модели напрямую.
    Set ws = wb.Worksheets(SH_SET)
    ws.Visible = XL_SHEET_VISIBLE
    On Error Resume Next
    Set pt = NewPivot(ws, "AA1", "Якорь срезов отчёта")
    If pt Is Nothing Then WriteLog "Якорь срезов не создался (" & Err.Description & "), срезы создаются без него"
    On Error GoTo 0
    ws.Visible = XL_SHEET_HIDDEN
    MakeCaches pt
    ' после сборки отчёт открывается на MAT к YA в рублях
    PresetSlicer "srWindow", "[Окно].[Окно].&[MAT]"
    PresetSlicer "srCompare", "[Сравнение].[Сравнение].&[YA]"
    PresetSlicer "srUnit", "[Единица].[Единица].&[руб]"
End Sub

Private Sub MakeCaches(ByVal pt As Object)
    MakeCache pt, "srPeriod", "[Календарь].[МесяцМетка]", XL_SORT_DESC
    MakeCache pt, "srWindow", "[Окно].[Окно]", XL_SORT_SOURCE
    MakeCache pt, "srCompare", "[Сравнение].[Сравнение]", XL_SORT_SOURCE
    MakeCache pt, "srUnit", "[Единица].[Единица]", XL_SORT_SOURCE
    MakeCache pt, "srNet", "[Сети].[Сеть]", XL_SORT_SOURCE
    MakeCache pt, "srFO", "[Регионы].[ФО]", XL_SORT_SOURCE
    MakeCache pt, "srRegion", "[Регионы].[СубъектРФ]", XL_SORT_SOURCE
    MakeCache pt, "srCat", "[Продукты].[Категория]", XL_SORT_SOURCE
    If srOk.Count = 0 Then
        Warn "Срезы не создались. Отчёт строится без них, на значениях по умолчанию."
    Else
        WriteLog "Срезы созданы: " & srOk.Count & " из 8 (способ " & scWay & ")"
    End If
End Sub

' Срезы создаются через типы Excel (ранняя привязка). Через «As Object» Excel получает имя поля
' по ссылке, и SlicerCaches.Add2 отвечает «Invalid procedure call or argument».
' Если срез не создаётся ни одним способом, сборка идёт дальше без него, причина в журнале.
Private Sub MakeCache(ByVal pt As Object, ByVal nm As String, ByVal fld As String, ByVal sortMode As Long)
    Dim sc As Excel.SlicerCache, xpt As Excel.PivotTable, p As Excel.PivotTable, d As String, way As Long
    Dim linked As Boolean, lv As Object
    If scWay > 0 Then Set sc = AddCacheWay(scWay, pt, fld, nm, d)
    Do While sc Is Nothing And way < 5
        way = way + 1
        If way <> scWay Then
            Set sc = AddCacheWay(way, pt, fld, nm, d)
            If Not sc Is Nothing Then scWay = way
        End If
    Loop
    If sc Is Nothing Then
        Warn "Срез «" & SlicerCaption(nm) & "» (" & fld & ") не создался:" & d
        Exit Sub
    End If
    On Error Resume Next
    If sc.Name <> nm Then sc.Name = nm
    On Error GoTo 0
    If sc.Name <> nm Then
        Warn "Срез «" & SlicerCaption(nm) & "» получил имя «" & sc.Name & "» вместо «" & nm & _
             "», формулы на него не сошлются. Убираю его"
        On Error Resume Next
        sc.Delete
        On Error GoTo 0
        Exit Sub
    End If
    srOk(nm) = True
    On Error Resume Next
    If pt Is Nothing Then
        linked = True
    Else
        Set xpt = pt
        For Each p In sc.PivotTables
            If p.Name = xpt.Name And p.Parent.Name = xpt.Parent.Name Then linked = True
        Next
    End If
    Err.Clear
    If Not linked Then
        sc.PivotTables.AddPivotTable xpt
        If Err.Number <> 0 Then WriteLog "Якорь срезов не подключился к срезу " & nm & ": " & Err.Description
        Err.Clear
    End If
    sc.SortItems = sortMode
    Set lv = sc.SlicerCacheLevels(1)
    lv.SortItems = sortMode
    On Error GoTo 0
End Sub

' Один способ создать кэш среза. При ошибке возвращает Nothing и дописывает причину в d.
Private Function AddCacheWay(ByVal way As Long, ByVal pt As Object, ByVal fld As String, ByVal nm As String, _
                             ByRef d As String) As Excel.SlicerCache
    Dim xb As Excel.Workbook, xpt As Excel.PivotTable, o As Object
    Set xb = wb
    On Error Resume Next
    Select Case way
        Case 1   ' от модели данных, как «Вставка > Срез > Модель данных»
            Set AddCacheWay = xb.SlicerCaches.Add2(xb.Connections(CN), fld, nm)
        Case 2   ' от сводной, как «Анализ сводной таблицы > Вставить срез»
            If Not pt Is Nothing Then
                Set xpt = pt
                Set AddCacheWay = xb.SlicerCaches.Add2(xpt, fld, nm)
            End If
        Case 3   ' от имени подключения
            Set AddCacheWay = xb.SlicerCaches.Add2(CN, fld, nm)
        Case 4   ' поздняя привязка, аргументы по значению
            Set o = wb.SlicerCaches.Add2(wb.Connections(CN), CStr(fld), CStr(nm))
            Set AddCacheWay = o
        Case 5   ' старый метод Add (Excel 2010)
            Set AddCacheWay = xb.SlicerCaches.Add(xb.Connections(CN), fld, nm)
    End Select
    If Err.Number <> 0 Then d = d & " | способ " & way & ": " & Err.Description
    Err.Clear
    If AddCacheWay Is Nothing Then Set AddCacheWay = xb.SlicerCaches(nm)   ' вдруг создался, но Excel ответил ошибкой
    Err.Clear
    On Error GoTo 0
End Function

' Выбор в срезе после сборки (MAT, YA, руб)
Private Sub PresetSlicer(ByVal nm As String, ByVal item As String)
    Dim xb As Excel.Workbook
    If Not srOk.Exists(nm) Then Exit Sub
    Set xb = wb
    On Error Resume Next
    xb.SlicerCaches(nm).VisibleSlicerItemsList = Array(item)
    If Err.Number <> 0 Then Warn "В срезе «" & SlicerCaption(nm) & "» не удалось выбрать " & item & ": " & Err.Description & _
                                 ". Выберите вручную"
    On Error GoTo 0
End Sub

' Полоса срезов в строках 8-17: сверху окно, сравнение, единица, сеть; снизу месяц, ФО, регион, категория
Private Sub AddSlicerBand(ByVal ws As Object, ByVal key As String)
    Dim x0 As Double, y0 As Double, wAll As Double, g As Double, w As Double, x As Double
    x0 = ws.Range("B8").Left
    y0 = ws.Range("B8").Top + 2
    wAll = ws.Range("B8:O8").Width
    g = 6
    x = x0
    w = (wAll - 3 * g) * 0.28
    PutSlicer ws, key, "srWindow", "[Окно].[Окно].[Окно]", "Окно", y0, x, w, 46, 4
    x = x + w + g
    w = (wAll - 3 * g) * 0.16
    PutSlicer ws, key, "srCompare", "[Сравнение].[Сравнение].[Сравнение]", "Сравнение", y0, x, w, 46, 2
    x = x + w + g
    w = (wAll - 3 * g) * 0.2
    PutSlicer ws, key, "srUnit", "[Единица].[Единица].[Единица]", "Единица", y0, x, w, 46, 3
    x = x + w + g
    PutSlicer ws, key, "srNet", "[Сети].[Сеть].[Сеть]", "Сеть", y0, x, x0 + wAll - x, 46, 3
    x = x0
    w = (wAll - 3 * g) * 0.15
    PutSlicer ws, key, "srPeriod", "[Календарь].[МесяцМетка].[МесяцМетка]", "Последний месяц", y0 + 52, x, w, 100, 1
    x = x + w + g
    w = (wAll - 3 * g) * 0.25
    PutSlicer ws, key, "srFO", "[Регионы].[ФО].[ФО]", "ФО", y0 + 52, x, w, 100, 2
    x = x + w + g
    w = (wAll - 3 * g) * 0.3
    PutSlicer ws, key, "srRegion", "[Регионы].[СубъектРФ].[СубъектРФ]", "Регион", y0 + 52, x, w, 100, 2
    x = x + w + g
    PutSlicer ws, key, "srCat", "[Продукты].[Категория].[Категория]", "Категория", y0 + 52, x, x0 + wAll - x, 100, 2
End Sub

Private Sub PutSlicer(ByVal ws As Object, ByVal key As String, ByVal cacheName As String, ByVal level As String, _
                      ByVal caption As String, ByVal T As Double, ByVal L As Double, ByVal W As Double, _
                      ByVal H As Double, ByVal nCols As Long)
    ' Тоже через типы Excel. Если срез не встал, сборка идёт дальше: формулы работают и без него на листе.
    Dim xb As Excel.Workbook, xws As Excel.Worksheet, sc As Excel.SlicerCache, sl As Excel.Slicer, sName As String, d As String
    If Not srOk.Exists(cacheName) Then Exit Sub
    Set xb = wb
    Set xws = ws
    sName = cacheName & "_" & key
    On Error Resume Next
    Set sc = xb.SlicerCaches(cacheName)
    If Not sc Is Nothing Then
        Set sl = sc.Slicers.Add(xws, level, sName, caption, T, L, W, H)
        If sl Is Nothing Then
            d = Err.Description
            Err.Clear
            Set sl = sc.Slicers.Add(xws, , sName, caption, T, L, W, H)
        End If
    End If
    If sl Is Nothing Then
        Warn "Срез «" & caption & "» не встал на лист «" & xws.Name & "»: " & d & " / " & Err.Description
        On Error GoTo 0
        Exit Sub
    End If
    sl.Style = "SlicerStyleLight1"
    sl.NumberOfColumns = nCols
    sl.RowHeight = 16
    On Error GoTo 0
End Sub

' Подключает сводную ко всем созданным срезам книги
Private Sub ConnectPivot(ByVal pt As Object)
    Dim nm As Variant, xb As Excel.Workbook, xpt As Excel.PivotTable
    Set xb = wb
    Set xpt = pt
    For Each nm In Split(CACHES, " ")
        If srOk.Exists(CStr(nm)) Then
            On Error Resume Next
            xb.SlicerCaches(CStr(nm)).PivotTables.AddPivotTable xpt
            If Err.Number <> 0 Then Warn "Сводная «" & xpt.Name & "» не подключилась к срезу " & nm & ": " & Err.Description
            On Error GoTo 0
        End If
    Next
End Sub

' Срезы для формул: только созданные. Возвращает ",srPeriod,srWindow" или пустую строку
Private Function SRL(ByVal names As String) As String
    Dim p As Variant, s As String
    For Each p In Split(names, ",")
        s = Trim$(CStr(p))
        If Len(s) > 0 Then
            If srOk.Exists(s) Then SRL = SRL & "," & s
        End If
    Next
End Function

' Подписи срезов, которые не создались, через запятую
Private Function MissingSlicers() As String
    Dim nm As Variant, s As String
    If srOk Is Nothing Then Exit Function
    For Each nm In Split(CACHES, " ")
        If Not srOk.Exists(CStr(nm)) Then s = s & ", " & SlicerCaption(CStr(nm))
    Next
    If Len(s) > 0 Then MissingSlicers = Mid$(s, 3)
End Function

Private Function SlicerCaption(ByVal nm As String) As String
    Select Case nm
        Case "srPeriod": SlicerCaption = "Последний месяц"
        Case "srWindow": SlicerCaption = "Окно"
        Case "srCompare": SlicerCaption = "Сравнение"
        Case "srUnit": SlicerCaption = "Единица"
        Case "srNet": SlicerCaption = "Сеть"
        Case "srFO": SlicerCaption = "ФО"
        Case "srRegion": SlicerCaption = "Регион"
        Case "srCat": SlicerCaption = "Категория"
        Case Else: SlicerCaption = nm
    End Select
End Function

' Служебные ячейки на скрытом листе настроек. Формулы листов ссылаются на них по именам отч_...
Private Sub BuildControls()
    Dim ws As Object, items As Variant, i As Long, xb As Excel.Workbook
    Set ws = wb.Worksheets(SH_SET)
    Set xb = wb
    items = Array( _
        Array("окно", "Выбранное окно (пусто: все месяцы в фильтре)", "=IFERROR(" & CVK("_Окно", "srWindow") & ","""")"), _
        Array("сравн", "Сравнение", "=IFERROR(" & CVK("_Сравнение", "srCompare") & ",""YA"")"), _
        Array("ед", "Единица", "=IFERROR(" & CVK("_Единица", "srUnit") & ",""руб"")"), _
        Array("масштаб", "Делитель продаж", "=IF(отч_ед=""кг"",1000,1000000)"), _
        Array("ед_подп", "Подпись единицы", "=IF(отч_ед=""кг"",""т"",IF(отч_ед=""шт"",""млн шт"",""млн руб""))"), _
        Array("начало", "Первый месяц окна", "=IFERROR(" & CVK("_Начало окна", "srPeriod,srWindow") & ",0)"), _
        Array("конец", "Последний месяц окна", "=IFERROR(" & CVK("_Конец окна", "srPeriod,srWindow") & ",0)"), _
        Array("с_начало", "Первый месяц сравнения", "=IFERROR(" & CVK("_Начало сравнения", "srPeriod,srWindow,srCompare") & ",0)"), _
        Array("с_конец", "Последний месяц сравнения", "=IFERROR(" & CVK("_Конец сравнения", "srPeriod,srWindow,srCompare") & ",0)"), _
        Array("первый", "Первый месяц в кубе", "=IFERROR(" & CVK("_Первый месяц данных", "") & ",0)"), _
        Array("последний", "Последний месяц в кубе", "=IFERROR(" & CVK("_Последний месяц данных", "") & ",0)"), _
        Array("рынок", "Рынок", "=IFERROR(" & CVK("_Рынок", "srNet,srFO,srRegion") & ","""")"), _
        Array("категория", "Категория", "=IFERROR(" & CVK("_Категория", "srCat") & ","""")"), _
        Array("mat_начало", "Первый месяц MAT по последнему месяцу в кубе", _
              "=INT((INT(отч_последний/100)*12+MOD(отч_последний,100)-12)/12)*100+MOD(INT(отч_последний/100)*12+MOD(отч_последний,100)-12,12)+1"), _
        Array("данные", "Период данных", "=IFERROR(" & FxMon("отч_первый") & "&"" - ""&" & FxMon("отч_последний") & ","""")"), _
        Array("mat", "MAT по последнему месяцу в кубе", "=IFERROR(" & FxMon("отч_mat_начало") & "&"" - ""&" & FxMon("отч_последний") & ","""")"), _
        Array("период", "Период для заголовков", "=IFERROR(IF(отч_окно="""",""Все месяцы в фильтре"",отч_окно)&"" (""&" & _
              FxRange("отч_начало", "отч_конец") & "&"") к ""&отч_сравн&"" (""&" & FxRange("отч_с_начало", "отч_с_конец") & "&"")"","""")"))
    ws.Range("L1").Value = "Служебные ячейки отчёта: формулы листов ссылаются на них по именам " & NAME_PFX & "..."
    ws.Range("L1").Font.Bold = True
    For i = 0 To UBound(items)
        ws.Cells(i + 2, 12).Value = items(i)(1)
        xb.Names.Add CStr(NAME_PFX & items(i)(0)), CStr("='" & SH_SET & "'!$M$" & (i + 2))
    Next
    For i = 0 To UBound(items)
        ws.Cells(i + 2, 13).Formula = items(i)(2)
    Next
    WriteLog "Служебные ячейки отчёта готовы"
End Sub

' Формула CUBEVALUE для меры отчёта: extra - свои аргументы (месяц, категория), slicers - срезы
Private Function CVK(ByVal key As String, ByVal slicers As String, Optional ByVal extra As String = "") As String
    CVK = "CUBEVALUE(""" & CN & """,""[Measures].[" & MN(key) & "]""" & extra & SRL(slicers) & ")"
End Function

' Подпись месяца по коду ГГГГММ: «Oct 2026», как в отчётах компании
Private Function FxMon(ByVal ref As String) As String
    FxMon = "CHOOSE(MOD(" & ref & ",100),""Jan"",""Feb"",""Mar"",""Apr"",""May"",""Jun"",""Jul"",""Aug"",""Sep"",""Oct"",""Nov"",""Dec"")" & _
            "&"" ""&INT(" & ref & "/100)"
End Function

' То же для оси графика: месяц и год в две строки
Private Function FxMonAxis(ByVal ref As String) As String
    FxMonAxis = "CHOOSE(MOD(" & ref & ",100),""Jan"",""Feb"",""Mar"",""Apr"",""May"",""Jun"",""Jul"",""Aug"",""Sep"",""Oct"",""Nov"",""Dec"")" & _
                "&CHAR(10)&INT(" & ref & "/100)"
End Function

' Диапазон месяцев: «Nov 2025 - Oct 2026» или один месяц
Private Function FxRange(ByVal a As String, ByVal b As String) As String
    FxRange = "IF(" & a & "=" & b & "," & FxMon(a) & "," & FxMon(a) & "&"" - ""&" & FxMon(b) & ")"
End Function

'==============================================================================
'  Лист 001: обзор ключевых показателей категорий
'==============================================================================

Private Sub BuildCategories()
    Dim ws As Object, ch As Object, i As Long, keys As Variant, names As Variant
    Set ws = NewSheet(SH_CAT)
    SetGrid ws
    SheetHeader ws, "Обзор ключевых показателей категорий"
    AddSlicerBand ws, "s1"

    Tile ws, 19, 2, 2, "=""Продажи, ""&отч_ед_подп", "Продажи", F_SALES, "Прирост, %", F_GROWTH, True
    Tile ws, 19, 4, 4, "Цена за шт, руб", "Цена за шт", F_PRICE, "Изм. цены за шт, %", F_CHG
    Tile ws, 19, 8, 4, "Цена за кг, руб", "Цена за кг", F_PRICE, "Изм. цены за кг, %", F_CHG
    Tile ws, 19, 12, 4, "Доля Маревен", "Доля Маревен в категории", F_PCT, "Изм. доли Маревен, п.п.", F_PP_GOOD
    Tile ws, 23, 2, 2, "Доля промо", "Доля промо", F_PCT, "Изм. доли промо, п.п.", F_PP
    Tile ws, 23, 4, 4, "Доля продаж по картам", "Доля по картам", F_PCT, "Изм. доли по картам, п.п.", F_PP
    Tile ws, 23, 8, 4, "SKU с продажами", "SKU с продажами", F_INT, "Изм. SKU с продажами", F_DINT
    Tile ws, 23, 12, 4, "TDP, пункты", "TDP", F_TDP, "Изм. TDP, п.", F_DTDP

    ' 13 месяцев по последний месяц окна (скрытые столбцы AA:AL, строки 5-17)
    ws.Range("AA4:AL4").Value = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Подпись", "Продажи", _
                                      "Год назад", "Полка", "Спрос", "Вес", "Цена за кг", "Изменение")
    For i = 0 To 12
        ws.Cells(5 + i, 27).Value = 12 - i
    Next
    ws.Range("AB5:AB17").Formula = "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-AA5"
    ws.Range("AC5:AC17").Formula = "=INT(AB5/12)*100+MOD(AB5,12)+1"
    ws.Range("AD5:AD17").Formula = "=""[Календарь].[Период].&[""&AC5&""]"""
    ws.Range("AE5:AE17").Formula = "=IFERROR(" & FxMonAxis("AC5") & ","""")"
    ' продажи месяца и тот же месяц год назад: без окна мера даёт сумму за месяц
    ws.Range("AF5:AF17").Formula = "=IFERROR(" & CVK("Продажи", TREND_SR, ",AD5") & "/отч_масштаб,NA())"
    ws.Range("AG5:AG17").Formula = "=IFERROR(" & CVK("Продажи, сравнение", TREND_SR, ",AD5") & "/отч_масштаб,NA())"
    ' факторы: окно, которое заканчивается этим месяцем, к сравнению; млн руб
    keys = Array("Вклад полки, руб", "Вклад спроса, руб", "Вклад веса упаковки, руб", "Вклад цены за кг, руб", _
                 "Изменение продаж, руб")
    For i = 0 To 4
        ws.Range(ws.Cells(5, 34 + i), ws.Cells(17, 34 + i)).Formula = "=IFERROR(" & CVK(CStr(keys(i)), DEC_SR, ",AD5") & _
                                                                     "/1000000,NA())"
    Next
    ws.Range("AF5:AK17").NumberFormat = F_CH_NUM
    ws.Range("AL5:AL17").NumberFormat = F_CH_DELTA

    SectionTitle ws, "B27", "=""Продажи по месяцам, ""&отч_ед_подп&"": текущий год и год назад"""
    Set ch = NewChart(ws, "B28:G43")
    AddSeries ch, "Продажи", ws.Range("AF5:AF17"), ws.Range("AE5:AE17")
    AddSeries ch, "Год назад", ws.Range("AG5:AG17"), ws.Range("AE5:AE17")
    StyleLines ch

    SectionTitle ws, "H27", "=""Факторы изменения продаж, млн руб: ""&IF(отч_окно="""",""месяц"",отч_окно)&"" к ""&отч_сравн"
    Set ch = NewChart(ws, "H28:O43")
    names = Array("Полка (TDP)", "Спрос на точку", "Вес упаковки", "Цена за кг", "Изменение продаж")
    For i = 0 To 4
        AddSeries ch, CStr(names(i)), ws.Range(ws.Cells(5, 34 + i), ws.Cells(17, 34 + i)), ws.Range("AE5:AE17")
    Next
    StyleDecomp ch
    With ws.Range("H44")
        .Value = "Столбцы: вклад факторов в изменение продаж. Линия: изменение продаж. Каждый месяц: окно, которое им заканчивается."
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With

    BuildCatTable ws
    ws.Columns("AA:AZ").Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_CAT & "» построен"
End Sub

' Таблица категорий: столбцы в порядке дашборда, вся ПБП первой строкой, категории по убыванию продаж
Private Sub BuildCatTable(ByVal ws As Object)
    Dim cols As Variant, i As Long, r As Long, k As Long, last As Long, mem As String, f As String
    cols = Array( _
        Array("=""Продажи, ""&отч_ед_подп", "Продажи", F_TSALES, True), _
        Array("=""Прирост к ""&отч_сравн", "Прирост, %", F_GROWTH, False), _
        Array("Доля в ПБП", "Доля в ПБП", F_PCT, False), _
        Array("Изм. доли в ПБП, п.п.", "Изм. доли в ПБП, п.п.", F_T_PP_GOOD, False), _
        Array("Доля Маревен", "Доля Маревен в категории", F_PCT, False), _
        Array("Изм. доли Маревен, п.п.", "Изм. доли Маревен, п.п.", F_T_PP_GOOD, False), _
        Array("Цена за шт, руб", "Цена за шт", F_PRICE, False), _
        Array("Изм. цены за шт", "Изм. цены за шт, %", F_CHG, False), _
        Array("Цена за кг, руб", "Цена за кг", F_PRICE, False), _
        Array("Изм. цены за кг", "Изм. цены за кг, %", F_CHG, False), _
        Array("Доля промо", "Доля промо", F_PCT, False), _
        Array("Доля по картам", "Доля по картам", F_PCT, False), _
        Array("SKU с продажами", "SKU с продажами", F_INT, False))
    last = 48 + N_CAT_ROWS
    SectionTitle ws, "B45", "Категории: продажи, доли и цены за окно"
    With ws.Range("B46")
        .Value = "Вся ПБП в выбранных сетях и регионах. Срез «Категория» на таблицу не действует. Порядок по продажам за окно."
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With
    ws.Cells(47, 2).Value = "Категория"
    For i = 0 To UBound(cols)
        If Left$(cols(i)(0), 1) = "=" Then ws.Cells(47, 3 + i).Formula = cols(i)(0) Else ws.Cells(47, 3 + i).Value = cols(i)(0)
    Next

    ' Список категорий и их место по продажам (скрытые столбцы AQ:AS)
    ws.Range("AQ46:AS46").Value = Array("Категория", "Продажи", "Место")
    ws.Range("AQ47").Formula = "=CUBESET(""" & CN & """,""[Продукты].[Категория].[Категория].Members"",""Категории"")"
    ws.Range("AR47").Formula = "=CUBESETCOUNT(AQ47)"
    For k = 1 To N_CAT_ROWS
        r = 48 + k
        ws.Cells(r, 43).Formula = "=IF(" & k & "<=$AR$47,CUBERANKEDMEMBER(""" & CN & """,$AQ$47," & k & "),"""")"
        ws.Cells(r, 44).Formula = "=IF(AQ" & r & "="""","""",IFERROR(" & _
                                  CVK("Продажи", TAB_SR, ",""[Продукты].[Категория].&[""&AQ" & r & "&""]""") & ",0))"
        ws.Cells(r, 45).Formula = "=IF(AR" & r & "="""","""",COUNTIF($AR$49:$AR$" & last & ","">""&AR" & r & _
                                  ")+COUNTIF($AR$49:AR" & r & ",AR" & r & "))"
        ws.Cells(r, 2).Formula = "=IFERROR(INDEX($AQ$49:$AQ$" & last & ",MATCH(" & k & ",$AS$49:$AS$" & last & ",0)),"""")"
    Next

    ' Строка 48: вся ПБП; строки 49 и ниже: категории по месту
    ws.Cells(48, 2).Value = "Вся ПБП"
    For r = 48 To last
        If r = 48 Then mem = "" Else mem = ",""[Продукты].[Категория].&[""&$B" & r & "&""]"""
        For i = 0 To UBound(cols)
            f = CVK(CStr(cols(i)(1)), TAB_SR, mem)
            If cols(i)(3) Then f = f & "/отч_масштаб"
            f = "IFERROR(" & f & ","""")"
            If r > 48 Then f = "IF($B" & r & "="""",""""," & f & ")"
            ws.Cells(r, 3 + i).Formula = "=" & f
            ws.Cells(r, 3 + i).NumberFormat = cols(i)(2)
        Next
    Next

    ' Оформление: шапка, итог ПБП, линии под заполненными строками, столбцы Маревен подсвечены
    With ws.Range(ws.Cells(47, 2), ws.Cells(47, 15))
        .Font.Bold = True
        .Font.Color = C_INK
        .Interior.Color = C_TILE
        .WrapText = True
        .VerticalAlignment = XL_CENTER
        .HorizontalAlignment = XL_CENTER
    End With
    ws.Cells(47, 2).HorizontalAlignment = XL_LEFT
    With ws.Range(ws.Cells(48, 2), ws.Cells(48, 15))
        .Font.Bold = True
        .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_EDGE_BOTTOM).Color = C_INK2
    End With
    ws.Range(ws.Cells(47, 7), ws.Cells(48, 8)).Interior.Color = C_WASH
    On Error Resume Next
    ws.Range("B49").Select
    With ws.Range(ws.Cells(49, 2), ws.Cells(last, 15)).FormatConditions.Add(XL_EXPRESSION, , "=$B49<>""""")
        .Borders(XL_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_BOTTOM).Color = C_GRID
    End With
    ws.Range("G49").Select
    With ws.Range(ws.Cells(49, 7), ws.Cells(last, 8)).FormatConditions.Add(XL_EXPRESSION, , "=$B49<>""""")
        .Interior.Color = C_WASH
    End With
    If Err.Number <> 0 Then WriteLog "Оформление таблицы категорий: " & Err.Description
    On Error GoTo 0
End Sub

'==============================================================================
'  Лист 002: резюме, последний лист отчёта
'==============================================================================

Private Sub BuildSummary()
    Dim ws As Object, pt As Object, ch As Object, th As Variant, i As Long, r As Long
    Set ws = NewSheet(SH_SUM)
    SetGrid ws
    SheetHeader ws, "Резюме: что произошло за период и что это значит для Маревен"
    AddSlicerBand ws, "s2"

    Tile ws, 19, 2, 2, "=""Продажи категории, ""&отч_ед_подп", "Продажи", F_SALES, "Прирост, %", F_GROWTH, True
    Tile ws, 19, 4, 4, "=""Продажи Маревен, ""&отч_ед_подп", "Продажи Маревен", F_SALES, "Прирост Маревен, %", F_GROWTH, True
    Tile ws, 19, 8, 4, "Доля Маревен в категории", "Доля Маревен в категории", F_PCT, "Изм. доли Маревен, п.п.", F_PP_GOOD
    Tile ws, 19, 12, 4, "Индекс цены Маревен, категория = 100", "Индекс цены Маревен", F_IDX, _
         "Изм. индекса цены Маревен, п.", F_DIDX
    Tile ws, 23, 2, 2, "Цена категории за шт, руб", "Цена за шт", F_PRICE, "Изм. цены за шт, %", F_CHG
    Tile ws, 23, 4, 4, "Доля промо в категории", "Доля промо", F_PCT, "Изм. доли промо, п.п.", F_PP
    Tile ws, 23, 8, 4, "Доля промо у Маревен", "Доля промо Маревен", F_PCT, "Изм. доли промо Маревен, п.п.", F_PP
    Tile ws, 23, 12, 4, "Доля продаж по картам", "Доля по картам", F_PCT, "Изм. доли по картам, п.п.", F_PP

    ' Сводная по производителям в скрытых столбцах AA:AD: из неё берутся выигравшие и проигравшие
    Set pt = NewPivot(ws, "AA6", "Производители отчёта")
    pt.ManualUpdate = True
    AddRowField pt, "[Продукты].[" & COL_PROD & "]"
    AddDataField pt, MN("Изм. доли в категории, п.п."), "Изм. доли, п.п. "
    AddDataField pt, MN("Доля в категории"), "Доля в категории "
    AddDataField pt, MN("Продажи"), "Продажи "
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    pt.ManualUpdate = False
    ConnectPivot pt

    ' Пять выигравших, пять проигравших и Маревен, если её нет среди них (AF:AO)
    ws.Range("AF7:AF506").Formula = "=IF(AND(AA7<>"""",ISNUMBER(AB7)),AB7+ROW()/1000000000,"""")"
    ws.Range("AG3").Formula = "=COUNT(AF7:AF506)"
    ws.Range("AH7:AH506").Formula = "=IF(AF7="""","""",COUNTIF($AF$7:$AF$506,"">""&AF7)+1)"
    ws.Range("AI7:AI506").Formula = "=IF(AH7="""","""",IF(OR(AH7<=5,AH7>$AG$3-5,AA7=""" & OWN & """),AH7,""""))"
    For i = 1 To 11
        ws.Cells(6 + i, 36).Value = i
    Next
    ws.Range("AK7:AK17").Formula = "=IFERROR(SMALL($AI$7:$AI$506,AJ7),"""")"
    ws.Range("AL7:AL17").Formula = "=IF(AK7="""","""",INDEX($AA$7:$AA$506,MATCH(AK7,$AH$7:$AH$506,0)))"
    ws.Range("AM7:AM17").Formula = "=IF(AK7="""","""",INDEX($AB$7:$AB$506,MATCH(AK7,$AH$7:$AH$506,0)))"
    ws.Range("AN7:AN17").Formula = "=IF(AL7=""" & OWN & """,ROUND(AM7,3),NA())"
    ws.Range("AO7:AO17").Formula = "=IF(OR(AL7="""",AL7=""" & OWN & """),NA(),ROUND(AM7,3))"
    ws.Range("AN7:AO17").NumberFormat = F_CH_PP

    SectionTitle ws, "B27", "Кто выиграл и кто проиграл долю в категории, п.п."
    Set ch = NewChart(ws, "B28:H43")
    AddSeries ch, "Маревен", ws.Range("AN7:AN17"), ws.Range("AL7:AL17")
    AddSeries ch, "Другие производители", ws.Range("AO7:AO17"), ws.Range("AL7:AL17")
    StyleBars ch, Array(C_ACCENT, C_OTHER)
    With ws.Range("B44")
        .Value = "Пять выигравших и пять проигравших по изменению доли. Маревен показана всегда."
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With

    SectionTitle ws, "I27", "Главное за период"
    th = Array("Рынок: размер, прирост и что его дало (объём или цена).", _
               "Где: сегмент, сеть или ФО с наибольшим вкладом в рост или падение.", _
               "Конкуренты: кто забрал долю и за счёт чего.", _
               "Маревен: доля, её изменение и главный драйвер.", _
               "Риск или возможность: цифра и следующий шаг.")
    For i = 0 To 4
        r = 28 + i * 3
        ws.Cells(r, 9).Value = (i + 1) & ". " & th(i)
        With ws.Range(ws.Cells(r, 9), ws.Cells(r + 1, 15))
            .Merge
            .WrapText = True
            .VerticalAlignment = XL_TOP
            .Font.Italic = True
            .Font.Color = C_MUTED
            .Interior.Color = C_TILE
            .IndentLevel = 1
        End With
    Next
    With ws.Range("I44")
        .Value = "Выводы впишите вместо подсказок. Пересборка отчёта создаёт лист заново, сохраните текст до неё."
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With
    ws.Columns("AA:AZ").Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_SUM & "» построен"
End Sub

'==============================================================================
'  Глоссарий: как считается каждая мера отчёта
'==============================================================================

Private Sub BuildGlossary()
    Dim ws As Object, rules As Variant, it As Variant, i As Long, r As Long, pass As Long
    Set ws = NewSheet(SH_GLOS)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 58
    ws.Columns("D").ColumnWidth = 80
    BackLink ws
    With ws.Range("B2")
        .Value = "Глоссарий показателей"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B3").Value = "Меры отчёта лежат в таблице модели «" & T_REPORT & "». Все цифры листов отчёта берутся из них."
    ws.Range("B3").Font.Color = C_INK2

    rules = Array( _
        "Окно: месяцы, за которые считается показатель. Месяц: выбранный месяц. L3M: три месяца по выбранный. " & _
        "YTD: с января по выбранный. MAT: двенадцать месяцев по выбранный.", _
        "Последний месяц окна выбирается в срезе «Последний месяц». Без выбора берётся последний месяц в данных.", _
        "Сравнение: YA, те же месяцы год назад; PP, столько же месяцев сразу перед окном.", _
        "Без выбора окна (например, если поставить меру в свою сводную таблицу) показатель считается за месяцы " & _
        "в фильтре, как обычная сумма по кубу. Сравнение без выбора: YA.", _
        "Единица (руб, кг, шт) меняет продажи, прирост и доли. Цены, SKU и TDP от единицы не зависят. " & _
        "Меры хранят продажи в рублях, килограммах и штуках; на листах отчёта они переведены в млн руб, тонны и млн шт.", _
        "Цены и доли считаются только через суммы (сумма руб / сумма кг), а не как среднее готовых цен.", _
        "Меры, имя которых начинается с «_», служебные: они возвращают то, что выбрано в срезах, для подписей листов.")
    r = 5
    SectionTitle ws, "B" & r, "Как читать показатели"
    For i = 0 To UBound(rules)
        r = r + 1
        ws.Cells(r, 2).Value = (i + 1) & ". " & rules(i)
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
            .Merge
            .WrapText = True
            .VerticalAlignment = XL_TOP
        End With
        ws.Rows(r).RowHeight = 28
    Next

    For pass = 0 To 1
        r = r + 2
        SectionTitle ws, "B" & r, IIf(pass = 0, "Показатели", "Служебные меры")
        r = r + 1
        ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).Value = Array("Мера в модели", "Что показывает", "Как считается")
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
            .Font.Bold = True
            .Interior.Color = C_TILE
            .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
            .Borders(XL_EDGE_BOTTOM).Color = C_INK2
        End With
        For Each it In gloss
            If CBool(it(3)) = (pass = 1) Then
                r = r + 1
                ws.Cells(r, 2).Value = "'" & MN(CStr(it(0)))
                ws.Cells(r, 3).Value = "'" & it(1)
                ws.Cells(r, 4).Value = "'" & it(2)
                With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
                    .WrapText = True
                    .VerticalAlignment = XL_TOP
                    .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
                    .Borders(XL_EDGE_BOTTOM).Color = C_GRID
                End With
            End If
        Next
    Next
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_GLOS & "» построен"
End Sub

'==============================================================================
'  Проверка: меры отчёта против сумм по месяцам
'==============================================================================

Private Sub BuildChecks()
    Dim ws As Object, i As Long, bridge As String, rub As String, kg As String
    Set ws = NewSheet(SH_CHK)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 70
    ws.Columns("C:E").ColumnWidth = 18
    BackLink ws
    With ws.Range("B2")
        .Value = "Проверка расчётов: меры отчёта против сумм по месяцам"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B3").Value = "Считается при текущих срезах: последний месяц, сеть, ФО, регион, категория. Рубли, допуск 0,5 руб."
    ws.Range("B3").Font.Color = C_INK2

    ' Помесячные продажи за 36 месяцев по последний месяц окна (скрытые столбцы AA:AE)
    rub = ",""[Единица].[Единица].&[руб]"""
    kg = ",""[Единица].[Единица].&[кг]"""
    For i = 0 To 35
        ws.Cells(6 + i, 27).Value = i
    Next
    ws.Range("AB6:AB41").Formula = "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-AA6"
    ws.Range("AC6:AC41").Formula = "=""[Календарь].[Период].&[""&(INT(AB6/12)*100+MOD(AB6,12)+1)&""]"""
    ws.Range("AD6:AD41").Formula = "=N(IFERROR(" & CVK("Продажи", MKT_SR, ",AC6" & rub) & ",0))"
    ws.Range("AE6").Formula = "=N(IFERROR(" & CVK("Продажи", MKT_SR, ",AC6" & kg) & ",0))"

    ws.Range("B5:E5").Value = Array("Проверка", "Мера отчёта", "Сумма по месяцам", "Статус")
    ws.Range("B5:E5").Font.Bold = True
    CheckRow ws, 6, "MAT: окно = 12 последних месяцев", WinCube("Продажи", "MAT", ""), "=SUM(AD6:AD17)", 0.5
    CheckRow ws, 7, "MAT к YA: сравнение = те же 12 месяцев год назад", WinCube("Продажи, сравнение", "MAT", "YA"), _
             "=SUM(AD18:AD29)", 0.5
    CheckRow ws, 8, "L3M к PP: сравнение = 3 месяца перед окном", WinCube("Продажи, сравнение", "L3M", "PP"), "=SUM(AD9:AD11)", 0.5
    CheckRow ws, 9, "YTD: окно = месяцы с января", WinCube("Продажи", "YTD", ""), _
             "=SUMPRODUCT((AA6:AA41<MOD(отч_конец,100))*AD6:AD41)", 0.5
    CheckRow ws, 10, "Месяц: окно = последний месяц", WinCube("Продажи", "Месяц", ""), "=AD6", 0.5
    bridge = "=(N(IFERROR(" & CVK("Вклад полки, руб", ALL_SR) & ",0))+N(IFERROR(" & CVK("Вклад спроса, руб", ALL_SR) & ",0))" & _
             "+N(IFERROR(" & CVK("Вклад веса упаковки, руб", ALL_SR) & ",0))+N(IFERROR(" & CVK("Вклад цены за кг, руб", ALL_SR) & _
             ",0)))/1000000"
    CheckRow ws, 11, "Факторы: полка + спрос + вес + цена = изменение продаж, млн руб", bridge, _
             "=N(IFERROR(" & CVK("Изменение продаж, руб", ALL_SR) & ",0))/1000000", 0.001
    CheckRow ws, 12, "Цена за кг за последний месяц = продажи в руб / продажи в кг, руб/кг", WinCube("Цена за кг", "Месяц", ""), _
             "=IF(AE6>0,AD6/AE6,0)", 0.005
    On Error Resume Next
    With ws.Range("E6:E12").FormatConditions
        .Delete
        With .Add(XL_CELL_VALUE, XL_EQUAL, "=""OK""")
            .Font.Color = C_GOOD
            .Font.Bold = True
        End With
        With .Add(XL_CELL_VALUE, XL_NOT_EQUAL, "=""OK""")
            .Font.Color = C_BAD
            .Font.Bold = True
        End With
    End With
    On Error GoTo 0
    ws.Range("B14").Formula = "=""Итого: ""&COUNTIF(E6:E12,""OK"")&"" из " & N_CHECKS & " проверок OK"""
    ws.Range("B14").Font.Bold = True
    With ws.Range("B16")
        .Value = "Внешняя сверка: в HTML-дашборде с тем же месяцем, окном, сравнением и рынком продажи и прирост " & _
                 "совпадают с плиткой на листе «" & SH_CAT & "»."
        .Font.Color = C_INK2
    End With
    ws.Columns("AA:AE").Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_CHK & "» построен"
End Sub

Private Sub CheckRow(ByVal ws As Object, ByVal r As Long, ByVal label As String, ByVal f1 As String, _
                     ByVal f2 As String, ByVal tol As Double)
    ws.Cells(r, 2).Value = label
    ws.Cells(r, 3).Formula = f1
    ws.Cells(r, 4).Formula = f2
    ws.Cells(r, 5).Formula = "=IF(ABS(C" & r & "-D" & r & ")<=" & Replace(CStr(tol), ",", ".") & ",""OK"",""РАСХОЖДЕНИЕ"")"
    ws.Range(ws.Cells(r, 3), ws.Cells(r, 4)).NumberFormat = IIf(tol < 0.01, "#,##0.000", "#,##0")
End Sub

' Мера за заданное окно и сравнение, в рублях, при текущем месяце и рынке
Private Function WinCube(ByVal key As String, ByVal winName As String, ByVal cmpName As String) As String
    Dim m As String
    m = ",""[Окно].[Окно].&[" & winName & "]"",""[Единица].[Единица].&[руб]"""
    If Len(cmpName) > 0 Then m = m & ",""[Сравнение].[Сравнение].&[" & cmpName & "]"""
    WinCube = "=N(IFERROR(" & CVK(key, "srPeriod," & MKT_SR, m) & ",0))"
End Function

'==============================================================================
'  Master: оглавление в формате компании
'==============================================================================

Private Sub BuildMaster()
    Dim ws As Object, toc As Variant, how As Variant, i As Long, r As Long, r1 As Long, r2 As Long
    Dim g1 As String, g2 As String
    Set ws = NewSheet(SH_MASTER)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 24
    ws.Columns("C").ColumnWidth = 26
    ws.Columns("D").ColumnWidth = 62
    ws.Columns("E").ColumnWidth = 8
    ws.Columns("F").ColumnWidth = 9
    With ws.Range("B1")
        .Value = Date
        .NumberFormat = "dd.mm.yyyy"
        .HorizontalAlignment = XL_LEFT
    End With
    With ws.Range("B2")
        .Value = "ANALYTICAL REPORT"
        .Font.Size = 16
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B4").Value = "КАТЕГОРИЯ:"
    ws.Range("C4").Value = "ПРОДУКЦИЯ БЫСТРОГО ПРИГОТОВЛЕНИЯ"
    ws.Range("B5").Value = "ИСПОЛНИЛ:"
    ws.Range("C5").Value = AUTHOR
    ws.Range("B7").Value = "Источники данных:"
    ws.Range("C7").Value = "данные X5 Dialog"
    ws.Range("B9").Value = "Период:"
    ws.Range("C9").Formula = "=отч_данные"
    ws.Range("B10").Value = "MAT"
    ws.Range("C10").Formula = "=отч_mat"
    ws.Range("C7").Font.Italic = True
    ws.Range("C9:C10").Font.Italic = True

    ' Оглавление: (1) раздел, (2) блок, (3) лист, (4) номер листа, ссылка
    ws.Range("B12:F12").Value = Array("(1)", "(2)", "(3)", "(4)", "Ссылка")
    With ws.Range("B12:F12")
        .Interior.Color = C_RED
        .Font.Color = RGB(255, 255, 255)
        .Font.Bold = True
    End With
    ws.Range("E12:F12").HorizontalAlignment = XL_CENTER
    toc = Array( _
        Array("Аналитические данные", "Категорийный обзор", "Обзор ключевых показателей категорий", 1, SH_CAT), _
        Array("Аналитические данные", "Выводы", "Резюме: что произошло за период и что это значит для Маревен", 2, SH_SUM), _
        Array("Справочно", "", "Глоссарий показателей", 0, SH_GLOS), _
        Array("Справочно", "", "Проверка расчётов", 0, SH_CHK))
    r = 12
    For i = 0 To UBound(toc)
        If toc(i)(0) <> g1 Then
            If Len(g1) > 0 Then
                If Len(g2) > 0 Then BoxRange ws.Range(ws.Cells(r2, 3), ws.Cells(r, 6))
                BoxRange ws.Range(ws.Cells(r1, 2), ws.Cells(r, 6))
            End If
            r = r + 1
            g1 = toc(i)(0)
            g2 = ""
            ws.Cells(r, 2).Value = g1
            r1 = r
        End If
        If toc(i)(1) <> g2 Then
            If Len(g2) > 0 Then BoxRange ws.Range(ws.Cells(r2, 3), ws.Cells(r, 6))
            g2 = toc(i)(1)
            If Len(g2) > 0 Then
                r = r + 1
                ws.Cells(r, 3).Value = g2
                r2 = r
            End If
        End If
        r = r + 1
        ws.Cells(r, 4).Value = toc(i)(2)
        If toc(i)(3) > 0 Then
            ws.Cells(r, 5).Value = toc(i)(3)
            ws.Cells(r, 5).NumberFormat = "000"
        End If
        ws.Cells(r, 5).HorizontalAlignment = XL_CENTER
        ws.Hyperlinks.Add ws.Cells(r, 6), "", "'" & toc(i)(4) & "'!A1", , "link"
        ws.Cells(r, 6).HorizontalAlignment = XL_CENTER
    Next
    If Len(g2) > 0 Then BoxRange ws.Range(ws.Cells(r2, 3), ws.Cells(r, 6))
    BoxRange ws.Range(ws.Cells(r1, 2), ws.Cells(r, 6))

    r = r + 2
    ws.Cells(r, 2).Formula = "=""Проверки расчётов: ""&COUNTIF('" & SH_CHK & "'!E6:E12,""OK"")&"" из " & N_CHECKS & " OK"""
    ws.Cells(r, 2).Font.Bold = True
    r = r + 2
    SectionTitle ws, "B" & r, "Как пользоваться"
    how = Array("Срезы вверху листов общие для всей книги: выбор на одном листе действует на всех.", _
                "Последний месяц: без выбора отчёт строится по последнему месяцу в данных.", _
                "Окно: Месяц, L3M, YTD или MAT. Сравнение: YA (те же месяцы год назад) или PP (столько же месяцев " & _
                "перед окном). После сборки выбраны MAT и YA.", _
                "Если снять выбор в срезе «Окно», показатели считаются за все месяцы, выбранные в срезе «Последний месяц».", _
                "Единица: руб, кг или шт. Продажи показаны в млн руб, тоннах или млн шт, цены всегда в рублях.", _
                "Маревен выделена цветом и стоит на своём месте в рейтингах.", _
                "Обновление данных: Данные -> Обновить всё (или макрос ОбновитьОтчёт), затем лист «" & SH_CHK & "».", _
                "Как считается каждый показатель: лист «" & SH_GLOS & "».")
    For i = 0 To UBound(how)
        r = r + 1
        ws.Cells(r, 2).Value = (i + 1) & ". " & how(i)
    Next
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_MASTER & "» построен"
End Sub

Private Sub BoxRange(ByVal rng As Object)
    Dim e As Variant
    On Error Resume Next
    For Each e In Array(XL_EDGE_LEFT, XL_EDGE_TOP, XL_EDGE_BOTTOM, XL_EDGE_RIGHT)
        With rng.Borders(CLng(e))
            .LineStyle = XL_CONTINUOUS
            .Weight = XL_THIN
            .Color = C_INK2
        End With
    Next
    On Error GoTo 0
End Sub

Private Sub OrderSheets()
    Dim seq As Variant, i As Long
    seq = Array(SH_MASTER, SH_CAT, SH_SUM, SH_GLOS, SH_CHK, SH_LOG)
    On Error Resume Next
    wb.Worksheets(SH_MASTER).Move Before:=wb.Worksheets(1)
    For i = 1 To UBound(seq)
        wb.Worksheets(CStr(seq(i))).Move After:=wb.Worksheets(CStr(seq(i - 1)))
    Next
    If Err.Number <> 0 Then WriteLog "Порядок листов: " & Err.Description
    On Error GoTo 0
End Sub

'==============================================================================
'  Общие элементы листов
'==============================================================================

Private Function NewSheet(ByVal nm As String) As Object
    Dim ws As Object
    On Error Resume Next
    Set ws = wb.Worksheets(nm)
    On Error GoTo 0
    If Not ws Is Nothing Then Err.Raise vbObjectError + 630, , "в книге уже есть лист «" & nm & _
                                        "», созданный не сборщиком. Переименуйте его и запустите сборку снова"
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ws.CustomProperties.Add MARK, "1"
    ws.Cells.Font.Size = 10
    On Error Resume Next
    ws.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 90
    On Error GoTo 0
    Set NewSheet = ws
End Function

' Сетка листов 001 и 002: A поле, B широкий столбец (плитка 1 и названия категорий), C:O по 10
Private Sub SetGrid(ByVal ws As Object)
    Dim r As Long
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 26
    ws.Columns("C:O").ColumnWidth = 10
    ws.Rows(1).RowHeight = 15
    ws.Rows(2).RowHeight = 24
    For r = 3 To 6
        ws.Rows(r).RowHeight = 14
    Next
    ws.Rows(7).RowHeight = 6
    For r = 8 To 17
        ws.Rows(r).RowHeight = 15.6
    Next
    ws.Rows(18).RowHeight = 8
    ws.Rows(19).RowHeight = 14
    ws.Rows(20).RowHeight = 28
    ws.Rows(21).RowHeight = 14
    ws.Rows(22).RowHeight = 8
    ws.Rows(23).RowHeight = 14
    ws.Rows(24).RowHeight = 28
    ws.Rows(25).RowHeight = 14
    ws.Rows(26).RowHeight = 10
    ws.Rows(27).RowHeight = 18
    ws.Rows(47).RowHeight = 30
End Sub

' Ссылка на оглавление, как в отчётах компании
Private Sub BackLink(ByVal ws As Object)
    ws.Hyperlinks.Add ws.Range("B1"), "", "'" & SH_MASTER & "'!A1", , "back to master"
    ws.Range("B1").Font.Size = 9
End Sub

' Шапка листа в формате компании: название, категория, период, рынок, единицы
Private Sub SheetHeader(ByVal ws As Object, ByVal title As String)
    BackLink ws
    With ws.Range("B2")
        .Value = title
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B3").Formula = "=""КАТЕГОРИЯ: ""&отч_категория"
    ws.Range("B4").Formula = "=""ПЕРИОД: ""&отч_период"
    ws.Range("B5").Formula = "=""РЫНОК: X5 Dialog, ""&отч_рынок"
    ws.Range("B6").Formula = "=""ЕДИНИЦЫ: продажи в ""&отч_ед_подп&"", цены в руб, доли в %"""
    ws.Range("B3:B6").Font.Color = C_INK2
End Sub

Private Sub SectionTitle(ByVal ws As Object, ByVal addr As String, ByVal text As String)
    With ws.Range(addr)
        If Left$(text, 1) = "=" Then .Formula = text Else .Value = text
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = C_INK
    End With
End Sub

' Плитка: подпись, значение за окно и изменение к сравнению
Private Sub Tile(ByVal ws As Object, ByVal r As Long, ByVal c1 As Long, ByVal nCols As Long, ByVal label As String, _
                 ByVal valKey As String, ByVal valFmt As String, ByVal dKey As String, ByVal dFmt As String, _
                 Optional ByVal scaled As Boolean = False)
    Dim c2 As Long, f As String
    c2 = c1 + nCols - 1
    With ws.Cells(r, c1)
        If Left$(label, 1) = "=" Then .Formula = label Else .Value = label
        .Font.Size = 9
        .Font.Color = C_INK2
    End With
    f = CVK(valKey, ALL_SR)
    If scaled Then f = f & "/отч_масштаб"
    With ws.Cells(r + 1, c1)
        .Formula = "=IFERROR(" & f & ",""-"")"
        .NumberFormat = valFmt
        .Font.Size = 18
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    With ws.Cells(r + 2, c1)
        .Formula = "=IFERROR(" & CVK(dKey, ALL_SR) & ","""")"
        .NumberFormat = dFmt
        .Font.Size = 9
        .Font.Color = C_INK2
    End With
    With ws.Range(ws.Cells(r, c1), ws.Cells(r + 2, c2))
        .Interior.Color = C_TILE
        .HorizontalAlignment = XL_LEFT
        .IndentLevel = 1
    End With
    ws.Range(ws.Cells(r, c1), ws.Cells(r, c2)).Merge
    ws.Range(ws.Cells(r + 1, c1), ws.Cells(r + 1, c2)).Merge
    ws.Range(ws.Cells(r + 2, c1), ws.Cells(r + 2, c2)).Merge
    With ws.Range(ws.Cells(r, c1), ws.Cells(r + 2, c1)).Borders(XL_EDGE_LEFT)
        .LineStyle = XL_CONTINUOUS
        .Weight = XL_THICK
        .Color = RGB(255, 255, 255)
    End With
End Sub

'==============================================================================
'  Сводные
'==============================================================================

Private Function NewPivot(ByVal ws As Object, ByVal addr As String, ByVal nm As String) As Object
    Dim pc As Object
    Set pc = wb.PivotCaches.Create(XL_EXTERNAL, wb.Connections(CN), XL_PT_V15)
    Set NewPivot = pc.CreatePivotTable(ws.Range(addr), nm, , XL_PT_V15)
End Function

Private Sub AddRowField(ByVal pt As Object, ByVal fld As String)
    Dim d As String
    On Error GoTo NoField
    With pt.CubeFields(fld)
        .Orientation = XL_ROW_FIELD
        .Position = 1
    End With
    Exit Sub
NoField:
    d = Err.Description
    Err.Raise vbObjectError + 640, , "поле " & fld & " не встало в сводную (" & d & "). Если столбец скрыт " & _
        "в Power Pivot, покажите его: правый клик по столбцу > Показать в клиентских средствах"
End Sub

Private Sub AddDataField(ByVal pt As Object, ByVal measure As String, ByVal caption As String, _
                         Optional ByVal fmt As String = "")
    Dim f As Object
    Set f = pt.AddDataField(pt.CubeFields("[Measures].[" & measure & "]"))
    On Error Resume Next
    f.Caption = caption
    If Err.Number <> 0 Then WriteLog "Подпись столбца «" & Trim$(caption) & "» не применилась: " & Err.Description
    Err.Clear
    If Len(fmt) > 0 Then f.NumberFormat = fmt
    If Err.Number <> 0 Then WriteLog "Формат столбца «" & Trim$(caption) & "» не применился: " & Err.Description
    On Error GoTo 0
End Sub

Private Sub StylePivot(ByVal pt As Object)
    On Error Resume Next
    pt.RowAxisLayout XL_TABULAR
    pt.TableStyle2 = "PivotStyleLight1"
    pt.ShowTableStyleRowStripes = False
    pt.HasAutoFormat = False
    pt.GrandTotalName = "Итого"
    On Error GoTo 0
End Sub

'==============================================================================
'  Графики. Числа в подписях и на осях берут формат исходных ячеек,
'  поэтому показываются одинаково в русском и английском Excel.
'==============================================================================

Private Function NewChart(ByVal ws As Object, ByVal area As String) As Object
    Dim rng As Object, co As Object
    Set rng = ws.Range(area)
    Set co = ws.ChartObjects.Add(rng.Left, rng.Top, rng.Width, rng.Height)
    On Error Resume Next
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .PlotVisibleOnly = False
        .HasTitle = False
        .ChartArea.Format.Line.Visible = MSO_FALSE
        .ChartArea.Font.Size = 9
        .ChartArea.Font.Color = C_INK2
    End With
    If Err.Number <> 0 Then WriteLog "Оформление графика: " & Err.Description
    On Error GoTo 0
    Set NewChart = co.Chart
End Function

Private Sub AddSeries(ByVal ch As Object, ByVal nm As String, ByVal vals As Object, ByVal cats As Object)
    ' Ряд ссылается на диапазон. Если Excel не примет диапазон, ряд задаётся формулой =SERIES(...).
    Dim s As Object
    On Error Resume Next
    Set s = ch.SeriesCollection.NewSeries
    s.Name = nm
    s.Values = vals
    s.XValues = cats
    If Err.Number <> 0 Then
        Err.Clear
        s.Formula = "=SERIES(""" & nm & """," & RefA1(cats) & "," & RefA1(vals) & "," & ch.SeriesCollection.Count & ")"
        If Err.Number <> 0 Then Warn "Ряд «" & nm & "» графика не задался: " & Err.Description
    End If
    On Error GoTo 0
End Sub

Private Function RefA1(ByVal rng As Object) As String
    RefA1 = "'" & Replace(rng.Worksheet.Name, "'", "''") & "'!" & rng.Address
End Function

' Линии: продажи цветом, год назад серым пунктиром
Private Sub StyleLines(ByVal ch As Object)
    On Error Resume Next
    ch.ChartType = XL_LINE
    With ch.SeriesCollection(1).Format.Line
        .ForeColor.RGB = C_ACCENT
        .Weight = 2.25
    End With
    With ch.SeriesCollection(2).Format.Line
        .ForeColor.RGB = C_MUTED
        .Weight = 1.5
        .DashStyle = MSO_DASH
    End With
    With ch.Axes(XL_VALUE)
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .TickLabels.NumberFormatLinked = True
        .Format.Line.Visible = MSO_FALSE
    End With
    With ch.Axes(XL_CATEGORY)
        .TickLabelSpacing = 1
        .Format.Line.ForeColor.RGB = C_GRID
    End With
    ch.HasLegend = True
    ch.Legend.Position = XL_TOP
    If Err.Number <> 0 Then WriteLog "Оформление линейного графика: " & Err.Description
    On Error GoTo 0
End Sub

' Факторы по месяцам: вклады столбцами с накоплением, изменение продаж линией с подписями
Private Sub StyleDecomp(ByVal ch As Object)
    Dim i As Long, colors As Variant
    colors = Array(C_ACCENT, C_S2, C_S3, C_S4)
    On Error Resume Next
    ch.ChartType = XL_COL_STACKED
    ch.ChartGroups(1).GapWidth = 60
    ch.ChartGroups(1).Overlap = 100
    For i = 1 To 4
        ch.SeriesCollection(i).Format.Fill.ForeColor.RGB = colors(i - 1)
        ch.SeriesCollection(i).Format.Line.Visible = MSO_FALSE
    Next
    With ch.SeriesCollection(5)
        .ChartType = XL_LINE_MARKERS
        .Format.Line.ForeColor.RGB = C_INK
        .Format.Line.Weight = 2
        .MarkerStyle = XL_MARKER_CIRCLE
        .MarkerSize = 5
        .MarkerBackgroundColor = C_INK
        .MarkerForegroundColor = C_INK
        .HasDataLabels = True
        .DataLabels.NumberFormatLinked = True
        .DataLabels.Position = XL_LABEL_ABOVE
        .DataLabels.Font.Size = 8
        .DataLabels.Font.Color = C_INK
    End With
    With ch.Axes(XL_VALUE)
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .TickLabels.NumberFormatLinked = True
        .Format.Line.Visible = MSO_FALSE
    End With
    With ch.Axes(XL_CATEGORY)
        .TickLabelPosition = XL_TICK_LOW
        .TickLabelSpacing = 1
        .Format.Line.ForeColor.RGB = C_GRID
    End With
    ch.HasLegend = True
    ch.Legend.Position = XL_BOTTOM
    If Err.Number <> 0 Then WriteLog "Оформление графика факторов: " & Err.Description
    On Error GoTo 0
End Sub

' Горизонтальные столбцы от нуля: ряды накладываются, пустые ячейки не рисуются
Private Sub StyleBars(ByVal ch As Object, ByVal colors As Variant)
    Dim i As Long, s As Object
    On Error Resume Next
    ch.ChartType = XL_BAR
    ch.ChartGroups(1).Overlap = 100
    ch.ChartGroups(1).GapWidth = 50
    For i = 1 To ch.SeriesCollection.Count
        Set s = ch.SeriesCollection(i)
        s.Format.Fill.ForeColor.RGB = colors(i - 1)
        s.HasDataLabels = True
        s.DataLabels.NumberFormatLinked = True
        s.DataLabels.Position = XL_LABEL_OUT
        s.DataLabels.Font.Size = 8
    Next
    With ch.Axes(XL_CATEGORY)
        .ReversePlotOrder = True
        .TickLabelPosition = XL_TICK_LOW
        .Format.Line.Visible = MSO_FALSE
    End With
    With ch.Axes(XL_VALUE)
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .TickLabels.NumberFormatLinked = True
        .Format.Line.Visible = MSO_FALSE
    End With
    ch.HasLegend = True
    ch.Legend.Position = XL_TOP
    If Err.Number <> 0 Then WriteLog "Оформление столбчатого графика: " & Err.Description
    On Error GoTo 0
End Sub
