Attribute VB_Name = "X5Report"
'==============================================================================
'  X5 Dialog: сборщик отчёта на модели куба
'  Версия 0.13.2, месячный куб. Листы: Master (оглавление), 001 (обзор категорий),
'  002 (сети и регионы), 003 (сегменты: вид упаковки, внешние параметры, вес),
'  004 (производители), 005 (бренды и линии), 006 (промо), 007 (продажи по картам лояльности),
'  008 (ABC и XYZ), 009 (резюме), «Глоссарий» и «Проверка».
'
'  Как запустить
'    1. Откройте файл куба (X5_Cube_monthly.xlsx) и книгу со сборщиком.
'    2. Перейдите в файл куба и запустите макрос СобратьОтчёт (Вид > Макросы).
'       Сначала сборщик сам перечитывает файлы куба (как Данные > Обновить всё) и пишет
'       сводку модели за последние месяцы: те же цифры, что в блоке [monthly] build_report.txt.
'
'  Что делает сборщик
'    - Добавляет в модель таблицы выбора «Окно», «Сравнение», «Единица» и таблицу
'      «Отчёт», к которой привязаны меры отчёта.
'    - Строит листы: срезы (сверху период и рынок, справа панель «Продукт»), плитки, графики,
'      таблицы, сводные с раскрытием до SKU, глоссарий и проверку.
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
Private Const SH_GEO As String = "002"
Private Const SH_SEG As String = "003"
Private Const SH_MFR As String = "004"
Private Const SH_BRD As String = "005"
Private Const SH_PROMO As String = "006"
Private Const SH_LOYAL As String = "007"
Private Const SH_ABC As String = "008"
Private Const SH_SUM As String = "009"
Private Const SH_GLOS As String = "Глоссарий"
Private Const SH_CHK As String = "Проверка"
Private Const MARK As String = "x5report"                        ' метка листов сборщика
' Срезы рынка видят все листы, срезы продукта стоят в панели справа на каждом листе
Private Const CACHES_MKT As String = "srPeriod srWindow srCompare srUnit srNet srFO srRegion srCat"
Private Const CACHES_PROD As String = "srMfr srBrand srLine srOrigin srCook"
Private Const CACHES As String = "srPeriod srWindow srCompare srUnit srNet srFO srRegion srCat srMfr srBrand srLine srOrigin srCook"
Private Const NAME_PFX As String = "отч_"                         ' имена служебных ячеек отчёта
Private Const N_CHECKS As Long = 22
' Порог «стабильно» для изменения доли: на экране с ±0,3 п.п. изменение окрашено, меньше - серое. Внутри 0.25,
' потому что 0,25 на экране уже 0,3. Строка - для формул и форматов (английская запись, не зависит от языка
' Excel), целое (порог * 100) - для условного форматирования, где запятая или точка зависит от языка
Private Const SHARE_FLAT As String = "0.25"
Private Const SHARE_FLAT_X100 As Long = 25
Private Const N_CAT_ROWS As Long = 20                            ' строк категорий в таблице листа 001
Private Const CAT_TOP As Long = 72                               ' лист 001: заголовок таблицы категорий
Private Const OLD_PSEG As String = "Ценовой_сегмент"             ' таблица версии 0.3, сборщик её удаляет
' Факторы по месяцам на листе 001 всегда MAT к YA: каждый месяц - MAT, который им заканчивается, к тем же
' 12 месяцам год назад. Окно и сравнение заданы членами куба, а не срезами
Private Const DEC_WIN As String = ",""[Окно].[Окно].&[MAT]"",""[Сравнение].[Сравнение].&[YA]"""
Private Const MAT_START As String = "(INT((INT(отч_конец/100)*12+MOD(отч_конец,100)-12)/12)*100+" & _
                                    "MOD(INT(отч_конец/100)*12+MOD(отч_конец,100)-12,12)+1)"
' Сравнение, заданное членом куба: два года назад (графики по месяцам)
Private Const CMP_2YA As String = ",""[Сравнение].[Сравнение].&[2YA]"""
Private Const COL_PACK As String = "Вид упаковки"                ' столбцы «Продукты» для листа сегментов
Private Const COL_PARAM As String = "Внешние параметры"          ' консистенция бульонов, вид лапши
Private Const COL_WEIGHT As String = "Вес (интерв.)"
Private Const COL_BRAND As String = "Бренд (корректный)"          ' лист 005: бренд и продуктовая линия
Private Const COL_LINE As String = "Продуктовая линия"
Private Const COL_SKU As String = "Название"                      ' SKU в сводных листов 004-007
Private Const COL_ORIGIN As String = "Происхождение"              ' срезы продукта для лапши и Азии
Private Const COL_COOK As String = "Способ приготовления"
' Лист 002: таблица = заголовок (TOP), пояснение, шапка, «Итого», N строк; затем 2 пустые строки
Private Const GEO_NET_TOP As Long = 46
Private Const GEO_FO_TOP As Long = 56
Private Const GEO_REG_TOP As Long = 71
Private Const N_NET_ROWS As Long = 5
Private Const N_FO_ROWS As Long = 10
Private Const N_REG_ROWS As Long = 90
Private Const DRILL_TOP As Long = 67            ' листы 004-007: заголовок сводной с раскрытием до SKU
' Лист 002, скрытые столбцы. Сводные начинаются в строке 6, расчёты по их строкам идут до HLP_LAST
Private Const GC_NET As Long = 27               ' AA:AF сводная по сетям
Private Const GC_FO As Long = 34                ' AH:AM сводная по ФО
Private Const GC_REG As Long = 41               ' AO:AT сводная по регионам
Private Const GC_RANK As Long = 48              ' AV:BA места строк сводных по продажам, по два столбца
Private Const GC_ROW As Long = 55               ' BC:BH строки таблиц: позиция в сводной и значения
Private Const GC_TOT As Long = 62               ' BJ:BN итоги выбранного рынка (строка 3)
Private Const GC_CH1 As Long = 68               ' BP:BX график вкладов регионов в прирост категории
Private Const GC_CH2 As Long = 78               ' BZ:CH график вкладов регионов в изменение доли Маревен
Private Const HLP_LAST As Long = 306
Private Const SM_COL As Long = 90               ' лист 003: CL:CZ доли видов упаковки по месяцам
' Листы 006 и 007, скрытые столбцы. Сводные начинаются в строке 6, расчёты по их строкам идут до HLP_LAST
Private Const PC_MFR As Long = 27               ' AA:AF сводная по производителям (вся категория)
Private Const PC_NET As Long = 51               ' AY:BC сводная по сетям (выбранное в срезах продукта)
Private Const PC_RANK As Long = 56              ' BD:BG места производителей, признак и продажи Маревен
Private Const PC_NRANK As Long = 65             ' BM:BN места сетей
Private Const PC_CH As Long = 93                ' CO:CU график производителей: категория и 11 мест, строки 6-17
Private Const PC_NCH As Long = 101              ' CW:CZ график сетей: 5 мест, строки 6-10
Private Const PC_MON As Long = 106              ' DB:DK доли за 12 месяцев, год и два года назад; на 006 DB:DM строки 20-43: промо за 24 MAT
Private Const SG_DRV_PACK As Long = 110         ' DF:DH лист 003: сводная «вид упаковки - продуктовая линия»
Private Const SG_DRV_PRM As Long = 114          ' DJ:DL сводная «внешние параметры - продуктовая линия»
Private Const SG_PRM_TOP As Long = 118          ' DN:DO внешние параметры по продажам
Private Const SG_DRV As Long = 121              ' DQ:DS сегменты блоков «кто двигает»: имя, число растущих и падающих линий
Private Const DRV_TOP As Long = 49              ' лист 003: шапка первого блока «кто двигает», второго на 10 ниже
' Сводные «сегмент - линия» блоков «кто двигает» перечисляют все сегменты и все линии (сотни строк), поэтому
' читаются до своей границы, а не до HLP_LAST. Длиннее - замечание в журнале и расхождение в проверках 18-19.
Private Const DRV_LAST As Long = 10006
Private Const PC_GH As Long = 121               ' DQ:DX контуры периода сравнения: производители DQ:DR, сети DT:DX
' Сводные листов 004-007 с раскрытием до SKU: набор столбцов
Private Const DR_MAIN As Long = 0               ' 004 и 005: продажи, доли, вклад, цены, промо, SKU
Private Const DR_PROMO As Long = 1              ' 006: доля промо, промо-давление, цены и скидка
Private Const DR_LOYAL As Long = 2              ' 007: доля продаж по картам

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
Private Const XL_COL_STACKED100 As Long = 53   ' xlColumnStacked100
Private Const XL_CATEGORY As Long = 1          ' xlCategory
Private Const XL_VALUE As Long = 2             ' xlValue
Private Const XL_LEFT As Long = -4131          ' xlLeft
Private Const XL_RIGHT As Long = -4152          ' xlRight
Private Const XL_CENTER As Long = -4108        ' xlCenter
Private Const XL_TOP As Long = -4160           ' xlTop и xlLegendPositionTop
Private Const XL_BOTTOM As Long = -4107        ' xlBottom и xlLegendPositionBottom
Private Const XL_TICK_LOW As Long = -4134      ' xlTickLabelPositionLow
Private Const XL_LABEL_OUT As Long = 2         ' xlLabelPositionOutsideEnd
Private Const XL_LABEL_ABOVE As Long = 0       ' xlLabelPositionAbove
Private Const XL_LABEL_RIGHT As Long = -4152   ' xlLabelPositionRight
Private Const XL_LABEL_LEFT As Long = -4131    ' xlLabelPositionLeft
Private Const XL_REPEAT_LABELS As Long = 2      ' xlRepeatLabels
Private Const XL_MARKER_CIRCLE As Long = 8     ' xlMarkerStyleCircle
Private Const XL_MARKER_NONE As Long = -4142   ' xlMarkerStyleNone
Private Const XL_TICK_NONE As Long = -4142     ' xlTickLabelPositionNone
Private Const XL_XY_SCATTER As Long = -4169    ' xlXYScatter: точки без линий
Private Const XL_DIR_X As Long = -4168         ' xlX: планки погрешности по горизонтали (только точечный график)
Private Const XL_EB_BOTH As Long = 1           ' xlErrorBarIncludeBoth
Private Const XL_EB_CUSTOM As Long = -4114     ' xlErrorBarTypeCustom: длины планок из ячеек
Private Const XL_NO_CAP As Long = 2            ' xlNoCap
Private Const XL_SCOPE_FIELDS As Long = 1      ' xlFieldsScope: правило на поле сводной, переживает её обновление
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
Private Const XL_COMPACT As Long = 0           ' xlCompactRow
Private Const XL_DESCENDING As Long = 2        ' xlDescending
Private Const XL_CV_NUMBER As Long = 0         ' xlConditionValueNumber
Private Const XL_CV_LOWEST As Long = 1         ' xlConditionValueLowestValue
Private Const XL_CV_HIGHEST As Long = 2        ' xlConditionValueHighestValue
Private Const MSO_FALSE As Long = 0            ' msoFalse
Private Const MSO_TRUE As Long = -1            ' msoTrue
Private Const C_CAT As Long = &H848A8C         ' категория на графиках с контуром сравнения: светлее, чтобы контур был виден
Private Const MSO_DASH As Long = 4             ' msoLineDash
Private Const MSO_ROUND_DOT As Long = 3        ' msoLineRoundDot
Private Const MSO_CF_RANGE As Long = 7         ' msoChartFieldRange: подписи данных из ячеек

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
Private subStep As String                ' операция внутри шага сборки, попадает в сообщение об остановке
Private passLines As Collection          ' сводка модели за последние месяцы: для листа «Проверка»
Private passNote As String               ' когда обновлена модель и что не обновилось: для листа «Проверка»
Private ALL_SR As String, TAB_SR As String, MKT_SR As String, TREND_SR As String
Private ALLP_SR As String, MKTP_SR As String, TRENDP_SR As String
Private PROD_SR As String                ' срезы продукта через запятую: производитель, бренд, линия, происхождение, способ
Private F_SALES As String, F_TSALES As String, F_GROWTH As String, F_CHG As String, F_PCT As String
Private F_PP_GOOD As String, F_PP As String, F_T_PP_GOOD As String, F_PRICE As String, F_INT As String
Private F_DINT As String, F_IDX As String, F_DIDX As String, F_TDP As String, F_DTDP As String, F_DTDP_GOOD As String
Private F_TDP_ND As String, F_DRV As String, F_ABC_SKU As String, F_ABC_SALES As String
Private F_ABC_SHARE As String
Private F_SKU1 As String, F_DSKU_GOOD As String, F_T_DSKU_GOOD As String   ' среднее число SKU в магазине
Private F_CH_NUM As String, F_CH_DELTA As String, F_CH_PP As String, F_CH_DELTA1 As String
Private C_ACCENT As Long, C_OTHER As Long, C_WASH As Long, C_GOOD As Long, C_BAD As Long
Private C_INK As Long, C_INK2 As Long, C_MUTED As Long, C_GRID As Long, C_TILE As Long
Private C_S2 As Long, C_S3 As Long, C_S4 As Long, C_S5 As Long, C_S6 As Long, C_S7 As Long, C_RED As Long
Private F_T_PP As String, F_T_PP2 As String, F_T_PP2_GOOD As String, F_PP2_GOOD As String, F_CH_PP2 As String
Private PACK_COLORS As Variant
Private MFR_COLORS As Variant
Private C_HEAT_NEG As Long, C_HEAT_POS As Long, C_HEAT_SHARE As Long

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
    stepName = "журнал": subStep = "": StartLog
    stepName = "проверка модели": subStep = "": CheckModel
    stepName = "обновление модели": subStep = "": RefreshModel
    stepName = "сводка модели": subStep = "": ModelPassport
    stepName = "удаление прошлой сборки": subStep = "": RemoveOldBuild
    stepName = "таблицы выбора": subStep = "": BuildSettings
    stepName = "меры": subStep = "": BuildMeasures
    stepName = "проверка мер": subStep = "": ProbeMeasures
    stepName = "срезы": subStep = "": BuildSlicers
    stepName = "служебные ячейки": subStep = "": BuildControls
    stepName = "лист «" & SH_CAT & "»": subStep = "": BuildCategories
    stepName = "лист «" & SH_GEO & "»": subStep = "": BuildGeo
    stepName = "лист «" & SH_SEG & "»": subStep = "": BuildSegments
    stepName = "лист «" & SH_MFR & "»": subStep = "": BuildMakers
    stepName = "лист «" & SH_BRD & "»": subStep = "": BuildBrands
    stepName = "лист «" & SH_PROMO & "»": subStep = "": BuildPromo
    stepName = "лист «" & SH_LOYAL & "»": subStep = "": BuildLoyal
    stepName = "лист «" & SH_ABC & "»": subStep = "": BuildAbc
    stepName = "лист «" & SH_SUM & "»": subStep = "": BuildSummary
    stepName = "лист «" & SH_GLOS & "»": subStep = "": BuildGlossary
    stepName = "лист «" & SH_CHK & "»": subStep = "": BuildChecks
    stepName = "лист «" & SH_MASTER & "»": subStep = "": BuildMaster
    stepName = "порядок листов": subStep = "": OrderSheets
    stepName = "расчёт формул": subStep = ""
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
    failMsg = "Сборка остановилась на шаге «" & stepName & IIf(Len(subStep) > 0, ", " & subStep, "") & "»: " & _
              Err.Description
    Resume Finish
End Sub

' Обновляет данные без пересборки листов: модель из файлов куба так же, как сборка (по подключениям и с
' ожиданием), сводные, все формулы и сводку модели на листе «Проверка», потом показывает итог проверок. Срезы
' и вид листов остаются. «Данные -> Обновить всё» обновляет подключения в фоне: формулы и сводные досчитываются
' уже после него, а сводка модели на «Проверке» остаётся от сборки
Public Sub ОбновитьОтчёт()
    Dim n As Long, calcMode As Long, ok As Boolean, failMsg As String, wsChk As Object
    If Not PickWorkbook() Then Exit Sub
    InitConsts
    On Error Resume Next
    Set wsChk = wb.Worksheets(SH_CHK)
    On Error GoTo 0
    If wsChk Is Nothing Then
        MsgBox "В книге «" & wb.Name & "» нет собранного отчёта (листа «" & SH_CHK & "»): запустите СобратьОтчёт.", _
               vbExclamation, "Отчёт X5"
        Exit Sub
    End If
    calcMode = Application.Calculation
    On Error GoTo Fail
    Application.ScreenUpdating = False
    Application.Calculation = XL_CALC_MANUAL
    StartLog "Журнал обновления отчёта"
    RefreshModel
    ModelPassport
    RefreshPivots
    WriteLog "Считаю формулы отчёта"
    Application.Calculation = calcMode
    Application.CalculateFull
    Application.CalculateUntilAsyncQueriesDone
    WritePassport wsChk
    ok = True
Finish:
    On Error Resume Next
    Application.Calculation = calcMode
    Application.ScreenUpdating = True
    Application.StatusBar = False
    If ok Then
        wb.Worksheets(SH_MASTER).Range("B1").Value = Date
        n = CountOk()
        WriteLog "Готово. Проверки: " & n & " из " & N_CHECKS & " OK. Замечаний: " & warnCount & "."
        If warnCount = 0 Then wsLog.Visible = XL_SHEET_HIDDEN
        MsgBox "Модель и отчёт обновлены. Проверки: " & n & " из " & N_CHECKS & " OK (лист «" & SH_CHK & "»)." & _
               IIf(warnCount > 0, vbLf & vbLf & "Замечаний: " & warnCount & ", они на листе «" & SH_LOG & "».", ""), _
               IIf(n = N_CHECKS And warnCount = 0, vbInformation, vbExclamation), "Отчёт X5"
    Else
        WriteLog failMsg
        If Not wsLog Is Nothing Then
            wsLog.Visible = XL_SHEET_VISIBLE
            wsLog.Activate
        End If
        MsgBox failMsg & vbLf & vbLf & "Подробности на листе «" & SH_LOG & "».", vbCritical, "Отчёт X5"
    End If
    Exit Sub
Fail:
    failMsg = "Обновление остановилось" & IIf(Len(subStep) > 0, " на «" & subStep & "»", "") & ": " & Err.Description
    Resume Finish
End Sub

' Сводные отчёта перечитывают модель после её обновления: каждый кэш сводных один раз, ошибки в журнал
Private Sub RefreshPivots()
    Dim pc As Object, n As Long, e As String
    Status "Обновляю сводные"
    On Error Resume Next
    For Each pc In wb.PivotCaches
        Err.Clear
        pc.Refresh
        If Err.Number <> 0 Then
            e = e & "; " & Err.Description
        Else
            n = n + 1
        End If
    Next
    Err.Clear
    On Error GoTo 0
    If Len(e) > 0 Then
        Warn "Не все сводные обновились (обновлено " & n & "): " & Mid$(e, 3)
    Else
        WriteLog "Сводные обновлены: " & n
    End If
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
    For Each nm In Array("Окно", "Сравнение", "Единица", OLD_PSEG, T_REPORT, "ABC", "XYZ")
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
    Set passLines = New Collection
    passNote = ""
    scWay = 0
    warnCount = 0
    ' какие срезы действуют на формулы: плитки, таблица категорий (без среза категории), рынок, тренд.
    ' Факторы по месяцам берут срезы рынка (MKT_SR), окно и сравнение у них свои (DEC_WIN).
    ALL_SR = "srPeriod,srWindow,srCompare,srUnit,srNet,srFO,srRegion,srCat"
    TAB_SR = "srPeriod,srWindow,srCompare,srUnit,srNet,srFO,srRegion"
    MKT_SR = "srNet,srFO,srRegion,srCat"
    TREND_SR = "srUnit,srNet,srFO,srRegion,srCat"
    ' те же списки со срезами продукта (производитель, бренд, линия, происхождение, способ приготовления):
    ' так считается выбранное в панели. Без них считается вся выбранная категория (плитки и графики листов 004
    ' и 005, производители на 006-008). Срез, которого нет в модели, SRL пропускает
    PROD_SR = "srMfr,srBrand,srLine,srOrigin,srCook"
    ALLP_SR = ALL_SR & "," & PROD_SR
    MKTP_SR = MKT_SR & "," & PROD_SR
    TRENDP_SR = TREND_SR & "," & PROD_SR
    ' форматы ячеек (английские коды для Range.NumberFormat): знак и цвет вместо стрелок
    F_SALES = "#,##0.0"
    F_TSALES = "[>=100]#,##0;#,##0.0"
    ' прирост от 1000% (почти нулевая база год назад) показывается как «>+999%»
    F_GROWTH = "[Color10][>=10]" & Q & ">+999%" & Q & ";[Red][<0]-0.0%;[Color10]+0.0%"
    F_CHG = "+0.0%;-0.0%;0.0%"
    F_PCT = "0.0%"
    ' изменение доли: зелёным с +0,3, красным с -0,3, остальное серым (стабильно). В третьей секции Excel сам ставит
    ' минус у отрицательных, во второй (с условием) - нет, поэтому минус там написан явно
    F_PP_GOOD = "[Color10][>=" & SHARE_FLAT & "]+0.0" & Q & " п.п." & Q & ";[Red][<=-" & SHARE_FLAT & "]-0.0" & Q & _
                " п.п." & Q & ";[Color16]0.0" & Q & " п.п." & Q
    F_PP = "+0.0" & Q & " п.п." & Q & ";-0.0" & Q & " п.п." & Q & ";0.0" & Q & " п.п." & Q
    F_T_PP_GOOD = "[Color10][>=" & SHARE_FLAT & "]+0.0;[Red][<=-" & SHARE_FLAT & "]-0.0;[Color16]0.0"
    F_PRICE = "#,##0.00"
    F_INT = "#,##0"
    F_DINT = "+#,##0;-#,##0;0"
    F_IDX = "0"
    F_DIDX = "+0.0;-0.0;0.0"
    F_TDP = "#,##0"
    F_DTDP = "+#,##0.0;-#,##0.0;0.0"
    F_DTDP_GOOD = "[Color10]+#,##0.0;[Red]-#,##0.0;0.0"
    F_TDP_ND = "[>=100]#,##0;#,##0.0"
    ' среднее число SKU в магазине (TDP / 100) и его изменение: в плитке с подписью «SKU», в таблице без неё
    F_SKU1 = "#,##0.0"
    F_DSKU_GOOD = "[Color10]+0.0" & Q & " SKU" & Q & ";[Red]-0.0" & Q & " SKU" & Q & ";0.0" & Q & " SKU" & Q
    F_T_DSKU_GOOD = "[Color10]+0.0;[Red]-0.0;0.0"
    F_DRV = "[Color10]+#,##0.0;[Red]-#,##0.0;0.0"
    F_ABC_SKU = "#,##0" & Q & " SKU" & Q
    F_ABC_SALES = Q & "дают " & Q & "0.0%" & Q & " продаж" & Q
    F_ABC_SHARE = "0.0%" & Q & " продаж" & Q           ' TDP целым, ND и WD одного SKU (до 100) с десятой
    ' исходные ячейки графиков: подписи и оси берут формат отсюда (связь с источником)
    F_CH_NUM = "#,##0"
    F_CH_DELTA = "+#,##0;-#,##0;0"
    F_CH_PP = "+0.0;-0.0;0.0"
    F_CH_PP2 = "+0.00;-0.00;0.00"
    F_CH_DELTA1 = "+#,##0.0;-#,##0.0;0.0"
    F_T_PP = "+0.0;-0.0;0.0"
    F_T_PP2 = "+0.00;-0.00;0.00"
    F_T_PP2_GOOD = "[Color10]+0.00;[Red]-0.00;0.00"
    F_PP2_GOOD = "[Color10]+0.00" & Q & " п.п." & Q & ";[Red]-0.00" & Q & " п.п." & Q & ";0.00" & Q & " п.п." & Q
    ' палитра дашборда
    C_ACCENT = RGB(42, 120, 214): C_OTHER = RGB(196, 194, 188): C_WASH = RGB(232, 241, 251)
    C_GOOD = RGB(0, 99, 0): C_BAD = RGB(208, 59, 59)
    C_INK = RGB(11, 11, 11): C_INK2 = RGB(82, 81, 78): C_MUTED = RGB(137, 135, 129)
    C_GRID = RGB(232, 231, 225): C_TILE = RGB(245, 245, 242)
    C_S2 = RGB(235, 104, 52): C_S3 = RGB(27, 175, 122): C_S4 = RGB(237, 161, 0)
    C_RED = RGB(192, 0, 0)        ' полоса оглавления в формате компании
    C_HEAT_NEG = RGB(244, 199, 195): C_HEAT_POS = RGB(198, 228, 198)
    C_HEAT_SHARE = RGB(180, 208, 242)
    C_S5 = RGB(232, 123, 164): C_S6 = RGB(0, 131, 0): C_S7 = RGB(98, 80, 214)
    ' 4 крупнейших вида упаковки на листе 003; синий не берётся: он только у Маревен
    PACK_COLORS = Array(C_S2, C_S3, C_S4, C_S5)
    MFR_COLORS = Array(C_S2, C_S3, C_S4, C_S5, C_S6, C_S7)   ' 6 мест на листах 004 и 005, синий у Маревен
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

Private Sub StartLog(Optional ByVal title As String = "Журнал сборки отчёта")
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
    wsLog.Range("A1").Value = title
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
    CountOk = Application.WorksheetFunction.CountIf(wb.Worksheets(SH_CHK).Range("E6:E" & (5 + N_CHECKS)), "OK")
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
    EnsureList ws, "Сравнение", "D3", Rows2(Array("Сравнение", "Порядок"), Array("YA", 1), Array("PP", 2), _
                                         Array("2YA", 3))
    EnsureList ws, "Единица", "G3", Rows2(Array("Единица", "Порядок"), Array("руб", 1), Array("кг", 2), Array("шт", 3))
    EnsureList ws, T_REPORT, "J3", Rows2(Array("Меры отчёта"), Array("меры отчёта"))
    AddToModel ws, "Окно"
    AddToModel ws, "Сравнение"
    AddToModel ws, "Единица"
    AddToModel ws, T_REPORT
    DropList ws, "ABC"
    DropList ws, "XYZ"
    RemoveOldSegTable ws
    ws.Visible = XL_SHEET_HIDDEN
End Sub

' Таблица выбора, которая больше не нужна (ABC и XYZ из сборки 0.12): убрать из модели и с листа настроек.
' Трогаем только таблицу на нашем листе настроек, свои таблицы модели пользователя не задеваются
Private Sub DropList(ByVal ws As Object, ByVal nm As String)
    Dim lo As Object, d As String
    On Error Resume Next
    Set lo = ws.ListObjects(nm)
    Err.Clear
    If lo Is Nothing Then Exit Sub
    wb.Connections("WorksheetConnection_" & nm).Delete
    d = Err.Description
    Err.Clear
    lo.Delete
    If Err.Number <> 0 Then d = d & " " & Err.Description
    On Error GoTo 0
    If HasModelTable(nm) Then
        Warn "Таблица «" & nm & "» от прошлой сборки осталась в модели (" & Trim$(d) & "), отчёту она не мешает"
    Else
        WriteLog "Убрана таблица выбора «" & nm & "» от прошлой сборки"
    End If
End Sub

' Таблица ценовых сегментов из версии 0.3 больше не нужна: убрать её из модели и с листа настроек.
' Меры отчёта к этому моменту уже удалены, на таблицу никто не ссылается.
Private Sub RemoveOldSegTable(ByVal ws As Object)
    If HasModelTable(OLD_PSEG) Then
        On Error Resume Next
        wb.Connections("WorksheetConnection_" & OLD_PSEG).Delete
        On Error GoTo 0
        If HasModelTable(OLD_PSEG) Then
            Warn "Таблица «" & OLD_PSEG & "» из прошлой версии осталась в модели, её можно удалить в Power Pivot"
        Else
            WriteLog "Таблица «" & OLD_PSEG & "» из прошлой версии убрана из модели"
        End If
    End If
    On Error Resume Next
    ws.ListObjects(OLD_PSEG).Delete
    On Error GoTo 0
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
    Dim lo As Object, rng As Object, r As Long, c As Long, same As Boolean
    On Error Resume Next
    Set lo = ws.ListObjects(nm)
    On Error GoTo 0
    Set rng = ws.Range(anchor).Resize(UBound(data, 1), UBound(data, 2))
    If Not lo Is Nothing Then
        ' таблица из прошлой сборки: если в новой версии в ней другие строки (2YA в «Сравнении»), переписать
        ' её и обновить в модели, иначе новый вариант не появится в срезе
        same = (lo.Range.Rows.Count = UBound(data, 1) And lo.Range.Columns.Count = UBound(data, 2))
        If same Then
            For r = 1 To UBound(data, 1)
                For c = 1 To UBound(data, 2)
                    If CStr(lo.Range.Cells(r, c).Value) <> CStr(data(r, c)) Then same = False
                Next
            Next
        End If
        If same Then Exit Sub
        lo.Resize rng
        rng.Value = data
        On Error Resume Next
        wb.Connections("WorksheetConnection_" & nm).Refresh
        If Err.Number <> 0 Then Warn "Таблица «" & nm & "» переписана на листе настроек, но модель её не обновила (" & _
                                    Err.Description & "). Нажмите «Обновить отчёт» после сборки"
        On Error GoTo 0
        WriteLog "Таблица выбора «" & nm & "» обновлена: строк " & (UBound(data, 1) - 1)
        Exit Sub
    End If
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
    Dim pW As String, pC As String, sku As String, dec As String, dRows As String, disc As String, dW As String
    Dim mat As String, abcT As String, one As String, cvx As String, mm As String, ka As Variant, kx As Variant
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
         "Продажи за период в выбранной единице: руб, кг или шт.", _
         "Сумма TOTAL_Руб за месяцы периода; при единице кг сумма TOTAL_КгЛ, при единице шт сумма TOTAL_Шт."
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
         "Продажи " & OWN & " за период в выбранной единице.", _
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
    AddM "Продажи Маревен, сравнение", DM("", DCmp(DOwn(uT))), fDec0, _
         "Продажи Маревен за период сравнения в выбранной единице.", _
         "Продажи Маревен за месяцы периода сравнения."

    ' --- Цены и индекс цены -----------------------------------------------------------
    AddM "Цена за шт", DM("", "DIVIDE(" & DWin(r) & ", " & DWin(qty) & ")"), fDec2, _
         "Средняя цена за штуку, руб.", _
         "Сумма TOTAL_Руб / сумма TOTAL_Шт за период."
    AddM "Изм. цены за шт, %", DRatioChg(r, qty), fPct1, _
         "Изменение цены за штуку к периоду сравнения.", _
         "Цена за шт / цена за шт в периоде сравнения - 1."
    AddM "Цена за кг", DM("", "DIVIDE(" & DWin(r) & ", " & DWin(k) & ")"), fDec2, _
         "Средняя цена за кг, руб (для жидких продуктов за литр).", _
         "Сумма TOTAL_Руб / сумма TOTAL_КгЛ за период."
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
    ' индекс цены к конкурентам (листы 004 и 005): цена за шт строки сводной / цена за шт остальной выборки * 100.
    ' Выборка - всё выбранное в срезах, как у долей от строки «Итого»: снимешь СТМ в срезе, индекс пересчитается
    AddM "Индекс цены к конкурентам", DM("VAR vR = " & DWin(r) & " VAR vQ = " & DWin(qty) & " VAR vRa = " & _
                                         DWin(DSel(r)) & " VAR vQa = " & DWin(DSel(qty)), _
                                         "IF(vR > 0 && vQ > 0 && vRa - vR > 0 && vQa - vQ > 0, " & _
                                         "DIVIDE(vR, vQ) / DIVIDE(vRa - vR, vQa - vQ) * 100)"), fDec0, _
         "Цена за шт строки относительно остальных в выборке: 100 - как у остальных, 120 - на 20% дороже, 80 - на 20% дешевле.", _
         "Цена за шт строки / ((руб всей выборки - руб строки) / (шт всей выборки - шт строки)) * 100. Выборка - всё " & _
         "выбранное в срезах; всегда за штуку. У строки «Итого» пусто."
    ' индекс цены в формате (лист 003): та же формула, база - остальные линии и SKU того же вида упаковки, внешних
    ' параметров и интервала веса. У строк самих форматов и у единственной линии формата пусто
    If HasModelColumn("Продукты", COL_PACK) And HasModelColumn("Продукты", COL_PARAM) And HasModelColumn("Продукты", COL_WEIGHT) Then
        AddM "Индекс цены в формате", DM("VAR vR = " & DWin(r) & " VAR vQ = " & DWin(qty) & " VAR vRf = " & _
                                         DWin(DFmt(r)) & " VAR vQf = " & DWin(DFmt(qty)), _
                                         "IF(vR > 0 && vQ > 0 && vRf - vR > 0 && vQf - vQ > 0, " & _
                                         "DIVIDE(vR, vQ) / DIVIDE(vRf - vR, vQf - vQ) * 100)"), fDec0, _
             "Цена за шт линии или SKU относительно остальных в том же формате (вид упаковки, параметры и вес): " & _
             "100 - как у остальных.", _
             "Цена за шт строки / цена за шт остальных строк формата * 100. Формат - выбранное в срезах с тем же " & _
             "видом упаковки, внешними параметрами и интервалом веса, что у строки."
    End If

    ' --- Промо и карты лояльности --------------------------------------------------
    AddM "Доля промо", DM("", "DIVIDE(" & DWin(uP) & ", " & DWin(uT) & ")"), fPct1, _
         "Доля продаж по промо.", _
         "Сумма PROMO / сумма TOTAL за период в выбранной единице."
    AddM "Изм. доли промо, п.п.", DShareChg(uP, uT), fDec1, _
         "Изменение доли промо к периоду сравнения.", _
         "(Доля промо - она же в периоде сравнения) * 100."
    AddM "Доля промо Маревен", DM("", "DIVIDE(" & DWin(DOwn(uP)) & ", " & DWin(DOwn(uT)) & ")"), fPct1, _
         "Доля промо в продажах Маревен.", _
         "Промо Маревен / все продажи Маревен за период."
    AddM "Изм. доли промо Маревен, п.п.", DShareChg(DOwn(uP), DOwn(uT)), fDec1, _
         "Изменение доли промо Маревен к периоду сравнения.", _
         "(Доля промо Маревен - она же в периоде сравнения) * 100."
    AddM "Доля по картам", DM("", "DIVIDE(" & DWin(uL) & ", " & DWin(uT) & ")"), fPct1, _
         "Доля продаж покупателям с картой лояльности X5.", _
         "Сумма LOYAL / сумма TOTAL за период в выбранной единице."
    AddM "Изм. доли по картам, п.п.", DShareChg(uL, uT), fDec1, _
         "Изменение доли по картам к периоду сравнения.", _
         "(Доля по картам - она же в периоде сравнения) * 100."
    AddM "Доля по картам Маревен", DM("", "DIVIDE(" & DWin(DOwn(uL)) & ", " & DWin(DOwn(uT)) & ")"), fPct1, _
         "Доля продаж Маревен покупателям с картой лояльности X5.", _
         "LOYAL Маревен / все продажи Маревен за период."
    AddM "Изм. доли по картам Маревен, п.п.", DShareChg(DOwn(uL), DOwn(uT)), fDec1, _
         "Изменение доли по картам у Маревен к периоду сравнения.", _
         "(Доля по картам Маревен - она же в периоде сравнения) * 100."

    ' --- Лист 006: продажи в промо, цены и скидка ------------------------------------------
    AddM "Продажи в промо", DM("", DWin(uP)), fDec0, _
         "Продажи по промо за период в выбранной единице.", _
         "Сумма PROMO_Руб за месяцы периода; при единице кг сумма PROMO_КгЛ, при единице шт сумма PROMO_Шт."
    AddM "Продажи в промо, сравнение", DM("", DCmp(uP)), fDec0, _
         "Продажи по промо за период сравнения в выбранной единице.", _
         "Та же сумма за месяцы периода сравнения."
    AddM "Доля в промо-продажах категории", DM("", "DIVIDE(" & DWin(uP) & ", " & DWin(DKat(uP)) & ")"), fPct1, _
         "Доля в продажах по промо своей категории. Рядом с долей в категории показывает, чья доля держится на промо.", _
         "Продажи в промо / продажи в промо всей категории в тех же сетях, регионах и месяцах."
    AddM "Цена за шт в промо", DM("", "DIVIDE(" & DWin(DS("PROMO_Руб")) & ", " & DWin(DS("PROMO_Шт")) & ")"), fDec2, _
         "Средняя цена за штуку в промо, руб.", _
         "Сумма PROMO_Руб / сумма PROMO_Шт за период."
    AddM "Цена за шт без промо", DM("VAR vR = " & DWin(r) & " - " & DWin(DS("PROMO_Руб")) & " VAR vQ = " & DWin(qty) & _
                                    " - " & DWin(DS("PROMO_Шт")), "IF(vR > 0 && vQ > 0, vR / vQ)"), fDec2, _
         "Средняя цена за штуку вне промо, руб.", _
         "(Сумма TOTAL_Руб - сумма PROMO_Руб) / (сумма TOTAL_Шт - сумма PROMO_Шт) за период."
    ' скидка по строкам факта (SKU, сеть, регион, месяц), где есть продажи и в промо, и без промо:
    ' (1 - цена в промо / цена без промо) * шт в промо = шт в промо - руб в промо * (шт без промо / руб без промо)
    dRows = "FILTER('Факт', 'Факт'[PROMO_Шт] > 0 && 'Факт'[PROMO_Руб] > 0 && 'Факт'[TOTAL_Шт] > 'Факт'[PROMO_Шт] && " & _
            "'Факт'[TOTAL_Руб] > 'Факт'[PROMO_Руб])"
    disc = "SUMX(" & dRows & ", 'Факт'[PROMO_Шт] - 'Факт'[PROMO_Руб] * ('Факт'[TOTAL_Шт] - 'Факт'[PROMO_Шт]) / " & _
           "('Факт'[TOTAL_Руб] - 'Факт'[PROMO_Руб]))"
    dW = "SUMX(" & dRows & ", 'Факт'[PROMO_Шт])"
    AddM "Скидка в промо, %", DM("", "DIVIDE(" & DWin(disc) & ", " & DWin(dW) & ")"), fPct1, _
         "Средняя скидка в промо к цене того же SKU без промо.", _
         "По каждому SKU в каждой сети, регионе и месяце: 1 - цена за шт в промо / цена за шт без промо. Среднее " & _
         "взвешено по штукам в промо. Строки без продаж в промо или без промо не участвуют."
    AddM "Изм. скидки в промо, п.п.", DM("VAR vA = DIVIDE(" & DWin(disc) & ", " & DWin(dW) & ") VAR vB = DIVIDE(" & _
                                         DCmp(disc) & ", " & DCmp(dW) & ")", _
                                         "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), (vA - vB) * 100)"), fDec1, _
         "Изменение скидки в промо к периоду сравнения.", _
         "(Скидка в промо - она же в периоде сравнения) * 100."
    AddM "Скидка в промо Маревен, %", DM("", "DIVIDE(" & DWin(DOwn(disc)) & ", " & DWin(DOwn(dW)) & ")"), fPct1, _
         "Средняя скидка в промо у Маревен.", _
         "Скидка в промо по строкам SKU Маревен."
    AddM "Изм. скидки в промо Маревен, п.п.", DM("VAR vA = DIVIDE(" & DWin(DOwn(disc)) & ", " & DWin(DOwn(dW)) & _
                                                 ") VAR vB = DIVIDE(" & DCmp(DOwn(disc)) & ", " & DCmp(DOwn(dW)) & ")", _
                                                 "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), (vA - vB) * 100)"), fDec1, _
         "Изменение скидки в промо у Маревен к периоду сравнения.", _
         "(Скидка в промо Маревен - она же в периоде сравнения) * 100."

    ' --- Ассортимент и полка -------------------------------------------------------------
    ' SKU - товар по названию: у X5 один товар бывает под несколькими PLU, считать их надо одним SKU (как в ABC)
    sku = "COUNTROWS(FILTER(VALUES('Продукты'[" & COL_SKU & "]), CALCULATE(COUNTROWS('Факт'), 'Факт'[TOTAL_Шт] > 0) > 0))"
    AddM "SKU с продажами", DM("", DWin(sku)), fInt, _
         "Число SKU с продажами за период. SKU - товар по названию: несколько PLU одного товара считаются одним SKU.", _
         "Число названий товара, у которых TOTAL_Шт больше нуля хотя бы в одной строке факта за месяцы периода."
    AddM "Изм. SKU с продажами", DM("VAR vA = " & DWin(sku) & " VAR vB = " & DCmp(sku), _
                                    "IF(NOT(ISBLANK(vB)), vA - vB)"), fInt, _
         "Изменение числа SKU с продажами к периоду сравнения, шт.", _
         "SKU с продажами - они же в периоде сравнения."
    AddM "TDP", DM("", DTdpWin() & " * 100"), fDec1, _
         "Пункты дистрибуции: сколько SKU в среднем продаётся в магазине, умноженное на 100.", _
         "Для каждого месяца: сумма магазинов с продажами SKU / магазины с продажами ПБП (таблица итогов X5). " & _
         "Среднее по месяцам периода, где в кубе есть магазины группы, * 100."
    AddM "Изм. TDP, п.", DM("VAR vA = " & DTdpWin() & " VAR vB = " & DTdpCmp(), _
                            "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), (vA - vB) * 100)"), fDec1, _
         "Изменение TDP к периоду сравнения в пунктах.", _
         "TDP - TDP в периоде сравнения."
    AddM "TDP взвешенный", DM("", DAvgWin(DWdM())), fDec1, _
         "Взвешенные пункты дистрибуции: сумма WD всех SKU. У одного SKU это его WD, %.", _
         "WD - взвешенная дистрибуция X5 (TOTAL_ВзвДистр). Для каждого месяца: WD SKU по парам сеть-регион, " & _
         "взвешенная продажами всей группы в этих парах, сумма по SKU. Среднее по месяцам периода, месяц без продаж SKU = 0."
    AddM "Изм. TDP взвешенного, п.", DM("VAR vA = " & DAvgWin(DWdM()) & " VAR vB = " & DAvgCmp(DWdM()), _
                                        "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), vA - vB)"), fDec1, _
         "Изменение взвешенного TDP к периоду сравнения в пунктах.", _
         "TDP взвешенный - он же в периоде сравнения."
    AddM "Магазины SKU", DM("", "IF(HASONEVALUE('Продукты'[PLU]), " & DAvgWin(DStoreM()) & ")"), fInt, _
         "Магазины с продажами SKU в среднем за месяц периода. Только у одного SKU.", _
         "Среднее по месяцам периода TOTAL_Магазины. У бренда и выше пусто: магазин с несколькими SKU " & _
         "засчитался бы несколько раз, уникальных магазинов бренда в данных X5 нет."
    AddM "Магазины X5", DM("", DAvgWin(DGrpStoreM())), fInt, _
         "Магазины X5 с продажами товаров группы в среднем за месяц периода. Фильтры продукта на них не действуют.", _
         "Среднее по месяцам периода TOTAL_Магазины из итогов X5 (таблица «Категория» в кубе). Месяцы без магазинов в ней " & _
         "пропускаются."
    AddM "Изм. магазинов X5, %", DM("VAR vA = " & DAvgWin(DGrpStoreM()) & " VAR vB = " & DAvgCmp(DGrpStoreM()), _
                                    "IF(vA > 0 && vB > 0, DIVIDE(vA, vB) - 1)"), fPct1, _
         "Изменение числа магазинов X5 с товарами группы к периоду сравнения.", _
         "Магазины X5 / они же в периоде сравнения - 1."
    ' среднее число SKU в магазине: TDP / 100. Так понятнее продажам: TDP 227 - это 2,3 SKU на полке среднего магазина
    AddM "Среднее число SKU в магазине", DM("", DTdpWin()), fDec1, _
         "Сколько разных SKU выбранного в среднем продаётся в одном магазине X5 с товарами группы. Это TDP / 100.", _
         "Для каждого месяца: сумма магазинов с продажами SKU / магазины с продажами ПБП (итоги X5). Среднее по " & _
         "месяцам периода, где в кубе есть магазины группы."
    AddM "Изм. среднего числа SKU в магазине", DM("VAR vA = " & DTdpWin() & " VAR vB = " & DTdpCmp(), _
                                                  "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), vA - vB)"), fDec1, _
         "На сколько SKU изменилось среднее число SKU в магазине к периоду сравнения.", _
         "Среднее число SKU в магазине - оно же в периоде сравнения."
    AddM "Среднее число SKU с учётом оборота", DM("", DAvgWin(DWdM()) & " / 100"), fDec1, _
         "То же среднее число SKU в магазине, но крупные по обороту магазины весят больше. Это TDP взвешенный / 100.", _
         "Сумма WD всех SKU (взвешенная дистрибуция X5, TOTAL_ВзвДистр) / 100, среднее по месяцам периода."
    AddM "Изм. среднего числа SKU с учётом оборота", DM("VAR vA = " & DAvgWin(DWdM()) & " VAR vB = " & DAvgCmp(DWdM()), _
                                                        "IF(NOT(ISBLANK(vA)) && NOT(ISBLANK(vB)), (vA - vB) / 100)"), fDec1, _
         "На сколько SKU изменилось среднее число SKU с учётом оборота к периоду сравнения.", _
         "Среднее число SKU с учётом оборота - оно же в периоде сравнения."

    ' --- Факторы изменения продаж в рублях: полка * спрос на точку * вес * цена за кг ----------
    ' Вклады считаются через логарифмическое среднее и в сумме дают ровно изменение продаж. Если в итогах X5
    ' нет магазинов ни за один месяц окна или сравнения, полку и спрос не разделить: вместо них вклад штук.
    dec = "VAR vR1 = " & DWin(r) & " VAR vR0 = " & DCmp(r) & " VAR vQ1 = " & DWin(qty) & " VAR vQ0 = " & DCmp(qty) & _
          " VAR vK1 = " & DWin(k) & " VAR vK0 = " & DCmp(k) & " VAR vT1 = " & DTdpWin() & " VAR vT0 = " & DTdpCmp() & _
          " VAR vL = IF(vR1 > 0 && vR0 > 0, IF(vR1 = vR0, vR1, (vR1 - vR0) / (LN(vR1) - LN(vR0))))" & _
          " VAR vOk = NOT(ISBLANK(vL)) && vQ1 > 0 && vQ0 > 0 && vK1 > 0 && vK0 > 0" & _
          " VAR vTok = vT1 > 0 && vT0 > 0"
    AddM "Вклад полки, руб", DM(dec, "IF(vOk && vTok, vL * LN(vT1 / vT0))"), fDec0, _
         "Часть изменения продаж в рублях за счёт полки (TDP).", _
         "L * ln(TDP / TDP сравнения), где L - логарифмическое среднее продаж периода и сравнения."
    AddM "Вклад спроса, руб", DM(dec, "IF(vOk && vTok, vL * LN((vQ1 / vT1) / (vQ0 / vT0)))"), fDec0, _
         "Часть изменения продаж за счёт продаж в штуках на пункт TDP (спрос на точку).", _
         "L * ln((шт / TDP) / (шт / TDP) сравнения)."
    AddM "Вклад штук, руб", DM(dec, "IF(vOk && NOT(vTok), vL * LN(vQ1 / vQ0))"), fDec0, _
         "Полка и спрос вместе, когда их не разделить: в кубе нет магазинов группы ни за один месяц периода или сравнения.", _
         "L * ln(шт / шт сравнения). Есть только вместо вкладов полки и спроса."
    AddM "Вклад веса упаковки, руб", DM(dec, "IF(vOk, vL * LN((vK1 / vQ1) / (vK0 / vQ0)))"), fDec0, _
         "Часть изменения продаж за счёт среднего веса штуки.", _
         "L * ln((кг / шт) / (кг / шт) сравнения)."
    AddM "Вклад цены за кг, руб", DM(dec, "IF(vOk, vL * LN((vR1 / vK1) / (vR0 / vK0)))"), fDec0, _
         "Часть изменения продаж за счёт цены за кг.", _
         "L * ln(цена за кг / цена за кг сравнения)."
    AddM "Изменение продаж, руб", DM("VAR vR1 = " & DWin(r) & " VAR vR0 = " & DCmp(r), "IF(vR0 > 0, vR1 - vR0)"), fDec0, _
         "Изменение продаж в рублях к периоду сравнения.", _
         "Продажи в руб - продажи в руб сравнения. Равно сумме четырёх вкладов."

    ' --- Структура: вклад строки в прирост и Маревен внутри строки ------------------------------
    AddM "Продажи (масштаб отчёта)", DM("", "DIVIDE(" & DWin(uT) & ", IF(vUnit = ""кг"", 1000, 1000000))"), fDec1, _
         "Продажи в единицах листов отчёта: млн руб, тонны или млн шт. Для сводных таблиц.", _
         "Продажи / 1 000 000 (руб и шт) или / 1 000 (кг)."
    AddM "Изменение продаж (масштаб отчёта)", DM("VAR vA = " & DWin(uT) & " VAR vB = " & DCmp(uT), _
                                                 "DIVIDE(vA - vB, IF(vUnit = ""кг"", 1000, 1000000))"), fDec1, _
         "Изменение продаж к периоду сравнения в единицах листов: млн руб, тонны или млн шт.", _
         "(Продажи - продажи сравнения) / 1 000 000 (руб и шт) или / 1 000 (кг). Пусто, если продаж нет в обоих периодах."
    AddM "Вклад в прирост категории, п.п.", DM("VAR vA = " & DWin(uT) & " VAR vB = " & DCmp(uT) & " VAR vK = " & _
                                                DCmp(DKat(uT)), "IF(vK > 0, (vA - vB) / vK * 100)"), fDec2, _
         "Сколько процентных пунктов прироста категории дала строка таблицы (сегмент, вид упаковки, вес).", _
         "(Продажи - продажи сравнения) / продажи всей категории в периоде сравнения * 100. Сумма по строкам равна приросту категории."
    AddM "Доля Маревен в сегменте", DM("", "DIVIDE(" & DWin(DOwn(uT)) & ", " & DWin(uT) & ")"), fPct1, _
         "Доля Маревен в продажах строки таблицы: вида упаковки, внешних параметров или веса.", _
         "Продажи Маревен / все продажи строки за период."
    AddM "Изм. доли Маревен в сегменте, п.п.", DShareChg(DOwn(uT), uT), fDec1, _
         "Изменение доли Маревен в продажах строки к периоду сравнения.", _
         "(Доля Маревен в сегменте - она же в периоде сравнения) * 100."

    ' --- Сводные листов 004-007: доли и вклад от строки «Итого», то есть от всего выбранного в срезах --------
    AddM "Доля в продажах", DM("", "DIVIDE(" & DWin(uT) & ", " & DWin(DSel(uT)) & ")"), fPct1, _
         "Доля строки сводной в продажах всего выбранного в срезах: от строки «Итого».", _
         "Продажи / продажи всех производителей, брендов и SKU, выбранных в срезах, в тех же сетях, регионах и месяцах."
    AddM "Изм. доли в продажах, п.п.", DShareChg(uT, DSel(uT)), fDec1, _
         "Изменение доли в продажах к периоду сравнения.", _
         "(Доля в продажах - она же в периоде сравнения) * 100. Пусто, если у строки нет продаж ни в периоде, ни в сравнении."
    AddM "Вклад в прирост, п.п.", DM("VAR vA = " & DWin(uT) & " VAR vB = " & DCmp(uT) & " VAR vK = " & DCmp(DSel(uT)), _
                                     "IF(vK > 0, (vA - vB) / vK * 100)"), fDec2, _
         "Сколько п.п. прироста строки «Итого» дала строка сводной.", _
         "(Продажи - продажи сравнения) / продажи всего выбранного в периоде сравнения * 100. Сумма по строкам равна приросту итога."
    AddM "Доля в промо-продажах", DM("", "DIVIDE(" & DWin(uP) & ", " & DWin(DSel(uP)) & ")"), fPct1, _
         "Доля строки сводной в продажах по промо всего выбранного в срезах.", _
         "Продажи в промо / продажи в промо всех строк, выбранных в срезах."

    ' --- ABC и XYZ: всегда MAT по последний месяц в фильтре, классы по всей выбранной категории ---------------
    ' ABC: SKU по убыванию продаж за MAT; A - пока продажи SKU выше него не набрали 80% категории, B - 95%, C - остальные.
    ' XYZ: коэффициент вариации продаж по 12 месяцам MAT, месяцы без продаж - ноль; X до 10%, Y до 25%, Z выше.
    mat = "CALCULATE(" & uT & ", " & DMatF() & ")"
    abcT = "VAR vT = " & DAbcT(uT, False) & " VAR vTot = SUMX(vT, [@s])"
    ' в анализе товар, у которого за MAT есть строка факта с TOTAL_Шт > 0 (то же правило, что у «SKU с продажами»);
    ' класс по продажам в единице среза, товар без продаж в этой единице (например, без веса при «кг») - класс C
    one = "VAR vMy = " & DKatSku(mat) & " VAR vN = " & DAbcN() & _
          " VAR vOne = HASONEVALUE('Продукты'[" & COL_SKU & "]) && vN > 0"
    cvx = "VAR vM = ADDCOLUMNS(" & DMatF() & ", ""@q"", " & DKatSku(uT) & " + 0) VAR vCv = DIVIDE(STDEVX.P(vM, [@q]), AVERAGEX(vM, [@q]))"
    AddM "Продажи за MAT", DM("", mat), fDec0, _
         "Продажи за 12 месяцев по последний месяц в фильтре, в выбранной единице. Для листа ABC и XYZ.", _
         "Сумма продаж за MAT, период в срезах не действует."
    AddM "Продажи за MAT (масштаб отчёта)", DM("", "DIVIDE(" & mat & ", IF(vUnit = ""кг"", 1000, 1000000))"), fDec1, _
         "Продажи за MAT в единицах листов: млн руб, тонны или млн шт.", "Продажи за MAT / 1 000 000 (руб и шт) или / 1 000 (кг)."
    AddM "Доля в продажах за MAT", DM("", "DIVIDE(" & DKatSku(mat) & ", " & DKat(mat) & ")"), fPct1, _
         "Доля SKU в продажах всей выбранной категории за MAT.", "Продажи SKU за MAT / продажи категории за MAT."
    AddM "Накопленная доля за MAT", DM(abcT & " " & one, "IF(vOne, DIVIDE(SUMX(FILTER(vT, [@s] >= vMy), [@s]), vTot))"), fPct1, _
         "Доля продаж категории за MAT у этого SKU и всех, кто продаёт больше него.", _
         "Сумма продаж SKU категории с продажами не меньше, чем у этого / продажи категории. Только у одного SKU."
    AddM "Класс ABC", DM(abcT & " " & one, "IF(vOne, VAR vB = SUMX(FILTER(vT, [@s] >= vMy), [@s]) - vMy RETURN " & _
                                         AbcCls("vB") & ")"), fGen, _
         "Класс ABC SKU: A - первые 80% продаж категории за MAT, B - следующие 15%, C - остальные.", _
         "Продажи SKU выше этого в сумме меньше 80% категории - A, меньше 95% - B, иначе C. Только у одного SKU."
    AddM "Коэф. вариации за MAT", DM(one & " " & cvx, "IF(vOne, vCv)"), fPct1, _
         "Разброс продаж SKU по 12 месяцам MAT: стандартное отклонение / среднее.", _
         "Месяцы без продаж считаются нулём. Только у одного SKU."
    ' минимум, среднее и максимум продаж в месяц: те же 12 месяцев и та же единица, что у вариации, пустой месяц - ноль;
    ' в масштабе листов (млн руб, тонны, млн шт), так среднее * 12 = продажи за MAT в соседнем столбце
    mm = "VAR vM = ADDCOLUMNS(" & DMatF() & ", ""@q"", " & DKatSku(uT) & " + 0) VAR vSc = IF(vUnit = ""кг"", 1000, 1000000)"
    AddM "Мин. продажи в месяц за MAT", DM(one & " " & mm, "IF(vOne, DIVIDE(MINX(vM, [@q]), vSc))"), fDec2, _
         "Наименьшие продажи SKU за месяц из 12 месяцев MAT, в единицах листов: млн руб, тонны или млн шт.", _
         "Минимум месячных продаж за MAT, месяц без продаж = 0. Только у одного SKU."
    AddM "Средние продажи в месяц за MAT", DM(one & " " & mm, "IF(vOne, DIVIDE(AVERAGEX(vM, [@q]), vSc))"), fDec2, _
         "Средние продажи SKU за месяц по 12 месяцам MAT, в единицах листов. Умноженные на 12, дают продажи за MAT.", _
         "Среднее месячных продаж за MAT, месяц без продаж = 0. Только у одного SKU."
    AddM "Макс. продажи в месяц за MAT", DM(one & " " & mm, "IF(vOne, DIVIDE(MAXX(vM, [@q]), vSc))"), fDec2, _
         "Наибольшие продажи SKU за месяц из 12 месяцев MAT, в единицах листов.", _
         "Максимум месячных продаж за MAT. Только у одного SKU."
    AddM "Класс XYZ", DM(one & " " & cvx, "IF(vOne, " & XyzCls("vCv") & ")"), fGen, _
         "Класс XYZ SKU: X - стабильный спрос (вариация до 10%), Y - до 25%, Z - больше 25%.", _
         "По коэффициенту вариации продаж за 12 месяцев MAT. Только у одного SKU."
    AddM "Месяцев с продажами за MAT", DM(one, "IF(vOne, COUNTROWS(FILTER(" & DMatF() & ", " & DKatSku(uT) & " > 0)))"), fInt, _
         "Сколько месяцев из 12 у SKU были продажи.", "Месяцы MAT, где продажи SKU больше нуля. Только у одного SKU."
    ' клетки матриц листа ABC и XYZ: класс зашит в меру, по паре мер (число SKU и доля продаж) на клетку и итоги
    For Each ka In Array("A", "B", "C", "")
        For Each kx In Array("X", "Y", "Z", "")
            AbcCellMeasures uT, CStr(ka), CStr(kx), False
            AbcCellMeasures uT, CStr(ka), CStr(kx), True
        Next
    Next
    AddM "_SKU Маревен", DM(one, "IF(vOne && CALCULATE(COUNTROWS('Продукты'), KEEPFILTERS('Продукты'[" & COL_PROD & "] = """ & _
                                OWN & """)) = COUNTROWS('Продукты'), 1)"), fGen, _
         "1 у строки SKU Маревен с продажами за MAT: подсветка в сводной листа ABC и XYZ.", "", True

    ' --- Служебные меры: подписи отчёта берут из них выбранное в срезах ----------------------
    AddM "_Окно", "IF(HASONEVALUE('Окно'[Окно]), VALUES('Окно'[Окно]), """")", fGen, _
         "Выбранный период; пусто, если не выбрано одно.", "", True
    AddM "_Сравнение", "IF(HASONEVALUE('Сравнение'[Сравнение]), VALUES('Сравнение'[Сравнение]), ""YA"")", fGen, _
         "Выбранное сравнение; без выбора YA.", "", True
    AddM "_Единица", "IF(HASONEVALUE('Единица'[Единица]), VALUES('Единица'[Единица]), ""руб"")", fGen, _
         "Выбранная единица; без выбора руб.", "", True
    AddM "_Начало окна", DM("", "YEAR(vStart) * 100 + MONTH(vStart)"), fCode, _
         "Первый месяц периода, ГГГГММ.", "", True
    AddM "_Конец окна", DM("", "YEAR(vEnd) * 100 + MONTH(vEnd)"), fCode, _
         "Последний месяц периода, ГГГГММ.", "", True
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
    AddM "_Продукт", "VAR vP = " & DPick(COL_PROD, "производитель ", "несколько производителей") & _
                     " VAR vB = " & DPick(COL_BRAND, "бренд ", "несколько брендов") & _
                     " VAR vL = " & DPick(COL_LINE, "линия ", "несколько линий") & _
                     " VAR vO = " & DPick(COL_ORIGIN, "происхождение ", "несколько вариантов происхождения") & _
                     " VAR vC = " & DPick(COL_COOK, "приготовление ", "несколько способов приготовления") & _
                     " RETURN vP & IF(vP <> """" && vB <> """", ""; "", """") & vB & " & _
                     "IF(vP & vB <> """" && vL <> """", ""; "", """") & vL & " & _
                     "IF(vP & vB & vL <> """" && vO <> """", ""; "", """") & vO & " & _
                     "IF(vP & vB & vL & vO <> """" && vC <> """", ""; "", """") & vC", fGen, _
         "Выбранное в срезах продукта текстом; пусто, если продукт не выбран.", "", True
    AddM "_Выбор", "VAR vL = " & DOne(COL_LINE) & " VAR vB = " & DOne(COL_BRAND) & " VAR vP = " & DOne(COL_PROD) & _
                   " VAR vAny = " & DAnyProd() & _
                   " RETURN IF(vL <> """", vL, IF(vB <> """", vB, IF(vP <> """", vP, IF(vAny, ""выбранное"", """"))))", fGen, _
         "Короткая подпись выбранного в срезах продукта: линия, бренд или производитель; пусто, если не выбрано.", "", True
    AddM "_Строка Маревен", DM("VAR vS = " & DWin(r) & " + " & DCmp(r) & " VAR vAll = COUNTROWS('Продукты')" & _
                               " VAR vOwn = CALCULATE(COUNTROWS('Продукты'), KEEPFILTERS('Продукты'[" & COL_PROD & "] = """ & _
                               OWN & """))", "IF(vS <> 0 && vAll > 0 && vOwn = vAll, 1)"), fCode, _
         "1 в строке сводной, все товары которой Маревен; для подсветки строк Маревен в сводных листов 004-007.", "", True
    AddM "_Нет магазинов в итогах X5", "VAR vEnd = MAX('Календарь'[НачалоПериода]) VAR vM = FILTER(ALL('Календарь'), " & _
                   "'Календарь'[НачалоПериода] > EDATE(vEnd, -36) && 'Календарь'[НачалоПериода] <= vEnd && " & _
                   "CALCULATE(SUM('Факт'[TOTAL_Руб])) > 0 && NOT(CALCULATE(SUM('Категория'[TOTAL_Магазины])) > 0)) " & _
                   "RETURN CONCATENATEX(vM, SWITCH(MONTH('Календарь'[НачалоПериода]), 1, ""Jan"", 2, ""Feb"", 3, ""Mar"", " & _
                   "4, ""Apr"", 5, ""May"", 6, ""Jun"", 7, ""Jul"", 8, ""Aug"", 9, ""Sep"", 10, ""Oct"", 11, ""Nov"", ""Dec"") " & _
                   "& "" "" & YEAR('Календарь'[НачалоПериода]), "", "")", fGen, _
         "Месяцы за 36 месяцев по месяц в фильтре, где есть продажи, но в кубе нет магазинов группы: для них TDP не считается.", _
         "", True

    WriteLog "Меры отчёта созданы: " & mName.Count & ". Всего мер в модели: " & wb.Model.ModelMeasures.Count
End Sub

' Проверка новых мер запросом DAX к модели сразу после их создания: если мера в этом Excel не считается,
' журнал покажет текст ошибки движка, а не пустые ячейки на листах. Запрос идёт без срезов, по всей модели.
' Сборку проверка не останавливает
Private Sub ProbeMeasures()
    Dim ado As Object, k As Variant, v As String, t As String, ok As Boolean, msg As String, bad As Long, cls As String
    Dim nAll As Double, nOwn As Double
    On Error Resume Next
    Set ado = wb.Model.DataModelConnection.ModelConnection.ADOConnection
    If Not ado Is Nothing Then
        If ado.State = 0 Then ado.Open
    End If
    If ado Is Nothing Or Err.Number <> 0 Then
        WriteLog "Проверка мер запросом к модели не запустилась: " & Err.Description
        Exit Sub
    End If
    On Error GoTo 0
    ' клетки матрицы листа ABC и XYZ
    For Each k In Array(AbcKey("SKU", "", "", False), AbcKey("SKU", "A", "", False), AbcKey("SKU", "", "X", False), _
                        AbcKey("доля", "A", "X", False), AbcKey("SKU", "", "", True), AbcKey("SKU", "A", "", True))
        v = DaxValue(ado, "EVALUATE ROW(""v"", [" & MN(CStr(k)) & "])", ok)
        If ok Then
            msg = msg & "; " & k & " = " & IIf(Len(v) > 0, v, "пусто")
            If k = AbcKey("SKU", "", "", False) Then nAll = Val(v)
            If k = AbcKey("SKU", "", "", True) Then nOwn = Val(v)
        Else
            bad = bad + 1
            Warn "Мера «" & MN(CStr(k)) & "» не считается в этом Excel: " & v
        End If
    Next
    ' меры сводной SKU у самого продаваемого SKU: класс ABC у него должен быть A
    t = "TOPN(1, VALUES('Продукты'[" & COL_SKU & "]), [" & MN("Продажи за MAT") & "])"
    For Each k In Array("Класс ABC", "Класс XYZ", "Накопленная доля за MAT", "Коэф. вариации за MAT", _
                        "Мин. продажи в месяц за MAT", "Средние продажи в месяц за MAT", "Макс. продажи в месяц за MAT", _
                        "Месяцев с продажами за MAT", "_SKU Маревен")
        v = DaxValue(ado, "EVALUATE ROW(""v"", CALCULATE([" & MN(CStr(k)) & "], " & t & "))", ok)
        If ok Then
            msg = msg & "; " & k & " у лидера = " & IIf(Len(v) > 0, v, "пусто")
            If k = "Класс ABC" Then cls = v
        Else
            bad = bad + 1
            Warn "Мера «" & MN(CStr(k)) & "» не считается в этом Excel: " & v
        End If
    Next
    If Len(cls) > 0 And cls <> "A" Then Warn "У самого продаваемого SKU класс ABC «" & cls & "», ожидался A"
    ' у лидера минимум <= среднее <= максимум, а среднее * 12 = продажи за MAT (допуск в миллионную долю)
    v = DaxValue(ado, "EVALUATE ROW(""v"", CALCULATE(IF([" & MN("Мин. продажи в месяц за MAT") & "] <= [" & _
        MN("Средние продажи в месяц за MAT") & "] && [" & MN("Средние продажи в месяц за MAT") & "] <= [" & _
        MN("Макс. продажи в месяц за MAT") & "] && ABS([" & MN("Средние продажи в месяц за MAT") & "] * 12 - [" & _
        MN("Продажи за MAT (масштаб отчёта)") & "]) * 1000000 <= ABS([" & MN("Продажи за MAT (масштаб отчёта)") & _
        "]) + 1, 1, 0), " & t & "))", ok)
    If ok And v <> "1" Then Warn "У самого продаваемого SKU минимум, среднее и максимум продаж в месяц не сходятся " & _
                                  "с продажами за MAT: проверь меры листа «" & SH_ABC & "»"
    If Not ok Then Warn "Сверка минимума, среднего и максимума продаж в месяц не посчиталась: " & v
    ' SKU Маревен должно быть больше нуля и меньше, чем SKU всей модели: иначе матрица Маревен считается неверно
    If nAll > 0 And (nOwn <= 0 Or nOwn >= nAll) Then Warn "Матрица Маревен на листе «" & SH_ABC & "»: SKU Маревен " & nOwn & _
                                                          " при " & nAll & " SKU в модели, так быть не должно"
    WriteLog "Проверка мер запросом к модели (без срезов, вся модель): " & IIf(bad = 0, "ошибок нет", "ошибок " & bad) & msg
End Sub

' Перед сборкой модель перечитывает файлы куба: отчёт не собирается на старых данных. Каждое подключение
' Power Query обновляется отдельно и с ожиданием, так видно, какая таблица не обновилась и почему.
' Прошлый отчёт до этого шага не трогается: если модель не обновилась и сборка остановлена, он остаётся.
Private Sub RefreshModel()
    Dim c As Object, t0 As Date, fails As String, e As String, n As Long
    t0 = Now
    WriteLog "Обновляю модель из файлов куба"
    For Each c In wb.Connections
        If ConnInModel(c) Then
            n = n + 1
            subStep = c.Name
            Status "Обновляю модель: " & c.Name
            e = RefreshConn(c)
            If Len(e) > 0 Then fails = fails & vbLf & c.Name & ": " & e
            WriteLog "  " & c.Name & IIf(Len(e) > 0, ": НЕ обновилось, " & e, ": обновлено") & ConnSource(c)
        End If
    Next
    subStep = ""
    passNote = "модель обновлена " & Format(Now, "dd.mm.yyyy hh:nn") & ", подключений " & n
    If n = 0 Then
        passNote = "модель не обновлялась: в книге нет подключений Power Query"
        Warn "В книге нет подключений модели к файлам куба (Power Query): модель не обновлялась"
    ElseIf Len(fails) > 0 Then
        passNote = passNote & ", не обновились: " & Replace(Mid$(fails, 2), vbLf, "; ")
        If MsgBox("Не все таблицы модели обновились:" & fails & vbLf & vbLf & _
                  "Продолжить на старых данных этих таблиц?", vbYesNo + vbExclamation + vbDefaultButton2, _
                  "Сборка отчёта") <> vbYes Then
            Err.Raise vbObjectError + 610, , "модель не обновилась, прошлый отчёт не тронут. " & _
                      Replace(Mid$(fails, 2), vbLf, "; ")
        End If
        Warn "Отчёт собран на старых данных таблиц, которые не обновились: " & Replace(Mid$(fails, 2), vbLf, "; ")
    Else
        WriteLog "Модель обновлена за " & Format(Now - t0, "nn:ss")
    End If
End Sub

' Подключение Power Query, загруженное в модель (тип OLEDB). Таблицы с листов и сама модель не в счёт
Private Function ConnInModel(ByVal c As Object) As Boolean
    On Error Resume Next
    ConnInModel = (c.Type = 1) And c.InModel
End Function

' Обновляет одно подключение и ждёт его конца: пусто, если всё прошло, иначе текст ошибки
Private Function RefreshConn(ByVal c As Object) As String
    Dim bg As Boolean, busy As Boolean, t As Single
    On Error Resume Next
    bg = c.OLEDBConnection.BackgroundQuery
    c.OLEDBConnection.BackgroundQuery = False
    Err.Clear
    c.Refresh
    If Err.Number <> 0 Then RefreshConn = IIf(Len(Err.Description) > 0, Err.Description, "ошибка " & Err.Number)
    Err.Clear
    t = Timer
    Do
        busy = False
        busy = c.OLEDBConnection.Refreshing
        If Not busy Then Exit Do
        DoEvents
        If Timer - t > 1800 Or Timer < t Then Exit Do
    Loop
    c.OLEDBConnection.BackgroundQuery = bg
End Function

' Из какого файла подключение берёт данные (для журнала): запрос по имени из строки подключения
' и его аргумент File.Contents или Folder.Files с подставленными запросами-параметрами
Private Function ConnSource(ByVal c As Object) As String
    Dim cs As String, nm As String, p As Long, qr As Object, names As String, texts As String
    On Error Resume Next
    cs = c.OLEDBConnection.Connection
    p = InStr(1, cs, "Location=", vbTextCompare)
    If p = 0 Then Exit Function
    nm = Mid$(cs, p + 9)
    If InStr(nm, ";") > 0 Then nm = Left$(nm, InStr(nm, ";") - 1)
    nm = Replace(nm, Chr(34), "")
    For Each qr In wb.Queries
        If qr.Name <> nm Then
            names = names & Chr(1) & qr.Name
            texts = texts & Chr(1) & FirstLiteral(qr.Formula)
        End If
    Next
    ConnSource = SourceArg(wb.Queries(nm).Formula, Mid$(names, 2), Mid$(texts, 2))
    If Len(ConnSource) > 0 Then ConnSource = ", файл " & ConnSource
End Function

' Путь из текста запроса Power Query: аргумент File.Contents (Folder.Files, Folder.Contents) до первой скобки.
' Имена других запросов (names, через Chr(1)) вне кавычек заменены их первой строкой в кавычках (texts),
' потом склейки « & » и кавычки убраны
Private Function SourceArg(ByVal f As String, ByVal names As String, ByVal texts As String) As String
    Dim p As Long, key As Variant, arg As String, nm() As String, tx() As String, part() As String
    Dim i As Long, j As Long, hit As String
    For Each key In Array("File.Contents(", "Folder.Files(", "Folder.Contents(")
        p = InStr(1, f, key, vbTextCompare)
        If p > 0 Then
            hit = key
            Exit For
        End If
    Next
    If p = 0 Then Exit Function
    arg = Mid$(f, p + Len(hit))
    If InStr(arg, ")") > 0 Then arg = Left$(arg, InStr(arg, ")") - 1)
    If Len(names) > 0 Then
        nm = Split(names, Chr(1))
        tx = Split(texts, Chr(1))
        part = Split(arg, Chr(34))
        For j = 0 To UBound(part) Step 2
            ' сначала метки на месте имён, потом тексты: подставленный путь не перебирается заново
            For i = 0 To UBound(nm)
                If Len(nm(i)) > 0 Then
                    If Len(tx(i)) > 0 Then part(j) = Replace(part(j), nm(i), Chr(2) & i & Chr(3))
                End If
            Next
            For i = 0 To UBound(nm)
                part(j) = Replace(part(j), Chr(2) & i & Chr(3), tx(i))
            Next
        Next
        arg = Join(part, Chr(34))
    End If
    arg = Replace(arg, Chr(34) & " & " & Chr(34), "")
    SourceArg = Trim$(Replace(arg, Chr(34), ""))
End Function

' Первая строка в кавычках вместе с кавычками (у запроса-параметра это его значение)
Private Function FirstLiteral(ByVal f As String) As String
    Dim a As Long, b As Long
    a = InStr(f, Chr(34))
    If a = 0 Then Exit Function
    b = InStr(a + 1, f, Chr(34))
    If b > a Then FirstLiteral = Mid$(f, a, b - a + 1)
End Function

' Сводка модели за последние три месяца в том же виде, что у x5_export.py и x5_build.py: PLU / с магазинами /
' с WD, итогов категории / с магазинами. Расхождение с блоком [monthly] build_report.txt значит, что модель читает не те
' файлы. Пропуск в последнем месяце - замечание. Сводка не останавливает сборку
Private Sub ModelPassport()
    Dim ado As Object, ok As Boolean, y As Long, m As Long, k As Long, d As Date, v As String, a() As String
    Dim mt As Object, rowsMsg As String, gaps As String
    Set passLines = New Collection
    On Error Resume Next
    For Each mt In wb.Model.ModelTables
        rowsMsg = rowsMsg & "; " & mt.Name & " " & Format(mt.RecordCount, "#,##0")
    Next
    Err.Clear
    Set ado = wb.Model.DataModelConnection.ModelConnection.ADOConnection
    If Not ado Is Nothing Then
        If ado.State = 0 Then ado.Open
    End If
    If ado Is Nothing Or Err.Number <> 0 Then
        WriteLog "Сводка модели не снята: " & Err.Description
        Exit Sub
    End If
    On Error GoTo 0
    If Len(rowsMsg) > 0 Then WriteLog "Строк в таблицах модели: " & Mid$(rowsMsg, 3)
    y = Val(DaxValue(ado, "EVALUATE ROW(""v"", YEAR(MAX('Календарь'[НачалоПериода])))", ok))
    If ok Then m = Val(DaxValue(ado, "EVALUATE ROW(""v"", MONTH(MAX('Календарь'[НачалоПериода])))", ok))
    If Not ok Or y = 0 Or m = 0 Then
        WriteLog "Сводка модели не снята: не нашёлся последний месяц календаря"
        Exit Sub
    End If
    WriteLog "Модель, последние месяцы: PLU / с магазинами / с WD, итогов категории / с магазинами"
    For k = 2 To 0 Step -1
        d = DateSerial(y, m - k, 1)
        v = DaxValue(ado, "EVALUATE ROW(""v"", " & PassCounts(d) & ")", ok)
        a = Split(v & "|||||", "|")
        If ok Then
            v = Format(d, "dd.mm.yyyy") & ": PLU " & a(0) & " / " & a(1) & " / " & a(2) & ", итогов " & a(3) & " / " & a(4)
            If k = 0 And Val(a(0)) > 0 Then
                If Val(a(1)) = 0 Then gaps = gaps & ", магазинов у PLU"
                If Val(a(2)) = 0 Then gaps = gaps & ", WD"
                If Val(a(3)) = 0 Then gaps = gaps & ", итогов категории"
                If Val(a(3)) > 0 And Val(a(4)) = 0 Then gaps = gaps & ", магазинов группы в итогах"
            End If
        Else
            v = Format(d, "dd.mm.yyyy") & ": не посчиталось, " & v
        End If
        passLines.Add v
        WriteLog "  " & v
    Next
    If Len(gaps) > 0 Then Warn "В модели за " & Format(DateSerial(y, m, 1), "mm.yyyy") & " есть продажи, но нет: " & _
        Mid$(gaps, 3) & ". Сверь с блоком [monthly] build_report.txt: если там они есть, модель читает другие файлы " & _
        "(файлы подключений выше в журнале)"
End Sub

' DAX: пять счётчиков месяца d одной строкой через «|»: строки PLU, из них с магазинами и с WD,
' итоги категории, из них с магазинами. Так же считают сводки x5_export.py и x5_build.py
Private Function PassCounts(ByVal d As Date) As String
    Dim f As String
    f = "'Календарь'[НачалоПериода] = DATE(" & Year(d) & ", " & Month(d) & ", 1)"
    PassCounts = "(CALCULATE(COUNTROWS('Факт'), " & f & ") + 0) & ""|"" & " & _
                 "(CALCULATE(COUNTROWS('Факт'), " & f & ", 'Факт'[TOTAL_Магазины] > 0) + 0) & ""|"" & " & _
                 "(CALCULATE(COUNTROWS('Факт'), " & f & ", 'Факт'[TOTAL_ВзвДистр] > 0) + 0) & ""|"" & " & _
                 "(CALCULATE(COUNTROWS('Категория'), " & f & ") + 0) & ""|"" & " & _
                 "(CALCULATE(COUNTROWS('Категория'), " & f & ", 'Категория'[TOTAL_Магазины] > 0) + 0)"
End Function

' Первое значение ответа на DAX-запрос; при ошибке ok = False и текст ошибки движка
Private Function DaxValue(ByVal ado As Object, ByVal qry As String, ByRef ok As Boolean) As String
    Dim rs As Object
    ok = False
    On Error GoTo Bad
    Set rs = CreateObject("ADODB.Recordset")
    rs.Open qry, ado
    If rs.EOF Then DaxValue = "" Else DaxValue = CStr(rs.Fields(0).Value & "")
    rs.Close
    ok = True
    Exit Function
Bad:
    DaxValue = Err.Description
End Function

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
           "VAR vShift = SWITCH(vCmp, ""PP"", (YEAR(vEnd) - YEAR(vStart)) * 12 + MONTH(vEnd) - MONTH(vStart) + 1, " & _
           """2YA"", 24, 12) "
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

' База индекса цены в формате: всё выбранное в срезах того же вида упаковки, внешних параметров и интервала веса,
' что у строки сводной (VALUES считаются в контексте строки, до снятия фильтров)
Private Function DFmt(ByVal x As String) As String
    DFmt = "CALCULATE(" & x & ", ALLSELECTED('Продукты'), VALUES('Продукты'[" & COL_PACK & "]), VALUES('Продукты'[" & _
           COL_PARAM & "]), VALUES('Продукты'[" & COL_WEIGHT & "]))"
End Function

' Всё выбранное в срезах: снимаются фильтры строк сводной, срезы категории и продукта остаются
Private Function DSel(ByVal x As String) As String
    DSel = "CALCULATE(" & x & ", ALLSELECTED('Продукты'))"
End Function

' Часть подписи продукта: в срезе одно значение - слово и значение, несколько - many, срез не тронут - пусто.
' Столбца нет в модели - пусто
Private Function DPick(ByVal col As String, ByVal word As String, ByVal many As String) As String
    Dim c As String
    If Not HasModelColumn("Продукты", col) Then DPick = """""": Exit Function
    c = "'Продукты'[" & col & "]"
    DPick = "IF(ISFILTERED(" & c & "), IF(HASONEVALUE(" & c & "), """ & word & """ & VALUES(" & c & "), """ & many & _
            """), """")"
End Function

' Значение среза продукта, если в нём выбрано ровно одно; иначе пусто
Private Function DOne(ByVal col As String) As String
    Dim c As String
    If Not HasModelColumn("Продукты", col) Then DOne = """""": Exit Function
    c = "'Продукты'[" & col & "]"
    DOne = "IF(ISFILTERED(" & c & ") && HASONEVALUE(" & c & "), VALUES(" & c & "), """")"
End Function

' Выбрано ли что-то в срезах продукта
Private Function DAnyProd() As String
    Dim col As Variant, s As String
    For Each col In Array(COL_PROD, COL_BRAND, COL_LINE, COL_ORIGIN, COL_COOK)
        If HasModelColumn("Продукты", CStr(col)) Then s = s & " || ISFILTERED('Продукты'[" & col & "])"
    Next
    If Len(s) = 0 Then DAnyProd = "FALSE()" Else DAnyProd = Mid$(s, 5)
End Function

' Продажи Маревен внутри текущего контекста. KEEPFILTERS обязателен: без него в строке другого производителя
' (сводная по производителям) фильтр «производитель = Маревен» заменял фильтр строки, и мера давала продажи
' Маревен по всему рынку в каждой строке. С KEEPFILTERS у чужого производителя пусто, у Маревен её продажи.
Private Function DOwn(ByVal x As String) As String
    DOwn = "CALCULATE(" & x & ", KEEPFILTERS('Продукты'[" & COL_PROD & "] = """ & OWN & """))"
End Function

' TDP одного месяца как доля: магазины с продажами SKU / магазины с продажами ПБП из таблицы итогов X5
Private Function DTdpM() As String
    DTdpM = "IF(CALCULATE(SUM('Категория'[TOTAL_Магазины])) > 0, DIVIDE(CALCULATE(SUM('Факт'[TOTAL_Магазины])), " & _
            "CALCULATE(SUM('Категория'[TOTAL_Магазины]))) + 0)"
End Function

' ABC и XYZ: 12 месяцев по последний месяц в фильтре (MAT), окно в срезах не действует
Private Function DMatF() As String
    DMatF = "FILTER(ALL('Календарь'), 'Календарь'[НачалоПериода] > EDATE(vEnd, -12) && 'Календарь'[НачалоПериода] <= vEnd)"
End Function

' Выражение для одного SKU (фильтр по названию остаётся) без фильтров производителя, бренда и линии
Private Function DKatSku(ByVal x As String) As String
    DKatSku = "CALCULATE(" & x & ", ALLEXCEPT('Продукты', 'Продукты'[Категория], 'Продукты'[" & COL_SKU & "]))"
End Function

' SKU всей выбранной категории: продажи за MAT (@s) и, если нужно, коэффициент вариации по 12 месяцам (@cv),
' пустой месяц - ноль. Для ABC без вариации: таблица легче
Private Function DAbcT(ByVal u As String, ByVal withCv As Boolean) As String
    DAbcT = "ADDCOLUMNS(CALCULATETABLE(VALUES('Продукты'[" & COL_SKU & "]), ALLEXCEPT('Продукты', 'Продукты'[Категория])), " & _
            """@s"", " & DKatSku("CALCULATE(" & u & ", " & DMatF() & ")") & ", ""@n"", " & DAbcN()
    If withCv Then DAbcT = DAbcT & ", ""@cv"", VAR vMm = ADDCOLUMNS(" & DMatF() & ", ""@q"", " & DKatSku(u) & _
                           " + 0) RETURN DIVIDE(STDEVX.P(vMm, [@q]), AVERAGEX(vMm, [@q]))"
    DAbcT = DAbcT & ")"
End Function

' Строки факта товара за MAT с продажами в штуках: товар в анализе ABC, если их больше нуля
Private Function DAbcN() As String
    DAbcN = DKatSku("CALCULATE(COUNTROWS('Факт'), 'Факт'[TOTAL_Шт] > 0, " & DMatF() & ")") & " + 0"
End Function

' Класс ABC по сумме продаж SKU выше (b) и продажам категории (vTot): 80% и 95% без дробных чисел в формуле,
' потому что русский Excel пишет DAX с десятичной запятой
Private Function AbcCls(ByVal b As String) As String
    AbcCls = "IF(" & b & " * 5 < vTot * 4, ""A"", IF(" & b & " * 20 < vTot * 19, ""B"", ""C""))"
End Function

' Класс XYZ по коэффициенту вариации: до 10% X, до 25% Y, выше Z
Private Function XyzCls(ByVal cv As String) As String
    XyzCls = "IF(" & cv & " * 10 <= 1, ""X"", IF(" & cv & " * 4 <= 1, ""Y"", ""Z""))"
End Function

' Ключ меры клетки: kind SKU или доля, a - A, B, C или пусто, x - X, Y, Z или пусто (пусто - итог по классу),
' own - мера матрицы Маревен
Private Function AbcKey(ByVal kind As String, ByVal a As String, ByVal x As String, ByVal forOwn As Boolean) As String
    AbcKey = "_ABC " & IIf(forOwn, "Маревен ", "") & kind & IIf(Len(a & x) > 0, " " & a & x, "")
End Function

' Пара мер клетки матрицы ABC/XYZ. Таблицы классов в модели не нужны: член чужой таблицы в CUBEVALUE
' русский Excel не нашёл (сборка 0.12), а мера с классом внутри считается как любая другая.
' own: SKU Маревен отбираются в самой мере, как в остальных мерах Маревен (KEEPFILTERS по производителю):
' член производителя в CUBEVALUE в сборке 0.12.1 матрицу Маревен не заполнил
Private Sub AbcCellMeasures(ByVal uT As String, ByVal a As String, ByVal x As String, ByVal forOwn As Boolean)
    Dim cols As String, cond As String, v As String, sel As String, lst As Boolean
    If Len(a) > 0 Then
        cols = ", ""@a"", VAR vMs = [@s] VAR vB = SUMX(FILTER(vT, [@s] >= vMs), [@s]) - vMs RETURN " & AbcCls("vB")
        cond = "[@a] = """ & a & """"
    End If
    If Len(x) > 0 Then
        cols = cols & ", ""@x"", " & XyzCls("[@cv]")
        cond = cond & IIf(Len(cond) > 0, " && ", "") & "[@x] = """ & x & """"
    End If
    sel = "VALUES('Продукты'[" & COL_SKU & "])"
    If forOwn Then sel = "CALCULATETABLE(" & sel & ", KEEPFILTERS('Продукты'[" & COL_PROD & "] = """ & OWN & """))"
    v = "VAR vT = " & DAbcT(uT, Len(x) > 0) & " VAR vTot = SUMX(vT, [@s]) VAR vC = " & _
        IIf(Len(cols) > 0, "ADDCOLUMNS(FILTER(vT, [@n] > 0)" & cols & ")", "FILTER(vT, [@n] > 0)") & _
        " VAR vSel = " & sel & " VAR vIn = FILTER(vC, CONTAINS(vSel, 'Продукты'[" & COL_SKU & _
        "], 'Продукты'[" & COL_SKU & "])) VAR vCell = " & IIf(Len(cond) > 0, "FILTER(vIn, " & cond & ")", "vIn")
    lst = (a = "A" And x = "X")
    If forOwn Then
        AddM AbcKey("SKU", a, x, True), DM(v, "COUNTROWS(vCell) + 0"), fInt, _
             "Число SKU Маревен с продажами за MAT в клетке матрицы Маревен; 16 мер, как у категории.", _
             "Классы по всей выбранной категории; SKU Маревен отбираются в мере по производителю.", True, lst
        AddM AbcKey("доля", a, x, True), DM(v, "DIVIDE(SUMX(vCell, [@s]), SUMX(vIn, [@s]))"), fPct1, _
             "Доля продаж Маревен за MAT у SKU Маревен клетки матрицы; 16 мер.", _
             "Продажи SKU Маревен клетки / продажи всех SKU Маревен категории.", True, lst
    Else
        AddM AbcKey("SKU", a, x, False), DM(v, "COUNTROWS(vCell) + 0"), fInt, _
             "Число SKU с продажами за MAT в клетке матрицы листа ABC и XYZ. В имени меры класс: AX, B, Z и так далее, " & _
             "без букв - все SKU. Таких мер 16: девять клеток и итоги.", _
             "Классы по всей выбранной категории; считаются SKU, попавшие в текущий фильтр продукта.", True, lst
        AddM AbcKey("доля", a, x, False), DM(v, "DIVIDE(SUMX(vCell, [@s]), SUMX(vIn, [@s]))"), fPct1, _
             "Доля продаж за MAT у SKU клетки матрицы, тоже 16 мер.", _
             "Продажи SKU клетки / продажи всех SKU в текущем фильтре продукта.", True, lst
    End If
End Sub

' Месяц с данными рынка: у всей группы есть продажи в выбранных сетях и регионах
Private Function DMonOk() As String
    DMonOk = "CALCULATE(SUM('Факт'[TOTAL_Руб]), ALL('Продукты')) > 0"
End Function

' Среднее по месяцам окна (без выбора окна - по месяцам в фильтре) и по месяцам сравнения; пустые месяцы пропускаются
Private Function DAvgWin(ByVal x As String) As String
    DAvgWin = "IF(vWin = """", AVERAGEX(VALUES('Календарь'[НачалоПериода]), " & x & "), AVERAGEX(" & DWinF() & ", " & x & "))"
End Function

Private Function DAvgCmp(ByVal x As String) As String
    DAvgCmp = "AVERAGEX(" & DCmpF() & ", " & x & ")"
End Function

' Магазины с продажами SKU за месяц: 0, если у рынка в месяце продажи есть, а у SKU нет
Private Function DStoreM() As String
    DStoreM = "IF(" & DMonOk() & ", CALCULATE(SUM('Факт'[TOTAL_Магазины])) + 0)"
End Function

' Магазины X5 с товарами группы за месяц из итогов X5; пусто, если X5 их не дала
Private Function DGrpStoreM() As String
    DGrpStoreM = "IF(CALCULATE(SUM('Категория'[TOTAL_Магазины])) > 0, CALCULATE(SUM('Категория'[TOTAL_Магазины])))"
End Function

' Сумма WD по SKU за месяц, %: WD каждой пары сеть-регион взвешена продажами всей группы в этой паре,
' знаменатель - продажи группы во всех выбранных сетях и регионах (пары без продаж SKU дают 0)
Private Function DWdM() As String
    Dim g As String
    g = "CALCULATE(SUM('Факт'[TOTAL_Руб]), ALL('Продукты'))"
    ' внешний CALCULATE переносит месяц из AVERAGEX в фильтр, иначе SUMMARIZE видел бы пары только из месяца среза
    DWdM = "IF(" & g & " > 0, DIVIDE(CALCULATE(SUMX(SUMMARIZE('Факт', 'Факт'[Сеть], 'Факт'[Регион]), " & _
           "CALCULATE(SUM('Факт'[TOTAL_ВзвДистр])) * " & g & ")), " & g & ") + 0)"
End Function

Private Function DTdpWin() As String
    DTdpWin = "IF(vWin = """", AVERAGEX(VALUES('Календарь'[НачалоПериода]), " & DTdpM() & "), " & _
              "AVERAGEX(" & DWinF() & ", " & DTdpM() & "))"
End Function

Private Function DTdpCmp() As String
    DTdpCmp = "AVERAGEX(" & DCmpF() & ", " & DTdpM() & ")"
End Function

' Изменение доли num/den в п.п. Пусто, если знаменателя нет в окне или в сравнении (строка пропала или появилась):
' раньше пропавший сегмент давал -100 п.п. Числителя нет в одном из периодов: доля 0, изменение считается.
' Числителя нет в обоих периодах: пусто, иначе сводные показали бы строки без продаж с нулём.
Private Function DShareChg(ByVal num As String, ByVal den As String) As String
    DShareChg = DM("VAR vNa = " & DWin(num) & " VAR vNb = " & DCmp(num) & " VAR vDa = " & DWin(den) & " VAR vDb = " & _
                   DCmp(den) & " VAR vA = DIVIDE(vNa + 0, vDa) VAR vB = DIVIDE(vNb + 0, vDb)", _
                   "IF(vDa <> 0 && vDb <> 0 && (vNa <> 0 || vNb <> 0), (vA - vB) * 100)")
End Function

' Изменение отношения num/den в % (цены). Пусто, если цены нет в окне или в сравнении: раньше было -100%.
Private Function DRatioChg(ByVal num As String, ByVal den As String) As String
    DRatioChg = DM("VAR vA = DIVIDE(" & DWin(num) & ", " & DWin(den) & ") VAR vB = DIVIDE(" & DCmp(num) & ", " & _
                   DCmp(den) & ")", "IF(vA > 0 && vB > 0, DIVIDE(vA, vB) - 1)")
End Function

' Добавляет меру в таблицу «Отчёт». Если имя занято вашей мерой, к имени добавляется « (отчёт)».
Private Sub AddM(ByVal key As String, ByVal dax As String, ByVal fmt As Object, Optional ByVal what As String = "", _
                 Optional ByVal how As String = "", Optional ByVal service As Boolean = False, _
                 Optional ByVal listed As Boolean = True)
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
    If listed Then gloss.Add Array(key, what, how, service)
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
    MakeCache pt, "srMfr", "[Продукты].[" & COL_PROD & "]", XL_SORT_SOURCE
    MakeCache pt, "srBrand", "[Продукты].[" & COL_BRAND & "]", XL_SORT_SOURCE
    MakeCache pt, "srLine", "[Продукты].[" & COL_LINE & "]", XL_SORT_SOURCE
    ' происхождение и способ приготовления заполнены для лапши и Азии; нет столбца в модели - нет и среза
    If HasModelColumn("Продукты", COL_ORIGIN) Then
        MakeCache pt, "srOrigin", "[Продукты].[" & COL_ORIGIN & "]", XL_SORT_SOURCE
    Else
        WriteLog "Среза «" & COL_ORIGIN & "» нет: в «Продукты» нет такого видимого столбца"
    End If
    If HasModelColumn("Продукты", COL_COOK) Then
        MakeCache pt, "srCook", "[Продукты].[" & COL_COOK & "]", XL_SORT_SOURCE
    Else
        WriteLog "Среза «" & COL_COOK & "» нет: в «Продукты» нет такого видимого столбца"
    End If
    If srOk.Count = 0 Then
        Warn "Срезы не создались. Отчёт строится без них, на значениях по умолчанию."
    Else
        WriteLog "Срезы созданы: " & srOk.Count & " из " & (UBound(Split(CACHES, " ")) + 1) & " (способ " & scWay & ")"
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

' Срезы листа: полоса в строках 8-17 (сверху окно, сравнение, единица, сеть; снизу месяц, ФО, регион) и панель
' «Продукт» справа в столбцах Q:T: категория, производитель, бренд, продуктовая линия. Списки в панели длинные,
' поэтому срезы высокие и в один столбец. Срезы общие для книги: выбор на одном листе действует на всех.
Private Sub AddSlicerBand(ByVal ws As Object, ByVal key As String)
    Dim x0 As Double, y0 As Double, wAll As Double, g As Double, w As Double, x As Double
    Dim px As Double, pw As Double, i As Long, cacheNames As Variant, cols As Variant, caps As Variant
    x0 = ws.Range("B8").Left
    y0 = ws.Range("B8").Top + 2
    wAll = ws.Range("B8:O8").Width
    g = 6
    x = x0
    w = (wAll - 3 * g) * 0.28
    PutSlicer ws, key, "srWindow", "[Окно].[Окно].[Окно]", "Период", y0, x, w, 46, 4
    x = x + w + g
    w = (wAll - 3 * g) * 0.16
    PutSlicer ws, key, "srCompare", "[Сравнение].[Сравнение].[Сравнение]", "Сравнение", y0, x, w, 46, 3
    x = x + w + g
    w = (wAll - 3 * g) * 0.2
    PutSlicer ws, key, "srUnit", "[Единица].[Единица].[Единица]", "Единица", y0, x, w, 46, 3
    x = x + w + g
    PutSlicer ws, key, "srNet", "[Сети].[Сеть].[Сеть]", "Сеть", y0, x, x0 + wAll - x, 46, 3
    x = x0
    w = (wAll - 2 * g) * 0.17
    PutSlicer ws, key, "srPeriod", "[Календарь].[МесяцМетка].[МесяцМетка]", "Последний месяц", y0 + 52, x, w, 100, 1
    x = x + w + g
    w = (wAll - 2 * g) * 0.36
    PutSlicer ws, key, "srFO", "[Регионы].[ФО].[ФО]", "ФО", y0 + 52, x, w, 100, 2
    x = x + w + g
    PutSlicer ws, key, "srRegion", "[Регионы].[СубъектРФ].[СубъектРФ]", "Регион", y0 + 52, x, x0 + wAll - x, 100, 2
    px = ws.Range("Q8").Left
    pw = ws.Range("Q8:T8").Width
    cacheNames = Array("srCat", "srMfr", "srBrand", "srLine")
    cols = Array("Категория", COL_PROD, COL_BRAND, COL_LINE)
    caps = Array("Категория", "Производитель", "Бренд", "Продуктовая линия")
    For i = 0 To 3
        PutSlicer ws, key, CStr(cacheNames(i)), "[Продукты].[" & cols(i) & "].[" & cols(i) & "]", CStr(caps(i)), _
                  y0 + i * 193, px, pw, 187, 1
    Next
    ' происхождение и способ приготовления: два коротких среза рядом под продуктовой линией
    PutSlicer ws, key, "srOrigin", "[Продукты].[" & COL_ORIGIN & "].[" & COL_ORIGIN & "]", "Происхождение", _
              y0 + 4 * 193, px, (pw - 6) / 2, 96, 1
    PutSlicer ws, key, "srCook", "[Продукты].[" & COL_COOK & "].[" & COL_COOK & "]", "Способ приготовления", _
              y0 + 4 * 193, px + (pw - 6) / 2 + 6, (pw - 6) / 2, 96, 1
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

' Подключает сводную к созданным срезам из списка: CACHES - все срезы, CACHES_MKT - без срезов продукта
' (такая сводная считает всю выбранную категорию, что бы ни было выбрано в панели «Продукт»)
Private Sub ConnectPivot(ByVal pt As Object, ByVal cacheList As String)
    Dim nm As Variant, xb As Excel.Workbook, xpt As Excel.PivotTable
    Set xb = wb
    Set xpt = pt
    For Each nm In Split(cacheList, " ")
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
        Case "srWindow": SlicerCaption = "Период"
        Case "srCompare": SlicerCaption = "Сравнение"
        Case "srUnit": SlicerCaption = "Единица"
        Case "srNet": SlicerCaption = "Сеть"
        Case "srFO": SlicerCaption = "ФО"
        Case "srRegion": SlicerCaption = "Регион"
        Case "srCat": SlicerCaption = "Категория"
        Case "srMfr": SlicerCaption = "Производитель"
        Case "srBrand": SlicerCaption = "Бренд"
        Case "srLine": SlicerCaption = "Продуктовая линия"
        Case "srOrigin": SlicerCaption = "Происхождение"
        Case "srCook": SlicerCaption = "Способ приготовления"
        Case Else: SlicerCaption = nm
    End Select
End Function

' Служебные ячейки на скрытом листе настроек. Формулы листов ссылаются на них по именам отч_...
Private Sub BuildControls()
    Dim ws As Object, items As Variant, i As Long, xb As Excel.Workbook
    Set ws = wb.Worksheets(SH_SET)
    Set xb = wb
    items = Array( _
        Array("окно", "Выбранный период (пусто: все месяцы в фильтре)", "=IFERROR(" & CVK("_Окно", "srWindow") & ","""")"), _
        Array("сравн", "Сравнение", "=IFERROR(" & CVK("_Сравнение", "srCompare") & ",""YA"")"), _
        Array("ед", "Единица", "=IFERROR(" & CVK("_Единица", "srUnit") & ",""руб"")"), _
        Array("масштаб", "Делитель продаж", "=IF(отч_ед=""кг"",1000,1000000)"), _
        Array("ед_подп", "Подпись единицы", "=IF(отч_ед=""кг"",""т"",IF(отч_ед=""шт"",""млн шт"",""млн руб""))"), _
        Array("начало", "Первый месяц периода", "=IFERROR(" & CVK("_Начало окна", "srPeriod,srWindow") & ",0)"), _
        Array("конец", "Последний месяц периода", "=IFERROR(" & CVK("_Конец окна", "srPeriod,srWindow") & ",0)"), _
        Array("с_начало", "Первый месяц сравнения", "=IFERROR(" & CVK("_Начало сравнения", "srPeriod,srWindow,srCompare") & ",0)"), _
        Array("с_конец", "Последний месяц сравнения", "=IFERROR(" & CVK("_Конец сравнения", "srPeriod,srWindow,srCompare") & ",0)"), _
        Array("первый", "Первый месяц в кубе", "=IFERROR(" & CVK("_Первый месяц данных", "") & ",0)"), _
        Array("последний", "Последний месяц в кубе", "=IFERROR(" & CVK("_Последний месяц данных", "") & ",0)"), _
        Array("рынок", "Рынок", "=IFERROR(" & CVK("_Рынок", "srNet,srFO,srRegion") & ","""")"), _
        Array("категория", "Категория", "=IFERROR(" & CVK("_Категория", "srCat") & ","""")"), _
        Array("продукт", "Выбор в срезах продукта текстом", "=IFERROR(" & CVK("_Продукт", PROD_SR) & ","""")"), _
        Array("выбор", "Короткая подпись выбранного продукта", "=IFERROR(" & CVK("_Выбор", PROD_SR) & ","""")"), _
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
Private Function FxMonName(ByVal ref As String) As String
    FxMonName = "CHOOSE(MOD(" & ref & ",100),""Jan"",""Feb"",""Mar"",""Apr"",""May"",""Jun"",""Jul"",""Aug"",""Sep"",""Oct"",""Nov"",""Dec"")"
End Function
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
    Dim fj As String
    Set ws = NewSheet(SH_CAT)
    SetGrid ws, 26
    SheetHeader ws, "Обзор ключевых показателей категорий"
    AddSlicerBand ws, "s1"

    ' плитки в три ряда: продажи и цены; промо, карты, магазины X5 и SKU; дистрибуция (строки 27-29)
    ws.Rows(26).RowHeight = 8
    ws.Rows(27).RowHeight = 14
    ws.Rows(28).RowHeight = 28
    ws.Rows(29).RowHeight = 14
    ws.Rows(30).RowHeight = 10
    ws.Rows(31).RowHeight = 18
    ws.Rows(49).RowHeight = 15
    ws.Rows(50).RowHeight = 15
    ws.Rows(51).RowHeight = 10
    ws.Rows(52).RowHeight = 18
    ws.Rows(69).RowHeight = 15
    Tile ws, 19, 2, 2, "=""Продажи, ""&отч_ед_подп", "Продажи", F_SALES, "Прирост, %", F_GROWTH, True
    Tile ws, 19, 4, 4, "Цена за шт, руб", "Цена за шт", F_PRICE, "Изм. цены за шт, %", F_CHG
    Tile ws, 19, 8, 4, "Цена за кг, руб", "Цена за кг", F_PRICE, "Изм. цены за кг, %", F_CHG
    Tile ws, 19, 12, 4, "Доля Маревен", "Доля Маревен в категории", F_PCT, "Изм. доли Маревен, п.п.", F_PP_GOOD
    Tile ws, 23, 2, 2, "Доля промо", "Доля промо", F_PCT, "Изм. доли промо, п.п.", F_PP
    Tile ws, 23, 4, 4, "Доля продаж по картам", "Доля по картам", F_PCT, "Изм. доли по картам, п.п.", F_PP
    ' магазины X5 с товарами группы: это рост сети, а не результат категории, поэтому изменение без цвета
    Tile ws, 23, 8, 4, "Магазины X5 с товарами группы", "Магазины X5", F_INT, "Изм. магазинов X5, %", F_CHG
    Tile ws, 23, 12, 4, "SKU с продажами", "SKU с продажами", F_INT, "Изм. SKU с продажами", F_DINT
    ' среднее число SKU в магазине (TDP / 100): если в итогах X5 нет магазинов за месяцы окна, плитка так и пишет,
    ' а не стоит пустой. Две широкие плитки: обычное среднее и с учётом оборота магазинов
    TileF ws, 27, 2, 6, "Среднее число SKU в магазине", "=IFERROR(IF(ISNUMBER(" & _
          CVK("Среднее число SKU в магазине", ALLP_SR) & ")," & CVK("Среднее число SKU в магазине", ALLP_SR) & _
          ",""-""),""-"")", F_SKU1, "=IFERROR(IF(ISNUMBER(" & CVK("Среднее число SKU в магазине", ALLP_SR) & ")," & _
          CVK("Изм. среднего числа SKU в магазине", ALLP_SR) & ",""в данных X5 нет числа магазинов группы за ""&" & _
          FxRange("отч_начало", "отч_конец") & "),"""")", F_DSKU_GOOD & ";[Red]@", 18
    TileF ws, 27, 8, 8, "Среднее число SKU в магазине, с учётом оборота", "=IFERROR(" & _
          CVK("Среднее число SKU с учётом оборота", ALLP_SR) & ",""-"")", F_SKU1, "=IFERROR(" & _
          CVK("Изм. среднего числа SKU с учётом оборота", ALLP_SR) & ","""")", F_DSKU_GOOD, 18

    ' 12 месяцев MAT по последний месяц окна (скрытые столбцы AA:AO, строки 6-17): продажи и TDP за три года.
    ' По оси только месяц, год в имени линии (строка 4): у точки линии «год назад» подсказка не показывает текущий год
    ws.Range("AA4:AE4").Value = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Месяц")
    For i = 0 To 11
        ws.Cells(6 + i, 27).Value = 11 - i
    Next
    ws.Range("AB6:AB17").Formula = "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-AA6"
    ws.Range("AC6:AC17").Formula = "=INT(AB6/12)*100+MOD(AB6,12)+1"
    ws.Range("AD6:AD17").Formula = "=""[Календарь].[Период].&[""&AC6&""]"""
    ws.Range("AE6:AE17").Formula = "=IFERROR(" & FxMonName("AC6") & ","""")"
    ' имена линий: период каждой (последние 12 месяцев, год назад, два года назад)
    For i = 0 To 2
        ws.Cells(4, 32 + i).Formula = "=IFERROR(" & FxMon("(AC6-" & (100 * i) & ")") & "&"" - ""&" & _
                                      FxMon("(AC17-" & (100 * i) & ")") & ","""")"
    Next
    ws.Range("AI4").Formula = "=AF4"
    ws.Range("AJ4").Formula = "=AG4"
    ws.Range("AM4").Formula = "=AH4"
    ' продажи месяца, тот же месяц год назад и два года назад: без окна мера даёт сумму за месяц
    ws.Range("AF6:AF17").Formula = "=IFERROR(" & CVK("Продажи", TRENDP_SR, ",AD6") & "/отч_масштаб,NA())"
    ws.Range("AG6:AG17").Formula = "=IFERROR(" & CVK("Продажи, сравнение", TRENDP_SR, ",AD6") & "/отч_масштаб,NA())"
    ws.Range("AH6:AH17").Formula = "=IFERROR(" & CVK("Продажи, сравнение", TRENDP_SR, ",AD6" & CMP_2YA) & _
                                   "/отч_масштаб,NA())"
    ' среднее число SKU в магазине за месяц и те же месяцы год и два года назад; месяц без магазинов в итогах X5
    ' на графике пустой
    ws.Range("AI6:AI17").Formula = "=IFERROR(IF(ISNUMBER(" & CVK("Среднее число SKU в магазине", TRENDP_SR, ",AD6") & _
                                   ")," & CVK("Среднее число SKU в магазине", TRENDP_SR, ",AD6") & ",NA()),NA())"
    ws.Range("AJ6:AJ17").Formula = "=IFERROR(IF(ISNUMBER(" & CVK("Среднее число SKU в магазине", TRENDP_SR, _
                                   ",""[Календарь].[Период].&[""&(AC6-100)&""]""") & ")," & _
                                   CVK("Среднее число SKU в магазине", TRENDP_SR, ",""[Календарь].[Период].&[""&(AC6-100)&""]""") & _
                                   ",NA()),NA())"
    ws.Range("AM6:AM17").Formula = "=IFERROR(IF(ISNUMBER(" & CVK("Среднее число SKU в магазине", TRENDP_SR, _
                                   ",""[Календарь].[Период].&[""&(AC6-200)&""]""") & ")," & _
                                   CVK("Среднее число SKU в магазине", TRENDP_SR, ",""[Календарь].[Период].&[""&(AC6-200)&""]""") & _
                                   ",NA()),NA())"
    ws.Range("AF6:AH17").NumberFormat = F_CH_NUM
    ws.Range("AI6:AJ17").NumberFormat = F_SKU1
    ws.Range("AM6:AM17").NumberFormat = F_SKU1
    ' месяцы без TDP (в итогах X5 нет числа магазинов): сначала два года назад, потом год назад, потом последние 12,
    ' для подписи под графиком
    ws.Range("AK4:AL4").Value = Array("Нет TDP", "Нет TDP год назад")
    ws.Range("AO4").Value = "Нет TDP два года назад"
    ws.Range("AK6:AK17").Formula = "=IF(ISNA(AI6),IFERROR(" & FxMon("AC6") & ","""")&"", "","""")"
    ws.Range("AL6:AL17").Formula = "=IF(ISNA(AJ6),IFERROR(" & FxMon("(AC6-100)") & ","""")&"", "","""")"
    ws.Range("AO6:AO17").Formula = "=IF(ISNA(AM6),IFERROR(" & FxMon("(AC6-200)") & ","""")&"", "","""")"
    fj = ""
    For i = 6 To 17
        fj = fj & "&AO" & i
    Next
    For i = 6 To 17
        fj = fj & "&AL" & i
    Next
    For i = 6 To 17
        fj = fj & "&AK" & i
    Next
    ws.Range("AK5").Formula = "=" & Mid$(fj, 2)

    ' факторы за 2 MAT: 24 месяца по последний месяц окна (скрытые строки 20-43). Каждый месяц - MAT, который им
    ' заканчивается, к тем же 12 месяцам год назад; млн руб. Окно и сравнение заданы членами куба (DEC_WIN),
    ' поэтому график не меняется при выборе окна и сравнения в срезах.
    ' Штуки: полка и спрос вместе, если в итогах X5 нет магазинов ни за один месяц MAT или его сравнения.
    ws.Range("AA19:AK19").Value = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Подпись", "Полка", _
                                        "Спрос", "Штуки", "Вес", "Цена за кг", "Изменение")
    For i = 0 To 23
        ws.Cells(20 + i, 27).Value = 23 - i
    Next
    ws.Range("AB20:AB43").Formula = "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-AA20"
    ws.Range("AC20:AC43").Formula = "=INT(AB20/12)*100+MOD(AB20,12)+1"
    ws.Range("AD20:AD43").Formula = "=""[Календарь].[Период].&[""&AC20&""]"""
    ws.Range("AE20:AE43").Formula = "=IFERROR(" & FxMonAxis("AC20") & ","""")"
    keys = Array("Вклад полки, руб", "Вклад спроса, руб", "Вклад штук, руб", "Вклад веса упаковки, руб", _
                 "Вклад цены за кг, руб", "Изменение продаж, руб")
    For i = 0 To 5
        ws.Range(ws.Cells(20, 32 + i), ws.Cells(43, 32 + i)).Formula = "=IFERROR(" & _
            CVK(CStr(keys(i)), MKTP_SR, ",AD20" & DEC_WIN) & "/1000000,NA())"
    Next
    ws.Range("AF20:AJ43").NumberFormat = F_CH_NUM
    ws.Range("AK20:AK43").NumberFormat = F_CH_DELTA
    ' месяцы без магазинов в итогах X5 за 36 месяцев по последний месяц графика: для подписи под графиком
    ws.Range("AN4").Value = "Нет магазинов"
    ws.Range("AN5").Formula = "=IFERROR(" & CVK("_Нет магазинов в итогах X5", MKT_SR, ",AD17") & ","""")"

    SectionTitle ws, "B31", "Факторы изменения продаж по месяцам, млн руб: MAT к YA за последние 2 MAT"
    Set ch = NewChart(ws, "B32:O48")
    names = Array("Полка (TDP)", "Спрос на точку", "Штуки: полка и спрос", "Вес упаковки", "Цена за кг", "Изменение продаж")
    For i = 0 To 5
        AddSeries ch, CStr(names(i)), ws.Range(ws.Cells(20, 32 + i), ws.Cells(43, 32 + i)), ws.Range("AE20:AE43")
    Next
    StyleDecomp ch
    MatLabels ch, 6, "#,##0"
    NoteText ws, "B49", "Всегда MAT к YA. Каждый столбец: MAT, который заканчивается этим месяцем, к тем же 12 месяцам " & _
                        "год назад. Столбцы: вклад факторов, линия: изменение продаж. Период и сравнение в срезах не влияют."
    NoteText ws, "B50", "=IF(AN5="""","""",""В данных X5 нет числа магазинов группы за ""&AN5&"": TDP в MAT посчитан по остальным месяцам. "")" & _
                        "&IF(COUNT(AH20:AH43)>0,""Серый столбец «Штуки»: полка и спрос вместе."","""")"

    SectionTitle ws, "B52", "=""Продажи, ""&отч_ед_подп&"" за последние 3 года"""
    Set ch = NewChart(ws, "B53:G68")
    For i = 0 To 2
        AddSeriesRef ch, ws.Cells(4, 32 + i), ws.Range(ws.Cells(6, 32 + i), ws.Cells(17, 32 + i)), ws.Range("AE6:AE17")
    Next
    StyleLines ch
    SectionTitle ws, "H52", "Среднее число SKU в магазине за последние 3 года"
    Set ch = NewChart(ws, "H53:O68")
    AddSeriesRef ch, ws.Range("AI4"), ws.Range("AI6:AI17"), ws.Range("AE6:AE17")
    AddSeriesRef ch, ws.Range("AJ4"), ws.Range("AJ6:AJ17"), ws.Range("AE6:AE17")
    AddSeriesRef ch, ws.Range("AM4"), ws.Range("AM6:AM17"), ws.Range("AE6:AE17")
    StyleLines ch
    NoteText ws, "B69", "Линии подписаны периодами, по оси только месяц. Период и сравнение в срезах на графики не влияют."
    NoteText ws, "H69", "=IF(AK5="""","""",""В данных X5 нет числа магазинов группы за ""&LEFT(AK5,LEN(AK5)-2)&" & _
                        """: среднее число SKU за эти месяцы не считается, точек нет."")"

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
    Dim t As Long, hl As Long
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
    t = CAT_TOP                      ' заголовок раздела; ниже подпись, шапка, строка всей ПБП и категории
    hl = 48 + N_CAT_ROWS             ' список категорий и их место: скрытые столбцы AQ:AS, строки 46-68
    last = t + 3 + N_CAT_ROWS
    ws.Rows(t + 2).RowHeight = 30
    SectionTitle ws, "B" & t, "Категории: продажи, доли и цены за период"
    With ws.Range("B" & (t + 1))
        .Value = "Вся ПБП в выбранных сетях и регионах. Срезы категории и продукта на таблицу не действуют. Порядок по продажам за период."
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With
    ws.Cells(t + 2, 2).Value = "Категория"
    For i = 0 To UBound(cols)
        If Left$(cols(i)(0), 1) = "=" Then ws.Cells(t + 2, 3 + i).Formula = cols(i)(0) Else ws.Cells(t + 2, 3 + i).Value = cols(i)(0)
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
        ws.Cells(r, 45).Formula = "=IF(AR" & r & "="""","""",COUNTIF($AR$49:$AR$" & hl & ","">""&AR" & r & _
                                  ")+COUNTIF($AR$49:AR" & r & ",AR" & r & "))"
        ws.Cells(t + 3 + k, 2).Formula = "=IFERROR(INDEX($AQ$49:$AQ$" & hl & ",MATCH(" & k & ",$AS$49:$AS$" & hl & _
                                         ",0)),"""")"
    Next

    ' Строка t + 3: вся ПБП; ниже категории по месту. Без срезов продукта: доля в ПБП считается от всей ПБП, и при
    ' выборе в панели «Продукт» строки и итог показывали бы только выбранное, а доли в сумме меньше 100%
    ws.Cells(t + 3, 2).Value = "Вся ПБП"
    For r = t + 3 To last
        If r = t + 3 Then mem = "" Else mem = ",""[Продукты].[Категория].&[""&$B" & r & "&""]"""
        For i = 0 To UBound(cols)
            f = CVK(CStr(cols(i)(1)), TAB_SR, mem)
            If cols(i)(3) Then f = f & "/отч_масштаб"
            f = "IFERROR(" & f & ","""")"
            If r > t + 3 Then f = "IF($B" & r & "="""",""""," & f & ")"
            ws.Cells(r, 3 + i).Formula = "=" & f
            ws.Cells(r, 3 + i).NumberFormat = cols(i)(2)
        Next
    Next

    ' Оформление: шапка, итог ПБП, линии под заполненными строками, столбцы Маревен подсвечены
    With ws.Range(ws.Cells(t + 2, 2), ws.Cells(t + 2, 15))
        .Font.Bold = True
        .Font.Color = C_INK
        .Interior.Color = C_TILE
        .WrapText = True
        .VerticalAlignment = XL_CENTER
        .HorizontalAlignment = XL_CENTER
    End With
    ws.Cells(t + 2, 2).HorizontalAlignment = XL_LEFT
    With ws.Range(ws.Cells(t + 3, 2), ws.Cells(t + 3, 15))
        .Font.Bold = True
        .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_EDGE_BOTTOM).Color = C_INK2
    End With
    ws.Range(ws.Cells(t + 2, 7), ws.Cells(t + 3, 8)).Interior.Color = C_WASH
    RowLines ws, t + 4, last, 15
    RowWash ws, t + 4, last, 7, 8
    ShareBars ws.Range("E" & (t + 4) & ":E" & last)
End Sub

'==============================================================================
'  Резюме: последний лист отчёта
'==============================================================================

' ABC и XYZ: классический анализ ассортимента. Всегда MAT по выбранный месяц (XYZ нужны 12 месяцев), окно в срезах
' не действует, единица действует. Классы считаются по всей выбранной категории: фильтры производителя, бренда и линии
' их не меняют, а только сужают сводную SKU.
Private Sub BuildAbc()
    Dim ws As Object, i As Long, j As Long, r As Long, k As Long, c0 As Long
    Dim ca As String, cx As String, d As String, ab As Variant, xy As Variant, labs As Variant, heat As Object, hc As Object
    Set ws = NewSheet(SH_ABC)
    SetGrid ws, 46
    SheetHeader ws, "ABC и XYZ: вклад SKU в продажи и стабильность спроса"
    ws.Range("B5").Formula = "=""ПЕРИОД: MAT (""&" & FxRange(MAT_START, "отч_конец") & _
                             "&""), ABC и XYZ всегда за 12 месяцев по выбранный месяц"""
    AddSlicerBand ws, "s9"
    ws.Rows("23:25").Hidden = True
    ab = Array("A", "B", "C")
    xy = Array("X", "Y", "Z")

    ' плитки: по всей выбранной категории; класс и Маревен заданы в самих мерах (_ABC ...), без членов куба
    subStep = "плитки"
    TileF ws, 19, 2, 2, "SKU с продажами за MAT", "=IFERROR(" & CVK(AbcKey("SKU", "", "", False), ALL_SR) & ",""-"")", F_INT, _
          "=IFERROR(""A: ""&" & CVK(AbcKey("SKU", "A", "", False), ALL_SR) & "&"", B: ""&" & CVK(AbcKey("SKU", "B", "", False), ALL_SR) & _
          "&"", C: ""&" & CVK(AbcKey("SKU", "C", "", False), ALL_SR) & ","""")", "@", 18
    TileF ws, 19, 4, 4, "Класс A: доля SKU", "=IFERROR(" & CVK(AbcKey("SKU", "A", "", False), ALL_SR) & "/" & _
          CVK(AbcKey("SKU", "", "", False), ALL_SR) & ",""-"")", F_PCT, "=IFERROR(" & CVK(AbcKey("доля", "A", "", False), ALL_SR) & _
          ","""")", F_ABC_SALES, 18
    TileF ws, 19, 8, 4, "Класс X: стабильный спрос", "=IFERROR(" & CVK(AbcKey("SKU", "", "X", False), ALL_SR) & ",""-"")", _
          F_ABC_SKU, "=IFERROR(" & CVK(AbcKey("доля", "", "X", False), ALL_SR) & ","""")", F_ABC_SHARE, 18
    TileF ws, 19, 12, 4, "Маревен в классе A", "=IFERROR(" & CVK(AbcKey("SKU", "A", "", True), ALL_SR) & ",""-"")", _
          F_ABC_SKU, "=IFERROR(""из ""&" & CVK(AbcKey("SKU", "A", "", False), ALL_SR) & "&"" SKU класса A в категории"","""")", _
          "@", 18

    ' матрицы 3 на 3: доля продаж (верхняя строка пары) и число SKU (нижняя). Слева вся категория, справа Маревен
    ws.Rows(26).RowHeight = 10
    ws.Rows(27).RowHeight = 18
    ws.Rows(28).RowHeight = 22
    For r = 29 To 36
        ws.Rows(r).RowHeight = IIf(r Mod 2 = 1, 20, 14)
    Next
    For i = 0 To 1
        c0 = IIf(i = 0, 2, 8)
        If i = 0 Then
            subStep = "матрица категории"
            labs = Array("A: первые 80% продаж", "B: следующие 15%", "C: остальные 5%", "Итого")
            SectionTitle ws, "B27", "Вся категория: доля продаж и число SKU по классам"
        Else
            subStep = "матрица Маревен"
            labs = Array("A", "B", "C", "Итого")
            SectionTitle ws, "H27", "Маревен: доля продаж Маревен и число SKU по классам"
        End If
        ws.Range(ws.Cells(28, c0), ws.Cells(28, c0 + 4)).Value = Array("", "X", "Y", "Z", "Итого")
        With ws.Range(ws.Cells(28, c0), ws.Cells(28, c0 + 4))
            .Font.Bold = True
            .Interior.Color = C_TILE
            .HorizontalAlignment = XL_CENTER
            .VerticalAlignment = XL_CENTER
            .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
            .Borders(XL_EDGE_BOTTOM).Color = C_INK2
        End With
        Set heat = Nothing
        For r = 0 To 3
            ws.Cells(29 + 2 * r, c0).Value = labs(r)
            ws.Cells(29 + 2 * r, c0).Font.Bold = True
            ca = IIf(r < 3, ab(IIf(r < 3, r, 0)), "")
            For j = 0 To 3
                cx = IIf(j < 3, xy(IIf(j < 3, j, 0)), "")
                ws.Cells(29 + 2 * r, c0 + 1 + j).Formula = "=IFERROR(" & CVK(AbcKey("доля", ca, cx, i = 1), ALL_SR) & ","""")"
                ws.Cells(30 + 2 * r, c0 + 1 + j).Formula = "=IFERROR(" & CVK(AbcKey("SKU", ca, cx, i = 1), ALL_SR) & ","""")"
            Next
            With ws.Range(ws.Cells(29 + 2 * r, c0 + 1), ws.Cells(29 + 2 * r, c0 + 4))
                .NumberFormat = F_PCT
                .Font.Bold = True
                .HorizontalAlignment = XL_CENTER
            End With
            With ws.Range(ws.Cells(30 + 2 * r, c0 + 1), ws.Cells(30 + 2 * r, c0 + 4))
                .NumberFormat = F_ABC_SKU
                .Font.Size = 8
                .Font.Color = C_INK2
                .HorizontalAlignment = XL_CENTER
            End With
            With ws.Range(ws.Cells(30 + 2 * r, c0), ws.Cells(30 + 2 * r, c0 + 4)).Borders(XL_EDGE_BOTTOM)
                .LineStyle = XL_CONTINUOUS
                .Color = IIf(r = 3, C_INK2, C_GRID)
            End With
            ' шкала цвета на девять клеток долей. Области собираются через Union: адрес строкой
            ' «C29:E29,C31:E31» русский Excel (разделитель списка «;») не принимает, это и была ошибка 1004
            If r < 3 Then
                Set hc = ws.Range(ws.Cells(29 + 2 * r, c0 + 1), ws.Cells(29 + 2 * r, c0 + 3))
                If heat Is Nothing Then Set heat = hc Else Set heat = Application.Union(heat, hc)
            End If
        Next
        HeatScale heat, False, C_HEAT_SHARE
    Next
    subStep = "подписи"
    NoteText ws, "B38", "ABC: SKU по убыванию продаж за MAT; A дают первые 80% продаж категории, B следующие 15%, C остальные. " & _
                        "XYZ: коэффициент вариации продаж по 12 месяцам MAT, месяцы без продаж считаются нулём."
    NoteText ws, "B39", "X: стабильный спрос, вариация до 10%. Y: колеблется, до 25%. Z: нерегулярный, больше 25%. " & _
                        "Маревен: доли от продаж Маревен, классы те же, что в категории."
    NoteText ws, "B40", "SKU здесь и на всех листах - товар по названию: несколько PLU одного товара считаются одним SKU. " & _
                        "В анализе товары с продажами в штуках за MAT, их столько же, сколько «SKU с продажами» на листе «" & _
                        SH_CAT & "» при периоде MAT."

    ' сводная SKU: если Excel её не построит, лист и вся сборка остаются, причина в журнале
    subStep = "сводная SKU"
    On Error Resume Next
    AbcPivot ws
    If Err.Number <> 0 Then
        d = Err.Description
        Err.Clear
        For k = ws.PivotTables.Count To 1 Step -1
            ws.PivotTables(k).TableRange2.Clear
        Next
        Err.Clear
        ws.Range("B43").Value = "Сводная не построена (" & subStep & "): " & d
        Warn "Лист «" & SH_ABC & "»: сводная SKU не построена на операции «" & subStep & "»: " & d
    End If
    ws.Range("A1").Select
    On Error GoTo 0
    subStep = ""
    WriteLog "Лист «" & SH_ABC & "» построен"
End Sub

' Члены матрицы ABC/XYZ для CUBEVALUE: пустой класс - без фильтра по этой оси
' Сводная SKU листа ABC и XYZ: плоский список по убыванию продаж за MAT, сужается срезами продукта
Private Sub AbcPivot(ByVal ws As Object)
    Dim pt As Object, hr As Long, a As Long, fc As Long, flds As Variant, f As Variant, last As Long
    hr = 43: a = 44
    SectionTitle ws, "B41", "=""SKU: классы ABC и XYZ, продажи за MAT в ""&отч_ед_подп"
    NoteText ws, "B42", "Сводная. Порядок по продажам за MAT. Классы, доля и накопленная доля по всей выбранной категории, " & _
                        "фильтры продукта сужают список. Мин., среднее и макс.: продажи SKU в месяц за те же 12 месяцев, " & _
                        "что и вариация, месяц без продаж = 0. SKU Маревен подсвечены."
    If Not HasModelColumn("Продукты", COL_SKU) Then
        ws.Range("B" & hr).Value = "Сводная не построена: в «Продукты» нет видимого столбца «" & COL_SKU & "»."
        Warn "Лист «" & ws.Name & "»: сводная SKU не построена, нет видимого столбца «" & COL_SKU & "»"
        Exit Sub
    End If
    subStep = "сводная SKU: создание"
    Set pt = NewPivot(ws, "B" & hr, "Сводная листа " & ws.Name)
    pt.ManualUpdate = True
    subStep = "сводная SKU: строки SKU"
    AddRowFieldAt pt, "[Продукты].[" & COL_SKU & "]", 1
    flds = Array(Array("Класс ABC", "ABC ", "General"), Array("Класс XYZ", "XYZ ", "General"), _
                 Array("Продажи за MAT (масштаб отчёта)", "Продажи за MAT ", F_SALES), _
                 Array("Доля в продажах за MAT", "Доля в продажах ", "0.00%"), _
                 Array("Накопленная доля за MAT", "Накопленная доля ", F_PCT), _
                 Array("Коэф. вариации за MAT", "Коэф. вариации ", F_PCT), _
                 Array("Мин. продажи в месяц за MAT", "Мин. в месяц ", "#,##0.000"), _
                 Array("Средние продажи в месяц за MAT", "Среднее в месяц ", "#,##0.000"), _
                 Array("Макс. продажи в месяц за MAT", "Макс. в месяц ", "#,##0.000"), _
                 Array("Месяцев с продажами за MAT", "Месяцев с продажами ", F_INT), Array("_SKU Маревен", "Маревен ", ";;;"))
    For Each f In flds
        subStep = "сводная SKU: мера «" & f(0) & "»"
        AddDataField pt, MN(CStr(f(0))), CStr(f(1)), CStr(f(2))
    Next
    fc = 13
    StylePivot pt
    On Error Resume Next
    pt.RowAxisLayout XL_COMPACT
    pt.CompactLayoutRowHeader = "SKU"
    pt.ColumnGrand = True
    pt.RowGrand = False
    On Error GoTo 0
    subStep = "сводная SKU: расчёт"
    pt.ManualUpdate = False
    subStep = "сводная SKU: срезы и оформление"
    ConnectPivot pt, CACHES
    TrySort pt, "[Продукты].[" & COL_SKU & "].[" & COL_SKU & "]", "Продажи за MAT ", MN("Продажи за MAT (масштаб отчёта)")
    With ws.Range(ws.Cells(hr, 2), ws.Cells(hr, fc - 1))
        .WrapText = True
        .Font.Bold = True
        .Interior.Color = C_TILE
        .VerticalAlignment = XL_CENTER
    End With
    ws.Rows(hr).RowHeight = 42
    ws.Cells(hr, fc).Font.Color = RGB(255, 255, 255)
    ' оформление на 5000 строк, а если SKU больше - до конца сводной и ещё на 1000 строк: новые SKU следующих
    ' месяцев при ОбновитьОтчёт без пересборки тоже попадут в оформление
    last = a + 4999
    If pt.TableRange1.Row + pt.TableRange1.Rows.Count + 999 > last Then last = pt.TableRange1.Row + pt.TableRange1.Rows.Count + 999
    ws.Range(ws.Cells(a, 3), ws.Cells(last, 4)).HorizontalAlignment = XL_CENTER
    OwnWash ws, ws.Range(ws.Cells(a, 2), ws.Cells(last, fc - 1)), "=$" & ColL(fc) & a & "=1"
    RowLines ws, a, last, fc - 1
    ShareBars ws.Range("F" & a & ":F" & last)
    ' класс ABC цветом: A зелёный, B жёлтый, C серый (XYZ без цвета)
    AbcTint ws, pt, "A", RGB(198, 239, 206), RGB(0, 97, 0)
    AbcTint ws, pt, "B", RGB(255, 235, 156), RGB(156, 101, 0)
    AbcTint ws, pt, "C", RGB(242, 242, 242), RGB(89, 89, 89)
End Sub

' Цвет класса ABC: правило самой сводной на поле «ABC» по строкам SKU (ScopeType = поле), а не на диапазоне листа:
' правило на диапазоне Excel при обновлении сводной вырезает из её ячеек, и цвета пропадали со сменой среза.
' По значению ячейки (буква), первым и без остановки: у SKU Маревен ячейка класса в цвете класса
Private Sub AbcTint(ByVal ws As Object, ByVal pt As Object, ByVal letter As String, ByVal fill As Long, ByVal ink As Long)
    Dim f As Object, cel As Object, fc As Object
    On Error Resume Next
    For Each f In pt.DataFields
        If Trim$(f.Caption) = "ABC" Then Set cel = f.DataRange.Cells(1, 1)
    Next
    If cel Is Nothing Then
        Warn "Цвет класса " & letter & " на листе «" & ws.Name & "» не задан: в сводной нет строк SKU или поля «ABC»"
        On Error GoTo 0
        Exit Sub
    End If
    Err.Clear
    Set fc = cel.FormatConditions.Add(XL_CELL_VALUE, XL_EQUAL, "=""" & letter & """")
    fc.Interior.Color = fill
    fc.Font.Color = ink
    fc.StopIfTrue = False
    fc.ScopeType = XL_SCOPE_FIELDS
    fc.SetFirstPriority
    If Err.Number <> 0 Then Warn "Цвет класса " & letter & " на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

Private Sub BuildSummary()
    Dim ws As Object, pt As Object, ch As Object, th As Variant, i As Long, r As Long
    Set ws = NewSheet(SH_SUM)
    SetGrid ws, 26
    SheetHeader ws, "Резюме: что произошло за период и что это значит для Маревен"
    AddSlicerBand ws, "s4"

    Tile ws, 19, 2, 2, "=IF(отч_выбор="""",""Продажи категории, "",""Продажи: ""&отч_выбор&"", "")&отч_ед_подп", _
         "Продажи", F_SALES, "Прирост, %", F_GROWTH, True
    Tile ws, 19, 4, 4, "=""Продажи Маревен, ""&отч_ед_подп", "Продажи Маревен", F_SALES, "Прирост Маревен, %", F_GROWTH, True
    Tile ws, 19, 8, 4, "Доля Маревен в категории", "Доля Маревен в категории", F_PCT, "Изм. доли Маревен, п.п.", F_PP_GOOD
    Tile ws, 19, 12, 4, "Индекс цены Маревен, категория = 100", "Индекс цены Маревен", F_IDX, _
         "Изм. индекса цены Маревен, п.", F_DIDX
    Tile ws, 23, 2, 2, "=IF(отч_выбор="""",""Цена категории за шт, руб"",""Цена за шт: ""&отч_выбор&"", руб"")", _
         "Цена за шт", F_PRICE, "Изм. цены за шт, %", F_CHG
    Tile ws, 23, 4, 4, "=IF(отч_выбор="""",""Доля промо в категории"",""Доля промо: ""&отч_выбор)", "Доля промо", F_PCT, _
         "Изм. доли промо, п.п.", F_PP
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
    ConnectPivot pt, CACHES_MKT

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
        .Value = "Пять выигравших и пять проигравших по изменению доли, по всей выбранной категории. Маревен показана всегда."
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
'  Лист 002: сети и регионы
'  Таблицы стоят на скрытых сводных: одна выборка из модели на таблицу. Формулы берут
'  из сводной строки по убыванию продаж и считают доли и вклады от итога рынка.
'==============================================================================

Private Sub BuildGeo()
    Dim ws As Object, ch As Object, tl As Variant, i As Long
    Set ws = NewSheet(SH_GEO)
    SetGrid ws, 26
    SheetHeader ws, "Обзор категории в разрезе сетей и регионов"
    AddSlicerBand ws, "s2"

    GeoPivot ws, GC_NET, "[Сети].[Сеть]", "Сети отчёта"
    GeoPivot ws, GC_FO, "[Регионы].[ФО]", "ФО отчёта"
    GeoPivot ws, GC_REG, "[Регионы].[СубъектРФ]", "Регионы отчёта"
    PutSpec ws, SpecGeo()
    GeoDistCols ws, GEO_NET_TOP, N_NET_ROWS, "[Сети].[Сеть]", _
                "srPeriod,srWindow,srCompare,srUnit,srFO,srRegion,srCat," & PROD_SR
    GeoDistCols ws, GEO_FO_TOP, N_FO_ROWS, "[Регионы].[ФО]", _
                "srPeriod,srWindow,srCompare,srUnit,srNet,srRegion,srCat," & PROD_SR
    GeoDistCols ws, GEO_REG_TOP, N_REG_ROWS, "[Регионы].[СубъектРФ]", _
                "srPeriod,srWindow,srCompare,srUnit,srNet,srFO,srCat," & PROD_SR

    tl = GeoTiles()
    For i = 0 To UBound(tl)
        TileF ws, CLng(tl(i)(0)), CLng(tl(i)(1)), CLng(tl(i)(2)), CStr(tl(i)(3)), CStr(tl(i)(4)), CStr(tl(i)(5)), _
              CStr(tl(i)(6)), CStr(tl(i)(7)), CLng(tl(i)(8))
    Next

    SectionTitle ws, "B27", "Регионы: наибольший вклад в рост и падение категории, п.п."
    Set ch = NewChart(ws, "B28:G43")
    AddSeries ch, "Рост", HelperRange(ws, GC_CH1 + 7), HelperRange(ws, GC_CH1 + 5)
    AddSeries ch, "Падение", HelperRange(ws, GC_CH1 + 8), HelperRange(ws, GC_CH1 + 5)
    StyleBars ch, Array(C_ACCENT, C_BAD)
    NoteText ws, "B44", "Пять регионов с наибольшим и пять с наименьшим вкладом."
    NoteText ws, "B45", "Вклады всех регионов в сумме дают прирост категории."

    SectionTitle ws, "H27", "Регионы: наибольший вклад в рост и падение доли Маревен, п.п."
    Set ch = NewChart(ws, "H28:O43")
    AddSeries ch, "Рост", HelperRange(ws, GC_CH2 + 7), HelperRange(ws, GC_CH2 + 5)
    AddSeries ch, "Падение", HelperRange(ws, GC_CH2 + 8), HelperRange(ws, GC_CH2 + 5)
    StyleBars ch, Array(C_ACCENT, C_BAD)
    NoteText ws, "H44", "На сколько п.п. регион изменил долю Маревен во всём выбранном рынке."
    NoteText ws, "H45", "Вклады всех регионов в сумме дают изменение доли Маревен."

    HelperRange(ws, GC_CH1 + 7).Resize(, 2).NumberFormat = F_CH_PP2
    HelperRange(ws, GC_CH2 + 7).Resize(, 2).NumberFormat = F_CH_PP2
    GeoTableFormat ws, GEO_NET_TOP, N_NET_ROWS, False
    GeoTableFormat ws, GEO_FO_TOP, N_FO_ROWS, False
    GeoTableFormat ws, GEO_REG_TOP, N_REG_ROWS, True
    ws.Columns(ColL(GC_NET) & ":" & ColL(GC_CH2 + 10)).Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_GEO & "» построен"
End Sub

' Скрытая сводная листа 002: строки (сеть, ФО или регион) и пять мер в выбранной единице
Private Sub GeoPivot(ByVal ws As Object, ByVal col As Long, ByVal fld As String, ByVal nm As String)
    Dim pt As Object
    Set pt = NewPivot(ws, ColL(col) & "6", nm)
    pt.ManualUpdate = True
    AddRowField pt, fld
    AddDataField pt, MN("Продажи"), "Продажи "
    AddDataField pt, MN("Продажи, сравнение"), "Продажи, сравнение "
    AddDataField pt, MN("Продажи Маревен"), "Продажи Маревен "
    AddDataField pt, MN("Продажи Маревен, сравнение"), "Продажи Маревен, сравнение "
    AddDataField pt, MN("Индекс цены Маревен"), "Индекс цены Маревен "
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES
End Sub

' Строки 6-15 скрытого столбца: источник графика листа 002
Private Function HelperRange(ByVal ws As Object, ByVal col As Long) As Object
    Set HelperRange = ws.Range(ws.Cells(6, col), ws.Cells(15, col))
End Function

' Формулы листа 002, кроме плиток: итоги рынка, места строк сводных, три таблицы и источники графиков
Private Function SpecGeo() As Collection
    Dim sp As Collection, lab As String, s1 As String, s0 As String, m1 As String, m0 As String
    Dim t1 As String, t0 As String, ex As String
    Set sp = New Collection
    TotalsSpec sp, ALLP_SR

    GeoTableSpec sp, GEO_NET_TOP, N_NET_ROWS, GC_NET, GC_RANK, "Сеть", _
        "=""Сети: продажи в ""&отч_ед_подп&"", вклад в прирост и доля Маревен""", _
        "Срез «Сеть» оставляет выбранные сети. Доля в продажах: от строки «Итого». Вклад в прирост: сколько п.п. прироста итога дала строка."
    GeoTableSpec sp, GEO_FO_TOP, N_FO_ROWS, GC_FO, GC_RANK + 2, "Федеральный округ", _
        "=""Федеральные округа: продажи в ""&отч_ед_подп&"", вклад в прирост и доля Маревен""", _
        "Срезы «ФО» и «Регион» оставляют выбранное. Вклад в долю Маревен: на сколько п.п. строка изменила долю Маревен в итоге."
    GeoTableSpec sp, GEO_REG_TOP, N_REG_ROWS, GC_REG, GC_RANK + 4, "Регион", _
        "=""Регионы: тепловая таблица, продажи в ""&отч_ед_подп", _
        "Зелёный: рост, красный: падение, синий: доля Маревен."

    lab = ColL(GC_REG): s1 = ColL(GC_REG + 1): s0 = ColL(GC_REG + 2): m1 = ColL(GC_REG + 3): m0 = ColL(GC_REG + 4)
    t1 = "$" & ColL(GC_TOT) & "$3": t0 = "$" & ColL(GC_TOT + 1) & "$3"
    ex = "AND($" & lab & "6<>""""," & HasSales("$" & s1 & "6", "$" & s0 & "6") & ","
    GeoChartSpec sp, GC_CH1, "=IF(" & ex & t0 & ">0),(N($" & s1 & "6)-N($" & s0 & "6))/" & t0 & "*100,"""")", GC_REG, 0
    GeoChartSpec sp, GC_CH2, "=IF(" & ex & t1 & ">0," & t0 & ">0),(N($" & m1 & "6)/" & t1 & "-N($" & m0 & "6)/" & t0 & _
                             ")*100,"""")", GC_REG, 0
    Set SpecGeo = sp
End Function

' Таблица листа 002: заголовок (top), пояснение, шапка, «Итого», n строк по убыванию продаж.
' pc - первый столбец сводной (подпись, продажи, сравнение, Маревен, Маревен сравнение, индекс), rc - столбцы места.
Private Sub GeoTableSpec(ByVal sp As Collection, ByVal top As Long, ByVal n As Long, ByVal pc As Long, ByVal rc As Long, _
                         ByVal caption As String, ByVal title As String, ByVal note As String)
    Dim t As Long, a As Long, z As Long, hr As Long, rg As String
    Dim P As String, B As String, s1 As String, s0 As String, m1 As String, m0 As String, ix As String
    Dim T1 As String, T0 As String, TM1 As String, TM0 As String, TIX As String
    RankSpec sp, pc, rc
    hr = top + 2: t = top + 3: a = t + 1: z = t + n
    P = "$" & ColL(GC_ROW) & a: B = "$B" & a
    s1 = "$" & ColL(GC_ROW + 1) & a: s0 = "$" & ColL(GC_ROW + 2) & a
    m1 = "$" & ColL(GC_ROW + 3) & a: m0 = "$" & ColL(GC_ROW + 4) & a: ix = "$" & ColL(GC_ROW + 5) & a
    T1 = "$" & ColL(GC_TOT) & "$3": T0 = "$" & ColL(GC_TOT + 1) & "$3": TM1 = "$" & ColL(GC_TOT + 2) & "$3"
    TM0 = "$" & ColL(GC_TOT + 3) & "$3": TIX = "$" & ColL(GC_TOT + 4) & "$3"
    rg = a & ":"

    SpecAdd sp, "B" & top, title
    SpecAdd sp, "B" & (top + 1), note
    SpecAdd sp, "B" & hr, caption
    SpecAdd sp, "C" & hr, "=""Продажи, ""&отч_ед_подп"
    SpecAdd sp, "D" & hr, "=""Прирост к ""&отч_сравн"
    SpecAdd sp, "E" & hr, "Доля в продажах"
    SpecAdd sp, "F" & hr, "Вклад в прирост, п.п."
    SpecAdd sp, "G" & hr, "Доля Маревен"
    SpecAdd sp, "H" & hr, "Изм. доли Маревен, п.п."
    SpecAdd sp, "I" & hr, "Вклад в долю Маревен, п.п."
    SpecAdd sp, "J" & hr, "Индекс цены Маревен"

    ' позиция k-й строки в сводной и её значения (скрытые столбцы)
    SpecAdd sp, ColL(GC_ROW) & a & ":" & ColL(GC_ROW) & z, "=IFERROR(MATCH(ROW()-" & t & "," & AbsCol(rc + 1) & ",0),"""")"
    SpecAdd sp, ColL(GC_ROW + 1) & a & ":" & ColL(GC_ROW + 1) & z, "=IF(" & P & "="""","""",N(INDEX(" & AbsCol(pc + 1) & "," & P & ")))"
    SpecAdd sp, ColL(GC_ROW + 2) & a & ":" & ColL(GC_ROW + 2) & z, "=IF(" & P & "="""","""",N(INDEX(" & AbsCol(pc + 2) & "," & P & ")))"
    SpecAdd sp, ColL(GC_ROW + 3) & a & ":" & ColL(GC_ROW + 3) & z, "=IF(" & P & "="""","""",N(INDEX(" & AbsCol(pc + 3) & "," & P & ")))"
    SpecAdd sp, ColL(GC_ROW + 4) & a & ":" & ColL(GC_ROW + 4) & z, "=IF(" & P & "="""","""",N(INDEX(" & AbsCol(pc + 4) & "," & P & ")))"
    SpecAdd sp, ColL(GC_ROW + 5) & a & ":" & ColL(GC_ROW + 5) & z, "=IF(" & P & "="""","""",IF(ISNUMBER(INDEX(" & AbsCol(pc + 5) & _
                                                                 "," & P & ")),INDEX(" & AbsCol(pc + 5) & "," & P & "),""""))"
    ' строки таблицы
    SpecAdd sp, "B" & rg & "B" & z, "=IF(" & P & "="""","""",INDEX(" & AbsCol(pc) & "," & P & "))"
    SpecAdd sp, "C" & rg & "C" & z, "=IF(" & B & "="""",""""," & s1 & "/отч_масштаб)"
    SpecAdd sp, "D" & rg & "D" & z, "=IF(OR(" & B & "=""""," & s0 & "<=0),""""," & s1 & "/" & s0 & "-1)"
    SpecAdd sp, "E" & rg & "E" & z, "=IF(OR(" & B & "=""""," & T1 & "<=0),""""," & s1 & "/" & T1 & ")"
    SpecAdd sp, "F" & rg & "F" & z, "=IF(OR(" & B & "=""""," & T0 & "<=0),"""",(" & s1 & "-" & s0 & ")/" & T0 & "*100)"
    SpecAdd sp, "G" & rg & "G" & z, "=IF(OR(" & B & "=""""," & s1 & "<=0),""""," & m1 & "/" & s1 & ")"
    SpecAdd sp, "H" & rg & "H" & z, "=IF(OR(" & B & "=""""," & s1 & "<=0," & s0 & "<=0),"""",(" & m1 & "/" & s1 & "-" & _
                                    m0 & "/" & s0 & ")*100)"
    SpecAdd sp, "I" & rg & "I" & z, "=IF(OR(" & B & "=""""," & T1 & "<=0," & T0 & "<=0),"""",(" & m1 & "/" & T1 & "-" & _
                                    m0 & "/" & T0 & ")*100)"
    SpecAdd sp, "J" & rg & "J" & z, "=IF(" & B & "="""",""""," & ix & ")"
    ' итог: выбранный рынок целиком
    SpecAdd sp, "B" & t, "Итого"
    SpecAdd sp, "C" & t, "=" & T1 & "/отч_масштаб"
    SpecAdd sp, "D" & t, "=IF(" & T0 & ">0," & T1 & "/" & T0 & "-1,"""")"
    SpecAdd sp, "E" & t, "=IF(" & T1 & ">0,1,"""")"
    SpecAdd sp, "F" & t, "=IF(" & T0 & ">0,(" & T1 & "-" & T0 & ")/" & T0 & "*100,"""")"
    SpecAdd sp, "G" & t, "=IF(" & T1 & ">0," & TM1 & "/" & T1 & ","""")"
    SpecAdd sp, "H" & t, "=IF(AND(" & T1 & ">0," & T0 & ">0),(" & TM1 & "/" & T1 & "-" & TM0 & "/" & T0 & ")*100,"""")"
    SpecAdd sp, "I" & t, "=H" & t
    SpecAdd sp, "J" & t, "=" & TIX
End Sub

' Источник графика: 5 строк сводной с наибольшим и 5 с наименьшим значением (bc: значение по строкам сводной,
' +1 место, +2 отбор, +4 место в графике, +5 имя, +6 значение, +7 и +8 два ряда графика). nc: столбец имён сводной.
' fc = 0: ряды «рост» (>= 0) и «падение» (< 0); иначе fc - столбец признака Маревен по строкам сводной, ряды
' «другие» и «Маревен» (выделение на своём месте), признак строки графика в +3.
Private Sub GeoChartSpec(ByVal sp As Collection, ByVal bc As Long, ByVal valF As String, ByVal nc As Long, _
                         ByVal fc As Long)
    Dim v As String, rk As String, kp As String, sl As String, nm As String, vl As String, ps As String, ng As String
    Dim fl As String
    v = ColL(bc): rk = ColL(bc + 1): kp = ColL(bc + 2)
    sl = ColL(bc + 4): nm = ColL(bc + 5): vl = ColL(bc + 6): ps = ColL(bc + 7): ng = ColL(bc + 8)
    SpecAdd sp, v & "6:" & v & HLP_LAST, valF
    SpecAdd sp, v & "3", "=COUNT(" & v & "6:" & v & HLP_LAST & ")"
    SpecAdd sp, rk & "6:" & rk & HLP_LAST, "=IF(" & v & "6="""","""",RANK(" & v & "6," & AbsCol(bc) & ",0)+COUNTIF($" & _
                                           v & "$5:" & v & "5," & v & "6))"
    SpecAdd sp, kp & "6:" & kp & HLP_LAST, "=IF(" & rk & "6="""","""",IF(OR(" & rk & "6<=5," & rk & "6>$" & v & "$3-5)," & _
                                           rk & "6,""""))"
    SpecAdd sp, sl & "6:" & sl & "15", "=IFERROR(SMALL(" & AbsCol(bc + 2) & ",ROW()-5),"""")"
    SpecAdd sp, nm & "6:" & nm & "15", "=IF(" & sl & "6="""","""",INDEX(" & AbsCol(nc) & ",MATCH(" & sl & "6," & _
                                       AbsCol(bc + 1) & ",0)))"
    SpecAdd sp, vl & "6:" & vl & "15", "=IF(" & sl & "6="""","""",INDEX(" & AbsCol(bc) & ",MATCH(" & sl & "6," & _
                                       AbsCol(bc + 1) & ",0)))"
    If fc > 0 Then
        fl = ColL(bc + 3)
        SpecAdd sp, fl & "6:" & fl & "15", "=IF(" & sl & "6="""",FALSE,INDEX(" & AbsCol(fc) & ",MATCH(" & sl & "6," & _
                                           AbsCol(bc + 1) & ",0)))"
        SpecAdd sp, ps & "6:" & ps & "15", "=IF(AND(ISNUMBER(" & vl & "6),NOT(" & fl & "6)),ROUND(" & vl & "6,4),NA())"
        SpecAdd sp, ng & "6:" & ng & "15", "=IF(AND(ISNUMBER(" & vl & "6)," & fl & "6),ROUND(" & vl & "6,4),NA())"
    Else
        SpecAdd sp, ps & "6:" & ps & "15", "=IF(AND(ISNUMBER(" & vl & "6)," & vl & "6>=0),ROUND(" & vl & "6,4),NA())"
        SpecAdd sp, ng & "6:" & ng & "15", "=IF(AND(ISNUMBER(" & vl & "6)," & vl & "6<0),ROUND(" & vl & "6,4),NA())"
    End If
End Sub

' Плитки листа 002: строка, первый столбец, ширина, подпись, значение, формат, строка под значением, формат, кегль.
' По три в ряд: B:D, E:I, J:O.
Private Function GeoTiles() As Variant
    Dim out(5) As Variant, a As Long, z As Long, bR As String, hR As String, iR As String
    Dim bN As String, hN As String
    a = GEO_REG_TOP + 4: z = GEO_REG_TOP + 3 + N_REG_ROWS
    bR = "B" & a & ":B" & z: hR = "H" & a & ":H" & z: iR = "I" & a & ":I" & z
    a = GEO_NET_TOP + 4: z = GEO_NET_TOP + 3 + N_NET_ROWS
    bN = "B" & a & ":B" & z: hN = "H" & a & ":H" & z
    out(0) = Array(19, 2, 3, "=IF(отч_выбор="""",""Продажи категории, "",""Продажи: ""&отч_выбор&"", "")&отч_ед_подп", _
                   "=IFERROR(" & CVK("Продажи", ALLP_SR) & "/отч_масштаб,""-"")", F_SALES, _
                   "=IFERROR(" & CVK("Прирост, %", ALLP_SR) & ","""")", F_GROWTH, 18)
    out(1) = Array(19, 5, 5, "Доля Маревен в категории", _
                   "=IFERROR(" & CVK("Доля Маревен в категории", ALLP_SR) & ",""-"")", F_PCT, _
                   "=IFERROR(" & CVK("Изм. доли Маревен, п.п.", ALLP_SR) & ","""")", F_PP_GOOD, 18)
    ' регионы по изменению доли Маревен: с +0,3 п.п. выросла, с -0,3 снизилась, между ними стабильна
    out(2) = Array(19, 10, 6, "Доля Маревен в регионах", _
                   "=IF(COUNT(" & hR & ")=0,""-"",""выросла в ""&COUNTIF(" & hR & ","">=""&" & SHARE_FLAT & _
                   ")&"", снизилась в ""&COUNTIF(" & hR & ",""<=""&-" & SHARE_FLAT & ")&"", стабильна в ""&(COUNT(" & _
                   hR & ")-COUNTIF(" & hR & ","">=""&" & SHARE_FLAT & ")-COUNTIF(" & hR & ",""<=""&-" & SHARE_FLAT & ")))", _
                   "General", "=""к ""&отч_сравн&""; стабильна, если изменение меньше ±0,3 п.п.""", "General", 13)
    out(3) = Array(23, 2, 3, "Сеть: лучшая динамика доли Маревен", _
                   "=IF(COUNT(" & hN & ")=0,""-"",INDEX(" & bN & ",MATCH(MAX(" & hN & ")," & hN & ",0)))", "General", _
                   "=IF(COUNT(" & hN & ")=0,"""",MAX(" & hN & "))", F_PP_GOOD, 13)
    out(4) = Array(23, 5, 5, "Регион: наибольший вклад в рост доли Маревен", _
                   "=IF(MAX(" & iR & ")>0,INDEX(" & bR & ",MATCH(MAX(" & iR & ")," & iR & ",0)),""нет роста"")", "General", _
                   "=IF(MAX(" & iR & ")>0,MAX(" & iR & "),"""")", F_PP2_GOOD, 13)
    out(5) = Array(23, 10, 6, "Регион: наибольший вклад в падение доли Маревен", _
                   "=IF(MIN(" & iR & ")<0,INDEX(" & bR & ",MATCH(MIN(" & iR & ")," & iR & ",0)),""нет падения"")", "General", _
                   "=IF(MIN(" & iR & ")<0,MIN(" & iR & "),"""")", F_PP2_GOOD, 13)
    GeoTiles = out
End Function

' Оформление таблицы листа 002. heat: таблица регионов с цветовыми шкалами
' Магазины X5 и TDP по строкам таблиц листа 002 (столбцы K:N). Итог - весь выбранный рынок; строка - её член
' в кубе и все срезы, кроме среза той же иерархии: два члена одной иерархии CUBEVALUE не принимает
Private Sub GeoDistCols(ByVal ws As Object, ByVal top As Long, ByVal n As Long, ByVal hier As String, ByVal srl As String)
    Dim t As Long, a As Long, z As Long, i As Long, k As Variant, fm As Variant, mem As String
    t = top + 3: a = t + 1: z = t + n
    ws.Range("K" & (top + 2) & ":N" & (top + 2)).Value = Array("Магазины X5", "Изм. магазинов X5", "SKU в магазине", _
                                                              "Изм. SKU в магазине")
    k = Array("Магазины X5", "Изм. магазинов X5, %", "Среднее число SKU в магазине", "Изм. среднего числа SKU в магазине")
    fm = Array(F_INT, F_CHG, F_SKU1, F_T_DSKU_GOOD)
    mem = ",""" & hier & ".&[""&$B" & a & "&""]"""
    For i = 0 To 3
        ws.Cells(t, 11 + i).Formula = "=IFERROR(" & CVK(CStr(k(i)), ALLP_SR) & ","""")"
        ws.Range(ws.Cells(a, 11 + i), ws.Cells(z, 11 + i)).Formula = "=IF($B" & a & "="""","""",IFERROR(" & _
            CVK(CStr(k(i)), srl, mem) & ",""""))"
        ws.Range(ws.Cells(t, 11 + i), ws.Cells(z, 11 + i)).NumberFormat = fm(i)
    Next
End Sub

Private Sub GeoTableFormat(ByVal ws As Object, ByVal top As Long, ByVal n As Long, ByVal heat As Boolean)
    Dim hr As Long, t As Long, a As Long, z As Long, fm As Variant, i As Long
    hr = top + 2: t = top + 3: a = t + 1: z = t + n
    With ws.Range("B" & top)
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = C_INK
    End With
    With ws.Range("B" & (top + 1))
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With
    With ws.Range("B" & hr & ":N" & hr)
        .Font.Bold = True
        .Font.Color = C_INK
        .Interior.Color = C_TILE
        .WrapText = True
        .VerticalAlignment = XL_CENTER
        .HorizontalAlignment = XL_CENTER
    End With
    ws.Range("B" & hr).HorizontalAlignment = XL_LEFT
    ws.Range("G" & hr & ":J" & hr).Interior.Color = C_WASH
    ws.Rows(hr).RowHeight = 42
    With ws.Range("B" & t & ":N" & t)
        .Font.Bold = True
        .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_EDGE_BOTTOM).Color = C_INK2
    End With
    ' рост и падение цветом во всех таблицах; в таблице регионов ещё и фоном (тепловая таблица)
    fm = Array(F_TSALES, F_GROWTH, F_PCT, F_T_PP2_GOOD, F_PCT, F_T_PP_GOOD, F_T_PP2_GOOD, F_IDX)
    For i = 0 To 7
        ws.Range(ws.Cells(t, 3 + i), ws.Cells(z, 3 + i)).NumberFormat = fm(i)
    Next
    RowLines ws, a, z, 14
    If heat Then
        HeatScale ws.Range("D" & a & ":D" & z), True, 0
        HeatScale ws.Range("F" & a & ":F" & z), True, 0
        HeatScale ws.Range("G" & a & ":G" & z), False, C_HEAT_SHARE
        HeatScale ws.Range("H" & a & ":H" & z), True, 0
        StableRule ws, ws.Range("H" & a & ":H" & z)
        HeatScale ws.Range("I" & a & ":I" & z), True, 0
    Else
        RowWash ws, a, z, 7, 10
        ShareBars ws.Range("E" & a & ":E" & z)
    End If
End Sub

'==============================================================================
'  Лист 003: сегменты по классификатору - вид упаковки, внешние параметры, вес
'  Скрытая сводная по видам упаковки даёт 4 крупнейших вида для плиток и графиков,
'  видимая сводная раскрывает вид упаковки до внешних параметров и интервала веса.
'==============================================================================

Private Sub BuildSegments()
    Dim ws As Object, ch As Object, tl As Variant, i As Long
    Set ws = NewSheet(SH_SEG)
    SetGrid ws, 46
    SheetHeader ws, "Обзор сегментов: вид упаковки, внешние параметры, вес"
    AddSlicerBand ws, "s3"
    If Not HasModelColumn("Продукты", COL_PACK) Then
        ws.Range("B19").Value = "В модели нет видимого столбца «" & COL_PACK & "» в таблице «Продукты», поэтому лист не построен."
        Warn "Лист «" & SH_SEG & "»: в «Продукты» нет видимого столбца «" & COL_PACK & "», лист не построен"
        Exit Sub
    End If

    GeoPivot ws, GC_NET, "[Продукты].[" & COL_PACK & "]", "Упаковка отчёта"
    ' блоки «кто двигает»: скрытые сводные «сегмент - линия» и место внешних параметров по продажам
    If HasModelColumn("Продукты", COL_LINE) Then
        DriverPivot ws, SG_DRV_PACK, COL_PACK, "Линии видов упаковки"
        If HasModelColumn("Продукты", COL_PARAM) Then
            DriverPivot ws, SG_DRV_PRM, COL_PARAM, "Линии внешних параметров"
            ParamTopPivot ws
        End If
    Else
        Warn "Лист «" & SH_SEG & "»: в «Продукты» нет видимого столбца «" & COL_LINE & "», блоки «кто двигает» пустые"
    End If
    PutSpec ws, SpecSeg()
    DriverBlocks ws

    tl = SegTiles()
    For i = 0 To UBound(tl)
        TileF ws, CLng(tl(i)(0)), CLng(tl(i)(1)), CLng(tl(i)(2)), CStr(tl(i)(3)), CStr(tl(i)(4)), CStr(tl(i)(5)), _
              CStr(tl(i)(6)), CStr(tl(i)(7)), CLng(tl(i)(8))
        On Error Resume Next
        With ws.Range(ws.Cells(CLng(tl(i)(0)), CLng(tl(i)(1))), ws.Cells(CLng(tl(i)(0)) + 2, CLng(tl(i)(1)))).Borders(XL_EDGE_LEFT)
            .LineStyle = XL_CONTINUOUS
            .Weight = XL_THICK
            .Color = PACK_COLORS(i Mod 4)
        End With
        On Error GoTo 0
    Next

    ws.Range(ws.Cells(5, SM_COL + 10), ws.Cells(17, SM_COL + 14)).NumberFormat = "0%"
    SectionTitle ws, "B27", "Доли видов упаковки по месяцам"
    Set ch = NewChart(ws, "B28:G43")
    For i = 0 To 4
        AddSeriesRef ch, ws.Cells(6 + i, GC_ROW + 1), ws.Range(ws.Cells(5, SM_COL + 10 + i), ws.Cells(17, SM_COL + 10 + i)), _
                     ws.Range(ws.Cells(5, SM_COL + 4), ws.Cells(17, SM_COL + 4))
    Next
    StyleShares ch, Array(PACK_COLORS(0), PACK_COLORS(1), PACK_COLORS(2), PACK_COLORS(3), C_OTHER)
    NoteText ws, "B44", "4 крупнейших вида упаковки по продажам за период, остальные собраны в «Прочие»."
    NoteText ws, "B45", "Доли в выбранной единице."

    SectionTitle ws, "H27", "=""Вклад видов упаковки в прирост категории, п.п.: ""&IF(отч_окно="""",""выбранные месяцы""," & _
                            "отч_окно)&"" к ""&отч_сравн"
    Set ch = NewChart(ws, "H28:O43")
    AddSeries ch, "Вклад в прирост, п.п.", ws.Range(ws.Cells(6, GC_CH1 + 5), ws.Cells(11, GC_CH1 + 5)), _
              ws.Range(ws.Cells(6, GC_ROW + 1), ws.Cells(11, GC_ROW + 1))
    StylePointBars ch, Array(PACK_COLORS(0), PACK_COLORS(1), PACK_COLORS(2), PACK_COLORS(3), C_OTHER, C_INK2)
    ws.Range(ws.Cells(6, GC_CH1 + 5), ws.Cells(11, GC_CH1 + 5)).NumberFormat = F_CH_PP2
    NoteText ws, "H44", "Сколько п.п. прироста категории дал каждый вид упаковки."
    NoteText ws, "H45", "В сумме они дают прирост категории (нижний столбец)."

    PackPivot ws
    ws.Columns(ColL(GC_NET) & ":" & ColL(SG_DRV + 3)).Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_SEG & "» построен"
End Sub

' Формулы листа 003, кроме плиток и видимой сводной. Строки 6-9: 4 крупнейших вида упаковки,
' 10: прочие, 11: итог категории. Столбцы: позиция в сводной, вид, продажи, сравнение, Маревен, Маревен сравнение.
Private Function SpecSeg() As Collection
    Dim sp As Collection, i As Long, j As Long, c As String, P As String, r As Long, hd As Variant
    Dim T1 As String, T0 As String, nm As String, s1 As String, s0 As String, m1 As String, m0 As String
    Set sp = New Collection
    TotalsSpec sp, ALLP_SR
    RankSpec sp, GC_NET, GC_RANK
    T1 = "$" & ColL(GC_TOT) & "$3": T0 = "$" & ColL(GC_TOT + 1) & "$3"

    ' 4 крупнейших вида упаковки по продажам за окно
    P = "$" & ColL(GC_ROW) & "6"
    SpecAdd sp, ColL(GC_ROW) & "6:" & ColL(GC_ROW) & "9", "=IFERROR(MATCH(ROW()-5," & AbsCol(GC_RANK + 1) & ",0),"""")"
    SpecAdd sp, ColL(GC_ROW + 1) & "6:" & ColL(GC_ROW + 1) & "9", "=IF(" & P & "="""","""",INDEX(" & AbsCol(GC_NET) & "," & P & "))"
    For j = 1 To 4
        c = ColL(GC_ROW + 1 + j)
        SpecAdd sp, c & "6:" & c & "9", "=IF(" & P & "="""",0,N(INDEX(" & AbsCol(GC_NET + j) & "," & P & ")))"
        ' прочие: итог рынка минус 4 крупнейших; итог: весь рынок
        SpecAdd sp, c & "10", "=MAX(0,$" & ColL(GC_TOT + j - 1) & "$3-SUM(" & c & "6:" & c & "9))"
        SpecAdd sp, c & "11", "=$" & ColL(GC_TOT + j - 1) & "$3"
    Next
    SpecAdd sp, ColL(GC_ROW + 1) & "10", "Прочие"
    SpecAdd sp, ColL(GC_ROW + 1) & "11", "=IF(отч_категория=""вся ПБП"",""Вся ПБП"",IF(отч_категория=""выбранные категории""," & _
                                         """Выбранные категории"",отч_категория))"
    ' доля в продажах, её изменение, доля Маревен, её изменение, вклад в прирост, значение для графика
    nm = "$" & ColL(GC_ROW + 1) & "6": s1 = "$" & ColL(GC_ROW + 2) & "6": s0 = "$" & ColL(GC_ROW + 3) & "6"
    m1 = "$" & ColL(GC_ROW + 4) & "6": m0 = "$" & ColL(GC_ROW + 5) & "6"
    hd = Array("Доля", "Изм. доли", "Доля Маревен", "Изм. доли Маревен", "Вклад в прирост", "Для графика")
    For j = 0 To 5
        SpecAdd sp, ColL(GC_CH1 + j) & "5", CStr(hd(j))
    Next
    c = ColL(GC_CH1)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & T1 & "<=0),""""," & s1 & "/" & T1 & ")"
    c = ColL(GC_CH1 + 1)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & T1 & "<=0," & T0 & "<=0),"""",(" & s1 & "/" & T1 & "-" & _
                                     s0 & "/" & T0 & ")*100)"
    c = ColL(GC_CH1 + 2)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & s1 & "<=0),""""," & m1 & "/" & s1 & ")"
    c = ColL(GC_CH1 + 3)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & s1 & "<=0," & s0 & "<=0),"""",(" & m1 & "/" & s1 & "-" & _
                                     m0 & "/" & s0 & ")*100)"
    c = ColL(GC_CH1 + 4)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & T0 & "<=0),"""",(" & s1 & "-" & s0 & ")/" & T0 & "*100)"
    c = ColL(GC_CH1 + 5)
    SpecAdd sp, c & "6:" & c & "11", "=IF(ISNUMBER($" & ColL(GC_CH1 + 4) & "6),ROUND($" & ColL(GC_CH1 + 4) & "6,4),NA())"

    ' 13 месяцев по последний месяц окна: продажи 4 крупнейших видов и всего рынка, их доли
    MonthAxisSpec sp
    P = "$" & ColL(SM_COL + 3) & "5"
    For j = 0 To 3
        c = ColL(SM_COL + 5 + j)
        r = 6 + j
        SpecAdd sp, c & "4", "=$" & ColL(GC_ROW + 1) & "$" & r
        SpecAdd sp, c & "5:" & c & "17", "=IF($" & ColL(GC_ROW + 1) & "$" & r & "="""",NA(),IFERROR(" & _
                                         CVK("Продажи", TRENDP_SR, "," & P & ",""[Продукты].[" & COL_PACK & "].&[""&$" & _
                                             ColL(GC_ROW + 1) & "$" & r & "&""]""") & ",NA()))"
    Next
    c = ColL(SM_COL + 9)
    SpecAdd sp, c & "4", "Весь рынок"
    SpecAdd sp, c & "5:" & c & "17", "=IFERROR(" & CVK("Продажи", TRENDP_SR, "," & P) & ",NA())"
    For j = 0 To 3
        c = ColL(SM_COL + 10 + j)
        SpecAdd sp, c & "5:" & c & "17", "=IF(AND(ISNUMBER(" & ColL(SM_COL + 5 + j) & "5),ISNUMBER($" & ColL(SM_COL + 9) & _
                                         "5)),IF($" & ColL(SM_COL + 9) & "5>0," & ColL(SM_COL + 5 + j) & "5/$" & _
                                         ColL(SM_COL + 9) & "5,0),0)"
    Next
    c = ColL(SM_COL + 14)
    SpecAdd sp, c & "5:" & c & "17", "=IF(ISNUMBER($" & ColL(SM_COL + 9) & "5),IF($" & ColL(SM_COL + 9) & "5>0,MAX(0,1-SUM(" & _
                                     ColL(SM_COL + 10) & "5:" & ColL(SM_COL + 13) & "5)),NA()),NA())"

    SpecAdd sp, "B67", "=""Вид упаковки, внешние параметры и вес: продажи в ""&отч_ед_подп&"", доли, вклад в прирост и цены"""
    SpecAdd sp, "B68", "Сводная: плюс раскрывает внешние параметры (консистенция бульонов, вид лапши), вес, продуктовые " & _
                       "линии и SKU. Порядок по продажам. Доля в категории и вклад - от всей категории: если в панели " & _
                       "«Продукт» выбрано что-то кроме категории, в «Итого» меньше 100%. Доля Маревен: в продажах строки. " & _
                       "Индекс цены в формате: 100 - цена за шт как у остальных того же вида упаковки, параметров и веса."
    DriverSpec sp
    Set SpecSeg = sp
End Function

' Плитки листа 003: доля 4 крупнейших видов упаковки в продажах и доля Маревен в каждом
' Блоки «кто двигает» листа 003: для 4 крупнейших видов упаковки (как на плитках) и 4 крупнейших значений
' внешних параметров по 3 продуктовые линии с наибольшим ростом и с наибольшим падением продаж к сравнению.
' Источник - скрытые сводные «сегмент - линия» (подпись сегмента в каждой строке), строки 7-DRV_LAST. Линии
' отбираются по значению изменения среди строк своего сегмента, а не по месту в сводной: порядок сегментов и
' линий и строки итогов на результат не влияют. При равных изменениях раньше идёт линия выше в сводной.
' Скрытые SG_DRV:SG_DRV+2, строки 6-13: сегмент, число растущих и число падающих линий (для справки).
Private Sub DriverSpec(ByVal sp As Collection)
    Dim b As Long, k As Long, j As Long, r As Long, piv As Long, top As Long, c1 As Long, c2 As Long
    Dim sg As String, lnR As String, vR As String, nmR As String
    Dim c As Variant, n As Variant
    c = Array(2, 4, 8, 12)
    n = Array(2, 4, 4, 4)
    SpecAdd sp, ColL(SG_DRV) & "5", "Сегмент"
    SpecAdd sp, ColL(SG_DRV + 1) & "5", "Растущих линий"
    SpecAdd sp, ColL(SG_DRV + 2) & "5", "Падающих линий"
    For b = 0 To 1
        piv = IIf(b = 0, SG_DRV_PACK, SG_DRV_PRM)
        top = DRV_TOP + 10 * b
        nmR = DrvCol(piv)
        lnR = DrvCol(piv + 1)
        vR = DrvCol(piv + 2)
        For k = 0 To 3
            r = 6 + 4 * b + k
            If b = 0 Then
                SpecAdd sp, ColL(SG_DRV) & r, "=$" & ColL(GC_ROW + 1) & "$" & (6 + k)
            Else
                SpecAdd sp, ColL(SG_DRV) & r, "=IF($" & ColL(SG_PRM_TOP) & "$" & (7 + k) & "="""",""""," & _
                                             "$" & ColL(SG_PRM_TOP) & "$" & (7 + k) & ")"
            End If
            sg = "$" & ColL(SG_DRV) & "$" & r
            SpecAdd sp, ColL(SG_DRV + 1) & r, "=IF(" & sg & "="""",0,COUNTIFS(" & nmR & "," & sg & "," & vR & ","">0""))"
            SpecAdd sp, ColL(SG_DRV + 2) & r, "=IF(" & sg & "="""",0,COUNTIFS(" & nmR & "," & sg & "," & vR & ",""<0""))"
            c1 = c(k): c2 = c(k) + n(k) - 1
            SpecAdd sp, ColL(c1) & top, "=IF(" & sg & "="""",""""," & sg & "&"":"")"
            For j = 1 To 3
                ' рост: j-е по величине положительное изменение сегмента, с наибольшего
                DrvCell sp, c1, c2, top + 1, j, 14, ">0", sg, nmR, lnR, vR
                ' падение: j-е по величине отрицательное, с наибольшего падения
                DrvCell sp, c1, c2, top + 4, j, 15, "<0", sg, nmR, lnR, vR
            Next
        Next
    Next
End Sub

' Столбец скрытой сводной «сегмент - линия», строки 7-DRV_LAST
Private Function DrvCol(ByVal col As Long) As String
    DrvCol = "$" & ColL(col) & "$7:$" & ColL(col) & "$" & DRV_LAST
End Function

' Строка блока «кто двигает» (r0 - первая строка роста или падения): в c2 j-е изменение сегмента нужного знака
' (AGGREGATE 14 - по убыванию, 15 - по возрастанию; ошибки от строк других сегментов пропускаются), в c1 линия
' строки сводной с этим изменением. Одно и то же изменение у нескольких линий: берётся следующая по порядку
' строка, столько раз, сколько это значение уже показано выше в той же тройке.
Private Sub DrvCell(ByVal sp As Collection, ByVal c1 As Long, ByVal c2 As Long, ByVal r0 As Long, ByVal j As Long, _
                    ByVal aggFn As Long, ByVal cmpOp As String, ByVal sg As String, ByVal nmR As String, ByVal lnR As String, _
                    ByVal vR As String)
    Dim v As String, occ As String, i As Long
    v = ColL(c2) & (r0 + j - 1)
    occ = "1"
    For i = 1 To j - 1
        occ = occ & "+(" & ColL(c2) & (r0 + i - 1) & "=" & v & ")"
    Next
    SpecAdd sp, v, "=IF(" & sg & "="""","""",IFERROR(AGGREGATE(" & aggFn & ",6," & vR & "/((" & nmR & "=" & sg & ")*(" & _
                   vR & cmpOp & "))," & j & "),""""))"
    SpecAdd sp, ColL(c1) & (r0 + j - 1), "=IF(" & v & "="""","""",IFERROR(INDEX(" & lnR & ",AGGREGATE(15,6,(ROW(" & vR & _
                   ")-6)/((" & nmR & "=" & sg & ")*(" & vR & "=" & v & "))," & occ & ")),""""))"
End Sub

' Скрытая сводная «сегмент - продуктовая линия» с изменением продаж в единице отчёта; подпись сегмента
' повторяется в каждой строке (блоки ищут строки сегмента по ней), линии внутри сегмента по убыванию изменения
' (только для глаз: блоки отбирают линии по значению). Блоки читают строки 7-DRV_LAST.
Private Sub DriverPivot(ByVal ws As Object, ByVal col As Long, ByVal segCol As String, ByVal nm As String)
    Dim pt As Object, lastR As Long
    Set pt = NewPivot(ws, ColL(col) & "6", nm)
    pt.ManualUpdate = True
    AddRowFieldAt pt, "[Продукты].[" & segCol & "]", 1
    AddRowFieldAt pt, "[Продукты].[" & COL_LINE & "]", 2
    AddDataField pt, MN("Изменение продаж (масштаб отчёта)"), "Изменение "
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    On Error Resume Next
    pt.RepeatAllLabels XL_REPEAT_LABELS
    pt.PivotFields("[Продукты].[" & segCol & "].[" & segCol & "]").Subtotals(1) = False
    If Err.Number <> 0 Then WriteLog "Сводная «" & nm & "»: подписи и итоги сегментов: " & Err.Description
    On Error GoTo 0
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES
    TrySort pt, "[Продукты].[" & COL_LINE & "].[" & COL_LINE & "]", "Изменение ", MN("Изменение продаж (масштаб отчёта)")
    On Error Resume Next
    lastR = pt.TableRange1.Row + pt.TableRange1.Rows.Count - 1
    On Error GoTo 0
    If lastR > DRV_LAST Then Warn "Сводная «" & nm & "»: " & (lastR - 6) & " строк, блоки «кто двигает» читают " & _
                                  (DRV_LAST - 6) & ", линии ниже не видны (увеличьте DRV_LAST)"
End Sub

' Скрытая сводная: значения внешних параметров по убыванию продаж (первые 4 - блоки «кто двигает»)
Private Sub ParamTopPivot(ByVal ws As Object)
    Dim pt As Object
    Set pt = NewPivot(ws, ColL(SG_PRM_TOP) & "6", "Внешние параметры по продажам")
    pt.ManualUpdate = True
    AddRowField pt, "[Продукты].[" & COL_PARAM & "]"
    AddDataField pt, MN("Продажи"), "Продажи "
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES
    TrySort pt, "[Продукты].[" & COL_PARAM & "].[" & COL_PARAM & "]", "Продажи ", MN("Продажи")
End Sub

' Оформление блоков «кто двигает»: заголовки, изменение сегмента в шапке (мера куба), цвета и форматы
Private Sub DriverBlocks(ByVal ws As Object)
    Dim b As Long, k As Long, top As Long, c1 As Long, c2 As Long, c As Variant, n As Variant, sg As String, hier As String
    Dim r As Long
    c = Array(2, 4, 8, 12)
    n = Array(2, 4, 4, 4)
    For b = 0 To 1
        top = DRV_TOP + 10 * b
        hier = "[Продукты].[" & IIf(b = 0, COL_PACK, COL_PARAM) & "]"
        SectionTitle ws, "B" & (top - 2), IIf(b = 0, "=""Кто двигает виды упаковки: продуктовые линии с наибольшим ростом и " & _
                     "падением, ""&отч_ед_подп&"", ""&IF(отч_окно="""",""выбранные месяцы"",отч_окно)&"" к ""&отч_сравн", _
                     "=""Кто двигает внешние параметры (консистенция, вид лапши): продуктовые линии, ""&отч_ед_подп")
        NoteText ws, "B" & (top - 1), IIf(b = 0, "4 крупнейших вида упаковки, как на плитках. Сверху 3 линии с наибольшим " & _
                 "ростом продаж, снизу 3 с наибольшим падением. Если таких линий меньше трёх, строки пустые.", _
                 "4 крупнейших значения «" & COL_PARAM & "» по продажам за период, коды как в классификаторе.")
        ws.Rows(top - 2).RowHeight = 18
        ws.Rows(top - 1).RowHeight = 15
        ws.Rows(top).RowHeight = 18
        For r = top + 1 To top + 6
            ws.Rows(r).RowHeight = 15
        Next
        For k = 0 To 3
            c1 = c(k): c2 = c(k) + n(k) - 1
            sg = "$" & ColL(SG_DRV) & "$" & (6 + 4 * b + k)
            ws.Cells(top, c2).Formula = "=IF(" & sg & "="""","""",IFERROR(" & _
                CVK("Изменение продаж (масштаб отчёта)", ALLP_SR, ",""" & hier & ".&[""&" & sg & "&""]""") & "*1,""""))"
            With ws.Range(ws.Cells(top, c1), ws.Cells(top, c2))
                .Interior.Color = C_TILE
                .Font.Bold = True
            End With
            On Error Resume Next
            With ws.Range(ws.Cells(top, c1), ws.Cells(top + 6, c1)).Borders(XL_EDGE_LEFT)
                .LineStyle = XL_CONTINUOUS
                .Weight = XL_THICK
                .Color = IIf(b = 0, PACK_COLORS(k), C_INK2)
            End With
            On Error GoTo 0
            With ws.Range(ws.Cells(top, c2), ws.Cells(top + 6, c2))
                .NumberFormat = F_DRV
                .HorizontalAlignment = XL_RIGHT
            End With
            With ws.Range(ws.Cells(top + 3, c1), ws.Cells(top + 3, c2)).Borders(XL_EDGE_BOTTOM)
                .LineStyle = XL_CONTINUOUS
                .Color = C_GRID
            End With
        Next
    Next
End Sub

Private Function SegTiles() As Variant
    Dim out(7) As Variant, i As Long, c As Variant, n As Variant, nm As String, r As String
    c = Array(2, 4, 8, 12)
    n = Array(2, 4, 4, 4)
    For i = 0 To 3
        r = CStr(6 + i)
        nm = "$" & ColL(GC_ROW + 1) & "$" & r
        out(i) = Array(19, c(i), n(i), "=IF(" & nm & "="""",""Нет данных"",""Упаковка ""&" & nm & "&"": доля в продажах"")", _
                       "=IF($" & ColL(GC_CH1) & "$" & r & "="""",""-"",$" & ColL(GC_CH1) & "$" & r & ")", F_PCT, _
                       "=$" & ColL(GC_CH1 + 1) & "$" & r, F_PP, 18)
        out(i + 4) = Array(23, c(i), n(i), "=IF(" & nm & "="""",""Нет данных"",""Доля Маревен в упаковке ""&" & nm & ")", _
                           "=IF($" & ColL(GC_CH1 + 2) & "$" & r & "="""",""-"",$" & ColL(GC_CH1 + 2) & "$" & r & ")", F_PCT, _
                           "=$" & ColL(GC_CH1 + 3) & "$" & r, F_PP_GOOD, 18)
    Next
    SegTiles = out
End Function

' Видимая сводная: вид упаковки -> внешние параметры -> интервал веса; порядок по продажам, раскрывается +/-
Private Sub PackPivot(ByVal ws As Object)
    Dim pt As Object, cols As Variant, i As Long, pos As Long, d As String, ok(4) As Boolean
    cols = Array(COL_PACK, COL_PARAM, COL_WEIGHT, COL_LINE, COL_SKU)
    Set pt = NewPivot(ws, "B69", "Упаковка, параметры и вес отчёта")
    pt.ManualUpdate = True
    For i = 0 To 4
        If HasModelColumn("Продукты", CStr(cols(i))) Then
            On Error Resume Next
            AddRowFieldAt pt, "[Продукты].[" & cols(i) & "]", pos + 1
            If Err.Number = 0 Then
                pos = pos + 1
                ok(i) = True
            Else
                d = d & " «" & cols(i) & "»: " & Err.Description & ";"
            End If
            Err.Clear
            On Error GoTo 0
        Else
            d = d & " нет видимого столбца «" & cols(i) & "»;"
        End If
    Next
    If pos = 0 Then
        On Error Resume Next
        pt.ManualUpdate = False
        pt.TableRange2.Clear
        On Error GoTo 0
        ws.Range("B69").Value = "Сводная не построена:" & d
        Warn "Лист «" & SH_SEG & "»: сводная не построена:" & d
        Exit Sub
    End If
    If Len(d) > 0 Then Warn "Лист «" & SH_SEG & "», сводная построена без части разрезов:" & d
    AddDataField pt, MN("Продажи (масштаб отчёта)"), "Продажи ", "#,##0.0"
    AddDataField pt, MN("Прирост, %"), "Прирост ", F_GROWTH
    AddDataField pt, MN("Доля в категории"), "Доля в категории ", F_PCT
    AddDataField pt, MN("Изм. доли в категории, п.п."), "Изм. доли, п.п. ", F_T_PP_GOOD
    AddDataField pt, MN("Вклад в прирост категории, п.п."), "Вклад в прирост, п.п. ", F_T_PP2_GOOD
    AddDataField pt, MN("Доля Маревен в сегменте"), "Доля Маревен ", F_PCT
    AddDataField pt, MN("Изм. доли Маревен в сегменте, п.п."), "Изм. доли Маревен, п.п. ", F_T_PP_GOOD
    AddDataField pt, MN("Цена за шт"), "Цена за шт, руб ", F_PRICE
    AddDataField pt, MN("Изм. цены за шт, %"), "Изм. цены за шт ", F_CHG
    If mName.Exists("Индекс цены в формате") Then AddDataField pt, MN("Индекс цены в формате"), "Индекс цены в формате ", F_IDX
    AddDataField pt, MN("Доля промо"), "Доля промо ", F_PCT
    AddDataField pt, MN("SKU с продажами"), "SKU с продажами ", F_INT
    StylePivot pt
    On Error Resume Next
    pt.RowAxisLayout XL_COMPACT
    pt.CompactLayoutRowHeader = "Упаковка, параметры, вес, линия, SKU"
    On Error GoTo 0
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES
    For i = 0 To 4
        If ok(i) Then TrySort pt, "[Продукты].[" & cols(i) & "].[" & cols(i) & "]", "Продажи ", MN("Продажи (масштаб отчёта)")
    Next
    ' упаковка, параметры и вес раскрыты как раньше; продуктовые линии и SKU свёрнуты под весом
    If ok(2) And ok(3) Then DrillSet pt, COL_WEIGHT, "", False
    If ok(3) And ok(4) Then DrillSet pt, COL_LINE, "", False
    On Error Resume Next
    With pt.TableRange1.Rows(1)
        .WrapText = True
        .RowHeight = 42
        .VerticalAlignment = XL_CENTER
    End With
    ws.Range("H69:I69").Interior.Color = C_WASH
    On Error GoTo 0
    ' сводная растёт при раскрытии: шкала доли и линии строк заданы с запасом на 5000 строк
    ShareBars ws.Range("E70:E5069")
    RowLines ws, 70, 5069, IIf(mName.Exists("Индекс цены в формате"), 14, 13)
End Sub

' Итоги рынка в скрытых ячейках строки 3. sr: ALLP_SR - выбранное в срезах продукта (листы 002 и 003),
' ALL_SR - вся выбранная категория (листы 004 и 005)
Private Sub TotalsSpec(ByVal sp As Collection, ByVal sr As String)
    Dim i As Long, hd As Variant, ky As Variant
    hd = Array("Продажи", "Продажи, сравнение", "Продажи Маревен", "Маревен, сравнение", "Индекс цены Маревен")
    ky = Array("Продажи", "Продажи, сравнение", "Продажи Маревен", "Продажи Маревен, сравнение")
    For i = 0 To 3
        SpecAdd sp, ColL(GC_TOT + i) & "2", CStr(hd(i))
        SpecAdd sp, ColL(GC_TOT + i) & "3", "=N(IFERROR(" & CVK(CStr(ky(i)), sr) & ",0))"
    Next
    SpecAdd sp, ColL(GC_TOT + 4) & "2", CStr(hd(4))
    SpecAdd sp, ColL(GC_TOT + 4) & "3", "=IFERROR(" & CVK("Индекс цены Маревен", sr) & ","""")"
End Sub

' Строка сводной есть в рейтинге, таблицах и графиках, только если у неё ненулевые продажи в окне или в сравнении.
' Строки, где непусты лишь меры Маревен или цены, отбрасываются (s1, s0 - ссылки на ячейки продаж строки)
Private Function HasSales(ByVal s1 As String, ByVal s0 As String) As String
    HasSales = "OR(N(" & s1 & ")<>0,N(" & s0 & ")<>0)"
End Function

' Место строки сводной (столбец pc - подпись, pc+1 - продажи, pc+2 - продажи сравнения) по продажам без повторов:
' столбцы rc и rc+1
Private Sub RankSpec(ByVal sp As Collection, ByVal pc As Long, ByVal rc As Long)
    Dim v As String, rk As String
    v = ColL(rc): rk = ColL(rc + 1)
    SpecAdd sp, v & "6:" & v & HLP_LAST, "=IF(AND(" & ColL(pc) & "6<>""""," & HasSales(ColL(pc + 1) & "6", ColL(pc + 2) & "6") & _
                                          "),N(" & ColL(pc + 1) & "6),"""")"
    SpecAdd sp, rk & "6:" & rk & HLP_LAST, "=IF(" & v & "6="""","""",RANK(" & v & "6," & AbsCol(rc) & ",0)+COUNTIF($" & _
                                           v & "$5:" & v & "5," & v & "6))"
End Sub

' Ссылка на ячейки листа отчёта для проверок
Private Function ShRef(ByVal sh As String, ByVal col As String, ByVal r1 As Long, ByVal r2 As Long) As String
    ShRef = "'" & sh & "'!" & col & r1
    If r2 > 0 Then ShRef = ShRef & ":" & col & r2
End Function

' Ряд графика, имя которого берётся из ячейки: подпись меняется вместе с данными
Private Sub AddSeriesRef(ByVal ch As Object, ByVal nameCell As Object, ByVal vals As Object, ByVal cats As Object)
    Dim s As Object
    AddSeries ch, "Ряд", vals, cats
    On Error Resume Next
    Set s = ch.SeriesCollection(ch.SeriesCollection.Count)
    s.Name = "=" & RefA1(nameCell)
    If Err.Number <> 0 Then WriteLog "Имя ряда графика не связалось с ячейкой: " & Err.Description
    On Error GoTo 0
End Sub

' Ось 13 месяцев по последний месяц окна (столбцы SM_COL..SM_COL+4, строки 5-17) для графиков по месяцам
Private Sub MonthAxisSpec(ByVal sp As Collection)
    MonthAxisAt sp, SM_COL
End Sub

' То же с первого столбца c0 (листы 006 и 007)
Private Sub MonthAxisAt(ByVal sp As Collection, ByVal c0 As Long)
    Dim i As Long, c As String, hd As Variant
    hd = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Подпись")
    For i = 0 To 4
        SpecAdd sp, ColL(c0 + i) & "4", CStr(hd(i))
    Next
    c = ColL(c0)
    For i = 0 To 12
        SpecAdd sp, c & (5 + i), CStr(12 - i)
    Next
    SpecAdd sp, ColL(c0 + 1) & "5:" & ColL(c0 + 1) & "17", "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-" & c & "5"
    SpecAdd sp, ColL(c0 + 2) & "5:" & ColL(c0 + 2) & "17", "=INT(" & ColL(c0 + 1) & "5/12)*100+MOD(" & _
                                                                 ColL(c0 + 1) & "5,12)+1"
    SpecAdd sp, ColL(c0 + 3) & "5:" & ColL(c0 + 3) & "17", "=""[Календарь].[Период].&[""&" & ColL(c0 + 2) & "5&""]"""
    SpecAdd sp, ColL(c0 + 4) & "5:" & ColL(c0 + 4) & "17", "=IFERROR(" & FxMonAxis(ColL(c0 + 2) & "5") & ","""")"
End Sub

'==============================================================================
'  Листы 004 и 005: производители и бренды
'  Скрытая сводная по измерению: продажи за окно и сравнение, продажи Маревен за окно и сравнение, цена за шт
'  и её изменение, доля промо, SKU. Строка относится к Маревен, если на Маревен больше половины её продаж.
'  Места по продажам дают плитки, графики долей и продаж по месяцам (5 крупнейших, шестым крупнейшая строка
'  Маревен вне пятёрки), график вкладов в прирост и таблицу всех строк. На 005 ещё гантели брендов и сводная
'  бренд -> продуктовые линии.
'==============================================================================

Private Sub BuildMakers()
    BuildTopSheet SH_MFR, COL_PROD, "Обзор производителей", "s5", 4, False, _
        Array("производителей", "Производители", "Производитель", "Маревен синим", _
              "Маревен в рамке; если она в пятёрке, шестым идёт шестой по продажам.", "шестым Маревен")
End Sub

Private Sub BuildBrands()
    BuildTopSheet SH_BRD, COL_BRAND, "Обзор брендов и продуктовых линий", "s6", 5, True, _
        Array("брендов", "Бренды", "Бренд", "бренды Маревен синим", _
              "Бренды Маревен в рамке; если бренд Маревен в пятёрке, шестым идёт шестой по продажам.", _
              "шестым крупнейший бренд Маревен")
End Sub

' Лист производителей или брендов. Плитки и графики считают всю выбранную категорию: срезы продукта на них не
' действуют, чтобы было видно место выбранного среди всех. Сводная внизу сужается срезами продукта.
' w: род. мн., им. мн., подпись строки, Маревен на графике вкладов, пояснение к рамке, шестое место.
' brands: лист брендов (гантели брендов, сводная бренд -> линия -> SKU), иначе производителей (производитель -> SKU).
Private Sub BuildTopSheet(ByVal sh As String, ByVal dimCol As String, ByVal title As String, ByVal key As String, _
                          ByVal nTiles As Long, ByVal brands As Boolean, ByVal w As Variant)
    Dim ws As Object, ch As Object, pt As Object, tl As Variant, i As Long, nItems As Long, cr As String
    Set ws = NewSheet(sh)
    SetGrid ws, 46
    SheetHeader ws, title
    AddSlicerBand ws, key
    If Not HasModelColumn("Продукты", dimCol) Then
        ws.Range("B19").Value = "В модели нет видимого столбца «" & dimCol & "» в таблице «Продукты», поэтому лист не построен."
        Warn "Лист «" & sh & "»: в «Продукты» нет видимого столбца «" & dimCol & "», лист не построен"
        Exit Sub
    End If

    Set pt = TopPivot(ws, dimCol, "Места листа " & sh)
    PutSpec ws, SpecTop(dimCol, brands)

    ' плитка Маревен отмечена синей полосой над ней (строка 18), где бы Маревен ни оказалась
    ws.Rows(18).RowHeight = 3
    tl = TopTiles(nTiles)
    For i = 0 To UBound(tl)
        TileF ws, CLng(tl(i)(0)), CLng(tl(i)(1)), CLng(tl(i)(2)), CStr(tl(i)(3)), CStr(tl(i)(4)), CStr(tl(i)(5)), _
              CStr(tl(i)(6)), CStr(tl(i)(7)), CLng(tl(i)(8))
        OwnFill ws, ws.Range(ws.Cells(18, CLng(tl(i)(1))), ws.Cells(18, CLng(tl(i)(1)) + CLng(tl(i)(2)) - 1)), _
                "=$" & ColL(GC_ROW + 4) & "$" & (6 + i), C_ACCENT
    Next
    ws.Rows("23:25").Hidden = True

    ' доли и продажи по месяцам: 5 крупнейших, шестое место и «Прочие», столбцы с накоплением
    ws.Range(ws.Cells(5, SM_COL + 12), ws.Cells(17, SM_COL + 24)).NumberFormat = F_TSALES
    SectionTitle ws, "B27", "Доли " & w(0) & " по месяцам"
    Set ch = NewChart(ws, "B28:G43")
    AddSlotSeries ws, ch
    StyleStackSlots ch, True
    SectionTitle ws, "H27", "=""Продажи " & w(0) & " по месяцам, ""&отч_ед_подп"
    Set ch = NewChart(ws, "H28:O43")
    AddSlotSeries ws, ch
    StyleStackSlots ch, False
    NoteText ws, "B44", "5 крупнейших " & w(0) & " за период, " & w(5) & ", остальные в «Прочие»."
    NoteText ws, "B45", CStr(w(4))

    ' вклад в прирост категории: 5 наибольших и 5 наименьших; на листе брендов слева от него гантели брендов
    ws.Rows(47).RowHeight = 18
    cr = IIf(brands, "H", "B")
    SectionTitle ws, cr & "47", "=""Вклад " & w(0) & " в прирост категории, п.п.: ""&IF(отч_окно="""",""выбранные месяцы""," & _
                                 "отч_окно)&"" к ""&отч_сравн"
    Set ch = NewChart(ws, cr & "48:O63")
    AddSeries ch, "Другие", HelperRange(ws, GC_CH2 + 7), HelperRange(ws, GC_CH2 + 5)
    AddSeries ch, "Маревен", HelperRange(ws, GC_CH2 + 8), HelperRange(ws, GC_CH2 + 5)
    StyleBars ch, Array(C_OTHER, C_ACCENT)
    On Error Resume Next
    ch.HasLegend = False
    On Error GoTo 0
    HelperRange(ws, GC_CH2 + 7).Resize(, 2).NumberFormat = F_CH_PP2
    NoteText ws, cr & "64", "Пять " & w(0) & " с наибольшим и пять с наименьшим вкладом, " & w(3) & "."
    NoteText ws, cr & "65", "Вклады всех " & w(0) & " в сумме дают прирост категории."
    If brands Then
        SectionTitle ws, "B47", "=""Доли 12 крупнейших брендов: ""&IF(отч_окно="""",""выбранные месяцы"",отч_окно)&" & _
                                """ и ""&отч_сравн"
        ws.Range(ws.Cells(6, SM_COL + 28), ws.Cells(17, SM_COL + 29)).NumberFormat = "0.0%"
        Set ch = NewChart(ws, "B48:G63")
        BrandDumbbell ws, ch
        NoteText ws, "B64", "Сверху вниз 12 крупнейших брендов. Пустая точка: доля в сравнении, полная: сейчас."
        NoteText ws, "B65", "Маревен синим. Линия зелёная: рост от 0,3 п.п., красная: падение, серая: стабильно."
    End If

    If brands Then
        DrillPivot ws, DRILL_TOP, Array(COL_BRAND, COL_LINE, COL_SKU), "Бренд, продуктовая линия, SKU", DR_MAIN, _
                   "=""Бренды, продуктовые линии и SKU: продажи в ""&отч_ед_подп&"", доли, вклад в прирост и цены""", _
                   "Сводная. Плюс у бренда раскрывает его продуктовые линии, у линии SKU. Порядок по продажам. " & _
                   "Бренды Маревен и всё внутри них подсвечены. Доли и вклад от строки «Итого». " & _
                   "Индекс цены: 100 - цена за шт как у остальных в срезах; уберёте СТМ в срезе, индекс пересчитается."
    Else
        DrillPivot ws, DRILL_TOP, Array(COL_PROD, COL_BRAND, COL_LINE, COL_SKU), "Производитель, бренд, линия, SKU", _
                   DR_MAIN, "=""Производители, бренды, продуктовые линии и SKU: продажи в ""&отч_ед_подп&" & _
                   """, доли, вклад в прирост и цены""", _
                   "Сводная. Плюс раскрывает бренды производителя, у бренда его продуктовые линии, у линии SKU. " & _
                   "Порядок по продажам, Маревен и всё внутри неё подсвечено. Доли и вклад от строки «Итого». " & _
                   "Индекс цены: 100 - цена за шт как у остальных в срезах; уберёте СТМ в срезе, индекс пересчитается."
    End If
    ws.Columns(ColL(GC_NET) & ":" & ColL(SM_COL + 50)).Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & sh & "» построен"
End Sub

' Скрытая сводная листов 004 и 005: строка измерения; продажи за окно и сравнение, продажи Маревен за окно
' и сравнение, цена за шт и её изменение, доля промо, SKU (столбцы AB:AI)
Private Function TopPivot(ByVal ws As Object, ByVal dimCol As String, ByVal nm As String) As Object
    Dim pt As Object
    Set pt = NewPivot(ws, ColL(GC_NET) & "6", nm)
    pt.ManualUpdate = True
    AddRowField pt, "[Продукты].[" & dimCol & "]"
    AddDataField pt, MN("Продажи"), "Продажи "
    AddDataField pt, MN("Продажи, сравнение"), "Продажи, сравнение "
    AddDataField pt, MN("Продажи Маревен"), "Продажи Маревен "
    AddDataField pt, MN("Продажи Маревен, сравнение"), "Продажи Маревен, сравнение "
    AddDataField pt, MN("Цена за шт"), "Цена за шт "
    AddDataField pt, MN("Изм. цены за шт, %"), "Изм. цены за шт "
    AddDataField pt, MN("Доля промо"), "Доля промо "
    AddDataField pt, MN("SKU с продажами"), "SKU с продажами "
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES_MKT
    Set TopPivot = pt
End Function

' Подсветка Маревен там, где её место меняется со срезами. Условие без функций (ссылка на ячейку с признаком),
' StopIfTrue = False (см. RowLines).
Private Sub OwnWash(ByVal ws As Object, ByVal rng As Object, ByVal cond As String)
    OwnFill ws, rng, cond, C_WASH
End Sub

' То же правило с заливкой цветом color: C_WASH - подсветка строк, C_ACCENT - синяя полоса над плиткой
Private Sub OwnFill(ByVal ws As Object, ByVal rng As Object, ByVal cond As String, ByVal color As Long)
    On Error Resume Next
    ws.Activate
    rng.Cells(1, 1).Select
    With rng.FormatConditions.Add(XL_EXPRESSION, , cond)
        .StopIfTrue = False
        .Interior.Color = color
    End With
    If Err.Number <> 0 Then Warn "Подсветка Маревен на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Формулы листов 004 и 005. Скрытые строки 6-10: 5 крупнейших по продажам за окно, 11: шестое место (крупнейшая
' строка Маревен вне пятёрки, иначе шестая по продажам), 12: «Прочие». Признак Маревен по строкам сводной: AX.
Private Function SpecTop(ByVal dimCol As String, ByVal withDumb As Boolean) As Collection
    Dim sp As Collection, j As Long, c As String, P As String, tot As String, sl As String, fl As String, sv As String
    Dim T1 As String, T0 As String, nm As String, s1 As String, s0 As String, lab As String, ok As String, rk As String
    Dim fc As String, mv As String
    Set sp = New Collection
    TotalsSpec sp, ALL_SR
    RankSpec sp, GC_NET, GC_RANK
    T1 = "$" & ColL(GC_TOT) & "$3": T0 = "$" & ColL(GC_TOT + 1) & "$3"
    rk = AbsCol(GC_RANK + 1)
    lab = ColL(GC_NET): s1 = ColL(GC_NET + 1): s0 = ColL(GC_NET + 2)

    ' строки сводной: признак Маревен (на неё больше половины продаж окна и сравнения), продажи строк Маревен
    fc = ColL(GC_RANK + 2): mv = ColL(GC_RANK + 3)
    SpecAdd sp, fc & "5", "Маревен"
    SpecAdd sp, fc & "6:" & fc & HLP_LAST, "=IF(AND($" & lab & "6<>""""," & HasSales("$" & s1 & "6", "$" & s0 & "6") & "),(N($" & _
        ColL(GC_NET + 3) & "6)+N($" & ColL(GC_NET + 4) & "6))>(N($" & s1 & "6)+N($" & s0 & "6))/2,FALSE)"
    SpecAdd sp, mv & "6:" & mv & HLP_LAST, "=IF($" & fc & "6,N($" & s1 & "6),"""")"

    ' места 1-6: позиция в сводной, имя, продажи за окно и за сравнение, признак Маревен
    P = "$" & ColL(GC_ROW) & "6"
    SpecAdd sp, ColL(GC_ROW) & "6:" & ColL(GC_ROW) & "10", "=IFERROR(MATCH(ROW()-5," & rk & ",0),"""")"
    fl = "$" & ColL(GC_ROW + 4) & "$6:$" & ColL(GC_ROW + 4) & "$10"
    SpecAdd sp, ColL(GC_ROW) & "11", "=IF(COUNTIF(" & fl & ",TRUE)>0,IFERROR(MATCH(6," & rk & ",0),""""),IF(COUNT(" & _
        AbsCol(GC_RANK + 3) & ")>0,MATCH(MAX(" & AbsCol(GC_RANK + 3) & ")," & AbsCol(GC_RANK + 3) & ",0),IFERROR(MATCH(6," & _
        rk & ",0),"""")))"
    SpecAdd sp, ColL(GC_ROW + 1) & "6:" & ColL(GC_ROW + 1) & "11", "=IF(" & P & "="""","""",INDEX(" & AbsCol(GC_NET) & "," & _
                                                                 P & "))"
    For j = 1 To 2
        c = ColL(GC_ROW + 1 + j)
        SpecAdd sp, c & "6:" & c & "11", "=IF(" & P & "="""",0,N(INDEX(" & AbsCol(GC_NET + j) & "," & P & ")))"
    Next
    c = ColL(GC_ROW + 4)
    SpecAdd sp, c & "6:" & c & "11", "=IF(" & P & "="""",FALSE,INDEX(" & AbsCol(GC_RANK + 2) & "," & P & "))"
    SpecAdd sp, ColL(GC_ROW + 1) & "12", "Прочие"

    ' доля в продажах и её изменение: плитки
    nm = "$" & ColL(GC_ROW + 1) & "6"
    SpecAdd sp, ColL(GC_CH1) & "5", "Доля"
    SpecAdd sp, ColL(GC_CH1 + 1) & "5", "Изм. доли"
    c = ColL(GC_CH1)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & T1 & "<=0),"""",$" & ColL(GC_ROW + 2) & "6/" & T1 & ")"
    c = ColL(GC_CH1 + 1)
    SpecAdd sp, c & "6:" & c & "11", "=IF(OR(" & nm & "=""""," & T1 & "<=0," & T0 & "<=0),"""",($" & ColL(GC_ROW + 2) & "6/" & _
                                     T1 & "-$" & ColL(GC_ROW + 3) & "6/" & T0 & ")*100)"

    ' вклад в прирост по строкам сводной: 5 наибольших и 5 наименьших, строки Маревен отдельным рядом
    GeoChartSpec sp, GC_CH2, "=IF(AND($" & lab & "6<>""""," & HasSales("$" & s1 & "6", "$" & s0 & "6") & "," & T0 & _
                             ">0),(N($" & s1 & _
                             "6)-N($" & s0 & "6))/" & T0 & "*100,"""")", GC_NET, GC_RANK + 2

    ' 13 месяцев: продажи мест 1-6 и всего рынка
    MonthAxisSpec sp
    P = "$" & ColL(SM_COL + 3) & "5"
    tot = "$" & ColL(SM_COL + 11) & "5"
    For j = 0 To 5
        sl = "$" & ColL(GC_ROW + 1) & "$" & (6 + j)
        c = ColL(SM_COL + 5 + j)
        SpecAdd sp, c & "4", "=" & sl
        SpecAdd sp, c & "5:" & c & "17", "=IF(" & sl & "="""",NA(),IFERROR(" & _
            CVK("Продажи", TREND_SR, "," & P & ",""[Продукты].[" & dimCol & "].&[""&SUBSTITUTE(" & sl & _
                ",""]"",""]]"")&""]""") & ",NA()))"
    Next
    c = ColL(SM_COL + 11)
    SpecAdd sp, c & "4", "Весь рынок"
    SpecAdd sp, c & "5:" & c & "17", "=IFERROR(" & CVK("Продажи", TREND_SR, "," & P) & ",NA())"

    ' ряды графиков в единицах листа: место без Маревен, Маревен на своём месте (с рамкой), «Прочие».
    ' Месяц без данных рынка: разрыв; месяц без продаж строки: 0
    SpecAdd sp, ColL(SM_COL + 12) & "4", "Места без Маревен"
    SpecAdd sp, ColL(SM_COL + 18) & "4", "Маревен на своём месте"
    SpecAdd sp, ColL(SM_COL + 24) & "4", "Прочие"
    ok = "ISNUMBER(" & tot & ")"
    For j = 0 To 5
        sl = "$" & ColL(GC_ROW + 1) & "$" & (6 + j)
        fl = "$" & ColL(GC_ROW + 4) & "$" & (6 + j)
        sv = ColL(SM_COL + 5 + j) & "5"
        c = ColL(SM_COL + 12 + j)
        SpecAdd sp, c & "5:" & c & "17", "=IF(OR(" & sl & "=""""," & fl & ",NOT(" & ok & ")),NA(),IF(ISNUMBER(" & sv & ")," & _
                                         sv & "/отч_масштаб,0))"
        c = ColL(SM_COL + 18 + j)
        SpecAdd sp, c & "5:" & c & "17", "=IF(OR(" & sl & "="""",NOT(" & fl & "),NOT(" & ok & ")),NA(),IF(ISNUMBER(" & sv & _
                                         ")," & sv & "/отч_масштаб,0))"
    Next
    c = ColL(SM_COL + 24)
    SpecAdd sp, c & "5:" & c & "17", "=IF(NOT(" & ok & "),NA(),MAX(0," & tot & "-SUMIF(" & ColL(SM_COL + 5) & "5:" & _
                                     ColL(SM_COL + 10) & "5,"">0""))/отч_масштаб)"

    If withDumb Then DumbSpec sp
    Set SpecTop = sp
End Function

' Гантели брендов (лист 005): 12 крупнейших по продажам за период, места 1-12 в строках 6-17, первое место наверху.
' Столбцы от SM_COL+26: позиция в сводной, бренд, доля сейчас и в периоде сравнения (от итогов категории в строке 3),
' изменение в п.п., признак Маревен, высота строки графика (12 у первого места), класс изменения по порогу
' «стабильно», X линий по классам (точка в доле сравнения, планка погрешности до доли сейчас), длины планок вправо
' и влево, X точек сейчас (другие и Маревен; в чужом ряду NA, точки нет). Дальше ряды подписей без NA: строка,
' X названий (0), X подписей справа (самая большая доля графика, она в строке 4), тексты названий (другие и
' Маревен), текст «доля, изменение п.п.» и он же по классам (рост, падение, прочие)
Private Sub DumbSpec(ByVal sp As Collection)
    Dim c0 As Long, i As Long, hd As Variant, cls As Variant, P As String, T1 As String, T0 As String, nm As String
    Dim nw As String, cm As String, dl As String, fl As String, kl As String, mx As String, c As String, tx As String
    c0 = SM_COL + 26
    T1 = "$" & ColL(GC_TOT) & "$3": T0 = "$" & ColL(GC_TOT + 1) & "$3"
    hd = Array("Место", "Бренд", "Доля сейчас", "Доля в сравнении", "Изм. доли, п.п.", "Маревен", "Строка графика", _
               "Класс", "Линия: рост", "Линия: падение", "Линия: стабильно", "Линия: вправо", "Линия: влево", _
               "Сейчас: другие", "Сейчас: Маревен", "Строка подписей", "Название: X", "Подпись: X", _
               "Название: другие", "Название: Маревен", "Подпись", "Подпись: рост", "Подпись: падение", "Подпись: прочие")
    For i = 0 To 23
        SpecAdd sp, ColL(c0 + i) & "5", CStr(hd(i))
    Next
    P = "$" & ColL(c0) & "6": nm = "$" & ColL(c0 + 1) & "6": nw = "$" & ColL(c0 + 2) & "6"
    cm = "$" & ColL(c0 + 3) & "6": dl = "$" & ColL(c0 + 4) & "6": fl = "$" & ColL(c0 + 5) & "6"
    kl = "$" & ColL(c0 + 7) & "6": mx = "$" & ColL(c0 + 17) & "$4"
    SpecAdd sp, ColL(c0) & "6:" & ColL(c0) & "17", "=IFERROR(MATCH(ROW()-5," & AbsCol(GC_RANK + 1) & ",0),"""")"
    SpecAdd sp, ColL(c0 + 1) & "6:" & ColL(c0 + 1) & "17", "=IF(" & P & "="""","""",INDEX(" & AbsCol(GC_NET) & "," & P & "))"
    SpecAdd sp, ColL(c0 + 2) & "6:" & ColL(c0 + 2) & "17", "=IF(OR(" & P & "=""""," & T1 & "<=0),NA(),N(INDEX(" & _
                                                           AbsCol(GC_NET + 1) & "," & P & "))/" & T1 & ")"
    SpecAdd sp, ColL(c0 + 3) & "6:" & ColL(c0 + 3) & "17", "=IF(OR(" & P & "=""""," & T0 & "<=0),NA(),N(INDEX(" & _
                                                           AbsCol(GC_NET + 2) & "," & P & "))/" & T0 & ")"
    SpecAdd sp, ColL(c0 + 4) & "6:" & ColL(c0 + 4) & "17", "=IF(AND(ISNUMBER(" & nw & "),ISNUMBER(" & cm & ")),(" & nw & _
                                                           "-" & cm & ")*100,NA())"
    SpecAdd sp, ColL(c0 + 5) & "6:" & ColL(c0 + 5) & "17", "=IF(" & P & "="""",FALSE,INDEX(" & AbsCol(GC_RANK + 2) & "," & P & "))"
    SpecAdd sp, ColL(c0 + 6) & "6:" & ColL(c0 + 6) & "17", "=IF(" & P & "="""",NA(),18-ROW())"
    SpecAdd sp, ColL(c0 + 7) & "6:" & ColL(c0 + 7) & "17", "=IF(ISNUMBER(" & dl & "),IF(" & dl & ">=" & SHARE_FLAT & _
                                                           ",""рост"",IF(" & dl & "<=-" & SHARE_FLAT & _
                                                           ",""падение"",""стабильно"")),"""")"
    cls = Array("рост", "падение", "стабильно")
    For i = 0 To 2
        c = ColL(c0 + 8 + i)
        SpecAdd sp, c & "6:" & c & "17", "=IF(" & kl & "=""" & cls(i) & """," & cm & ",NA())"
    Next
    SpecAdd sp, ColL(c0 + 11) & "6:" & ColL(c0 + 11) & "17", "=IF(ISNUMBER(" & dl & "),MAX(0," & nw & "-" & cm & "),0)"
    SpecAdd sp, ColL(c0 + 12) & "6:" & ColL(c0 + 12) & "17", "=IF(ISNUMBER(" & dl & "),MAX(0," & cm & "-" & nw & "),0)"
    SpecAdd sp, ColL(c0 + 13) & "6:" & ColL(c0 + 13) & "17", "=IF(AND(ISNUMBER(" & nw & "),NOT(" & fl & "))," & nw & ",NA())"
    SpecAdd sp, ColL(c0 + 14) & "6:" & ColL(c0 + 14) & "17", "=IF(AND(ISNUMBER(" & nw & ")," & fl & ")," & nw & ",NA())"
    ' Ряды подписей: точки во всех 12 строках, без NA, а видимость задаёт текст (пусто - подписи не видно).
    ' У точки, которая на время среза становится NA, Excel теряет подпись из ячеек, и её приходилось сбрасывать
    SpecAdd sp, ColL(c0 + 15) & "6:" & ColL(c0 + 15) & "17", "=18-ROW()"
    SpecAdd sp, ColL(c0 + 16) & "6:" & ColL(c0 + 16) & "17", "=0"
    ' подписи справа выровнены по самой большой доле графика (сейчас или в сравнении); без данных - в нуле
    c = "$" & ColL(c0 + 2) & "$6:$" & ColL(c0 + 3) & "$17"
    SpecAdd sp, ColL(c0 + 17) & "4", "=IF(COUNT(" & c & ")=0,NA(),AGGREGATE(4,6," & c & "))"
    SpecAdd sp, ColL(c0 + 17) & "6:" & ColL(c0 + 17) & "17", "=IF(ISNUMBER(" & mx & ")," & mx & ",0)"
    SpecAdd sp, ColL(c0 + 18) & "6:" & ColL(c0 + 18) & "17", "=IF(AND(" & nm & "<>"""",NOT(" & fl & "))," & nm & ","""")"
    SpecAdd sp, ColL(c0 + 19) & "6:" & ColL(c0 + 19) & "17", "=IF(AND(" & nm & "<>""""," & fl & ")," & nm & ","""")"
    ' текст «12,3%, +0,4 п.п.»: знак только у изменения, которое видно после округления до 0,1
    SpecAdd sp, ColL(c0 + 20) & "6:" & ColL(c0 + 20) & "17", "=IF(ISNUMBER(" & nw & "),FIXED(" & nw & "*100,1)&""%""&IF(ISNUMBER(" & _
                                                             dl & "),"", ""&IF(" & dl & ">=0.05,""+"",IF(" & dl & _
                                                             "<=-0.05,""-"",""""))&FIXED(ABS(" & dl & "),1)&"" п.п."",""""),"""")"
    ' тот же текст по классам: у каждого из трёх рядов подписей справа свой цвет
    tx = "$" & ColL(c0 + 20) & "6"
    SpecAdd sp, ColL(c0 + 21) & "6:" & ColL(c0 + 21) & "17", "=IF(" & kl & "=""рост""," & tx & ","""")"
    SpecAdd sp, ColL(c0 + 22) & "6:" & ColL(c0 + 22) & "17", "=IF(" & kl & "=""падение""," & tx & ","""")"
    SpecAdd sp, ColL(c0 + 23) & "6:" & ColL(c0 + 23) & "17", "=IF(OR(" & kl & "=""рост""," & kl & "=""падение"")," & _
                                                             """""," & tx & ")"
End Sub

' Плитки листов 004 и 005: доли крупнейших по продажам за окно (4 или 5) и изменение к сравнению
Private Function TopTiles(ByVal nTiles As Long) As Variant
    Dim out() As Variant, i As Long, c As Variant, n As Variant, nm As String, r As String
    ReDim out(nTiles - 1)
    If nTiles = 5 Then
        c = Array(2, 4, 7, 10, 13)
        n = Array(2, 3, 3, 3, 3)
    Else
        c = Array(2, 4, 8, 12)
        n = Array(2, 4, 4, 4)
    End If
    For i = 0 To nTiles - 1
        r = CStr(6 + i)
        nm = "$" & ColL(GC_ROW + 1) & "$" & r
        out(i) = Array(19, c(i), n(i), "=IF(" & nm & "="""",""Нет данных""," & nm & "&"": доля в продажах"")", _
                       "=IF($" & ColL(GC_CH1) & "$" & r & "="""",""-"",$" & ColL(GC_CH1) & "$" & r & ")", F_PCT, _
                       "=$" & ColL(GC_CH1 + 1) & "$" & r, F_PP, 18)
    Next
    TopTiles = out
End Function

' Ряды графиков долей и продаж: на каждое из 6 мест два ряда (место без Маревен и Маревен на этом месте),
' затем «Прочие». Имена рядов берутся из ячеек мест, поэтому меняются вместе со срезами.
Private Sub AddSlotSeries(ByVal ws As Object, ByVal ch As Object)
    Dim k As Long, cats As Object
    Set cats = ws.Range(ws.Cells(5, SM_COL + 4), ws.Cells(17, SM_COL + 4))
    For k = 0 To 5
        AddSeriesRef ch, ws.Cells(6 + k, GC_ROW + 1), ws.Range(ws.Cells(5, SM_COL + 12 + k), ws.Cells(17, SM_COL + 12 + k)), cats
        AddSeriesRef ch, ws.Cells(6 + k, GC_ROW + 1), ws.Range(ws.Cells(5, SM_COL + 18 + k), ws.Cells(17, SM_COL + 18 + k)), cats
    Next
    AddSeriesRef ch, ws.Cells(12, GC_ROW + 1), ws.Range(ws.Cells(5, SM_COL + 24), ws.Cells(17, SM_COL + 24)), cats
End Sub

' Столбцы с накоплением: у каждого места свой цвет, у ряда Маревен тот же цвет и тёмная рамка, «Прочие» серые.
' Ряды Маревен убраны из легенды: в ней имена мест в их цветах. pct = True: доли (100%), иначе продажи.
Private Sub StyleStackSlots(ByVal ch As Object, ByVal pct As Boolean)
    Dim i As Long, n As Long, k As Long
    On Error Resume Next
    ch.ChartType = IIf(pct, XL_COL_STACKED100, XL_COL_STACKED)
    ch.ChartGroups(1).GapWidth = 40
    ch.ChartGroups(1).Overlap = 100
    n = ch.SeriesCollection.Count
    For i = 1 To n
        With ch.SeriesCollection(i).Format
            If i = n Then
                .Fill.ForeColor.RGB = C_OTHER
            Else
                .Fill.ForeColor.RGB = MFR_COLORS((i - 1) \ 2)
            End If
            .Line.Visible = True
            If i < n And i Mod 2 = 0 Then
                .Line.ForeColor.RGB = C_INK
                .Line.Weight = 1.75
            Else
                .Line.ForeColor.RGB = RGB(255, 255, 255)
                .Line.Weight = 0.75
            End If
        End With
    Next
    With ch.Axes(XL_VALUE)
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .Format.Line.Visible = MSO_FALSE
        ' ось абсолютов в общем формате: формат таблицы давал смесь «50,0» и «100», а целые теряли бы доли при малых продажах
        If Not pct Then .TickLabels.NumberFormat = "General"
    End With
    With ch.Axes(XL_CATEGORY)
        .TickLabelSpacing = 1
        .TickLabels.Font.Size = 8
        .Format.Line.ForeColor.RGB = C_GRID
    End With
    ch.HasLegend = True
    ch.Legend.Position = XL_BOTTOM
    ch.Legend.Font.Size = 8
    For k = n - 1 To 2 Step -2
        ch.Legend.LegendEntries(k).Delete
    Next
    ch.HasTitle = False
    If Err.Number <> 0 Then WriteLog "Оформление графика по месяцам: " & Err.Description
    On Error GoTo 0
End Sub

' Гантели брендов (лист 005): точечный график по столбцам DumbSpec. Линия - невидимая точка в доле сравнения
' с планкой погрешности по X до доли сейчас, по ряду на класс: зелёная (рост от +0,3 п.п.), красная (падение),
' серая (стабильно). Поверх пустые точки (доля в периоде сравнения) и полные (доля сейчас, бренды Маревен синие).
' Слева названия (точки в 0, подписи слева), справа «доля, изменение п.п.» в цвете линии. Подписи из ячеек
' (Excel 2013 и новее). Ось Y скрыта: строки 12 (первое место) - 1, тонкие линии между строками
Private Sub BrandDumbbell(ByVal ws As Object, ByVal ch As Object)
    Dim c0 As Long, i As Long, s As Object, y As Object, yl As Object, nm As Variant, clr As Variant, w As Double
    c0 = SM_COL + 26
    Set y = ws.Range(ws.Cells(6, c0 + 6), ws.Cells(17, c0 + 6))
    Set yl = ws.Range(ws.Cells(6, c0 + 15), ws.Cells(17, c0 + 15))
    On Error Resume Next
    ch.ChartType = XL_XY_SCATTER
    Err.Clear
    nm = Array("Рост доли", "Падение доли", "Доля стабильна")
    clr = Array(C_GOOD, C_BAD, C_OTHER)
    For i = 0 To 2
        Set s = DumbSeries(ch, CStr(nm(i)), ws.Range(ws.Cells(6, c0 + 8 + i), ws.Cells(17, c0 + 8 + i)), y)
        s.MarkerStyle = XL_MARKER_NONE
        XErrBars ws, s, c0 + 11, c0 + 12, CLng(clr(i))
    Next
    Set s = DumbSeries(ch, "Доля в периоде сравнения", ws.Range(ws.Cells(6, c0 + 3), ws.Cells(17, c0 + 3)), y)
    DotStyle s, RGB(255, 255, 255), C_INK2, 7
    Set s = DumbSeries(ch, "Доля сейчас", ws.Range(ws.Cells(6, c0 + 13), ws.Cells(17, c0 + 13)), y)
    DotStyle s, C_INK2, RGB(255, 255, 255), 8
    Set s = DumbSeries(ch, "Доля сейчас: бренды Маревен", ws.Range(ws.Cells(6, c0 + 14), ws.Cells(17, c0 + 14)), y)
    DotStyle s, C_ACCENT, RGB(255, 255, 255), 8
    ' ряды подписей: точки во всех 12 строках без NA (иначе Excel теряет подписи из ячеек при смене среза),
    ' лишние подписи пустые: у каждого ряда свой столбец текста
    For i = 0 To 1
        Set s = DumbSeries(ch, IIf(i = 0, "Названия", "Названия: бренды Маревен"), _
                           ws.Range(ws.Cells(6, c0 + 16), ws.Cells(17, c0 + 16)), yl)
        s.MarkerStyle = XL_MARKER_NONE
        CellLabels ws, s, c0 + 18 + i, XL_LABEL_LEFT, IIf(i = 0, C_INK, C_ACCENT), (i = 1)
    Next
    clr = Array(C_GOOD, C_BAD, C_INK2)
    For i = 0 To 2
        Set s = DumbSeries(ch, "Подписи: " & LCase$(CStr(nm(i))), _
                           ws.Range(ws.Cells(6, c0 + 17), ws.Cells(17, c0 + 17)), yl)
        s.MarkerStyle = XL_MARKER_NONE
        CellLabels ws, s, c0 + 21 + i, XL_LABEL_RIGHT, CLng(clr(i)), False
    Next
    With ch.Axes(XL_VALUE)
        .MinimumScale = 0.5
        .MaximumScale = 12.5
        .MajorUnit = 1
        .TickLabelPosition = XL_TICK_NONE
        .Format.Line.Visible = MSO_FALSE
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
    End With
    With ch.Axes(XL_CATEGORY)
        .MinimumScale = 0
        .TickLabels.NumberFormat = "0%"
        .TickLabels.Font.Size = 8
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .Format.Line.ForeColor.RGB = C_GRID
    End With
    ch.HasLegend = False
    ch.HasTitle = False
    ' слева место под названия брендов, справа под подписи
    w = ch.ChartArea.Width
    With ch.PlotArea
        .InsideLeft = 118
        .InsideTop = 6
        .InsideWidth = w - 118 - 96
        .InsideHeight = ch.ChartArea.Height - 6 - 24
    End With
    If Err.Number <> 0 Then Warn "Гантели брендов на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Ряд точечного графика гантелей: X и Y из диапазонов листа
Private Function DumbSeries(ByVal ch As Object, ByVal nm As String, ByVal xs As Object, ByVal ys As Object) As Object
    Dim s As Object
    On Error Resume Next
    Set s = ch.SeriesCollection.NewSeries
    s.ChartType = XL_XY_SCATTER
    s.Name = nm
    s.XValues = xs
    s.Values = ys
    If Err.Number <> 0 Then Warn "Гантели брендов, ряд «" & nm & "»: " & Err.Description
    On Error GoTo 0
    Set DumbSeries = s
End Function

' Точки ряда: круг размера sz, заливка fill, край edge
Private Sub DotStyle(ByVal s As Object, ByVal fill As Long, ByVal edge As Long, ByVal sz As Long)
    On Error Resume Next
    s.MarkerStyle = XL_MARKER_CIRCLE
    s.MarkerSize = sz
    s.MarkerBackgroundColor = fill
    s.MarkerForegroundColor = edge
    If Err.Number <> 0 Then Warn "Гантели брендов, точки ряда: " & Err.Description
    On Error GoTo 0
End Sub

' Подписи точек ряда из ячеек столбца col (строки 6-17): позиция pos, цвет ink, полужирные при bold
Private Sub CellLabels(ByVal ws As Object, ByVal s As Object, ByVal col As Long, ByVal pos As Long, ByVal ink As Long, _
                       ByVal bold As Boolean)
    On Error Resume Next
    s.HasDataLabels = True
    s.DataLabels.Format.TextFrame2.TextRange.InsertChartField MSO_CF_RANGE, "='" & ws.Name & "'!$" & ColL(col) & "$6:$" & _
                                                              ColL(col) & "$17", 0
    s.DataLabels.ShowRange = True
    s.DataLabels.ShowValue = False
    s.DataLabels.ShowCategoryName = False
    s.DataLabels.ShowSeriesName = False
    s.DataLabels.Position = pos
    s.DataLabels.Font.Size = 8
    s.DataLabels.Font.Color = ink
    s.DataLabels.Font.Bold = bold
    If Err.Number <> 0 Then Warn "Гантели брендов, подписи из ячеек: " & Err.Description
    On Error GoTo 0
End Sub

' Планка погрешности ряда по X: вправо на значения столбца cPlus, влево на cMinus (строки 6-17), без засечек.
' Ссылки строкой R1C1; если Excel их не принял, диапазонами
Private Sub XErrBars(ByVal ws As Object, ByVal s As Object, ByVal cPlus As Long, ByVal cMinus As Long, ByVal color As Long)
    On Error Resume Next
    s.ErrorBar XL_DIR_X, XL_EB_BOTH, XL_EB_CUSTOM, "='" & ws.Name & "'!R6C" & cPlus & ":R17C" & cPlus, _
               "='" & ws.Name & "'!R6C" & cMinus & ":R17C" & cMinus
    If Err.Number <> 0 Then
        Err.Clear
        s.ErrorBar XL_DIR_X, XL_EB_BOTH, XL_EB_CUSTOM, ws.Range(ws.Cells(6, cPlus), ws.Cells(17, cPlus)), _
                   ws.Range(ws.Cells(6, cMinus), ws.Cells(17, cMinus))
    End If
    With s.ErrorBars
        .EndStyle = XL_NO_CAP
        .Format.Line.Visible = MSO_TRUE
        .Format.Line.ForeColor.RGB = color
        .Format.Line.Weight = 3
    End With
    If Err.Number <> 0 Then Warn "Линии гантелей на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Сводная листов 004-007 с раскрытием до SKU: заголовок в строке top, пояснение в top+1, сводная с B(top+2).
' cols - столбцы «Продукты» по уровням (последний - SKU), kind - набор столбцов (DR_...). Срезы продукта
' сужают сводную. Доли и вклад считаются от строки «Итого». Последний столбец сводной - скрытый признак строки
' Маревен: по нему подсвечены Маревен и всё внутри неё, где бы строка ни оказалась после раскрытия.
Private Sub DrillPivot(ByVal ws As Object, ByVal top As Long, ByVal cols As Variant, ByVal rowHeader As String, _
                       ByVal kind As Long, ByVal title As String, ByVal note As String)
    Dim pt As Object, i As Long, pos As Long, d As String, ok() As Boolean, fc As Long, hr As Long, a As Long
    hr = top + 2: a = top + 3
    SectionTitle ws, "B" & top, title
    NoteText ws, "B" & (top + 1), note
    ReDim ok(UBound(cols))
    Set pt = NewPivot(ws, "B" & hr, "Сводная листа " & ws.Name)
    pt.ManualUpdate = True
    For i = 0 To UBound(cols)
        If HasModelColumn("Продукты", CStr(cols(i))) Then
            On Error Resume Next
            AddRowFieldAt pt, "[Продукты].[" & cols(i) & "]", pos + 1
            If Err.Number = 0 Then
                pos = pos + 1
                ok(i) = True
            Else
                d = d & " «" & cols(i) & "»: " & Err.Description & ";"
            End If
            Err.Clear
            On Error GoTo 0
        Else
            d = d & " нет видимого столбца «" & cols(i) & "»;"
        End If
    Next
    If pos = 0 Then
        On Error Resume Next
        pt.ManualUpdate = False
        pt.TableRange2.Clear
        On Error GoTo 0
        ws.Range("B" & hr).Value = "Сводная не построена:" & d
        Warn "Лист «" & ws.Name & "»: сводная не построена:" & d
        Exit Sub
    End If
    If Len(d) > 0 Then Warn "Лист «" & ws.Name & "», сводная построена без части уровней:" & d
    AddDataField pt, MN("Продажи (масштаб отчёта)"), "Продажи ", F_SALES
    AddDataField pt, MN("Прирост, %"), "Прирост ", F_GROWTH
    Select Case kind
        Case DR_PROMO
            AddDataField pt, MN("Доля промо"), "Доля промо ", F_PCT
            AddDataField pt, MN("Изм. доли промо, п.п."), "Изм. доли промо, п.п. ", F_T_PP
            AddDataField pt, MN("Доля в продажах"), "Доля в продажах ", F_PCT
            AddDataField pt, MN("Доля в промо-продажах"), "Доля в промо-продажах ", F_PCT
            AddDataField pt, MN("Цена за шт в промо"), "Цена за шт в промо, руб ", F_PRICE
            AddDataField pt, MN("Цена за шт без промо"), "Цена за шт без промо, руб ", F_PRICE
            AddDataField pt, MN("Скидка в промо, %"), "Скидка в промо ", F_PCT
            fc = 12
        Case DR_LOYAL
            AddDataField pt, MN("Доля по картам"), "Доля по картам ", F_PCT
            AddDataField pt, MN("Изм. доли по картам, п.п."), "Изм. доли по картам, п.п. ", F_T_PP
            fc = 7
        Case Else
            AddDataField pt, MN("Доля в продажах"), "Доля в продажах ", F_PCT
            AddDataField pt, MN("Изм. доли в продажах, п.п."), "Изм. доли, п.п. ", F_T_PP_GOOD
            AddDataField pt, MN("Вклад в прирост, п.п."), "Вклад в прирост, п.п. ", F_T_PP2_GOOD
            AddDataField pt, MN("Цена за шт"), "Цена за шт, руб ", F_PRICE
            AddDataField pt, MN("Изм. цены за шт, %"), "Изм. цены за шт ", F_CHG
            AddDataField pt, MN("Индекс цены к конкурентам"), "Индекс цены к конкурентам ", F_IDX
            AddDataField pt, MN("Доля промо"), "Доля промо ", F_PCT
            AddDataField pt, MN("SKU с продажами"), "SKU с продажами ", F_INT
            ' дистрибуция: магазины только у SKU; TDP и взвешенный TDP у SKU равны его ND и WD, выше - сумма по SKU
            AddDataField pt, MN("Магазины SKU"), "Магазины (для SKU) ", F_INT
            AddDataField pt, MN("TDP"), "TDP (для SKU: ND, %) ", F_TDP_ND
            AddDataField pt, MN("TDP взвешенный"), "TDP взв. (для SKU: WD, %) ", F_TDP_ND
            fc = 16
    End Select
    ' признак строки Маревен: число не видно (формат ;;;), по нему работает подсветка
    AddDataField pt, MN("_Строка Маревен"), "Маревен ", ";;;"
    StylePivot pt
    On Error Resume Next
    pt.RowAxisLayout XL_COMPACT
    pt.CompactLayoutRowHeader = rowHeader
    pt.ColumnGrand = True
    On Error GoTo 0
    pt.ManualUpdate = False
    ConnectPivot pt, CACHES
    For i = 0 To UBound(cols)
        If ok(i) Then TrySort pt, "[Продукты].[" & cols(i) & "].[" & cols(i) & "]", "Продажи ", MN("Продажи (масштаб отчёта)")
    Next
    ' все уровни свёрнуты, кроме SKU; у Маревен видны её бренды
    For i = 0 To UBound(cols) - 1
        If ok(i) Then DrillSet pt, CStr(cols(i)), "", False
    Next
    If ok(0) And cols(0) = COL_PROD Then DrillSet pt, COL_PROD, OWN, True

    ' оформление: шапка, строки Маревен по признаку, линии строк, шкала доли (с запасом на 5000 строк)
    On Error Resume Next
    With ws.Range(ws.Cells(hr, 2), ws.Cells(hr, fc - 1))
        .Font.Bold = True
        .Font.Color = C_INK
        .Interior.Color = C_TILE
        .WrapText = True
        .VerticalAlignment = XL_CENTER
        .HorizontalAlignment = XL_CENTER
    End With
    ws.Cells(hr, 2).HorizontalAlignment = XL_LEFT
    ws.Cells(hr, fc).Font.Color = RGB(255, 255, 255)
    ws.Rows(hr).RowHeight = 42
    On Error GoTo 0
    OwnWash ws, ws.Range(ws.Cells(a, 2), ws.Cells(a + 4999, fc - 1)), "=$" & ColL(fc) & a & "=1"
    RowLines ws, a, a + 4999, fc - 1
    ShareBars ws.Range(ws.Cells(a, 5), ws.Cells(a + 4999, 5))
End Sub

' Свернуть или раскрыть уровень col сводной на модели: весь (item пусто) или один элемент. Если Excel не
' принял свёртку, сводная остаётся раскрытой, замечание в журнале.
Private Sub DrillSet(ByVal pt As Object, ByVal col As String, ByVal item As String, ByVal down As Boolean)
    Dim fName As String, en As Long, ed As String
    fName = "[Продукты].[" & col & "].[" & col & "]"
    On Error Resume Next
    If Len(item) = 0 Then
        pt.PivotFields(fName).DrilledDown = down
        If Err.Number <> 0 Then
            Err.Clear
            pt.PivotFields(fName).ShowDetail = down
        End If
    Else
        pt.PivotFields(fName).PivotItems("[Продукты].[" & col & "].&[" & item & "]").DrilledDown = down
    End If
    en = Err.Number
    ed = Err.Description
    On Error GoTo 0
    If en <> 0 Then Warn "Сводная «" & pt.Name & "»: не удалось " & IIf(down, "раскрыть ", "свернуть ") & col & " " & item & _
                         ": " & ed
End Sub

'==============================================================================
'  Формулы листов списком: адрес и формула (или текст). Тот же список проверяется вне Excel.
'==============================================================================

Private Sub SpecAdd(ByVal sp As Collection, ByVal addr As String, ByVal f As String)
    sp.Add Array(addr, f)
End Sub

Private Sub PutSpec(ByVal ws As Object, ByVal sp As Collection)
    Dim it As Variant
    For Each it In sp
        If Left$(CStr(it(1)), 1) = "=" Then
            ws.Range(CStr(it(0))).Formula = CStr(it(1))
        Else
            ws.Range(CStr(it(0))).Value = CStr(it(1))
        End If
    Next
End Sub

Private Sub PutCell(ByVal cell As Object, ByVal s As String)
    If Left$(s, 1) = "=" Then
        cell.Formula = s
    Else
        cell.Value = s
    End If
End Sub

' Буквы столбца по номеру: 27 -> AA
Private Function ColL(ByVal n As Long) As String
    Dim s As String
    Do While n > 0
        s = Chr$(65 + ((n - 1) Mod 26)) & s
        n = (n - 1) \ 26
    Loop
    ColL = s
End Function

' Столбец скрытых расчётов по строкам сводных: $X$6:$X$306
Private Function AbsCol(ByVal c As Long) As String
    AbsCol = "$" & ColL(c) & "$6:$" & ColL(c) & "$" & HLP_LAST
End Function

Private Sub NoteText(ByVal ws As Object, ByVal addr As String, ByVal text As String)
    With ws.Range(addr)
        If Left$(text, 1) = "=" Then .Formula = text Else .Value = text
        .Font.Size = 9
        .Font.Color = C_MUTED
    End With
End Sub

' Тонкая линия под заполненными строками таблицы. Условие без функций: Excel читает формулу условия
' на языке интерфейса, а относительная ссылка в ней считается от выделенной ячейки.
' StopIfTrue = False обязательно: у правила, созданного из VBA, по умолчанию True (в интерфейсе наоборот).
' С True правило линий, сработав в заполненной строке, отключает правила ниже: подсветку Маревен и цветовые шкалы.
Private Sub RowLines(ByVal ws As Object, ByVal r1 As Long, ByVal r2 As Long, ByVal c2 As Long)
    On Error Resume Next
    ws.Activate
    ws.Cells(r1, 2).Select
    With ws.Range(ws.Cells(r1, 2), ws.Cells(r2, c2)).FormatConditions.Add(XL_EXPRESSION, , "=$B" & r1 & "<>""""")
        .StopIfTrue = False
        .Borders(XL_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_BOTTOM).Color = C_GRID
    End With
    If Err.Number <> 0 Then Warn "Линии таблицы на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Подсветка столбцов Маревен в заполненных строках (StopIfTrue = False: см. RowLines)
Private Sub RowWash(ByVal ws As Object, ByVal r1 As Long, ByVal r2 As Long, ByVal c1 As Long, ByVal c2 As Long)
    On Error Resume Next
    ws.Activate
    ws.Cells(r1, c1).Select
    With ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)).FormatConditions.Add(XL_EXPRESSION, , "=$B" & r1 & "<>""""")
        .StopIfTrue = False
        .Interior.Color = C_WASH
    End With
    If Err.Number <> 0 Then Warn "Подсветка столбцов Маревен на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Шкала доли: голубые полосы данных от нуля до наибольшего значения диапазона, число остаётся видно
Private Sub ShareBars(ByVal rng As Object)
    Dim db As Object
    On Error Resume Next
    Set db = rng.FormatConditions.AddDatabar
    db.BarColor.Color = C_HEAT_SHARE
    db.BarFillType = 0                     ' xlDataBarFillSolid
    db.BarBorder.Type = 0                  ' xlDataBarBorderNone
    db.MinPoint.Modify XL_CV_NUMBER, 0
    db.MaxPoint.Modify XL_CV_HIGHEST
    db.ShowValue = True
    If Err.Number <> 0 Then Warn "Шкала доли на листе «" & rng.Worksheet.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

' Цветовая шкала: diverging - красный (минимум), белый (0), зелёный (максимум); иначе белый -> hiColor.
' Шкала ставится первым правилом листа, чтобы её не перекрыли правила оформления таблицы.
' Стабильная доля в тепловой таблице: изменение меньше ±0,3 п.п. на экране серое и без заливки шкалы. Правило
' первым и с «остановить, если истина»: так шкала цвета до этих клеток не доходит. Формула без функций с
' разделителями и без дробных чисел: условное форматирование читает формулу на языке Excel
Private Sub StableRule(ByVal ws As Object, ByVal rng As Object)
    On Error Resume Next
    ws.Activate
    rng.Cells(1, 1).Select
    With rng.FormatConditions.Add(XL_EXPRESSION, , "=ABS(" & rng.Cells(1, 1).Address(False, False) & ")*100<" & SHARE_FLAT_X100)
        .Font.Color = C_MUTED
        .StopIfTrue = True
        .SetFirstPriority
    End With
    If Err.Number <> 0 Then Warn "Серые стабильные доли на листе «" & ws.Name & "»: " & Err.Description
    On Error GoTo 0
End Sub

Private Sub HeatScale(ByVal rng As Object, ByVal diverging As Boolean, ByVal hiColor As Long)
    Dim cs As Object
    On Error Resume Next
    If diverging Then
        Set cs = rng.FormatConditions.AddColorScale(3)
        cs.ColorScaleCriteria(1).Type = XL_CV_LOWEST
        cs.ColorScaleCriteria(1).FormatColor.Color = C_HEAT_NEG
        cs.ColorScaleCriteria(2).Type = XL_CV_NUMBER
        cs.ColorScaleCriteria(2).Value = 0
        cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 255, 255)
        cs.ColorScaleCriteria(3).Type = XL_CV_HIGHEST
        cs.ColorScaleCriteria(3).FormatColor.Color = C_HEAT_POS
    Else
        Set cs = rng.FormatConditions.AddColorScale(2)
        cs.ColorScaleCriteria(1).Type = XL_CV_LOWEST
        cs.ColorScaleCriteria(1).FormatColor.Color = RGB(255, 255, 255)
        cs.ColorScaleCriteria(2).Type = XL_CV_HIGHEST
        cs.ColorScaleCriteria(2).FormatColor.Color = hiColor
    End If
    cs.SetFirstPriority
    If Err.Number <> 0 Then Warn "Цветовая шкала не применилась: " & Err.Description
    On Error GoTo 0
End Sub

' Сортировка поля сводной по убыванию продаж. Ключ по справке Excel: уникальное имя поля данных
' ([Measures].[...]), а не подпись столбца; для сводной на модели Excel передаёт ещё строку столбцов этой меры.
' Попытки идут от точного ключа к подписи. Удачной считается та, после которой поле реально стоит по убыванию
' меры; если ни одна не прошла, остаётся замечание с причинами.
Private Sub TrySort(ByVal pt As Object, ByVal fld As String, ByVal caption As String, ByVal measure As String)
    Dim pf As Object, df As Object, pl As Object, keys(2) As String, tried As String, d As String
    Dim nm As String, cp As String, sn As String, k As Long, i As Long, ok As Boolean
    keys(0) = "[Measures].[" & measure & "]"
    keys(2) = caption
    On Error Resume Next
    Set pf = pt.PivotFields(fld)
    d = Err.Description
    Err.Clear
    For Each df In pt.DataFields
        nm = "": cp = "": sn = ""
        nm = df.Name
        cp = df.Caption
        sn = df.SourceName
        If cp = caption Or nm = caption Or sn = keys(0) Then
            k = df.Position
            If Len(sn) > 0 Then keys(0) = sn
            keys(1) = nm
            Exit For
        End If
    Next
    Err.Clear
    If k > 0 Then Set pl = pt.PivotColumnAxis.PivotLines(k)
    Err.Clear
    On Error GoTo 0
    If pf Is Nothing Then
        Warn "Сводная «" & pt.Name & "»: нет поля " & fld & " для сортировки (" & d & ")"
        Exit Sub
    End If
    d = ""
    For i = 0 To 2
        If Len(keys(i)) > 0 And InStr(tried, "|" & keys(i) & "|") = 0 Then
            tried = tried & "|" & keys(i) & "|"
            If Not pl Is Nothing Then ok = SortTry(pf, keys(i), pl, d)
            If Not ok Then ok = SortTry(pf, keys(i), Nothing, d)
            If ok Then Exit For
        End If
    Next
    If ok Then
        WriteLog "Сводная «" & pt.Name & "»: " & fld & " по убыванию, ключ " & keys(i)
    Else
        Warn "Сортировка сводной «" & pt.Name & "» (" & fld & ") по продажам не применилась:" & d
    End If
End Sub

' Одна попытка сортировки. True, если поле после неё стоит по убыванию и ключ сортировки не его подписи.
' Свойства читаются в переменные до If: ошибка в условии If при On Error Resume Next выполнила бы ветку Then.
Private Function SortTry(ByVal pf As Object, ByVal key As String, ByVal pl As Object, ByRef d As String) As Boolean
    Dim so As Long, sf As String, fName As String, fCap As String, en As Long, ed As String, how As String
    how = key
    If Not pl Is Nothing Then how = key & " со строкой столбцов"
    On Error Resume Next
    fName = pf.Name
    fCap = pf.Caption
    Err.Clear
    If pl Is Nothing Then
        pf.AutoSort XL_DESCENDING, key
    Else
        pf.AutoSort XL_DESCENDING, key, pl, 1
    End If
    en = Err.Number
    ed = Err.Description
    Err.Clear
    so = pf.AutoSortOrder
    sf = pf.AutoSortField
    Err.Clear
    On Error GoTo 0
    If en <> 0 Then
        d = d & " | " & how & ": " & ed
    ElseIf so = XL_DESCENDING And Len(sf) > 0 And sf <> fName And sf <> fCap Then
        SortTry = True
    Else
        d = d & " | " & how & ": порядок " & so & ", ключ «" & sf & "»"
    End If
End Function

' Доли видов упаковки по месяцам: столбцы с накоплением, цвета рядов задаются по порядку
Private Sub StyleShares(ByVal ch As Object, ByVal colors As Variant)
    Dim i As Long
    On Error Resume Next
    ch.ChartType = XL_COL_STACKED
    ch.ChartGroups(1).GapWidth = 40
    ch.ChartGroups(1).Overlap = 100
    For i = 1 To ch.SeriesCollection.Count
        With ch.SeriesCollection(i).Format
            .Fill.ForeColor.RGB = colors(i - 1)
            .Line.Visible = True
            .Line.ForeColor.RGB = RGB(255, 255, 255)
            .Line.Weight = 0.75
        End With
    Next
    With ch.Axes(XL_VALUE)
        .MinimumScale = 0
        .MaximumScale = 1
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
    ch.Legend.Position = XL_BOTTOM
    If Err.Number <> 0 Then WriteLog "Оформление графика долей видов упаковки: " & Err.Description
    On Error GoTo 0
End Sub

' Горизонтальные столбцы одного ряда, у каждого свой цвет
Private Sub StylePointBars(ByVal ch As Object, ByVal colors As Variant)
    Dim i As Long, s As Object
    On Error Resume Next
    ch.ChartType = XL_BAR
    ch.ChartGroups(1).GapWidth = 50
    Set s = ch.SeriesCollection(1)
    For i = 1 To s.Points.Count
        s.Points(i).Format.Fill.ForeColor.RGB = colors(i - 1)
    Next
    s.HasDataLabels = True
    s.DataLabels.NumberFormatLinked = True
    s.DataLabels.Position = XL_LABEL_OUT
    s.DataLabels.Font.Size = 8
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
    ch.HasLegend = False
    ch.HasTitle = False
    If Err.Number <> 0 Then WriteLog "Оформление графика вкладов видов упаковки: " & Err.Description
    On Error GoTo 0
End Sub

'==============================================================================
'  Листы 006 и 007: промо и продажи по картам лояльности
'  Скрытые сводные по производителям (на 006 ещё по брендам) и по сетям: продажи за окно и сравнение, продажи
'  Маревен (признак строки Маревен, как на 004 и 005), доля промо или по картам и её изменение; на 006 ещё доля
'  в промо-продажах категории, цены за шт в промо и без промо и скидка. Места по продажам дают таблицы и график
'  10 крупнейших производителей (одиннадцатым Маревен, если её нет среди них). Графики по месяцам берут
'  CUBEVALUE по каждому месяцу, окно и сравнение в срезах на них не действуют.
'==============================================================================

Private Sub BuildPromo()
    BuildPartSheet SH_PROMO, True, "Обзор промо", "s7"
End Sub

Private Sub BuildLoyal()
    BuildPartSheet SH_LOYAL, False, "Обзор продаж по картам лояльности", "s8"
End Sub

' Доля промо (лист 006) или по картам (007) и её изменение: у категории и у Маревен
Private Function PartKeys(ByVal promo As Boolean) As Variant
    If promo Then
        PartKeys = Array("Доля промо", "Изм. доли промо, п.п.", "Доля промо Маревен", "Изм. доли промо Маревен, п.п.")
    Else
        PartKeys = Array("Доля по картам", "Изм. доли по картам, п.п.", "Доля по картам Маревен", _
                         "Изм. доли по картам Маревен, п.п.")
    End If
End Function

' Лист 006 (promo = True) или 007: плитки, доли по месяцам, на 006 промо за 24 MAT, доли по сетям,
' доли 10 крупнейших производителей против категории, сводная производитель -> бренд -> линия -> SKU.
' Плитки, графики по месяцам и по сетям считают выбранное в срезах продукта (подпись «категория» меняется на
' выбранное), график производителей всю выбранную категорию.
Private Sub BuildPartSheet(ByVal sh As String, ByVal promo As Boolean, ByVal title As String, ByVal key As String)
    Dim ws As Object, ch As Object, pt As Object, k As Variant, word As String, cats As Object
    Dim mc As Long, ac As String, sel As String, i As Long
    k = PartKeys(promo)
    word = IIf(promo, "промо", "по картам")
    ' подпись выбранного в срезах продукта; без выбора «категория»
    sel = "IF(отч_выбор="""",""категория"",отч_выбор)"
    Set ws = NewSheet(sh)
    SetGrid ws, 46
    SheetHeader ws, title
    AddSlicerBand ws, key

    If promo Then
        Tile ws, 19, 2, 2, "=IF(отч_выбор="""",""Доля промо в категории"",""Доля промо: ""&отч_выбор)", CStr(k(0)), F_PCT, _
             CStr(k(1)), F_PP
        Tile ws, 19, 4, 4, "Доля промо у Маревен", CStr(k(2)), F_PCT, CStr(k(3)), F_PP
        Tile ws, 19, 8, 4, "=IF(отч_выбор="""",""Скидка в промо в категории"",""Скидка в промо: ""&отч_выбор)", _
             "Скидка в промо, %", F_PCT, "Изм. скидки в промо, п.п.", F_PP
        Tile ws, 19, 12, 4, "Скидка в промо у Маревен", "Скидка в промо Маревен, %", F_PCT, _
             "Изм. скидки в промо Маревен, п.п.", F_PP
    Else
        Tile ws, 19, 2, 2, "=IF(отч_выбор="""",""Доля продаж по картам в категории"",""Доля продаж по картам: ""&отч_выбор)", _
             CStr(k(0)), F_PCT, CStr(k(1)), F_PP
        Tile ws, 19, 4, 4, "Доля продаж по картам у Маревен", CStr(k(2)), F_PCT, CStr(k(3)), F_PP
    End If
    ws.Rows("23:25").Hidden = True

    ' скрытые сводные: производители (вся категория: график производителей и проверки) и сети (выбранное)
    Set pt = PartPivot(ws, PC_MFR, "[Продукты].[" & COL_PROD & "]", "Производители листа " & sh, True, Array(k(0)), _
                       CACHES_MKT)
    Set pt = PartPivot(ws, PC_NET, "[Сети].[Сеть]", "Сети листа " & sh, False, Array(k(0), k(2)), CACHES)
    PutSpec ws, SpecPart(promo)

    ' доли по месяцам: выбранное (без выбора категория) и Маревен, у каждой последние 12 месяцев и те же месяцы
    ' годом и двумя раньше; имена рядов из строки 4
    mc = PC_MON
    Set cats = HelperRows(ws, mc + 4, 6, 17)
    HelperRows(ws, mc + 5, 6, 17).Resize(, 6).NumberFormat = F_PCT
    SectionTitle ws, "B27", "=""Доля " & word & ": ""&" & sel & "&"" и Маревен за последние 3 года"""
    Set ch = NewChart(ws, "B28:G43")
    For i = 0 To 5
        AddSeriesRef ch, ws.Cells(4, mc + 5 + i), HelperRows(ws, mc + 5 + i, 6, 17), cats
    Next
    StyleShareLines ch
    NoteText ws, "B44", "Сплошная линия: последние 12 месяцев, штрих: год назад, точки: два года назад."
    NoteText ws, "B45", "Каждый месяц отдельно, период и сравнение в срезах на график не влияют."

    ' 006: изменение продаж за 24 MAT в промо и без промо, как факторы на листе 001; подписи только у MAT год
    ' назад и последнего MAT
    If promo Then
        HelperRows(ws, mc + 9, 20, 43).Resize(, 3).NumberFormat = F_CH_DELTA1
        SectionTitle ws, "H27", "=""Изменение продаж за MAT, ""&отч_ед_подп&"": в промо и без промо, последние 2 MAT"""
        Set ch = NewChart(ws, "H28:O43")
        Set cats = HelperRows(ws, mc + 4, 20, 43)
        AddSeries ch, "В промо", HelperRows(ws, mc + 9, 20, 43), cats
        AddSeries ch, "Без промо", HelperRows(ws, mc + 10, 20, 43), cats
        AddSeries ch, "Изменение продаж", HelperRows(ws, mc + 11, 20, 43), cats
        StyleBridge ch, Array(C_S2, C_OTHER), "Оформление графика промо за 24 MAT"
        On Error Resume Next
        ch.SeriesCollection(3).HasDataLabels = False
        ch.Axes(XL_CATEGORY).TickLabelSpacing = 3
        If Err.Number <> 0 Then WriteLog "Подписи графика промо за 24 MAT: " & Err.Description
        On Error GoTo 0
        MatLabels ch, 3, "#,##0.0"
        NoteText ws, "H44", "Каждый столбец: MAT, который заканчивается этим месяцем, к тем же 12 месяцам год назад. " & _
                            "Период и сравнение в срезах на график не влияют."
        NoteText ws, "H45", "Столбцы: изменение продаж в промо и без промо, линия: изменение всех продаж."
    End If

    ' доли по сетям: выбранное и Маревен
    ac = IIf(promo, "B47", "H27")
    SectionTitle ws, ac, "=""Доля " & word & " по сетям: ""&" & sel & "&"" и Маревен"""
    Set ch = NewChart(ws, IIf(promo, "B48:G63", "H28:O43"))
    HelperRows(ws, PC_GH + 4, 6, 19).Resize(, 2).NumberFormat = F_PCT
    HelperRows(ws, PC_GH + 7, 6, 19).NumberFormat = F_PCT
    AddSeriesRef ch, ws.Cells(5, PC_GH + 4), HelperRows(ws, PC_GH + 4, 6, 19), HelperRows(ws, PC_GH + 3, 6, 19)
    AddSeries ch, "Маревен", HelperRows(ws, PC_GH + 5, 6, 19), HelperRows(ws, PC_GH + 3, 6, 19)
    AddSeriesRef ch, ws.Cells(5, PC_GH + 7), HelperRows(ws, PC_GH + 7, 6, 19), HelperRows(ws, PC_GH + 3, 6, 19)
    StyleBars ch, Array(C_CAT, C_ACCENT, C_INK)
    GhostSeries ch, 3
    NoteText ws, IIf(promo, "B64", "H44"), "Сети по убыванию продаж за период. Заливка: выбранный период, пунктир: период сравнения."

    ' доля у 10 крупнейших производителей и у всей категории: срезы продукта на график не действуют
    ac = IIf(promo, "H47", "B47")
    SectionTitle ws, ac, IIf(promo, "Промо-давление: доля промо у 10 крупнейших производителей и в категории", _
                                    "Доля по картам у 10 крупнейших производителей и в категории")
    Set ch = NewChart(ws, IIf(promo, "H48:O63", "B48:O63"))
    HelperRows(ws, PC_CH + 4, 6, 17).Resize(, 3).NumberFormat = F_PCT
    AddSeries ch, "Вся категория", HelperRows(ws, PC_CH + 4, 6, 17), HelperRows(ws, PC_CH + 1, 6, 17)
    AddSeries ch, "Другие производители", HelperRows(ws, PC_CH + 5, 6, 17), HelperRows(ws, PC_CH + 1, 6, 17)
    AddSeries ch, "Маревен", HelperRows(ws, PC_CH + 6, 6, 17), HelperRows(ws, PC_CH + 1, 6, 17)
    HelperRows(ws, PC_GH + 1, 6, 17).NumberFormat = F_PCT
    AddSeriesRef ch, ws.Cells(5, PC_GH + 1), HelperRows(ws, PC_GH + 1, 6, 17), HelperRows(ws, PC_CH + 1, 6, 17)
    StyleBars ch, Array(C_CAT, C_OTHER, C_ACCENT, C_INK)
    GhostSeries ch, 4
    ac = IIf(promo, "H", "B")
    NoteText ws, ac & "64", "10 крупнейших производителей по продажам за период, по всей выбранной категории. Пунктир: период сравнения."
    NoteText ws, ac & "65", "Одиннадцатым Маревен, если её нет среди них, иначе одиннадцатый по продажам."

    ' сводная производитель -> бренд -> линия -> SKU: сужается срезами продукта
    If promo Then
        DrillPivot ws, DRILL_TOP, Array(COL_PROD, COL_BRAND, COL_LINE, COL_SKU), "Производитель, бренд, линия, SKU", _
                   DR_PROMO, "=""Производители, бренды, продуктовые линии и SKU: продажи в ""&отч_ед_подп&" & _
                   """, доля промо, промо-давление, цены и скидка""", _
                   "Сводная. Плюс раскрывает бренды производителя, у бренда линии, у линии SKU. Порядок по продажам. " & _
                   "Доли в продажах и в промо-продажах: от строки «Итого»."
    Else
        DrillPivot ws, DRILL_TOP, Array(COL_PROD, COL_BRAND, COL_LINE, COL_SKU), "Производитель, бренд, линия, SKU", _
                   DR_LOYAL, "=""Производители, бренды, продуктовые линии и SKU: продажи в ""&отч_ед_подп&" & _
                   """ и доля продаж по картам""", _
                   "Сводная. Плюс раскрывает бренды производителя, у бренда линии, у линии SKU. Порядок по продажам. " & _
                   "Маревен и всё внутри неё подсвечено."
    End If
    ws.Columns(ColL(PC_MFR) & ":" & ColL(PC_GH + 8)).Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & sh & "» построен"
End Sub

' Скрытая сводная листов 006 и 007: строка измерения fld; продажи за окно и сравнение, при withOwn продажи
' Маревен за окно и сравнение, затем меры keys
Private Function PartPivot(ByVal ws As Object, ByVal col As Long, ByVal fld As String, ByVal nm As String, _
                           ByVal withOwn As Boolean, ByVal keys As Variant, ByVal cacheList As String) As Object
    Dim pt As Object, i As Long
    Set pt = NewPivot(ws, ColL(col) & "6", nm)
    pt.ManualUpdate = True
    AddRowField pt, fld
    AddDataField pt, MN("Продажи"), "Продажи "
    AddDataField pt, MN("Продажи, сравнение"), "Продажи, сравнение "
    If withOwn Then
        AddDataField pt, MN("Продажи Маревен"), "Продажи Маревен "
        AddDataField pt, MN("Продажи Маревен, сравнение"), "Продажи Маревен, сравнение "
    End If
    For i = 0 To UBound(keys)
        AddDataField pt, MN(CStr(keys(i))), CStr(keys(i)) & " "
    Next
    StylePivot pt
    pt.ColumnGrand = False
    pt.RowGrand = False
    pt.ManualUpdate = False
    ConnectPivot pt, cacheList
    Set PartPivot = pt
End Function

' Строк в сводной без шапки; 0, если сводная не построилась
Private Function PivotRows(ByVal pt As Object) As Long
    On Error Resume Next
    PivotRows = pt.TableRange1.Rows.Count - 1
    On Error GoTo 0
End Function

' Строки r1-r2 скрытого столбца: источник графика
Private Function HelperRows(ByVal ws As Object, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As Object
    Set HelperRows = ws.Range(ws.Cells(r1, col), ws.Cells(r2, col))
End Function

' Признак строки Маревен в столбце fc: на Маревен больше половины продаж строки за окно и сравнение. При withSales
' в столбце fc+1 продажи строк Маревен за окно (для 11-го места графика). pc - первый столбец сводной
Private Sub OwnFlagSpec(ByVal sp As Collection, ByVal pc As Long, ByVal fc As Long, ByVal withSales As Boolean)
    Dim lab As String, s1 As String, s0 As String, f As String
    lab = ColL(pc): s1 = ColL(pc + 1): s0 = ColL(pc + 2): f = ColL(fc)
    SpecAdd sp, f & "5", "Маревен"
    SpecAdd sp, f & "6:" & f & HLP_LAST, "=IF(AND($" & lab & "6<>""""," & HasSales("$" & s1 & "6", "$" & s0 & "6") & _
        "),(N($" & ColL(pc + 3) & "6)+N($" & ColL(pc + 4) & "6))>(N($" & s1 & "6)+N($" & s0 & "6))/2,FALSE)"
    If withSales Then SpecAdd sp, ColL(fc + 1) & "6:" & ColL(fc + 1) & HLP_LAST, "=IF($" & f & "6,N($" & s1 & "6),"""")"
End Sub

' Формулы листов 006 и 007, кроме плиток: места и признак Маревен строк сводных, источники графиков
' производителей (вся категория), сетей и по месяцам (выбранное в срезах продукта)
Private Function SpecPart(ByVal promo As Boolean) As Collection
    Dim sp As Collection, k As Variant, c0 As Long, j As Long, P As String, c As String, v As String, f As String
    Dim rk As String, mv As String, fl As String, cm As String, hd As Variant, nt As String
    Dim T1 As String, T0 As String, P1 As String, P0 As String, dp As String
    Dim i As Long, r As Long, nsr As String, sfx As Variant, ky As String, mm As String
    Set sp = New Collection
    k = PartKeys(promo)

    ' места строк сводных по продажам, признак Маревен
    RankSpec sp, PC_MFR, PC_RANK
    OwnFlagSpec sp, PC_MFR, PC_RANK + 2, True
    RankSpec sp, PC_NET, PC_NRANK

    ' график производителей: строка 6 - вся категория, 7-16 - 10 крупнейших, 17 - Маревен вне десятки или 11-й
    c0 = PC_CH
    hd = Array("Место", "Строка", "Доля", "Маревен", "Ряд: категория", "Ряд: другие", "Ряд: Маревен")
    For j = 0 To 6
        SpecAdd sp, ColL(c0 + j) & "5", CStr(hd(j))
    Next
    rk = AbsCol(PC_RANK + 1)
    mv = AbsCol(PC_RANK + 3)
    fl = "$" & ColL(c0 + 3) & "$7:$" & ColL(c0 + 3) & "$16"
    P = "$" & ColL(c0) & "7"
    SpecAdd sp, ColL(c0 + 1) & "6", "Вся категория"
    SpecAdd sp, ColL(c0 + 2) & "6", "=IFERROR(" & CVK(CStr(k(0)), ALL_SR) & "*1,NA())"
    SpecAdd sp, ColL(c0 + 3) & "6", "=FALSE"
    SpecAdd sp, ColL(c0) & "7:" & ColL(c0) & "16", "=IFERROR(MATCH(ROW()-6," & rk & ",0),"""")"
    SpecAdd sp, ColL(c0) & "17", "=IF(COUNTIF(" & fl & ",TRUE)>0,IFERROR(MATCH(11," & rk & ",0),""""),IF(COUNT(" & mv & _
        ")>0,MATCH(MAX(" & mv & ")," & mv & ",0),IFERROR(MATCH(11," & rk & ",0),"""")))"
    SpecAdd sp, ColL(c0 + 1) & "7:" & ColL(c0 + 1) & "17", "=IF(" & P & "="""","""",INDEX(" & AbsCol(PC_MFR) & "," & P & "))"
    SpecAdd sp, ColL(c0 + 2) & "7:" & ColL(c0 + 2) & "17", "=IF(" & P & "="""",NA(),IF(ISNUMBER(INDEX(" & _
        AbsCol(PC_MFR + 5) & "," & P & ")),INDEX(" & AbsCol(PC_MFR + 5) & "," & P & "),NA()))"
    SpecAdd sp, ColL(c0 + 3) & "7:" & ColL(c0 + 3) & "17", "=IF(" & P & "="""",FALSE,INDEX(" & AbsCol(PC_RANK + 2) & "," & _
                                                          P & "))"
    v = "$" & ColL(c0 + 2) & "7": f = "$" & ColL(c0 + 3) & "7"
    SpecAdd sp, ColL(c0 + 4) & "6", "=$" & ColL(c0 + 2) & "6"
    SpecAdd sp, ColL(c0 + 4) & "7:" & ColL(c0 + 4) & "17", "=NA()"
    SpecAdd sp, ColL(c0 + 5) & "6", "=NA()"
    SpecAdd sp, ColL(c0 + 5) & "7:" & ColL(c0 + 5) & "17", "=IF(AND(ISNUMBER(" & v & "),NOT(" & f & "))," & v & ",NA())"
    SpecAdd sp, ColL(c0 + 6) & "6", "=NA()"
    SpecAdd sp, ColL(c0 + 6) & "7:" & ColL(c0 + 6) & "17", "=IF(AND(ISNUMBER(" & v & ")," & f & ")," & v & ",NA())"

    ' график сетей: 5 мест по продажам, доля у категории и у Маревен
    c0 = PC_NCH
    hd = Array("Место", "Сеть", "=IF(отч_выбор="""",""Категория"",отч_выбор)", "Маревен")
    For j = 0 To 3
        SpecAdd sp, ColL(c0 + j) & "5", CStr(hd(j))
    Next
    P = "$" & ColL(c0) & "6"
    SpecAdd sp, ColL(c0) & "6:" & ColL(c0) & "10", "=IFERROR(MATCH(ROW()-5," & AbsCol(PC_NRANK + 1) & ",0),"""")"
    SpecAdd sp, ColL(c0 + 1) & "6:" & ColL(c0 + 1) & "10", "=IF(" & P & "="""","""",INDEX(" & AbsCol(PC_NET) & "," & P & "))"
    For j = 0 To 1
        c = ColL(c0 + 2 + j)
        SpecAdd sp, c & "6:" & c & "10", "=IF(" & P & "="""",NA(),IF(ISNUMBER(INDEX(" & AbsCol(PC_NET + 3 + j) & "," & P & _
                                         ")),INDEX(" & AbsCol(PC_NET + 3 + j) & "," & P & "),NA()))"
    Next

    ' контуры периода сравнения (скрытые DQ:DX): доля в сравнении = доля - изменение доли / 100. Изменение даёт
    ' мера куба, саму долю в сравнении считает формула. Производители: строки 6-17, как на графике
    c0 = PC_GH
    SpecAdd sp, ColL(c0) & "5", "Изм. доли, п.п."
    SpecAdd sp, ColL(c0 + 1) & "5", "=отч_сравн"
    SpecAdd sp, ColL(c0) & "6", "=IFERROR(" & CVK(CStr(k(1)), ALL_SR) & "*1,"""")"
    SpecAdd sp, ColL(c0) & "7:" & ColL(c0) & "17", "=IF($" & ColL(PC_CH + 1) & "7="""","""",IFERROR(" & _
        CVK(CStr(k(1)), ALL_SR, ",""[Продукты].[" & COL_PROD & "].&[""&$" & ColL(PC_CH + 1) & "7&""]""") & "*1,""""))"
    SpecAdd sp, ColL(c0 + 1) & "6:" & ColL(c0 + 1) & "17", "=IF(AND(ISNUMBER($" & ColL(PC_CH + 2) & "6),ISNUMBER($" & _
        ColL(c0) & "6)),$" & ColL(PC_CH + 2) & "6-$" & ColL(c0) & "6/100,NA())"
    ' сети парами строк «сеть: выбранное» и «сеть: Маревен» с пустой строкой между сетями (строки 6-19):
    ' так контур периода сравнения встаёт точно на свой столбец
    c0 = PC_GH + 3
    hd = Array("Строка", "=IF(отч_выбор="""",""Категория"",отч_выбор)", "Маревен", "Изм. доли, п.п.", "=отч_сравн")
    For j = 0 To 4
        SpecAdd sp, ColL(c0 + j) & "5", CStr(hd(j))
    Next
    nsr = "srPeriod,srWindow,srCompare,srUnit,srFO,srRegion,srCat," & PROD_SR
    For i = 0 To 4
        nt = "$" & ColL(PC_NCH + 1) & "$" & (6 + i)
        For j = 0 To 1
            r = 6 + 3 * i + j
            If j = 0 Then
                SpecAdd sp, ColL(c0) & r, "=IF(" & nt & "="""",""""," & nt & "&"": ""&IF(отч_выбор="""",""категория"",отч_выбор))"
            Else
                SpecAdd sp, ColL(c0) & r, "=IF(" & nt & "="""",""""," & nt & "&"": Маревен"")"
            End If
            SpecAdd sp, ColL(c0 + 1 + j) & r, "=$" & ColL(PC_NCH + 2 + j) & "$" & (6 + i)
            SpecAdd sp, ColL(c0 + 2 - j) & r, "=NA()"
            SpecAdd sp, ColL(c0 + 3) & r, "=IF(" & nt & "="""","""",IFERROR(" & CVK(CStr(k(1 + 2 * j)), nsr, _
                ",""[Сети].[Сеть].&[""&" & nt & "&""]""") & "*1,""""))"
            SpecAdd sp, ColL(c0 + 4) & r, "=IF(AND(ISNUMBER(" & ColL(c0 + 1 + j) & r & "),ISNUMBER(" & ColL(c0 + 3) & r & _
                "))," & ColL(c0 + 1 + j) & r & "-" & ColL(c0 + 3) & r & "/100,NA())"
        Next
        If i < 4 Then
            r = 8 + 3 * i
            SpecAdd sp, ColL(c0) & r, "="""""
            SpecAdd sp, ColL(c0 + 1) & r, "=NA()"
            SpecAdd sp, ColL(c0 + 2) & r, "=NA()"
            SpecAdd sp, ColL(c0 + 3) & r, "="""""
            SpecAdd sp, ColL(c0 + 4) & r, "=NA()"
        End If
    Next

    ' 12 месяцев по последний месяц окна (строки 6-17): доля у категории и у Маревен, у каждой три линии - последние
    ' 12 месяцев, те же месяцы год назад и два года назад; по оси только месяц, год в имени линии (строка 4)
    c0 = PC_MON
    hd = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Месяц")
    For j = 0 To 4
        SpecAdd sp, ColL(c0 + j) & "4", CStr(hd(j))
    Next
    For i = 0 To 11
        SpecAdd sp, ColL(c0) & (6 + i), CStr(11 - i)
    Next
    SpecAdd sp, ColL(c0 + 1) & "6:" & ColL(c0 + 1) & "17", "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-" & ColL(c0) & "6"
    SpecAdd sp, ColL(c0 + 2) & "6:" & ColL(c0 + 2) & "17", "=INT(" & ColL(c0 + 1) & "6/12)*100+MOD(" & ColL(c0 + 1) & "6,12)+1"
    SpecAdd sp, ColL(c0 + 3) & "6:" & ColL(c0 + 3) & "17", "=""[Календарь].[Период].&[""&" & ColL(c0 + 2) & "6&""]"""
    SpecAdd sp, ColL(c0 + 4) & "6:" & ColL(c0 + 4) & "17", "=IFERROR(" & FxMonName(ColL(c0 + 2) & "6") & ","""")"
    sfx = Array("", " год назад", " 2 года назад")
    For j = 0 To 5
        c = ColL(c0 + 5 + j)
        ky = CStr(k(IIf(j < 3, 0, 2)))
        If j Mod 3 = 0 Then
            mm = "$" & ColL(c0 + 3) & "6"
        Else
            mm = """[Календарь].[Период].&[""&($" & ColL(c0 + 2) & "6-" & (100 * (j Mod 3)) & ")&""]"""
        End If
        If j < 3 Then
            SpecAdd sp, c & "4", "=IF(отч_выбор="""",""Категория"",отч_выбор)" & IIf(j > 0, "&""" & sfx(j) & """", "")
        Else
            SpecAdd sp, c & "4", "Маревен" & sfx(j - 3)
        End If
        SpecAdd sp, c & "6:" & c & "17", "=IFERROR(" & CVK(ky, TRENDP_SR, "," & mm) & "*1,NA())"
    Next
    If promo Then
        ' промо за 24 MAT (строки 20-43): каждый месяц - MAT, который им заканчивается, к тем же 12 месяцам год назад
        ' (окно и сравнение заданы членами куба, DEC_WIN); изменение в промо, без промо и всего в единицах листа
        hd = Array("Месяцев назад", "Номер месяца", "ГГГГММ", "Член куба", "Подпись", "Продажи", "Продажи, сравнение", _
                   "Продажи в промо", "Продажи в промо, сравнение", "В промо", "Без промо", "Изменение продаж")
        For j = 0 To 11
            SpecAdd sp, ColL(c0 + j) & "19", CStr(hd(j))
        Next
        For i = 0 To 23
            SpecAdd sp, ColL(c0) & (20 + i), CStr(23 - i)
        Next
        SpecAdd sp, ColL(c0 + 1) & "20:" & ColL(c0 + 1) & "43", "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-" & ColL(c0) & "20"
        SpecAdd sp, ColL(c0 + 2) & "20:" & ColL(c0 + 2) & "43", "=INT(" & ColL(c0 + 1) & "20/12)*100+MOD(" & _
                                                               ColL(c0 + 1) & "20,12)+1"
        SpecAdd sp, ColL(c0 + 3) & "20:" & ColL(c0 + 3) & "43", "=""[Календарь].[Период].&[""&" & ColL(c0 + 2) & "20&""]"""
        SpecAdd sp, ColL(c0 + 4) & "20:" & ColL(c0 + 4) & "43", "=IFERROR(" & FxMonAxis(ColL(c0 + 2) & "20") & ","""")"
        cm = "$" & ColL(c0 + 3) & "20"
        For j = 0 To 3
            c = ColL(c0 + 5 + j)
            SpecAdd sp, c & "20:" & c & "43", "=IFERROR(" & CVK(CStr(hd(5 + j)), TRENDP_SR, "," & cm & DEC_WIN) & ","""")"
        Next
        ' без продаж за MAT год назад - разрыв
        T1 = ColL(c0 + 5) & "20": T0 = ColL(c0 + 6) & "20": P1 = ColL(c0 + 7) & "20": P0 = ColL(c0 + 8) & "20"
        dp = ColL(c0 + 9) & "20"
        SpecAdd sp, ColL(c0 + 9) & "20:" & ColL(c0 + 9) & "43", "=IF(AND(ISNUMBER(" & T1 & "),N(" & T0 & ")>0),(N(" & P1 & _
                                                               ")-N(" & P0 & "))/отч_масштаб,NA())"
        SpecAdd sp, ColL(c0 + 10) & "20:" & ColL(c0 + 10) & "43", "=IF(ISNUMBER(" & dp & "),(" & T1 & "-" & T0 & _
                                                                 ")/отч_масштаб-" & dp & ",NA())"
        SpecAdd sp, ColL(c0 + 11) & "20:" & ColL(c0 + 11) & "43", "=IF(ISNUMBER(" & dp & "),(" & T1 & "-" & T0 & _
                                                                 ")/отч_масштаб,NA())"
    End If
    Set SpecPart = sp
End Function

' Доли по месяцам: категория тёмно-серыми линиями, Маревен синими. У каждой три ряда подряд: последние 12 месяцев
' сплошной, год назад штрихом, два года назад точками; прошлые годы тоньше и бледнее
Private Sub StyleShareLines(ByVal ch As Object)
    Dim i As Long, yr As Long
    On Error Resume Next
    ch.ChartType = XL_LINE
    For i = 1 To ch.SeriesCollection.Count
        yr = (i - 1) Mod 3
        With ch.SeriesCollection(i).Format.Line
            .ForeColor.RGB = IIf(i <= 3, C_INK2, C_ACCENT)
            .Weight = IIf(yr = 0, 2.25, 1.5)
            If yr = 1 Then .DashStyle = MSO_DASH
            If yr = 2 Then .DashStyle = MSO_ROUND_DOT
            .Transparency = IIf(yr = 0, 0, IIf(yr = 1, 0.25, 0.45))
        End With
    Next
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
    If Err.Number <> 0 Then WriteLog "Оформление графика долей по месяцам: " & Err.Description
    On Error GoTo 0
End Sub

' Горизонтальные столбцы двух рядов рядом: категория тёмно-серая, Маревен синяя, подписи значений
' Ряд периода сравнения на столбчатом графике: тот же столбец пунктирным контуром без заливки и подписей.
' Ряды графика с наложением 100, поэтому контур встаёт ровно на столбец своей строки
Private Sub GhostSeries(ByVal ch As Object, ByVal idx As Long)
    Dim s As Object
    On Error Resume Next
    Set s = ch.SeriesCollection(idx)
    s.HasDataLabels = False
    s.Format.Fill.Visible = MSO_FALSE
    s.Format.Line.Visible = MSO_TRUE
    s.Format.Line.ForeColor.RGB = C_INK
    s.Format.Line.DashStyle = MSO_DASH
    s.Format.Line.Weight = 1.25
    If Err.Number <> 0 Then WriteLog "Контур периода сравнения на графике: " & Err.Description
    On Error GoTo 0
End Sub

Private Sub StyleTwinBars(ByVal ch As Object)
    Dim i As Long, s As Object, colors As Variant
    colors = Array(C_INK2, C_ACCENT)
    On Error Resume Next
    ch.ChartType = XL_BAR
    ch.ChartGroups(1).Overlap = -10
    ch.ChartGroups(1).GapWidth = 80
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
        .MinimumScale = 0
        .HasMajorGridlines = True
        .MajorGridlines.Format.Line.ForeColor.RGB = C_GRID
        .TickLabels.NumberFormatLinked = True
        .Format.Line.Visible = MSO_FALSE
    End With
    ch.HasLegend = True
    ch.Legend.Position = XL_TOP
    If Err.Number <> 0 Then WriteLog "Оформление графика по сетям: " & Err.Description
    On Error GoTo 0
End Sub

'==============================================================================
'  Глоссарий: как пользоваться отчётом, словарь показателей простыми словами и как считается каждая мера
'==============================================================================

Private Sub BuildGlossary()
    Dim ws As Object, rules As Variant, sheetRules As Variant, it As Variant, r As Long, pass As Long, lst As Collection
    Set ws = NewSheet(SH_GLOS)
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 58
    ws.Columns("D").ColumnWidth = 80
    BackLink ws
    With ws.Range("B2")
        .Value = "Глоссарий: как читать отчёт"
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B3").Value = "Сначала - как пользоваться отчётом, потом словарь показателей простыми словами. Внизу для " & _
                           "аналитика: как считается каждая мера (меры лежат в таблице модели «" & T_REPORT & "»)."
    ws.Range("B3").Font.Color = C_INK2

    r = 5
    SectionTitle ws, "B" & r, "Как пользоваться отчётом"
    r = GlossList(ws, r, GlossUse())

    r = r + 2
    SectionTitle ws, "B" & r, "Словарь показателей"
    r = r + 1
    GlossHead ws, r, Array("Показатель на листе", "Простыми словами", "Пример")
    For Each it In GlossDict()
        r = r + 1
        ws.Cells(r, 2).Value = "'" & it(0)
        ws.Cells(r, 3).Value = "'" & it(1)
        ws.Cells(r, 4).Value = "'" & it(2)
        GlossRowStyle ws, r
    Next

    rules = Array( _
        "Без выбора в срезе «Последний месяц» берётся последний месяц в данных. Без выбора периода (например, если " & _
        "поставить меру в свою сводную таблицу) показатель считается за месяцы в фильтре, как обычная сумма по кубу. " & _
        "Сравнение без выбора: YA.", _
        "Меры хранят продажи в рублях, килограммах и штуках; на листах отчёта они переведены в млн руб, тонны и млн шт. " & _
        "Цены, SKU и TDP от единицы не зависят.", _
        "Цены и доли считаются только через суммы (сумма руб / сумма кг), а не как среднее готовых цен.", _
        "Меры, имя которых начинается с «_», служебные: подписи листов (то, что выбрано в срезах), подсветка строк Маревен и клетки матрицы ABC и XYZ (_ABC ...).", _
        "Срезы продукта (категория, производитель, бренд, продуктовая линия, происхождение и способ приготовления) " & _
        "действуют на всех листах. Плитки и графики листов «" & SH_MFR & "» и «" & SH_BRD & "», графики производителей на «" & _
        SH_PROMO & "» и «" & SH_LOYAL & "», классы на «" & SH_ABC & "» и график выигравших и проигравших долю на «" & _
        SH_SUM & "» всегда считают всю выбранную категорию, таблица категорий на «" & SH_CAT & "» - всю ПБП (срезы " & _
        "категории и продукта на неё не действуют), остальное считает выбранное.", _
        "В сводных листов «" & SH_MFR & "»-«" & SH_LOYAL & "» доли и вклад в прирост считаются от строки «Итого», то есть " & _
        "от всего выбранного в срезах; вклады всех строк в сумме дают прирост итога.", _
        "Дистрибуция. ND: доля магазинов X5 с продажами SKU среди магазинов, где продаются товары группы. WD: взвешенная дистрибуция X5 (TOTAL_ВзвДистр), по сетям и регионам взвешена продажами группы. ND и WD точно считаются только у SKU: у бренда, линии и производителя - TDP (сумма ND его SKU) и TDP взвешенный (сумма WD), магазин с тремя SKU бренда засчитался бы трижды, уникальных магазинов бренда в данных X5 нет. За период - среднее по месяцам. Магазины X5: магазины с товарами группы из итогов X5, фильтры продукта на них не действуют.", _
        "Пунктирный контур столбца на графиках за период (листы «" & SH_PROMO & "» и «" & SH_LOYAL & "»): то же значение в периоде сравнения из среза.")
    sheetRules = Array( _
        "Лист «" & SH_CAT & "». Графики по месяцам не зависят от периода и сравнения в срезах: продажи и TDP за последние 12 месяцев рядом с теми же месяцами год и два года назад, каждая линия подписана своим периодом, по оси только месяц. Месяц, за который в кубе нет магазинов группы (итоговые строки X5 без PLU), на графике TDP пустой, под графиком он назван. Факторы изменения продаж всегда MAT к YA за последние 2 MAT (24 месяца): каждый месяц - MAT, который им заканчивается, к тем же 12 месяцам год назад. " & _
        "Месяц, за который в кубе нет магазинов группы (итоговые строки X5): TDP в MAT считается по остальным месяцам; если магазинов нет ни за один месяц MAT или сравнения, полка и спрос идут одним серым столбцом «Штуки».", _
        "Как считаются факторы на листе «" & SH_CAT & "». Продажи в рублях = полка (TDP) x спрос на точку (штук на пункт TDP) x вес упаковки (кг на штуку) x цена за кг. Изменение продаж делится между множителями по тому, насколько изменился каждый: вклад фактора = изменение продаж x ln(рост фактора) / ln(рост продаж). Логарифм нужен, потому что множители перемножаются: так вклады в сумме ровно равны изменению продаж и не зависят от порядка факторов (метод LMDI). Пример: полка +10%, спрос на точку -5%, цена +15%; продажи выросли со 100 до 120,2 млн руб, вклады: полка +10,5, спрос -5,6, цена +15,3.", _
        "Лист «" & SH_GEO & "». Вклад в долю Маревен: на сколько п.п. строка изменила долю Маревен в итоге таблицы, в сумме по строкам это изменение доли. Магазины X5 и TDP по строкам: среднее за месяцы периода; изменение числа магазинов без цвета, это рост сети, а не результат категории.", _
        "Лист «" & SH_SEG & "». Сегменты из классификатора: вид упаковки, внешние параметры (консистенция бульонов, вид лапши) и интервал веса. Плитки и графики показывают 4 крупнейших вида упаковки по продажам за период, остальные виды собраны в «Прочие». Блоки «кто двигает»: у 4 крупнейших видов упаковки и 4 крупнейших значений внешних параметров по 3 продуктовые линии с наибольшим ростом и с наибольшим падением продаж к периоду сравнения (в единицах отчёта, не в %). Сводная раскрывается до продуктовых линий и SKU, " & _
        "индекс цены в формате - цена за шт линии или SKU / цена за шт остальных с тем же видом упаковки, параметрами и весом * 100.", _
        "Лист «" & SH_MFR & "». Производитель: «" & COL_PROD & "» из классификатора. Плитки: 4 крупнейших по продажам за период. Графики долей и продаж по месяцам: 5 крупнейших и шестым Маревен, если её нет в пятёрке (иначе шестой " & _
        "по продажам), остальные в «Прочие»; Маревен в рамке. Плитки и графики считают всю выбранную категорию. Сводная: производитель -> бренд -> линия -> SKU по убыванию продаж, сужается срезами продукта; " & _
        "индекс цены к конкурентам - цена за шт строки / цена за шт остальных в срезах * 100.", _
        "Лист «" & SH_BRD & "». Бренд: «" & COL_BRAND & "», линия: «" & COL_LINE & "» из классификатора. Бренд Маревен: на Маревен больше половины продаж бренда за период и сравнение. Плитки: 5 крупнейших брендов. Графики по месяцам: " & _
        "5 крупнейших и шестым крупнейший бренд Маревен, если бренда Маревен нет в пятёрке. Гантели брендов: 12 крупнейших по продажам сверху вниз; пустая точка - доля в периоде сравнения, полная - доля сейчас (бренды Маревен синие); линия зелёная при росте доли на 0,3 п.п. и больше, красная при таком же падении, серая, если доля стабильна; справа доля сейчас и её изменение. Плитки и графики считают всю выбранную категорию. Сводная: бренд -> линия -> SKU по убыванию продаж, сужается срезами продукта.", _
        "Лист «" & SH_PROMO & "». Промо: продажи по промо-механикам сети (PROMO в данных X5). Промо-давление: доля промо производителя рядом с долей промо категории; доля в промо-продажах рядом с долей в продажах показывает, чья " & _
        "доля держится на промо. Скидка: 1 - цена за шт в промо / цена за шт без промо по каждому SKU в сети, регионе и месяце, среднее взвешено по штукам в промо. Изменение продаж за MAT: 24 точки, каждая MAT, который заканчивается этим месяцем, к тем же 12 месяцам год назад; изменения в промо и без промо в сумме дают изменение продаж, подписи у MAT год назад и последнего MAT. Доля промо по месяцам: последние 12 месяцев, год и два года назад.", _
        "Лист «" & SH_LOYAL & "». По картам: продажи покупателям с картой лояльности X5 (LOYAL в данных X5). Покупателей, частоты и среднего чека по картам в отчёте нет: X5 даёт их по каждому SKU, при сложении покупатель считается несколько раз. Доля по картам по месяцам: последние 12 месяцев, год и два года назад.", _
        "Лист «" & SH_ABC & "». ABC и XYZ всегда за MAT по выбранный месяц, период в срезах не действует. ABC: SKU по убыванию продаж за MAT; A - пока продажи SKU выше него не набрали 80% продаж категории, B - до 95%, C - остальные. XYZ: коэффициент вариации (стандартное отклонение / среднее) продаж по 12 месяцам MAT, месяцы без продаж считаются нулём; X до 10% (стабильный спрос), Y до 25%, Z больше 25%. Мин., среднее и макс. в месяц: продажи SKU в месяц из тех же 12 месяцев и в выбранной единице, месяц без продаж = 0; среднее, умноженное на 12, равно продажам за MAT. Новые и выведенные SKU обычно попадают в Z. Классы считаются по всей выбранной категории, фильтры производителя, бренда и линии их не меняют. Матрица Маревен: доли от продаж Маревен. " & _
        "SKU здесь, как и на всех листах, - товар по названию (несколько PLU одного товара - один SKU); при периоде MAT число SKU совпадает с «SKU с продажами» на листе «" & SH_CAT & "», это сверяет лист «" & SH_CHK & "».")
    r = r + 2
    SectionTitle ws, "B" & r, "Для аналитика: как считается"
    Set lst = New Collection
    For Each it In rules
        lst.Add it
    Next
    For Each it In sheetRules
        lst.Add it
    Next
    r = GlossList(ws, r, lst)

    For pass = 0 To 1
        r = r + 2
        SectionTitle ws, "B" & r, IIf(pass = 0, "Показатели", "Служебные меры")
        r = r + 1
        GlossHead ws, r, Array("Мера в модели", "Что показывает", "Как считается")
        For Each it In gloss
            If CBool(it(3)) = (pass = 1) Then
                r = r + 1
                ws.Cells(r, 2).Value = "'" & MN(CStr(it(0)))
                ws.Cells(r, 3).Value = "'" & it(1)
                ws.Cells(r, 4).Value = "'" & it(2)
                GlossRowStyle ws, r
            End If
        Next
    Next
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_GLOS & "» построен"
End Sub

' Нумерованный список под заголовком в строке r: каждая запись в B:D одной объединённой строкой с переносом.
' Возвращает последнюю занятую строку
Private Function GlossList(ByVal ws As Object, ByVal r As Long, ByVal lst As Collection) As Long
    Dim it As Variant, i As Long
    For Each it In lst
        i = i + 1
        r = r + 1
        ws.Cells(r, 2).Value = i & ". " & it
        With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
            .Merge
            .WrapText = True
            .VerticalAlignment = XL_TOP
        End With
        ws.Rows(r).RowHeight = 15 * (1 + Len(it) \ 150)
    Next
    GlossList = r
End Function

' Шапка таблицы глоссария в B:D строки r
Private Sub GlossHead(ByVal ws As Object, ByVal r As Long, ByVal heads As Variant)
    ws.Range(ws.Cells(r, 2), ws.Cells(r, 4)).Value = heads
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
        .Font.Bold = True
        .Interior.Color = C_TILE
        .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_EDGE_BOTTOM).Color = C_INK2
    End With
End Sub

' Строка таблицы глоссария: перенос, по верхнему краю, тонкая линия снизу
Private Sub GlossRowStyle(ByVal ws As Object, ByVal r As Long)
    With ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
        .WrapText = True
        .VerticalAlignment = XL_TOP
        .Borders(XL_EDGE_BOTTOM).LineStyle = XL_CONTINUOUS
        .Borders(XL_EDGE_BOTTOM).Color = C_GRID
    End With
End Sub

' «Как пользоваться отчётом»: листы, срезы, единица, продукт, доли и п.п., правило «стабильно», цвета, индексы
' цены, гантели, сводные, пустые клетки, проверка. Простыми словами, для продаж
Private Function GlossUse() As Collection
    Dim u As New Collection
    u.Add "Что где. «" & SH_CAT & "» - категория целиком: продажи, цены, магазины, полка и спрос. «" & SH_GEO & _
          "» - сети, федеральные округа и регионы. «" & SH_SEG & "» - сегменты: вид упаковки, внешние параметры, вес. «" & _
          SH_MFR & "» - производители, «" & SH_BRD & "» - бренды и продуктовые линии. «" & SH_PROMO & "» - промо, «" & _
          SH_LOYAL & "» - продажи по картам X5. «" & SH_ABC & "» - ABC и XYZ по SKU. «" & SH_SUM & "» - главное на одной странице."
    u.Add "Срезы сверху листа. «Последний месяц» - до какого месяца смотрим. «Период» - сколько месяцев складываем: " & _
          "Месяц - один месяц, L3M - последние 3 месяца, YTD - с января по выбранный месяц, MAT - последние 12 месяцев " & _
          "(годовая картина без сезонности). «Сравнение» - с чем сравниваем: YA - те же месяцы год назад, 2YA - два года " & _
          "назад, PP - столько же месяцев прямо перед периодом. После сборки выбраны MAT и YA."
    u.Add "«Единица»: руб, кг или шт. Меняет продажи, прирост и доли; на листах это млн руб, тонны и млн шт. Цены, SKU " & _
          "и магазины от единицы не зависят."
    u.Add "Панель «Продукт» справа: категория, производитель, бренд, продуктовая линия, происхождение и способ " & _
          "приготовления (два последних нужны для лапши и азии). Выбор действует на всех листах. Плитки и графики «" & _
          SH_MFR & "» и «" & SH_BRD & "» всегда показывают всю категорию, чтобы было видно место выбранного среди всех, " & _
          "а таблица категорий на «" & SH_CAT & "» - всю ПБП. Что выбрано, написано в шапке листа в строке «ПРОДУКТ»: " & _
          "без выбора там «все производители, бренды и линии»."
    u.Add "Доля и п.п. Доля - часть продаж в %. Изменение доли пишем в п.п. (процентных пунктах): было 20%, стало " & _
          "21,5% - это +1,5 п.п. Прирост в % - другое: он показывает, насколько выросли сами продажи."
    u.Add "Стабильно. Изменение доли меньше 0,3 п.п. в любую сторону (на экране от -0,2 до +0,2) - это шум: оно серое, " & _
          "а на «" & SH_GEO & "» считается в «стабильна». Зелёный - доля выросла на 0,3 п.п. и больше, красный - упала " & _
          "на 0,3 п.п. и больше. Вклады и изменения цен порог не трогает."
    u.Add "Цвета. Синий - Маревен: строки, столбцы и точки стоят на своём месте среди конкурентов, а не первыми. " & _
          "Зелёный и красный - рост и падение. Серый - стабильно или «Прочие». На «" & SH_ABC & "» класс ABC залит: " & _
          "A зелёный, B жёлтый, C серый."
    u.Add "Индекс цены: 100 - цена за штуку как у тех, с кем сравниваем, 120 - на 20% дороже, 80 - на 20% дешевле. На «" & _
          SH_MFR & "» и «" & SH_BRD & "» сравниваем со всеми остальными, кто выбран в срезах: уберите СТМ в срезе " & _
          "«Бренд» или «Производитель», и индекс пересчитается. На «" & SH_SEG & "» - внутри формата: тот же вид " & _
          "упаковки, параметры и вес."
    u.Add "Гантели на «" & SH_BRD & "»: 12 крупнейших брендов сверху вниз. Пустая точка - доля в периоде сравнения, " & _
          "полная - доля сейчас, линия между ними показывает, куда сдвинулась доля. Справа доля сейчас и изменение в п.п."
    u.Add "Сводные внизу листов: плюс раскрывает следующий уровень (производитель, бренд, линия, SKU). На «" & SH_MFR & _
          "»-«" & SH_LOYAL & "» доли и вклады считаются от строки «Итого», то есть от всего выбранного в срезах. На «" & _
          SH_SEG & "» доля в категории и вклад - от всей категории: если в панели «Продукт» выбрано что-то кроме " & _
          "категории, в «Итого» меньше 100%. На «" & SH_ABC & "» доля и классы - от всей категории, срезы продукта " & _
          "только сужают список SKU."
    u.Add "Пусто или «-»: у строки нет продаж в периоде или в периоде сравнения, сравнивать не с чем."
    u.Add "Лист «" & SH_CHK & "» сверяет расчёты отчёта между собой. Если там есть «РАСХОЖДЕНИЕ», не опирайтесь на " & _
          "цифры и напишите аналитику."
    Set GlossUse = u
End Function

' Словарь показателей: подпись как на листе (несколько подписей через « / »), простыми словами, пример.
' Каждая подпись показателя на листах должна здесь быть (t20 сверяет со сводными, плитками и таблицами)
Private Function GlossDict() As Collection
    Dim d As New Collection
    GD d, "Продажи / Продажи за MAT", "Сколько продали за период в выбранной единице: млн руб, тонны или млн шт. На «" & SH_ABC & _
          "» всегда за последние 12 месяцев (MAT).", "120,5 млн руб за MAT"
    GD d, "Прирост", "На сколько процентов продажи больше или меньше, чем в периоде сравнения.", _
          "+8%: продали на 8% больше, чем год назад"
    GD d, "Доля в продажах / Доля в категории", "Какая часть продаж приходится на строку: от итога таблицы или от всей " & _
          "категории.", "25%: каждый четвёртый рубль категории"
    GD d, "Изм. доли, п.п.", "На сколько процентных пунктов изменилась доля к периоду сравнения.", "было 20%, стало 21,5%: +1,5 п.п."
    GD d, "Вклад в прирост, п.п.", "Сколько пунктов прироста категории дала строка. Вклады всех строк в сумме равны приросту " & _
          "категории.", "категория +5%, бренд дал +2 п.п.: 2 пункта из 5"
    GD d, "Доля Маревен / Доля Маревен в категории", "Какая часть продаж строки (категории, сети, региона, сегмента) " & _
          "приходится на Маревен.", "30%: почти каждая третья продажа наша"
    GD d, "Изм. доли Маревен, п.п.", "На сколько пунктов изменилась доля Маревен к периоду сравнения.", "+0,8 п.п."
    GD d, "Вклад в долю Маревен, п.п.", "На сколько пунктов строка сдвинула общую долю Маревен в итоге таблицы. Вклады всех " & _
          "строк в сумме дают изменение доли Маревен. Доля в регионе может расти, а вклад быть отрицательным, если сам " & _
          "регион теряет вес в продажах категории.", "-0,4 п.п.: из-за этого региона общая доля Маревен ниже на 0,4"
    GD d, "Цена за шт, руб / Цена за кг, руб", "Средняя цена: рубли продаж, делённые на проданные штуки (или килограммы).", _
          "45,3 руб за штуку"
    GD d, "Изм. цены за шт", "На сколько процентов изменилась цена за штуку к периоду сравнения.", "+6%: штука подорожала на 6%"
    GD d, "Индекс цены Маревен / Индекс цены Маревен, категория = 100", "Цена Маревен к средней цене всей категории " & _
          "(вместе с Маревен), за штуку или за кг при единице кг. 100 - как в среднем по категории.", _
          "112: Маревен на 12% дороже среднего"
    GD d, "Индекс цены к конкурентам", "Цена за штуку строки к цене за штуку всех остальных, кто выбран в срезах (листы «" & _
          SH_MFR & "» и «" & SH_BRD & "»). Всегда за штуку.", "95: на 5% дешевле остальных"
    GD d, "Индекс цены в формате", "Цена за штуку линии или SKU к остальным того же формата: вид упаковки, внешние " & _
          "параметры и вес (лист «" & SH_SEG & "»). У строк самих форматов пусто.", "130: на 30% дороже соседей по формату"
    GD d, "Доля промо / Доля промо у Маревен", "Какая часть продаж сделана по промо-механикам сети.", "35%: треть продаж в промо"
    GD d, "Изм. доли промо, п.п.", "На сколько пунктов изменилась доля промо к периоду сравнения.", "+4 п.п."
    GD d, "Доля в промо-продажах", "Доля строки среди всех промо-продаж в срезах. Если она заметно выше доли в продажах, " & _
          "доля строки держится на промо.", "доля 20%, в промо 35%: продажи опираются на промо"
    GD d, "Цена за шт в промо, руб / Цена за шт без промо, руб", "Средняя цена штуки в промо и вне промо.", "38 и 49 руб"
    GD d, "Скидка в промо / Скидка в промо у Маревен", "Насколько цена в промо ниже обычной цены того же SKU, в среднем " & _
          "по проданным в промо штукам.", "22%: в промо на 22% дешевле"
    GD d, "Доля по картам / Доля продаж по картам / Доля продаж по картам у Маревен", "Какая часть продаж пришлась на " & _
          "покупателей с картой лояльности X5.", "60%: шесть продаж из десяти по карте"
    GD d, "Изм. доли по картам, п.п.", "На сколько пунктов изменилась доля продаж по картам.", "-1,2 п.п."
    GD d, "SKU с продажами / SKU с продажами за MAT", "Сколько разных товаров продавалось за период. SKU - товар по " & _
          "названию: несколько PLU одного товара считаются одним SKU.", "218 SKU"
    GD d, "Магазины X5 / Магазины X5 с товарами группы / Изм. магазинов X5", "Сколько магазинов X5 продавали товары " & _
          "группы, в среднем за месяц. Изменение показывает рост сети, а не результат категории, поэтому без цвета.", _
          "12 400 магазинов, +3%"
    GD d, "Магазины (для SKU)", "В скольких магазинах продавался SKU, в среднем за месяц. Только у SKU: у бренда магазин " & _
          "с несколькими его SKU посчитался бы несколько раз.", "8 300 магазинов"
    GD d, "TDP (для SKU: ND, %)", "У SKU - в какой доле магазинов он продаётся (ND, %). У линии, бренда и выше - сумма по " & _
          "их SKU (TDP): сколько всего точек на полке.", "ND 60%: SKU есть в 6 магазинах из 10"
    GD d, "TDP взв. (для SKU: WD, %)", "То же, но магазины весят по обороту группы (WD): крупный магазин значит больше.", _
          "WD 75%: SKU стоит там, где 75% оборота группы"
    GD d, "Среднее число SKU в магазине / SKU в магазине / Изм. SKU в магазине", "Сколько SKU в среднем стоит на полке " & _
          "одного магазина (TDP / 100). Изменение - в SKU.", "2,3 SKU, +0,2"
    GD d, "Среднее число SKU в магазине, с учётом оборота", "То же, но крупные магазины весят больше (взвешенный TDP / 100).", _
          "3,1 SKU"
    GD d, "ABC / Класс A: доля SKU / Маревен в классе A", "Вклад SKU в продажи за последние 12 месяцев. A - самые " & _
          "продаваемые SKU, которые вместе дают первые 80% продаж категории, B - следующие 15%, C - остальные 5%.", _
          "A: 40 SKU из 218 дают 80% продаж"
    GD d, "XYZ / Класс X: стабильный спрос", "Ровность спроса по 12 месяцам. X - ровный (колебания до 10%), Y - умеренный " & _
          "(до 25%), Z - рывками; новые и выведенные товары обычно в Z.", "X: продаётся каждый месяц примерно одинаково"
    GD d, "Накопленная доля", "Доля продаж этого SKU вместе со всеми SKU, которые продают больше него. До 80% - класс A, " & _
          "до 95% - класс B.", "78%: SKU ещё в классе A"
    GD d, "Коэф. вариации", "Насколько продажи SKU скачут от месяца к месяцу, в % от среднего; по нему класс XYZ.", _
          "8%: ровно, 60%: рывками"
    GD d, "Мин. в месяц / Среднее в месяц / Макс. в месяц", "Самый слабый, средний и самый сильный месяц SKU за последние " & _
          "12 месяцев; месяц без продаж - ноль.", "0,2 / 1,1 / 2,4 млн руб"
    GD d, "Месяцев с продажами", "Сколько из последних 12 месяцев SKU продавался.", "12: продаётся весь год"
    GD d, "Полка и спрос (факторы на «" & SH_CAT & "»)", "Почему изменились продажи: полка (сколько SKU стоит в магазинах, " & _
          "TDP), спрос (сколько продаёт одна точка полки), вес упаковки и цена. Вклады факторов в сумме равны изменению " & _
          "продаж.", "+20,2 млн руб: полка +10,5, спрос -5,6, цена +15,3"
    GD d, "Промо-давление", "Доля промо производителя рядом с долей промо всей категории: кто продаёт через промо " & _
          "больше рынка.", "Маревен 40% при рынке 30%: опираемся на промо сильнее рынка"
    Set GlossDict = d
End Function

' Строка словаря показателей
Private Sub GD(ByVal d As Collection, ByVal cap As String, ByVal plain As String, ByVal ex As String)
    d.Add Array(cap, plain, ex)
End Sub

'==============================================================================
'  Проверка: меры отчёта против сумм по месяцам
'==============================================================================

Private Sub BuildChecks()
    Dim ws As Object, i As Long, bridge As String, rub As String, kg As String
    Dim sht As String, sl As String, pRow As String, pIdx As String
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
    ws.Range("B3").Value = "Считается при текущих срезах: последний месяц, сеть, ФО, регион, категория (на листах «" & SH_GEO & _
                           "» и «" & SH_SEG & "» ещё и продукт). Проверки 8-14 сверяют таблицы и скрытые сводные листов «" & _
                           SH_GEO & "»-«" & SH_LOYAL & "» с итогом рынка при выбранных периоде и единице. Проверки 16-17 сверяют " & _
                           "матрицу категории на листе «" & SH_ABC & "», 18-19 - скрытые сводные блоков «кто двигает» " & _
                           "листа «" & SH_SEG & "» с изменением продаж (все строки сводной видны блокам). Проверка 20: " & _
                           "SKU считаются одинаково на «" & SH_CAT & "» и в ABC. Проверка 21: индекс цены Маревен в " & _
                           "сводной листа «" & SH_MFR & "» = расчёт из продаж в руб и шт при всех срезах. Проверка 22: " & _
                           "доли категорий в таблице листа «" & SH_CAT & "» (вся ПБП) в сумме 100%."
    ws.Range("B3").Font.Color = C_INK2

    ' Помесячные продажи за 36 месяцев по последний месяц окна (скрытые столбцы AA:AE)
    rub = ",""[Единица].[Единица].&[руб]"""
    kg = ",""[Единица].[Единица].&[кг]"""
    sht = ",""[Единица].[Единица].&[шт]"""
    For i = 0 To 35
        ws.Cells(6 + i, 27).Value = i
    Next
    ws.Range("AB6:AB41").Formula = "=INT(отч_конец/100)*12+MOD(отч_конец,100)-1-AA6"
    ws.Range("AC6:AC41").Formula = "=""[Календарь].[Период].&[""&(INT(AB6/12)*100+MOD(AB6,12)+1)&""]"""
    ws.Range("AD6:AD41").Formula = "=N(IFERROR(" & CVK("Продажи", MKT_SR, ",AC6" & rub) & ",0))"
    ws.Range("AE6").Formula = "=N(IFERROR(" & CVK("Продажи", MKT_SR, ",AC6" & kg) & ",0))"

    ws.Range("B5:E5").Value = Array("Проверка", "Мера отчёта", "Сумма по месяцам", "Статус")
    ws.Range("B5:E5").Font.Bold = True
    CheckRow ws, 6, "MAT: период = 12 последних месяцев", WinCube("Продажи", "MAT", ""), "=SUM(AD6:AD17)", 0.5
    CheckRow ws, 7, "MAT к YA: сравнение = те же 12 месяцев год назад", WinCube("Продажи, сравнение", "MAT", "YA"), _
             "=SUM(AD18:AD29)", 0.5
    CheckRow ws, 8, "L3M к PP: сравнение = 3 месяца перед периодом", WinCube("Продажи, сравнение", "L3M", "PP"), "=SUM(AD9:AD11)", 0.5
    CheckRow ws, 9, "YTD: период = месяцы с января", WinCube("Продажи", "YTD", ""), _
             "=SUMPRODUCT((AA6:AA41<MOD(отч_конец,100))*AD6:AD41)", 0.5
    CheckRow ws, 10, "Месяц: период = последний месяц", WinCube("Продажи", "Месяц", ""), "=AD6", 0.5
    bridge = "=(N(IFERROR(" & CVK("Вклад полки, руб", ALL_SR) & ",0))+N(IFERROR(" & CVK("Вклад спроса, руб", ALL_SR) & ",0))" & _
             "+N(IFERROR(" & CVK("Вклад штук, руб", ALL_SR) & ",0))" & _
             "+N(IFERROR(" & CVK("Вклад веса упаковки, руб", ALL_SR) & ",0))+N(IFERROR(" & CVK("Вклад цены за кг, руб", ALL_SR) & _
             ",0)))/1000000"
    CheckRow ws, 11, "Факторы: полка + спрос (или штуки) + вес + цена = изменение продаж, млн руб", bridge, _
             "=N(IFERROR(" & CVK("Изменение продаж, руб", ALL_SR) & ",0))/1000000", 0.001
    CheckRow ws, 12, "Цена за кг за последний месяц = продажи в руб / продажи в кг, руб/кг", WinCube("Цена за кг", "Месяц", ""), _
             "=IF(AE6>0,AD6/AE6,0)", 0.005
    CheckRow ws, 13, "Сети и регионы: вклады ФО в прирост категории в сумме = приросту категории, п.п.", _
             "=N(SUM(" & ShRef(SH_GEO, "F", GEO_FO_TOP + 4, GEO_FO_TOP + 3 + N_FO_ROWS) & "))", _
             "=N(" & ShRef(SH_GEO, "F", GEO_FO_TOP + 3, 0) & ")", 0.001
    CheckRow ws, 14, "Сети и регионы: вклады регионов в изменение доли Маревен в сумме = изменению доли, п.п.", _
             "=N(SUM(" & ShRef(SH_GEO, "I", GEO_REG_TOP + 4, GEO_REG_TOP + 3 + N_REG_ROWS) & "))", _
             "=N(" & ShRef(SH_GEO, "I", GEO_REG_TOP + 3, 0) & ")", 0.001
    CheckRow ws, 15, "Сегменты: продажи всех видов упаковки в сумме = продажам рынка", _
             "=N(SUM(" & ShRef(SH_SEG, ColL(GC_NET + 1), 6, HLP_LAST) & "))", "=N(" & ShRef(SH_SEG, ColL(GC_TOT), 3, 0) & ")", 0.5
    CheckRow ws, 16, "Производители: продажи всех производителей в сумме = продажам рынка", _
             "=N(SUM(" & ShRef(SH_MFR, ColL(GC_NET + 1), 6, HLP_LAST) & "))", "=N(" & ShRef(SH_MFR, ColL(GC_TOT), 3, 0) & ")", 0.5
    CheckRow ws, 17, "Бренды: продажи всех брендов в сумме = продажам рынка", _
             "=N(SUM(" & ShRef(SH_BRD, ColL(GC_NET + 1), 6, HLP_LAST) & "))", "=N(" & ShRef(SH_BRD, ColL(GC_TOT), 3, 0) & ")", 0.5
    CheckRow ws, 18, "Промо: продажи в промо всех производителей в сумме = продажам в промо рынка", _
             "=N(SUMPRODUCT(" & ShRef(SH_PROMO, ColL(PC_MFR + 1), 6, HLP_LAST) & "," & _
             ShRef(SH_PROMO, ColL(PC_MFR + 5), 6, HLP_LAST) & "))", "=N(IFERROR(" & CVK("Продажи в промо", ALL_SR) & ",0))", 0.5
    CheckRow ws, 19, "Карты: продажи по картам всех производителей в сумме = продажам по картам рынка", _
             "=N(SUMPRODUCT(" & ShRef(SH_LOYAL, ColL(PC_MFR + 1), 6, HLP_LAST) & "," & _
             ShRef(SH_LOYAL, ColL(PC_MFR + 5), 6, HLP_LAST) & "))", _
             "=N(IFERROR(" & CVK("Доля по картам", ALL_SR) & "*" & CVK("Продажи", ALL_SR) & ",0))", 0.5
    CheckRow ws, 20, "MAT к 2YA: сравнение = те же 12 месяцев два года назад", WinCube("Продажи, сравнение", "MAT", "2YA"), _
             "=SUM(AD30:AD41)", 0.5
    CheckRow ws, 21, "ABC и XYZ: доли продаж девяти клеток матрицы категории в сумме = 100%", _
             "=N(SUM('" & SH_ABC & "'!C29:E29,'" & SH_ABC & "'!C31:E31,'" & SH_ABC & "'!C33:E33))", "=N('" & SH_ABC & "'!F35)", 0.001
    CheckRow ws, 22, "ABC и XYZ: SKU девяти клеток в сумме = SKU с продажами за MAT", _
             "=N(SUM('" & SH_ABC & "'!C30:E30,'" & SH_ABC & "'!C32:E32,'" & SH_ABC & "'!C34:E34))", "=N('" & SH_ABC & "'!F36)", 0.5
    CheckRow ws, 23, "Кто двигает, виды упаковки: изменение продаж всех строк сводной блоков в сумме = изменению продаж " & _
             "в срезах (единица отчёта)", "=N(SUM(" & ShRef(SH_SEG, ColL(SG_DRV_PACK + 2), 7, DRV_LAST) & "))", _
             "=N(IFERROR(" & CVK("Изменение продаж (масштаб отчёта)", ALLP_SR) & ",0))", 0.001
    CheckRow ws, 24, "Кто двигает, внешние параметры: изменение продаж всех строк сводной блоков в сумме = изменению " & _
             "продаж в срезах (единица отчёта)", "=N(SUM(" & ShRef(SH_SEG, ColL(SG_DRV_PRM + 2), 7, DRV_LAST) & "))", _
             "=N(IFERROR(" & CVK("Изменение продаж (масштаб отчёта)", ALLP_SR) & ",0))", 0.001
    CheckRow ws, 25, "SKU: «SKU с продажами» за MAT (лист «" & SH_CAT & "», без срезов продукта) = SKU в ABC (лист «" & _
             SH_ABC & "»)", "=N(IFERROR(" & CVK("SKU с продажами", "srPeriod,srUnit,srNet,srFO,srRegion,srCat", DEC_WIN) & _
             ",0))", "=N(IFERROR(" & CVK(AbcKey("SKU", "", "", False), ALL_SR) & ",0))", 0.5
    ' индекс Маревен: строка Маревен в сводной листа 004 (мера с ALLSELECTED) против расчёта из продаж в руб и шт.
    ' Единица задана членом, срез единицы снят: индекс всегда за штуку. Без Маревен в срезах обе стороны 0
    sl = Replace(ALLP_SR, ",srUnit", "")
    pRow = ShRef(SH_MFR, "B", DRILL_TOP + 3, DRILL_TOP + 5002)
    pIdx = ShRef(SH_MFR, "J", DRILL_TOP + 3, DRILL_TOP + 5002)
    CheckRow ws, 26, "Индекс цены к конкурентам: Маревен в сводной листа «" & SH_MFR & "» = цена за шт Маревен / цена " & _
             "за шт остальных в срезах * 100 (из продаж в руб и шт)", _
             "=N(IFERROR(INDEX(" & pIdx & ",MATCH(""" & OWN & """," & pRow & ",0)),0))", _
             "=N(IFERROR((" & CVK("Продажи Маревен", sl, rub) & "/" & CVK("Продажи Маревен", sl, sht) & ")/((" & _
             CVK("Продажи", sl, rub) & "-" & CVK("Продажи Маревен", sl, rub) & ")/(" & CVK("Продажи", sl, sht) & "-" & _
             CVK("Продажи Маревен", sl, sht) & "))*100,0))", 0.001
    ' доли категорий в таблице листа 001: таблица считает всю ПБП без срезов категории и продукта, доли в сумме 100%.
    ' Меньше - в таблице видны не все категории или в модели есть продажи без категории
    CheckRow ws, 27, "Доли категорий в таблице листа «" & SH_CAT & "» в сумме = 100% (вся ПБП, срезы продукта на " & _
             "таблицу не действуют)", "=N(SUM(" & ShRef(SH_CAT, "E", CAT_TOP + 4, CAT_TOP + 3 + N_CAT_ROWS) & "))", "=1", 0.0005
    On Error Resume Next
    With ws.Range("E6:E" & (5 + N_CHECKS)).FormatConditions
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
    ws.Range("B" & (7 + N_CHECKS)).Formula = "=""Итого: ""&COUNTIF(E6:E" & (5 + N_CHECKS) & ",""OK"")&"" из " & N_CHECKS & _
                                             " проверок OK"""
    ws.Range("B" & (7 + N_CHECKS)).Font.Bold = True
    ' справка о данных, в счёт проверок не идёт: месяцы, где в итогах X5 нет магазинов (для них TDP не считается)
    With ws.Range("B" & (11 + N_CHECKS))
        .Value = "Данные куба: месяцы, за которые в кубе нет магазинов группы (итоговые строки X5), за 36 месяцев по последний месяц периода. TDP в них не считается."
        .Font.Color = C_INK2
    End With
    ws.Range("C" & (11 + N_CHECKS)).Formula = "=IFERROR(IF(" & CVK("_Нет магазинов в итогах X5", "srPeriod," & MKT_SR) & _
        "="""",""нет""," & CVK("_Нет магазинов в итогах X5", "srPeriod," & MKT_SR) & "),""нет данных"")"
    With ws.Range("B" & (9 + N_CHECKS))
        .Value = "Внешняя сверка: в HTML-дашборде с тем же месяцем, периодом, сравнением и рынком продажи и прирост " & _
                 "совпадают с плиткой на листе «" & SH_CAT & "»."
        .Font.Color = C_INK2
    End With
    WritePassport ws
    ws.Columns("AA:AE").Hidden = True
    On Error Resume Next
    ws.Range("A1").Select
    On Error GoTo 0
    WriteLog "Лист «" & SH_CHK & "» построен"
End Sub

' Сводка модели под проверками, в счёт проверок не идёт: те же цифры, что в блоке [monthly] build_report.txt.
' Пишут сборка и ОбновитьОтчёт; строки прошлой сводки стираются
Private Sub WritePassport(ByVal ws As Object)
    Dim i As Long
    ws.Range("B" & (13 + N_CHECKS) & ":B" & (23 + N_CHECKS)).ClearContents
    With ws.Range("B" & (13 + N_CHECKS))
        .Value = "Данные в модели" & IIf(Len(passNote) > 0, " (" & passNote & ")", "") & _
                 ": последние месяцы, PLU / с магазинами / с WD, итогов категории / с магазинами. " & _
                 "Те же цифры должны быть в блоке [monthly] build_report.txt."
        .Font.Color = C_INK2
    End With
    For i = 1 To passLines.Count
        ws.Range("B" & (13 + N_CHECKS + i)).Value = "'" & passLines(i)
    Next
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
        Array("Аналитические данные", "Территориальный обзор", "Обзор категории в разрезе сетей и регионов", 2, SH_GEO), _
        Array("Аналитические данные", "Обзор сегментов категории", "Обзор сегментов: вид упаковки, внешние параметры, вес", 3, _
              SH_SEG), _
        Array("Аналитические данные", "Конкурентный обзор", "Обзор производителей: доли, вклад в прирост, цены", 4, SH_MFR), _
        Array("Аналитические данные", "Конкурентный обзор", "Обзор брендов и продуктовых линий: доли и их изменение, цены", 5, _
              SH_BRD), _
        Array("Аналитические данные", "Промо и карты лояльности", "Промо: доля продаж в промо, промо-давление " & _
              "производителей, цены и скидки", 6, SH_PROMO), _
        Array("Аналитические данные", "Промо и карты лояльности", "Продажи по картам лояльности X5: категория, " & _
              "Маревен, производители и сети", 7, SH_LOYAL), _
        Array("Аналитические данные", "Ассортимент", "ABC и XYZ: вклад SKU в продажи и стабильность спроса", 8, SH_ABC), _
        Array("Аналитические данные", "Выводы", "Резюме: что произошло за период и что это значит для Маревен", 9, SH_SUM), _
        Array("Справочно", "", "Глоссарий: как пользоваться отчётом и что значат показатели", 0, SH_GLOS), _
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
    ws.Cells(r, 2).Formula = "=""Проверки расчётов: ""&COUNTIF('" & SH_CHK & "'!E6:E" & (5 + N_CHECKS) & ",""OK"")&"" из " & _
                             N_CHECKS & " OK"""
    ws.Cells(r, 2).Font.Bold = True
    r = r + 2
    SectionTitle ws, "B" & r, "Как пользоваться"
    how = Array("Срезы вверху листов общие для всей книги: выбор на одном листе действует на всех.", _
                "Последний месяц: без выбора отчёт строится по последнему месяцу в данных.", _
                "Период: Месяц, L3M, YTD или MAT. Сравнение: YA (те же месяцы год назад), 2YA (два года назад) или PP " & _
                "(столько же месяцев перед периодом). После сборки выбраны MAT и YA.", _
                "Если снять выбор в срезе «Период», показатели считаются за все месяцы, выбранные в срезе «Последний месяц».", _
                "Единица: руб, кг или шт. Продажи показаны в млн руб, тоннах или млн шт, цены всегда в рублях.", _
                "Маревен выделена цветом и стоит на своём месте в рейтингах.", _
                "Панель «Продукт» справа: категория, производитель, бренд, продуктовая линия, происхождение и способ " & _
                "приготовления. Выбор действует на всех " & _
                "листах; плитки и графики листов «" & SH_MFR & "» и «" & SH_BRD & "» всегда считают всю выбранную категорию, " & _
                "таблица категорий на «" & SH_CAT & "» - всю ПБП. Что выбрано, написано в шапке листа в строке «ПРОДУКТ».", _
                "Сводные на листах «" & SH_SEG & "»-«" & SH_LOYAL & "» раскрываются кнопками + и -: на «" & SH_SEG & _
                "» вид упаковки -> внешние параметры -> интервал веса -> линия -> SKU, на «" & SH_MFR & "», «" & _
                SH_PROMO & "» и «" & SH_LOYAL & "» производитель -> бренд -> линия -> SKU, на «" & SH_BRD & _
                "» бренд -> линия -> SKU.", _
                "Обновление данных: макрос ОбновитьОтчёт (модель, сводные, формулы и сводка модели, с ожиданием), " & _
                "затем лист «" & SH_CHK & "». «Данные -> Обновить всё» обновляет в фоне: цифры досчитываются после.", _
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
    seq = Array(SH_MASTER, SH_CAT, SH_GEO, SH_SEG, SH_MFR, SH_BRD, SH_PROMO, SH_LOYAL, SH_ABC, SH_SUM, SH_GLOS, SH_CHK, SH_LOG)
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

' Сетка листов: A поле, B широкий столбец (bWidth: 26; 46 на листах, где сводная раскрывается до SKU), C:O по 10,
' P зазор, Q:T панель срезов продукта. Строки 3-7 шапка, 8-17 срезы, 19-25 плитки, с 27 графики
Private Sub SetGrid(ByVal ws As Object, ByVal bWidth As Double)
    Dim r As Long
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = bWidth
    ws.Columns("C:O").ColumnWidth = 10
    ws.Columns("P").ColumnWidth = 2
    ws.Columns("Q:T").ColumnWidth = 10
    ws.Rows(1).RowHeight = 15
    ws.Rows(2).RowHeight = 24
    For r = 3 To 7
        ws.Rows(r).RowHeight = 14
    Next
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
End Sub

' Ссылка на оглавление, как в отчётах компании
Private Sub BackLink(ByVal ws As Object)
    ws.Hyperlinks.Add ws.Range("B1"), "", "'" & SH_MASTER & "'!A1", , "back to master"
    ws.Range("B1").Font.Size = 9
End Sub

' Шапка листа в формате компании: название, категория, продукт, период, рынок, единицы
Private Sub SheetHeader(ByVal ws As Object, ByVal title As String)
    BackLink ws
    With ws.Range("B2")
        .Value = title
        .Font.Size = 15
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    ws.Range("B3").Formula = "=""КАТЕГОРИЯ: ""&отч_категория"
    ws.Range("B4").Formula = "=""ПРОДУКТ: ""&IF(отч_продукт="""",""все производители, бренды и линии"",отч_продукт)"
    ws.Range("B5").Formula = "=""ПЕРИОД: ""&отч_период"
    ws.Range("B6").Formula = "=""РЫНОК: X5 Dialog, ""&отч_рынок"
    ws.Range("B7").Formula = "=""ЕДИНИЦЫ: продажи в ""&отч_ед_подп&"", цены в руб, доли в %"""
    ws.Range("B3:B7").Font.Color = C_INK2
End Sub

Private Sub SectionTitle(ByVal ws As Object, ByVal addr As String, ByVal text As String)
    With ws.Range(addr)
        If Left$(text, 1) = "=" Then .Formula = text Else .Value = text
        .Font.Bold = True
        .Font.Size = 11
        .Font.Color = C_INK
    End With
End Sub

' Плитка: подпись, значение за окно и изменение к сравнению (меры отчёта при всех срезах, включая продукт)
Private Sub Tile(ByVal ws As Object, ByVal r As Long, ByVal c1 As Long, ByVal nCols As Long, ByVal label As String, _
                 ByVal valKey As String, ByVal valFmt As String, ByVal dKey As String, ByVal dFmt As String, _
                 Optional ByVal scaled As Boolean = False)
    Dim f As String
    f = CVK(valKey, ALLP_SR)
    If scaled Then f = f & "/отч_масштаб"
    TileF ws, r, c1, nCols, label, "=IFERROR(" & f & ",""-"")", valFmt, "=IFERROR(" & CVK(dKey, ALLP_SR) & ","""")", dFmt, 18
End Sub

' Плитка из готовых формул или текста: подпись, значение (кегль valSize), строка под значением
Private Sub TileF(ByVal ws As Object, ByVal r As Long, ByVal c1 As Long, ByVal nCols As Long, ByVal label As String, _
                  ByVal fVal As String, ByVal valFmt As String, ByVal fDelta As String, ByVal dFmt As String, _
                  ByVal valSize As Long)
    Dim c2 As Long
    c2 = c1 + nCols - 1
    PutCell ws.Cells(r, c1), label
    With ws.Cells(r, c1)
        .Font.Size = 9
        .Font.Color = C_INK2
    End With
    PutCell ws.Cells(r + 1, c1), fVal
    With ws.Cells(r + 1, c1)
        .NumberFormat = valFmt
        .Font.Size = valSize
        .Font.Bold = True
        .Font.Color = C_INK
    End With
    PutCell ws.Cells(r + 2, c1), fDelta
    With ws.Cells(r + 2, c1)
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
    AddRowFieldAt pt, fld, 1
End Sub

Private Sub AddRowFieldAt(ByVal pt As Object, ByVal fld As String, ByVal pos As Long)
    Dim d As String
    On Error GoTo NoField
    With pt.CubeFields(fld)
        .Orientation = XL_ROW_FIELD
        .Position = pos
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
    ' у графика с одним рядом Excel сам включает заголовок с именем ряда; заголовки графиков стоят в ячейках листа
    Err.Clear
    ch.HasTitle = False
    Err.Clear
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
    If ch.SeriesCollection.Count >= 3 Then
        With ch.SeriesCollection(3).Format.Line
            .ForeColor.RGB = C_OTHER
            .Weight = 1.5
            .DashStyle = MSO_ROUND_DOT
        End With
    End If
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

' Факторы по месяцам: вклады столбцами с накоплением, изменение продаж линией с подписями. «Штуки» серые и без
' строки легенды: появляются, только если в итогах X5 нет магазинов, и тогда их объясняет подпись под графиком
Private Sub StyleDecomp(ByVal ch As Object)
    StyleBridge ch, Array(C_ACCENT, C_S2, C_OTHER, C_S3, C_S4), "Оформление графика факторов"
    On Error Resume Next
    ch.Legend.LegendEntries(3).Delete
    If Err.Number <> 0 Then WriteLog "Строка «Штуки» в легенде графика факторов осталась: " & Err.Description
    On Error GoTo 0
End Sub

' Столбцы с накоплением цветов colors и линия итога с подписями (ряд после столбцов)
' Подписи двух MAT на графиках по 24 MAT (факторы 001, промо 006): точки 12 и 24 линии изменения продаж
' (MAT год назад и текущий MAT). idx - номер ряда линии, nf - формат числа без знака
Private Sub MatLabels(ByVal ch As Object, ByVal idx As Long, ByVal nf As String)
    Dim ln As Object, pts As Variant, pfx As Variant, i As Long
    pts = Array(12, 24)
    pfx = Array("MAT YA к 2YA: ", "MAT к YA: ")
    On Error Resume Next
    Set ln = ch.SeriesCollection(idx)
    For i = 0 To 1
        With ln.Points(pts(i))
            .HasDataLabel = True
            .DataLabel.NumberFormat = Q & pfx(i) & Q & "+" & nf & ";" & Q & pfx(i) & Q & "-" & nf & ";" & Q & pfx(i) & Q & "0"
            .DataLabel.Position = XL_LABEL_ABOVE
            .DataLabel.Font.Bold = True
            .DataLabel.Font.Size = 9
        End With
    Next
    If Err.Number <> 0 Then WriteLog "Подписи двух MAT на графике факторов: " & Err.Description
    On Error GoTo 0
End Sub

Private Sub StyleBridge(ByVal ch As Object, ByVal colors As Variant, ByVal what As String)
    Dim i As Long, n As Long
    n = UBound(colors) + 1
    On Error Resume Next
    ch.ChartType = XL_COL_STACKED
    ch.ChartGroups(1).GapWidth = 60
    ch.ChartGroups(1).Overlap = 100
    For i = 1 To n
        ch.SeriesCollection(i).Format.Fill.ForeColor.RGB = colors(i - 1)
        ch.SeriesCollection(i).Format.Line.Visible = MSO_FALSE
    Next
    With ch.SeriesCollection(n + 1)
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
    If Err.Number <> 0 Then WriteLog what & ": " & Err.Description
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
