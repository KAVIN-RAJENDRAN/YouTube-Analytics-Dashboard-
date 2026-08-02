Option Explicit
'=============================================================================
' YOUTUBE CHANNEL ANALYTICS DASHBOARD BUILDER
Private Const SRC_SHEET As String = "YouTube Data"
Private Const PIVOT_SHEET As String = "Pivot"
Private Const DASH_SHEET As String = "Dashboard"
Private Const HELPER_SHEET As String = "Dashboard_Source"
Private Const SRC_TABLE As String = "tblYouTubeDashboardSource"

Private mBuildStep As String

Public Sub BuildYouTubeAnalyticsDashboard()
    Dim wb As Workbook
    Dim wsPivot As Worksheet
    Dim wsDash As Worksheet
    Dim wsHelper As Worksheet
    Dim lo As ListObject
    Dim pc As PivotCache
    Dim pts(1 To 6) As PivotTable
    Dim oldCalc As XlCalculation

    On Error GoTo CleanFail

    mBuildStep = "Initialize workbook"
    Set wb = ThisWorkbook
    If Not SheetExists(wb, SRC_SHEET) Then
        Err.Raise vbObjectError + 1000, , "Source sheet '" & SRC_SHEET & "' was not found."
    End If

    oldCalc = Application.Calculation
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    mBuildStep = "Delete prior dashboard sheets"
    DeleteSheetIfExists wb, DASH_SHEET
    DeleteSheetIfExists wb, PIVOT_SHEET
    DeleteSheetIfExists wb, HELPER_SHEET

    mBuildStep = "Build normalized helper source"
    Set wsHelper = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsHelper.Name = HELPER_SHEET
    Set lo = BuildHelperTable(wb, wsHelper)

    mBuildStep = "Create pivot sheet"
    Set wsPivot = wb.Worksheets.Add(After:=wsHelper)
    wsPivot.Name = PIVOT_SHEET
    wsPivot.Tab.Color = RGB(255, 0, 0)
    wsPivot.Cells.Font.Name = "Segoe UI"

    mBuildStep = "Create pivot tables"
    Set pc = wb.PivotCaches.Create(SourceType:=xlDatabase, SourceData:=lo.Range.Address(True, True, xlR1C1, True))
    BuildPivotTables wsPivot, pc, pts

    mBuildStep = "Create dashboard sheet"
    Set wsDash = wb.Worksheets.Add(After:=wsPivot)
    wsDash.Name = DASH_SHEET
    wsDash.Tab.Color = RGB(255, 0, 0)

    mBuildStep = "Build dashboard visuals"
    BuildDashboard wsDash, pts

    mBuildStep = "Build slicers"
    BuildSlicers wb, wsDash, pts

    mBuildStep = "Finalize workbook"
    wsHelper.Visible = xlSheetVeryHidden
    wsDash.Activate

    ' Apply Macro8 exactly as recorded
    ApplyMacro8Formatting
    wsDash.Shapes.Range(Array("ytLogoMark")).Select
    AdjustLogoShapes
      ActiveWindow.DisplayGridlines = False
    ActiveWindow.Zoom = 60

    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True

    SaveBuildStatus wb, "OK"
    Application.CalculateFullRebuild

    If Application.Visible Then MsgBox "YouTube Channel Analytics dashboard created successfully.", vbInformation, "Dashboard Builder"
    Exit Sub

CleanFail:
    Application.Calculation = oldCalc
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    SaveBuildStatus wb, "FAILED during: " & mBuildStep & " | " & Err.Description

    If Application.Visible Then
        MsgBox "Dashboard build failed during: " & mBuildStep & vbCrLf & Err.Description, vbCritical, "Dashboard Builder"
    End If
End Sub

Private Sub SaveBuildStatus(ByVal wb As Workbook, ByVal statusText As String)
    On Error Resume Next
    wb.Names("_YouTubeDashboardBuildStatus").Delete
    wb.Names.Add Name:="_YouTubeDashboardBuildStatus", RefersTo:="=""" & Replace(statusText, """", "'") & """"
    On Error GoTo 0
End Sub

Private Function BuildHelperTable(ByVal wb As Workbook, ByVal ws As Worksheet) As ListObject
    Dim src As Worksheet
    Dim lastRow As Long
    Dim r As Long
    Dim headers As Variant
    Dim data As Variant
    Dim outArr() As Variant
    Dim lo As ListObject

    Set src = wb.Worksheets(SRC_SHEET)
    lastRow = src.Cells(src.Rows.Count, "A").End(xlUp).Row
    If lastRow < 2 Then Err.Raise vbObjectError + 1001, , "Source sheet has no data rows."

    headers = Array("Date", "Year", "Month", "Views", "Average View duration", "Subscribers Gained", _
                    "Watch Time Hours", "Revenue $", "Age Group", "Gender", "Device", "Source", "Country")

    ws.Range("A1").Resize(1, UBound(headers) + 1).Value = headers
    data = src.Range("A2:L" & lastRow).Value

    ReDim outArr(1 To UBound(data, 1), 1 To 13)

    For r = 1 To UBound(data, 1)
        outArr(r, 1) = CoerceDateValue(data(r, 1))
        outArr(r, 2) = Year(CoerceDateValue(data(r, 1)))
        outArr(r, 3) = CStr(data(r, 2))
        outArr(r, 4) = ToNumber(data(r, 3))
        outArr(r, 5) = ToNumber(data(r, 4))
        outArr(r, 6) = ToNumber(data(r, 5))
        outArr(r, 7) = ToNumber(data(r, 6))
        outArr(r, 8) = ToNumber(data(r, 7))
        outArr(r, 9) = ToNumber(data(r, 8))
        outArr(r, 10) = CStr(data(r, 9))
        outArr(r, 11) = CStr(data(r, 10))
        outArr(r, 12) = CStr(data(r, 11))
        outArr(r, 13) = CStr(data(r, 12))
    Next r

    ws.Range("A2").Resize(UBound(outArr, 1), UBound(outArr, 2)).Value = outArr
    ws.Columns("A").NumberFormat = "yyyy-mm-dd"
    ws.Columns("H").NumberFormat = "$#,##0"

    Set lo = ws.ListObjects.Add(xlSrcRange, ws.Range("A1").CurrentRegion, , xlYes)
    lo.Name = SRC_TABLE
    lo.TableStyle = "TableStyleMedium2"
    Set BuildHelperTable = lo
End Function

Private Sub BuildPivotTables(ByVal ws As Worksheet, ByVal pc As PivotCache, ByRef pts() As PivotTable)
    Dim nextCol As Long
    nextCol = 1

    mBuildStep = "Create pivot: Monthly Views Trend"
    Set pts(1) = CreateMonthlyPivot(ws, pc, nextCol)
    nextCol = NextPivotColumn(pts(1))

    mBuildStep = "Create pivot: Traffic Source Analysis"
    Set pts(2) = CreateSingleMetricPivot(ws, pc, nextCol, "ptTrafficSourceAnalysis", "Traffic Source Analysis", "Source", "Views", "Total Views", "#,##0")
    nextCol = NextPivotColumn(pts(2))

    mBuildStep = "Create pivot: Device Type Performance"
    Set pts(3) = CreateSingleMetricPivot(ws, pc, nextCol, "ptDeviceTypePerformance", "Device Type Performance", "Device", "Views", "Total Views", "#,##0")
    nextCol = NextPivotColumn(pts(3))

    mBuildStep = "Create pivot: Subscriber Growth Analysis"
    Set pts(4) = CreateSingleMetricPivot(ws, pc, nextCol, "ptSubscriberGrowthAnalysis", "Subscriber Growth Analysis", "Month", "Subscribers Gained", "Total Subscribers Gained", "#,##0")
    SortMonthItems pts(4), "Month"
    nextCol = NextPivotColumn(pts(4))

    mBuildStep = "Create pivot: Revenue by Country"
    Set pts(5) = CreateSingleMetricPivot(ws, pc, nextCol, "ptRevenueByCountry", "Revenue by Country", "Country", "Revenue $", "Total Revenue", """$""#,##0")
    pts(5).PivotFields("Country").AutoSort xlDescending, "Total Revenue"

    On Error Resume Next
    pts(5).PivotFields("Country").AutoShow xlAutomatic, xlTop, 10, "Total Revenue"
    On Error GoTo 0
    nextCol = NextPivotColumn(pts(5))

    mBuildStep = "Create pivot: Monthly Views Trend (by Year)"
    Set pts(6) = CreateMonthlyViewsByYearPivot(ws, pc, nextCol)

    ws.Columns.AutoFit
    ws.Rows(1).RowHeight = 28
    ws.Activate
    ActiveWindow.DisplayGridlines = False
End Sub

Private Function CreateMonthlyPivot(ByVal ws As Worksheet, ByVal pc As PivotCache, ByVal startCol As Long) As PivotTable
    Dim pt As PivotTable
    Dim dfViews As PivotField
    Dim dfSubs As PivotField
    Dim dfWatch As PivotField
    Dim dfRevenue As PivotField
    Dim dfAvg As PivotField

    mBuildStep = "Monthly pivot: create table"
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Cells(2, startCol), tableName:="ptMonthlyViewsTrend")

    With pt
        .ManualUpdate = True
        mBuildStep = "Monthly pivot: add Month row field"
        .PivotFields("Month").Orientation = xlRowField

        mBuildStep = "Monthly pivot: add Total Views"
        Set dfViews = .AddDataField(.PivotFields("Views"), "Total Views", xlSum)

        mBuildStep = "Monthly pivot: add Total Subscribers"
        Set dfSubs = .AddDataField(.PivotFields("Subscribers Gained"), "Total Subscribers", xlSum)

        mBuildStep = "Monthly pivot: add Watch Time Hours"
        Set dfWatch = .AddDataField(.PivotFields("Watch Time Hours"), "Total Watch Time Hours", xlSum)

        mBuildStep = "Monthly pivot: add Estimated Revenue"
        Set dfRevenue = .AddDataField(.PivotFields("Revenue $"), "Estimated Revenue", xlSum)

        mBuildStep = "Monthly pivot: add Average View Duration"
        Set dfAvg = .AddDataField(.PivotFields("Average View duration"), "Avg View Duration", xlAverage)

        mBuildStep = "Monthly pivot: format data fields"
        dfViews.NumberFormat = "#,##0"
        dfSubs.NumberFormat = "#,##0"
        dfWatch.NumberFormat = "#,##0"
        dfRevenue.NumberFormat = """$""#,##0"
        dfAvg.NumberFormat = "0.0"

        .RowAxisLayout xlTabularRow
        .TableStyle2 = "PivotStyleMedium9"
        .ManualUpdate = False

        mBuildStep = "Monthly pivot: refresh"
        .RefreshTable
    End With

    mBuildStep = "Monthly pivot: sort months"
    SortMonthItems pt, "Month"

    mBuildStep = "Monthly pivot: format header"
    FormatPivotHeader ws, pt, "Monthly Views Trend"

    Set CreateMonthlyPivot = pt
End Function

Private Function CreateMonthlyViewsByYearPivot(ByVal ws As Worksheet, ByVal pc As PivotCache, ByVal startCol As Long) As PivotTable
    Dim pt As PivotTable
    Dim df As PivotField

    mBuildStep = "Monthly Views Trend (by Year) pivot: create table"
    Set pt = pc.CreatePivotTable(TableDestination:=ws.Cells(2, startCol), tableName:="Monthly Views Trend")

    With pt
        .ManualUpdate = True
        mBuildStep = "Monthly Views Trend (by Year) pivot: add Month row field"
        .PivotFields("Month").Orientation = xlRowField

        mBuildStep = "Monthly Views Trend (by Year) pivot: add Year column field"
        .PivotFields("Year").Orientation = xlColumnField

        mBuildStep = "Monthly Views Trend (by Year) pivot: add Total Views"
        Set df = .AddDataField(.PivotFields("Views"), "Total Views", xlSum)
        df.NumberFormat = "#,##0"
        .ColumnGrand = False
        .RowGrand = False

        .RowAxisLayout xlTabularRow
        .TableStyle2 = "PivotStyleMedium9"
        .ManualUpdate = False

        mBuildStep = "Monthly Views Trend (by Year) pivot: refresh"
        .RefreshTable
    End With

    mBuildStep = "Monthly Views Trend (by Year) pivot: sort months"
    SortMonthItems pt, "Month"

    mBuildStep = "Monthly Views Trend (by Year) pivot: format header"
    FormatPivotHeader ws, pt, "Monthly Views Trend"

    Set CreateMonthlyViewsByYearPivot = pt
End Function

Private Function CreateSingleMetricPivot(ByVal ws As Worksheet, ByVal pc As PivotCache, ByVal startCol As Long, _
                                       ByVal ptName As String, ByVal title As String, ByVal rowField As String, _
                                       ByVal valueField As String, ByVal valueCaption As String, _
                                       ByVal numFmt As String) As PivotTable
    Dim pt As PivotTable
    Dim df As PivotField

    Set pt = pc.CreatePivotTable(TableDestination:=ws.Cells(2, startCol), tableName:=ptName)

    With pt
        .ManualUpdate = True
        .PivotFields(rowField).Orientation = xlRowField
        Set df = .AddDataField(.PivotFields(valueField), valueCaption, xlSum)
        df.NumberFormat = numFmt
        .RowAxisLayout xlTabularRow
        .TableStyle2 = "PivotStyleMedium9"
        .ManualUpdate = False
        .RefreshTable
    End With

    FormatPivotHeader ws, pt, title
    Set CreateSingleMetricPivot = pt
End Function

Private Sub FormatPivotHeader(ByVal ws As Worksheet, ByVal pt As PivotTable, ByVal title As String)
    Dim firstCol As Long
    Dim lastCol As Long
    Dim headerRange As Range

    firstCol = pt.TableRange2.Column
    lastCol = firstCol + pt.TableRange2.Columns.Count - 1
    Set headerRange = ws.Range(ws.Cells(1, firstCol), ws.Cells(1, lastCol))

    headerRange.Merge
    With headerRange
        .Value = title
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 10
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(190, 0, 0)
    End With
End Sub

Private Sub BuildDashboard(ByVal ws As Worksheet, ByRef pts() As PivotTable)
    SetupDashboardGrid ws
    AddDashboardHeader ws
    AddKpiFormulas ws
    AddKpiCards ws
    AddDashboardCharts ws, pts
End Sub

Private Sub SetupDashboardGrid(ByVal ws As Worksheet)
    Dim i As Long
    ws.Cells.Clear
    ws.Cells.Font.Name = "Segoe UI"
    ws.Cells.Font.Color = RGB(255, 255, 255)
    ws.Cells.Interior.Color = RGB(18, 18, 22)
    ws.Rows.RowHeight = 21

    For i = 1 To 24
        ws.Columns(i).ColumnWidth = 10
    Next i

    ws.Columns("A:C").ColumnWidth = 12
    ws.Columns("D:W").ColumnWidth = 10.5

    ws.Rows("1:2").RowHeight = 30
    ws.Rows("3:3").RowHeight = 9.6
    ws.Rows("4:9").RowHeight = 24
    ws.Rows("10:31").RowHeight = 22
    ws.Range("AA:AE").EntireColumn.Hidden = True
    ws.Columns("X").ColumnWidth = 0.75
    ws.Range("Y1:AO31").Interior.Color = RGB(18, 18, 22)

    ws.Activate
    ActiveWindow.DisplayGridlines = False
End Sub

Private Sub AddDashboardHeader(ByVal ws As Worksheet)
    Dim logo As Shape
    Dim play As Shape
    Dim leftPos As Double
    Dim topPos As Double
    Dim logoW As Double
    Dim logoH As Double
    Dim playW As Double
    Dim playH As Double
    leftPos = ws.Range("A1").Left + 42
    topPos = ws.Range("A1").Top + 31
    logoW = 74 * 1.2567567568 * 1.1075268817
    logoH = 54 * 1.1948529412 * 1.0769230769

    Set logo = ws.Shapes.AddShape(msoShapeRoundedRectangle, leftPos - 29 - 5, topPos + 1, logoW, logoH)
    With logo
        .Name = "ytLogoMark"
        .Fill.ForeColor.RGB = RGB(255, 0, 0)
        .Line.Visible = msoFalse
        .Adjustments.Item(1) = 0.22
    End With
    playW = 22.97 * 1.3472451053
    playH = 27 * 1.4424059493

    Set play = ws.Shapes.AddShape(msoShapeIsoscelesTriangle, _
                                  leftPos + 29.07 - 21 - 3, _
                                  topPos + 14.5 + 7.0000787402 - (playH - 27) - 3 + 9, _
                                  playW, playH)
    With play
        .Name = "ytLogoPlay"
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoFalse
        .Rotation = 90
    End With

    With ws.Range("B1:W3")
        .Merge
        .Value = "YOUTUBE CHANNEL ANALYTICS | OVERVIEW DASHBOARD"
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Font.Name = "Segoe UI Semibold"
        .Font.Size = 36
        .Font.Color = RGB(255, 255, 255)
    End With
End Sub

Private Sub AddKpiFormulas(ByVal ws As Worksheet)
    With ws
        .Range("AA1").Value = "KPI Store"
        .Range("AA2").Formula = "=GETPIVOTDATA(""Total Subscribers"",Pivot!$A$2)"
        .Range("AA3").Formula = "=GETPIVOTDATA(""Total Views"",Pivot!$A$2)"
        .Range("AA4").Formula = "=GETPIVOTDATA(""Total Watch Time Hours"",Pivot!$A$2)"
        .Range("AA5").Formula = "=GETPIVOTDATA(""Estimated Revenue"",Pivot!$A$2)"
        .Range("AA6").Formula = "=GETPIVOTDATA(""Avg View Duration"",Pivot!$A$2)"

        .Range("AA2:AA4").NumberFormat = "#,##0"
        .Range("AA5").NumberFormat = """$""#,##0"
        .Range("AA6").NumberFormat = "0.0"

        .Range("AB2").Formula = "=TEXT(AA2,""#,##0"")"
        .Range("AB3").Formula = "=TEXT(AA3,""#,##0"")"
        .Range("AB4").Formula = "=TEXT(AA4,""#,##0"")"
        .Range("AB5").Formula = "=TEXT(AA5,""$#,##0"")"
        .Range("AB6").Formula = "=TEXT(AA6,""0.0"")"
    End With
End Sub

Private Sub AddKpiCards(ByVal ws As Worksheet)
    AddKpiCard ws, ws.Range("D4:G8"), "Total Subscribers", "AB2", RGB(229, 9, 20), RGB(105, 0, 8), "SUB", _
               widthScale:=1.0768643622, growLeftward:=True
    AddKpiCard ws, ws.Range("H4:K8"), "Total Video Views", "AB3", RGB(255, 45, 45), RGB(126, 0, 0), "VIEW"
    AddKpiCard ws, ws.Range("L4:O8"), "Watch Time Hours", "AB4", RGB(202, 24, 24), RGB(72, 25, 34), "TIME"
    AddKpiCard ws, ws.Range("P4:S8"), "Estimated Revenue", "AB5", RGB(255, 75, 43), RGB(133, 22, 7), "$"
    AddKpiCard ws, ws.Range("T4:W8"), "Average View Duration", "AB6", RGB(236, 0, 0), RGB(82, 0, 24), "AVG", _
               widthScale:=1.0663846051
End Sub

Private Sub AddKpiCard(ByVal ws As Worksheet, ByVal cardRange As Range, ByVal title As String, _
                       ByVal formulaCell As String, ByVal color1 As Long, ByVal color2 As Long, _
                       ByVal iconText As String, _
                       Optional ByVal heightScale As Double = 0.8992628993, _
                       Optional ByVal widthScale As Double = 1, _
                       Optional ByVal growLeftward As Boolean = False)
    Dim bg As Shape
    Dim icon As Shape
    Dim titleShape As Shape
    Dim valueShape As Shape
    Dim marginX As Double
    Dim marginY As Double
    Dim baseW As Double
    Dim baseH As Double
    Dim cardW As Double
    Dim cardH As Double
    Dim bgLeft As Double
    Dim bgTop As Double

    marginX = cardRange.width * 0.07
    marginY = cardRange.height * 0.093
    baseW = cardRange.width - (2 * marginX)
    baseH = cardRange.height - (2 * marginY)

    cardW = baseW * widthScale
    cardH = baseH * heightScale

    ' heightScale anchors from the top (top edge fixed, card gets shorter upward from the bottom)
    bgTop = cardRange.Top + marginY

    If growLeftward Then
        ' anchored from the bottom-right: right edge stays fixed, extra width extends left
        bgLeft = cardRange.Left + marginX + baseW - cardW
    Else
        ' anchored from the top-left: left edge stays fixed, extra width extends right
        bgLeft = cardRange.Left + marginX
    End If

    Set bg = ws.Shapes.AddShape(msoShapeRoundedRectangle, bgLeft, bgTop, cardW, cardH)
    With bg
        .Name = "card_" & Replace(title, " ", "_")
        .Fill.TwoColorGradient msoGradientHorizontal, 1
        .Fill.ForeColor.RGB = color1
        .Fill.BackColor.RGB = color2
        .Fill.Transparency = 0.08
        .Line.ForeColor.RGB = RGB(255, 95, 95)
        .Line.Transparency = 0.45
        .Adjustments.Item(1) = 0.12
    End With

    Set icon = ws.Shapes.AddShape(msoShapeOval, bg.Left + 12, bg.Top + 14, 34, 34)
    With icon
        .Name = "icon_" & Replace(title, " ", "_")
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Fill.Transparency = 0.88
        .Line.Visible = msoFalse
        .TextFrame2.TextRange.Text = iconText
        .TextFrame2.TextRange.Font.Size = 8
        .TextFrame2.TextRange.Font.Bold = msoTrue
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
    Const TITLE_LEFT_INSET As Double = 54 - 5 - 7
    Const TITLE_TOP_INSET As Double = 10 - 2
    Const TITLE_WIDTH_SCALE As Double = 1.1059322742 * 1.0788093809
    Const TITLE_HEIGHT_SCALE As Double = 1.228

    Set titleShape = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, bg.Left + TITLE_LEFT_INSET, bg.Top + TITLE_TOP_INSET, _
                                          (bg.width - 64) * TITLE_WIDTH_SCALE, 30 * TITLE_HEIGHT_SCALE)
    With titleShape
        .Name = "title_" & Replace(title, " ", "_")
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .TextFrame2.WordWrap = msoTrue
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.Text = title
        .TextFrame2.TextRange.Font.Name = "Segoe UI Semibold"
        .TextFrame2.TextRange.Font.Size = 16
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 225, 225)
    End With

    Set valueShape = ws.Shapes.AddTextbox(msoTextOrientationHorizontal, bg.Left + 12, bg.Top + 40, bg.width - 24, bg.height - 50)
    With valueShape
        .Name = "value_" & Replace(title, " ", "_")
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        .DrawingObject.Formula = "='" & DASH_SHEET & "'!" & ws.Range(formulaCell).Address
        .TextFrame2.TextRange.Font.Name = "Segoe UI Semibold"
        .TextFrame2.TextRange.Font.Size = 20
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextFrame2.VerticalAnchor = msoAnchorMiddle
        .TextFrame2.TextRange.ParagraphFormat.Alignment = msoAlignCenter
    End With
End Sub

Private Sub AddDashboardCharts(ByVal ws As Worksheet, ByRef pts() As PivotTable)
    Dim wb As Workbook
    Dim bg2 As Long
    Dim accent6 As Long

    Set wb = ws.Parent
    bg2 = ThemeColorRGB(wb, msoThemeLight2)
    accent6 = ThemeColorRGB(wb, msoThemeAccent6)
    AddChartPanel ws, pts(6), ws.Range("D10:K20"), "Monthly Views Trend", xlLineMarkers, 0, 39
    AddChartPanel ws, pts(2), ws.Range("L10:R20"), "Traffic Source Analysis", xlDoughnut, 0, 39, _
                  dataLabelStyle:="PercentageWhite", _
                  pointColors:=Array(RGB(192, 0, 0), RGB(79, 129, 189), RGB(155, 187, 89), _
                                      BrightenColor(bg2, -0.25), RGB(255, 192, 0), BrightenColor(accent6, 0.4)), _
                  hideSeriesLine:=True, legendHeightPt:=149.513
    AddChartPanel ws, pts(3), ws.Range("D22:K32"), "Device Type Performance", xlColumnClustered, 0, 53, _
                  dataLabelStyle:="OutsideEndWhite", _
                  pointColors:=Array(RGB(146, 208, 80), -1, RGB(79, 129, 189), BrightenColor(bg2, -0.25)), _
                  hideSeriesLine:=True
    AddChartPanel ws, pts(4), ws.Range("L22:R32"), "Subscriber Growth Analysis", xlColumnClustered, 0, 53, _
                  forceNoLegend:=True, _
                  seriesSolidColor:=RGB(242, 220, 219), _
                  hideSeriesLine:=True, _
                  dataLabelStyle:="White"
    AddChartPanel ws, pts(5), ws.Range("S10:W32"), "Revenue by Country", xlBarClustered, 0, _
                  34, 0, 1, 0.9599196882, 14, 0.936440678, 0.964919527, _
                  dataLabelStyle:="OutsideEndWhite", reverseCategoryAxis:=True
End Sub

Private Sub AddChartPanel(ByVal ws As Worksheet, ByVal pt As PivotTable, ByVal panelRange As Range, _
                          ByVal title As String, ByVal chartType As XlChartType, ByVal keepSeries As Long, _
                          Optional ByVal pTopOff As Double = 0, Optional ByVal cTopTight As Double = 0, _
                          Optional ByVal pLeftOff As Double = 0, Optional ByVal pHeightScale As Double = 1, _
                          Optional ByVal cLeftPad As Double = 8, Optional ByVal cWidthScale As Double = 1, _
                          Optional ByVal cHeightScale As Double = 1, _
                          Optional ByVal dataLabelStyle As String = "", _
                          Optional ByVal forceNoLegend As Boolean = False, _
                          Optional ByVal pointColors As Variant, _
                          Optional ByVal hideSeriesLine As Boolean = False, _
                          Optional ByVal legendHeightPt As Double = 0, _
                          Optional ByVal seriesGradientColors As Variant, _
                          Optional ByVal seriesSolidColor As Variant, _
                          Optional ByVal reverseCategoryAxis As Boolean = False)
    Dim panel As Shape
    Dim co As ChartObject
    Dim chartRange As Range
    Dim i As Long
    Dim baseChartHeight As Double

    Set panel = ws.Shapes.AddShape(msoShapeRoundedRectangle, _
                                   panelRange.Left + 3 - pLeftOff, _
                                   panelRange.Top + 3 - pTopOff, _
                                   panelRange.width - 6, _
                                   (panelRange.height - 6) * pHeightScale)
    With panel
        .Fill.ForeColor.RGB = RGB(31, 31, 38)
        .Fill.Transparency = 0.04
        .Line.ForeColor.RGB = RGB(255, 70, 70)
        .Line.Transparency = 0.6
        .Adjustments.Item(1) = 0.08
        .ZOrder msoSendToBack
    End With

    Set chartRange = pt.TableRange1
    baseChartHeight = (panelRange.height - 6) - 14

    Set co = ws.ChartObjects.Add(panel.Left + cLeftPad, _
                                 panel.Top + 6 - cTopTight, _
                                 (panel.width - 16) * cWidthScale, _
                                 baseChartHeight * cHeightScale)
    With co.Chart
        .SetSourceData Source:=chartRange
        .chartType = chartType
        .HasTitle = True
        .ChartTitle.Text = title
        .ChartTitle.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .ChartTitle.Format.TextFrame2.TextRange.Font.Size = 16
        .ChartArea.Format.Fill.ForeColor.RGB = RGB(31, 31, 38)
        .PlotArea.Format.Fill.ForeColor.RGB = RGB(31, 31, 38)
        .ChartArea.Format.Line.Visible = msoFalse
        .HasLegend = (chartType = xlDoughnut Or chartType = xlAreaStacked Or chartType = xlLine Or chartType = xlLineMarkers)

        If .HasLegend Then
            .Legend.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(235, 235, 235)
            ' Macro5: legend height pinned so it stops auto-resizing.
            If legendHeightPt > 0 Then .Legend.height = legendHeightPt
            ' Requested: Monthly Views Trend's legend positioned at the top.
            If title = "Monthly Views Trend" Then .Legend.Position = xlLegendPositionTop
        End If

        On Error Resume Next
        .Axes(xlCategory).TickLabels.Font.Color = RGB(230, 230, 230)
        .Axes(xlValue).TickLabels.Font.Color = RGB(230, 230, 230)
        .Axes(xlCategory).Format.Line.ForeColor.RGB = RGB(95, 95, 105)
        .Axes(xlValue).Format.Line.ForeColor.RGB = RGB(95, 95, 105)
        .Axes(xlValue).MajorGridlines.Format.Line.ForeColor.RGB = RGB(65, 65, 72)
        On Error GoTo 0

        ' Macro1: Revenue by Country's category axis had ReversePlotOrder set.
        If reverseCategoryAxis Then
            On Error Resume Next
            .Axes(xlCategory).ReversePlotOrder = True
            On Error GoTo 0
        End If

        If keepSeries > 0 Then
            On Error Resume Next
            For i = .SeriesCollection.Count To keepSeries + 1 Step -1
                .SeriesCollection(i).Delete
            Next i
            On Error GoTo 0
        End If

        ApplyChartColors co.Chart
        If Not IsMissing(pointColors) Then
            Dim p As Long
            For p = LBound(pointColors) To UBound(pointColors)
                If CLng(pointColors(p)) >= 0 Then
                    On Error Resume Next
                    With .FullSeriesCollection(1).Points(p - LBound(pointColors) + 1).Format.Fill
                        .Visible = msoTrue
                        .ForeColor.RGB = pointColors(p)
                        .Transparency = 0
                        .Solid
                    End With
                    On Error GoTo 0
                End If
            Next p
        End If

        ' Macro5: two-color diagonal gradient fill on the Subscriber Growth area series.
        If Not IsMissing(seriesGradientColors) Then
            With .FullSeriesCollection(1).Format.Fill
                .Visible = msoTrue
                .ForeColor.RGB = seriesGradientColors(0)
                .BackColor.RGB = seriesGradientColors(1)
                .TwoColorGradient msoGradientDiagonalUp, 1
            End With
        End If

        ' Exact solid bar color requested for Subscriber Growth Analysis (#F2DCDB).
        If Not IsMissing(seriesSolidColor) Then
            With .FullSeriesCollection(1).Format.Fill
                .Visible = msoTrue
                .ForeColor.RGB = seriesSolidColor
                .Transparency = 0
                .Solid
            End With
        End If
        If hideSeriesLine Then .FullSeriesCollection(1).Format.Line.Visible = msoFalse

        If forceNoLegend Then .HasLegend = False
        ' Requested chart font sizes
        Select Case title
            Case "Monthly Views Trend"
                On Error Resume Next
                .Axes(xlCategory).TickLabels.Font.Size = 14
                .Axes(xlValue).TickLabels.Font.Size = 14
                On Error GoTo 0
                Dim mvtSeries As Series
                For Each mvtSeries In .FullSeriesCollection
                    Select Case mvtSeries.Name
                        Case "2025"
                            mvtSeries.Format.Line.ForeColor.RGB = RGB(0, 176, 80)
                        Case "2026"
                            mvtSeries.Format.Line.ForeColor.RGB = RGB(255, 0, 0)
                    End Select
                Next mvtSeries
            Case "Traffic Source Analysis"
                On Error Resume Next
                If .HasLegend Then .Legend.Font.Size = 14
                .FullSeriesCollection(1).DataLabels.Font.Size = 14
                On Error GoTo 0
            Case "Revenue by Country"
                On Error Resume Next
                .Axes(xlCategory).TickLabels.Font.Size = 14
                .Axes(xlValue).TickLabels.Font.Size = 14
                .FullSeriesCollection(1).DataLabels.Font.Size = 12
                On Error GoTo 0
            Case "Subscriber Growth Analysis"
                On Error Resume Next
                .FullSeriesCollection(1).ApplyDataLabels
                .FullSeriesCollection(1).DataLabels.Font.Size = 12
                On Error GoTo 0
            Case "Device Type Performance"
                On Error Resume Next
                .Axes(xlCategory).TickLabels.Font.Size = 14
                .Axes(xlValue).TickLabels.Font.Size = 14
                .FullSeriesCollection(1).DataLabels.Font.Size = 14
                On Error GoTo 0
        End Select

        Select Case dataLabelStyle
            Case "PercentageWhite"
                .FullSeriesCollection(1).ApplyDataLabels
                With .FullSeriesCollection(1).DataLabels
                    .ShowPercentage = True
                    .ShowValue = False
                    .Font.Color = RGB(255, 255, 255)
                End With
            Case "OutsideEndWhite"
                .FullSeriesCollection(1).ApplyDataLabels
                With .FullSeriesCollection(1).DataLabels
                    On Error Resume Next
                    .Position = xlLabelPositionOutsideEnd
                    On Error GoTo 0
                    .Font.Color = RGB(255, 255, 255)
                End With
            Case "White"
                .FullSeriesCollection(1).ApplyDataLabels
                .FullSeriesCollection(1).DataLabels.Font.Color = RGB(255, 255, 255)
        End Select
    End With

    On Error Resume Next
    co.Chart.ShowAllFieldButtons = False
    co.Chart.ShowValueFieldButtons = False
    On Error GoTo 0
End Sub

Private Sub BuildSlicers(ByVal wb As Workbook, ByVal wsDash As Worksheet, ByRef pts() As PivotTable)
    Dim leftPos As Double
    Dim topPos As Double
    Dim gap As Double
    Dim yHeight As Double
    Dim mHeight As Double
    Const SLICER_ROW_HEIGHT_PT As Double = 28.3464566929134   ' Macro3 final value = exactly 1 cm
    Const YEAR_SLICER_LEFT_OFFSET As Double = -174 + -303
    Const YEAR_SLICER_TOP_OFFSET As Double = 126 + 127
    Const YEAR_SLICER_HEIGHT_SCALE As Double = 1.131840796
    Const MONTH_SLICER_LEFT_OFFSET As Double = -264 + -492
    Const MONTH_SLICER_TOP_OFFSET As Double = 225 + 234
    Const MONTH_SLICER_HEIGHT_SCALE As Double = 1.3838664812

    leftPos = wsDash.Range("A10").Left + 5
    topPos = wsDash.Range("A10").Top
    gap = 10

    yHeight = 80
    mHeight = 286
    AddConnectedSlicer wb, wsDash, pts, "Year", "sliYear", "Year", _
                        leftPos + YEAR_SLICER_LEFT_OFFSET, topPos + YEAR_SLICER_TOP_OFFSET, _
                        150, yHeight * YEAR_SLICER_HEIGHT_SCALE, SLICER_ROW_HEIGHT_PT
    topPos = topPos + yHeight + gap

    AddConnectedSlicer wb, wsDash, pts, "Month", "sliMonth", "Month", _
                        leftPos + MONTH_SLICER_LEFT_OFFSET, topPos + MONTH_SLICER_TOP_OFFSET, _
                        150, mHeight * MONTH_SLICER_HEIGHT_SCALE, SLICER_ROW_HEIGHT_PT
    wsDash.Shapes.Range(Array("sliYear_Obj")).Select
    wsDash.Shapes("sliYear_Obj").IncrementLeft -442
    wsDash.Shapes("sliYear_Obj").IncrementTop 124
    wsDash.Shapes.Range(Array("sliMonth_Obj")).Select
    wsDash.Shapes("sliMonth_Obj").IncrementLeft -740
    wsDash.Shapes("sliMonth_Obj").IncrementTop 238
End Sub

Private Sub AddConnectedSlicer(ByVal wb As Workbook, ByVal ws As Worksheet, ByRef pts() As PivotTable, _
                               ByVal fieldName As String, ByVal slicerName As String, ByVal caption As String, _
                               ByVal leftPos As Double, ByVal topPos As Double, _
                               ByVal widthPx As Double, ByVal heightPx As Double, _
                               Optional ByVal rowHeightPt As Double = 0)
    Dim sc As SlicerCache
    Dim sl As Slicer
    Dim i As Long

    On Error Resume Next
    wb.SlicerCaches(slicerName).Delete
    On Error GoTo 0

    Set sc = wb.SlicerCaches.Add(pts(1), fieldName, slicerName)
    sc.Name = slicerName
    sc.CrossFilterType = xlSlicerCrossFilterShowItemsWithDataAtTop
    For i = 2 To 6
        sc.PivotTables.AddPivotTable pts(i)
    Next i

    Set sl = sc.Slicers.Add(ws, , slicerName & "_Obj", caption, leftPos, topPos, widthPx, heightPx)
    With sl
        .Style = "SlicerStyleDark2"
        .NumberOfColumns = 1
        If rowHeightPt > 0 Then .RowHeight = rowHeightPt
    End With
End Sub

Private Sub ApplyChartColors(ByVal ch As Chart)
    Dim colors As Variant
    Dim s As Series
    Dim i As Long

    colors = Array(RGB(255, 0, 0), RGB(255, 95, 95), RGB(255, 160, 80), RGB(255, 255, 255), RGB(160, 160, 170))

    On Error Resume Next
    For i = 1 To ch.SeriesCollection.Count
        Set s = ch.SeriesCollection(i)
        s.Format.Fill.ForeColor.RGB = colors((i - 1) Mod (UBound(colors) + 1))
        s.Format.Line.ForeColor.RGB = colors((i - 1) Mod (UBound(colors) + 1))
        s.Format.Line.Weight = 2
    Next i
    On Error GoTo 0
End Sub

Private Function ThemeColorRGB(ByVal wb As Workbook, ByVal schemeIndex As MsoThemeColorSchemeIndex) As Long
    ThemeColorRGB = wb.Theme.ThemeColorScheme.colors(schemeIndex)
End Function

Private Function BrightenColor(ByVal baseRGB As Long, ByVal brightness As Double) As Long
    Dim r As Double, g As Double, b As Double
    r = baseRGB Mod 256
    g = (baseRGB \ 256) Mod 256
    b = (baseRGB \ 65536) Mod 256

    If brightness >= 0 Then
        r = r + (255 - r) * brightness
        g = g + (255 - g) * brightness
        b = b + (255 - b) * brightness
    Else
        r = r * (1 + brightness)
        g = g * (1 + brightness)
        b = b * (1 + brightness)
    End If

    BrightenColor = RGB(CLng(r), CLng(g), CLng(b))
End Function

Private Sub SortMonthItems(ByVal pt As PivotTable, ByVal fieldName As String)
    Dim months As Variant
    Dim i As Long

    months = Array("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")

    On Error Resume Next
    For i = LBound(months) To UBound(months)
        pt.PivotFields(fieldName).PivotItems(CStr(months(i))).Position = i + 1
    Next i
    On Error GoTo 0
End Sub

Private Function NextPivotColumn(ByVal pt As PivotTable) As Long
    NextPivotColumn = pt.TableRange2.Column + pt.TableRange2.Columns.Count + 1
End Function

Private Function CoerceDateValue(ByVal Value As Variant) As Date
    If IsDate(Value) Then
        CoerceDateValue = CDate(Value)
    ElseIf IsNumeric(Value) Then
        CoerceDateValue = DateSerial(1899, 12, 30) + CDbl(Value)
    Else
        Err.Raise vbObjectError + 1002, , "Invalid date value in source data."
    End If
End Function

Private Function ToNumber(ByVal Value As Variant) As Double
    Dim txt As String
    If IsError(Value) Or IsEmpty(Value) Then
        ToNumber = 0
    ElseIf IsNumeric(Value) Then
        ToNumber = CDbl(Value)
    Else
        txt = CStr(Value)
        txt = Replace(txt, "$", vbNullString)
        txt = Replace(txt, ",", vbNullString)
        txt = Replace(txt, " ", vbNullString)
        If Len(txt) = 0 Or Not IsNumeric(txt) Then
            ToNumber = 0
        Else
            ToNumber = CDbl(txt)
        End If
    End If
End Function

Private Function SheetExists(ByVal wb As Workbook, ByVal sheetName As String) As Boolean
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = wb.Worksheets(sheetName)
    On Error GoTo 0
    SheetExists = Not ws Is Nothing
End Function

Private Sub DeleteSheetIfExists(ByVal wb As Workbook, ByVal sheetName As String)
    If SheetExists(wb, sheetName) Then
        wb.Worksheets(sheetName).Visible = xlSheetVisible
        wb.Worksheets(sheetName).Delete
    End If
End Sub

Private Sub ApplyMacro8Formatting()
'
' Macro8 Macro
'

'
    Range("Y1:AM30").Select
    ActiveWindow.ScrollColumn = 2
    ActiveWindow.ScrollColumn = 1
    With Selection.Interior
        .Pattern = xlSolid
        .PatternColorIndex = xlAutomatic
        .ThemeColor = xlThemeColorDark1
        .TintAndShade = 0
        .PatternTintAndShade = 0
    End With
    Range("AG7").Select
    ActiveSheet.Shapes.Range(Array("title_Total_Subscribers")).Select
    ActiveSheet.Shapes.Range(Array("title_Total_Subscribers", _
        "title_Total_Video_Views")).Select
    ActiveSheet.Shapes.Range(Array("title_Total_Subscribers", _
        "title_Total_Video_Views", "title_Watch_Time_Hours")).Select
    ActiveSheet.Shapes.Range(Array("title_Total_Subscribers", _
        "title_Total_Video_Views", "title_Watch_Time_Hours", "title_Estimated_Revenue" _
        )).Select
    ActiveSheet.Shapes.Range(Array("title_Total_Subscribers", _
        "title_Total_Video_Views", "title_Watch_Time_Hours", "title_Estimated_Revenue" _
        , "title_Average_View_Duration")).Select
    ActiveSheet.Shapes.Range(Array("value_Total_Subscribers")).Select
    ActiveSheet.Shapes.Range(Array("value_Total_Subscribers", _
        "value_Total_Video_Views")).Select
    ActiveSheet.Shapes.Range(Array("value_Total_Subscribers", _
        "value_Total_Video_Views", "value_Watch_Time_Hours")).Select
    ActiveSheet.Shapes.Range(Array("value_Total_Subscribers", _
        "value_Total_Video_Views", "value_Watch_Time_Hours", "value_Estimated_Revenue" _
        )).Select
    ActiveSheet.Shapes.Range(Array("value_Total_Subscribers", _
        "value_Total_Video_Views", "value_Watch_Time_Hours", "value_Estimated_Revenue" _
        , "value_Average_View_Duration")).Select
    Selection.ShapeRange.TextFrame2.TextRange.Font.Bold = msoTrue
    Selection.ShapeRange.TextFrame2.TextRange.Font.Bold = msoFalse
    Selection.ShapeRange.TextFrame2.TextRange.Font.Bold = msoTrue
    Selection.ShapeRange.TextFrame2.TextRange.Font.Bold = msoFalse
    ActiveSheet.ChartObjects("Chart 26").Activate
    ActiveChart.Legend.Select
    Selection.Left = 282.401
    Selection.Top = 43.015
    Selection.Left = 245.401
    Selection.width = 126.816
    Selection.width = 141.816
    ActiveSheet.ChartObjects("Chart 32").Activate
    ActiveChart.ChartTitle.Select
    ActiveSheet.ChartObjects("Chart 26").Activate
    ActiveChart.ChartTitle.Select
    ActiveSheet.ChartObjects("Chart 24").Activate
    ActiveChart.ChartTitle.Select
    ActiveSheet.ChartObjects("Chart 28").Activate
    ActiveChart.ChartTitle.Select
    ActiveSheet.ChartObjects("Chart 30").Activate
    ActiveChart.ChartTitle.Select
    ActiveSheet.ChartObjects("Chart 28").Activate
    ActiveChart.FullSeriesCollection(1).DataLabels.Select
    ActiveChart.Axes(xlCategory).Select
    ActiveChart.Axes(xlValue).Select
    ActiveSheet.ChartObjects("Chart 24").Activate
    ActiveChart.Axes(xlValue).Select
    ActiveChart.Axes(xlCategory).Select
    ActiveSheet.ChartObjects("Chart 26").Activate
    ActiveChart.FullSeriesCollection(1).DataLabels.Select
    ActiveChart.ChartArea.Select
    ActiveChart.PlotArea.Select
    Selection.Top = 29.546
    Selection.width = 168.236
    Selection.height = 168.236
    ActiveChart.PlotArea.Select
    Selection.Left = 67.828
    Selection.Top = 39.546
    ActiveChart.PlotArea.Select
    Selection.Left = 53.828
    Selection.Top = 37.546
    ActiveSheet.ChartObjects("Chart 32").Activate
    ActiveChart.Axes(xlCategory).Select
    ActiveChart.FullSeriesCollection(1).DataLabels.Select
    Range("AF18").Select
End Sub

Private Sub AdjustLogoShapes()
    Selection.ShapeRange.ScaleWidth 0.8058252427, msoFalse, msoScaleFromTopLeft
    Selection.ShapeRange.ScaleHeight 0.744076625, msoFalse, msoScaleFromTopLeft
    Selection.ShapeRange.IncrementLeft 162
    Selection.ShapeRange.IncrementTop -21
    ActiveSheet.Shapes.Range(Array("ytLogoPlay")).Select
    Selection.ShapeRange.ScaleWidth 1.0350693424, msoFalse, msoScaleFromTopLeft
    Selection.ShapeRange.ScaleHeight 0.7685043095, msoFalse, _
        msoScaleFromBottomRight
    Selection.ShapeRange.IncrementLeft 158.0001574803
    Selection.ShapeRange.IncrementTop -30
    Range("AF7").Select
End Sub
