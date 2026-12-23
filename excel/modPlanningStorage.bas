Attribute VB_Name = "modPlanningStorage"
Option Explicit

' Catalog boundary: typed JSON values in, text-safe worksheet values out.
Public Function PlanningCatalogFields() As Variant
    PlanningCatalogFields = Array("origin", "destination", "mode", "month", "base_year", "price", _
        "annual_rate", "baggage_included", "source", "previous_source", "reference_date", _
        "previous_date", "rate_method", "quote_id", "rail_class", "firm", "sample_count", "price_method", "uncertainty", "retrieved_at")
End Function

Public Function PlanningCoverageFields() As Variant
    PlanningCoverageFields = Array("origin", "destination", "mode", "status", "checked_at", "source")
End Function

Public Function PlanningText(ByVal record As Object, ByVal key As String, Optional ByVal required As Boolean = False) As String
    If Not record.Exists(key) Then
        If required Then Err.Raise 5, , "Отсутствует поле каталога: " & key
        Exit Function
    End If
    If VarType(record(key)) <> vbString Then Err.Raise 5, , "Ожидается строка каталога: " & key
    PlanningText = record(key)
    If required And Len(Trim$(PlanningText)) = 0 Then Err.Raise 5, , "Пустое поле каталога: " & key
End Function

Private Function CatalogNumber(ByVal record As Object, ByVal key As String) As Double
    If Not record.Exists(key) Then Err.Raise 5, , "Отсутствует число каталога: " & key
    Select Case VarType(record(key))
    Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
        CatalogNumber = CDbl(record(key))
    Case Else
        Err.Raise 5, , "Ожидается число, не строка или флаг: " & key
    End Select
End Function

Private Function CatalogBoolean(ByVal record As Object, ByVal key As String, Optional ByVal required As Boolean = True) As Boolean
    If Not record.Exists(key) Then
        If required Then Err.Raise 5, , "Отсутствует флаг каталога: " & key
        Exit Function
    End If
    If VarType(record(key)) <> vbBoolean Then Err.Raise 5, , "Ожидается логический флаг: " & key
    CatalogBoolean = record(key)
End Function

Public Function PlanningCatalogMatrix(ByVal root As Object) As Variant
    Dim records As Variant, matrix() As Variant, fields As Variant, rec As Object
    Dim i As Long, j As Long, value As Double, mode As String
    fields = PlanningCatalogFields()
    Dim encoded As Boolean, dictionary As Variant, rowValues As Variant, columns As Variant
    encoded = root.Exists("record_values")
    If encoded Then
        If PlanningText(root, "record_encoding", True) <> "dictionary_columns_v1" Then Err.Raise 5, , "Неизвестная упаковка каталога"
        records = root("record_values"): dictionary = root("strings"): columns = root("record_columns")
        If UBound(columns) <> UBound(fields) Then Err.Raise 5, , "Неверная ширина каталога"
        For j = 0 To UBound(fields)
            If CStr(columns(j)) <> CStr(fields(j)) Then Err.Raise 5, , "Неверный порядок полей каталога"
        Next j
    Else
        records = root("records")
    End If
    If UBound(records) < 0 Then Err.Raise 5, , "Пустой набор плановых цен"
    If UBound(records) >= 1048575 Then Err.Raise 5, , "Каталог превышает размер листа"
    ReDim matrix(1 To UBound(records) + 1, 1 To pcFieldCount)
    For i = 0 To UBound(records)
        If encoded Then
            rowValues = records(i)
            If UBound(rowValues) <> UBound(fields) Then Err.Raise 5, , "Неверная ширина строки каталога"
            Set rec = CreateObject("Scripting.Dictionary")
            For j = 0 To UBound(fields)
                Select Case j + 1
                Case pcMonth, pcBaseYear, pcPrice, pcAnnualRate, pcSampleCount, pcBaggage, pcFirm
                    rec.Add CStr(fields(j)), rowValues(j)
                Case Else
                    Select Case VarType(rowValues(j))
                    Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal
                        value = CDbl(rowValues(j))
                    Case Else
                        Err.Raise 5, , "Неверный тип ссылки словаря"
                    End Select
                    If value < 0 Or value > UBound(dictionary) Or value <> Fix(value) Then Err.Raise 5, , "Неверная ссылка словаря"
                    If VarType(dictionary(CLng(value))) <> vbString Then Err.Raise 5, , "В словаре ожидался текст"
                    rec.Add CStr(fields(j)), dictionary(CLng(value))
                End Select
            Next j
        Else
            Set rec = records(i)
        End If
        For j = 0 To UBound(fields)
            Select Case j + 1
            Case pcMonth, pcBaseYear, pcPrice, pcAnnualRate
                matrix(i + 1, j + 1) = CatalogNumber(rec, CStr(fields(j)))
            Case pcBaggage
                matrix(i + 1, j + 1) = CatalogBoolean(rec, CStr(fields(j)))
            Case pcFirm
                matrix(i + 1, j + 1) = CatalogBoolean(rec, CStr(fields(j)), False)
            Case pcSampleCount
                value = 1
                If rec.Exists("sample_count") Then value = CatalogNumber(rec, "sample_count")
                If value <= 0 Or value <> Fix(value) Then Err.Raise 5, , "Некорректный размер выборки"
                matrix(i + 1, j + 1) = value
            Case Else
                matrix(i + 1, j + 1) = PlanningText(rec, CStr(fields(j)), _
                    j + 1 = pcOrigin Or j + 1 = pcDestination Or j + 1 = pcMode Or j + 1 = pcSource)
            End Select
        Next j
        value = matrix(i + 1, pcMonth)
        If value < 1 Or value > 12 Or value <> Fix(value) Then Err.Raise 5, , "Месяц каталога вне 1..12"
        value = matrix(i + 1, pcBaseYear)
        If value < 1 Or value > 9999 Or value <> Fix(value) Then Err.Raise 5, , "Некорректный базовый год"
        If matrix(i + 1, pcPrice) <= 0 Or matrix(i + 1, pcAnnualRate) <= -1 Then Err.Raise 5, , "Некорректная цена или индекс"
        mode = matrix(i + 1, pcMode)
        If mode <> "air" And mode <> "rail" And mode <> "bus" Then Err.Raise 5, , "Неизвестный вид транспорта"
        If mode = "rail" And matrix(i + 1, pcRailClass) = "" Then Err.Raise 5, , "Не указан класс ЖД"
    Next i
    PlanningCatalogMatrix = matrix
End Function

Public Function PlanningCoverageMatrix(ByVal root As Object) As Variant
    Dim rows As Variant, fields As Variant, matrix() As Variant, i As Long, j As Long, rec As Object
    rows = root("coverage"): fields = PlanningCoverageFields()
    If UBound(rows) < 0 Or UBound(rows) >= 1048575 Then Err.Raise 5, , "Некорректный размер покрытия"
    ReDim matrix(1 To UBound(rows) + 1, 1 To 6)
    For i = 0 To UBound(rows)
        Set rec = rows(i)
        For j = 0 To 5
            matrix(i + 1, j + 1) = PlanningText(rec, CStr(fields(j)), True)
        Next j
    Next i
    PlanningCoverageMatrix = matrix
End Function

Public Sub WritePlanningValues(ByVal target As Range, ByVal values As Variant)
    ' Value2 alone still interprets strings beginning with = as formulas.
    ' Set text format BEFORE assignment. Numeric/Boolean variants retain their types.
    target.NumberFormat = "@"
    target.Value2 = values
End Sub

Private Function BackupFolder() As String
    If ThisWorkbook.Path = "" Then Err.Raise 5, , "Сначала сохраните книгу"
    BackupFolder = ThisWorkbook.Path & "\_backup_план"
End Function

Private Function RegexLiteral(ByVal value As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(value)
        ch = Mid$(value, i, 1)
        If InStr(1, "\^$.|?*+()[]{}", ch, vbBinaryCompare) > 0 Then RegexLiteral = RegexLiteral & "\"
        RegexLiteral = RegexLiteral & ch
    Next i
End Function

Public Function PlanningBackupMatches(ByVal fileName As String, ByVal workbookName As String) As Boolean
    Dim fs As Object, pattern As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    Set pattern = CreateObject("VBScript.RegExp")
    pattern.IgnoreCase = True
    pattern.Pattern = "^" & RegexLiteral(fs.GetBaseName(workbookName)) & _
        "_[0-9]{8}_[0-9]{6}(_[0-9]{3})?\." & RegexLiteral(fs.GetExtensionName(workbookName)) & "$"
    PlanningBackupMatches = pattern.Test(fileName)
End Function

Public Sub CreatePlanningBackup()
    Dim fs As Object, folder As String, stem As String, file As String, suffix As Long, extension As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = BackupFolder()
    If Not fs.FolderExists(folder) Then fs.CreateFolder folder
    extension = "." & fs.GetExtensionName(ThisWorkbook.Name)
    stem = folder & "\" & fs.GetBaseName(ThisWorkbook.Name) & "_" & Format(Now, "yyyymmdd_hhnnss")
    file = stem & extension
    Do While fs.FileExists(file)
        suffix = suffix + 1
        If suffix > 999 Then Err.Raise 5, , "Слишком много резервных копий за секунду"
        file = stem & "_" & Format$(suffix, "000") & extension
    Loop
    ThisWorkbook.SaveCopyAs file
End Sub

Public Sub PrunePlanningBackups()
    ' Called only after the workbook operation succeeds; never prune on failure.
    Dim fs As Object, folder As String, count As Long, item As Object, oldest As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    folder = BackupFolder()
    Do
        count = 0: Set oldest = Nothing
        For Each item In fs.GetFolder(folder).Files
            If PlanningBackupMatches(item.Name, ThisWorkbook.Name) Then
                count = count + 1
                If oldest Is Nothing Then
                    Set oldest = item
                ElseIf item.DateLastModified < oldest.DateLastModified Then
                    Set oldest = item
                End If
            End If
        Next item
        If count <= 3 Then Exit Do
        oldest.Delete
    Loop
End Sub

Public Function PlanningHotelMatrix(ByVal root As Object) As Variant
    Dim rows As Variant, matrix() As Variant, rec As Object, i As Long, price As Variant
    If Not root.Exists("hotel_quotes") Then Exit Function
    rows = root("hotel_quotes")
    If UBound(rows) < 0 Then Exit Function
    ReDim matrix(1 To UBound(rows) + 1, 1 To 10)
    For i = 0 To UBound(rows)
        Set rec = rows(i)
        matrix(i + 1, 1) = PlanningText(rec, "city", True)
        price = PlanningFilteredHotelMean(rec)
        If IsNull(price) Then
            matrix(i + 1, 2) = 0
        Else
            matrix(i + 1, 2) = price
        End If
        matrix(i + 1, 3) = CLng(Left$(PlanningText(rec, "retrieved_at", True), 4))
        matrix(i + 1, 4) = CLng(Mid$(PlanningText(rec, "retrieved_at", True), 6, 2))
        matrix(i + 1, 5) = CatalogNumber(rec, "annual_rate")
        If matrix(i + 1, 5) <= -1 Then Err.Raise 5, , "Некорректный индекс проживания"
        matrix(i + 1, 6) = PlanningText(rec, "source", True)
        matrix(i + 1, 7) = PlanningText(rec, "rate_source", True)
        matrix(i + 1, 8) = PlanningText(rec, "retrieved_at", True)
        matrix(i + 1, 9) = PlanningText(rec, "rate_method", True)
        matrix(i + 1, 10) = IIf(IsNull(price), "Нет свежих цен после фильтров книги", "ok")
    Next i
    PlanningHotelMatrix = matrix
End Function

Public Function PlanningReadJson(ByVal source As String) As Object
    Dim req As Object, stream As Object, contents As String
    If LCase$(Left$(source, 8)) = "https://" Then
        Set req = CreateObject("WinHttp.WinHttpRequest.5.1")
        req.SetTimeouts 10000, 10000, 30000, 30000
        req.Open "GET", source, False
        req.Send
        If req.Status <> 200 Then Err.Raise 5, , "HTTP " & req.Status & ": " & source
        contents = req.ResponseText
    Else
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 2: stream.Charset = "utf-8": stream.Open
        stream.LoadFromFile source
        contents = stream.ReadText: stream.Close
    End If
    Set PlanningReadJson = JsonParse(contents)
End Function

Public Function PlanningSupplement(ByVal values As Variant, ByVal snapshot As Object, _
    ByVal indices As Object, ByVal scenario As Object, ByVal countries As Object) As Variant
    Dim origin As String, city As String, mode As Variant, direction As Variant, country As String
    Dim cities As Variant, item As Variant, block As Object, originCountry As String, excluded As Object
    Dim records As New Collection, entry As Variant, output() As Variant, row As Long, col As Long, month As Long
    Dim rate As Double, rateSource As String, rateMethod As String, domestic As Boolean
    Dim category As Object, categoryRate As Double
    origin = PlanningText(snapshot("origin"), "city", True)
    cities = snapshot("cities")
    Set excluded = CreateObject("Scripting.Dictionary")
    For Each item In indices("excluded_territories")
        excluded(PlanningCityKey(CStr(item))) = True
    Next item
    Set category = indices("indices")("passenger_transport")
    categoryRate = CDbl(category("index")) / 100 - 1
    If indices("unit") <> "percent_of_same_month_previous_year" Or categoryRate <= -1 Or scenario("annual_rate") <= -1 Then
        Err.Raise 5, , "Неподдерживаемые индексы для справочных тарифов"
    End If
    For Each item In cities
        city = PlanningText(item, "city", True)
        country = PlanningText(item, "country_code")
        If country <> "" Then
            If Not countries.Exists(city) Then countries.Add city, country
            If countries(city) = "" Then countries(city) = country
        ElseIf Not countries.Exists(city) Then
            countries.Add city, ""
        End If
    Next item
    If countries.Exists(origin) Then originCountry = countries(origin)
    For Each item In cities
        city = PlanningText(item, "city", True)
        If city = origin Then GoTo NextCity
        domestic = (originCountry = "RU" And countries(city) = "RU")
        If excluded.Exists(PlanningCityKey(origin)) Or excluded.Exists(PlanningCityKey(city)) Then domestic = False
        If domestic Then
            rate = categoryRate
            rateSource = PlanningText(indices, "source", True)
            rateMethod = "directory_official_category_scenario"
        Else
            rate = CDbl(scenario("annual_rate"))
            rateSource = PlanningText(scenario, "source", True)
            rateMethod = "directory_macro_scenario"
        End If
        For Each mode In Array("rail", "bus")
            If item.Exists(mode) Then
                If IsObject(item(mode)) Then
                    Set block = item(mode)
                    If PlanningText(block, "status") = "ok" Then
                        For Each direction In Array("there", "back")
                            If direction = "there" Then
                                PlanningDirectoryDirection records, block, "there", origin, city, CStr(mode), rate, rateSource, rateMethod
                            Else
                                PlanningDirectoryDirection records, block, "back", city, origin, CStr(mode), rate, rateSource, rateMethod
                            End If
                        Next direction
                    End If
                End If
            End If
        Next mode
NextCity:
    Next item
    Dim recordCount As Long
    For Each entry In records
        If entry(pcMode) = "rail" Then recordCount = recordCount + 1 Else recordCount = recordCount + 12
    Next entry
    ReDim output(1 To UBound(values, 1) + recordCount, 1 To pcFieldCount)
    For row = 1 To UBound(values, 1)
        For col = 1 To pcFieldCount: output(row, col) = values(row, col): Next col
    Next row
    For Each entry In records
        ' Month 0 means a raw rail observation usable in every month of the scenario.
        Dim firstMonth As Long, lastMonth As Long
        firstMonth = 1: lastMonth = 12
        If entry(pcMode) = "rail" Then firstMonth = 0: lastMonth = 0
        For month = firstMonth To lastMonth
            For col = 1 To pcFieldCount: output(row, col) = entry(col): Next col
            output(row, pcMonth) = month
            row = row + 1
        Next month
    Next entry
    PlanningSupplement = output
End Function

Private Sub PlanningDirectoryDirection(ByVal records As Collection, ByVal block As Object, _
    ByVal direction As String, ByVal origin As String, ByVal city As String, ByVal mode As String, _
    ByVal rate As Double, ByVal rateSource As String, ByVal rateMethod As String)
    Dim rides As Variant, ride As Variant, fares As Object, buckets As Object, key As Variant, cls As Variant
    Dim bucket As Collection, firm As Boolean, stamp As String, source As String, parts As Variant
    stamp = PlanningText(block, "updated_at")
    If Len(stamp) < 10 Then Exit Sub
    If Not IsNumeric(Left$(stamp, 4)) Then Exit Sub
    If Not block.Exists(direction) Then Exit Sub
    rides = block(direction)
    If Not IsArray(rides) Then Exit Sub
    Set buckets = CreateObject("Scripting.Dictionary")
    If mode = "rail" Then
        source = "https://www.tutu.ru/poezda/"
        For Each ride In rides
            If IsArray(ride) Then
                If UBound(ride) >= 3 Then
                    If IsObject(ride(3)) Then
                        firm = (Val(CStr(ride(1))) <> 0)
                        Set fares = ride(3)
                        For Each cls In fares.Keys
                            AddDirectoryFare buckets, CStr(cls) & "|" & CStr(Abs(CLng(firm))), fares(cls)
                        Next cls
                    End If
                End If
            End If
        Next ride
    Else
        source = PlanningText(block, direction & "_url")
        If source = "" Then Exit Sub
        For Each ride In rides
            If IsArray(ride) Then
                If UBound(ride) >= 2 Then
                    If Left$(CStr(ride(0)), 9) = "мин. цена" Then AddDirectoryFare buckets, "|0", ride(2)
                End If
            End If
        Next ride
    End If
    For Each key In buckets.Keys
        parts = Split(key, "|")
        Set bucket = buckets(key)
        Dim entry(1 To pcFieldCount) As Variant
        entry(pcOrigin) = origin: entry(pcDestination) = city: entry(pcMode) = mode
        entry(pcBaseYear) = CLng(Left$(stamp, 4))
        entry(pcAnnualRate) = rate: entry(pcBaggage) = False
        entry(pcSource) = source: entry(pcPreviousSource) = rateSource
        entry(pcReferenceDate) = Left$(stamp, 10): entry(pcPreviousDate) = ""
        entry(pcRateMethod) = rateMethod: entry(pcQuoteId) = ""
        entry(pcRailClass) = parts(0): entry(pcFirm) = (parts(1) = "1")
        entry(pcSampleCount) = bucket.Count: entry(pcPriceMethod) = "directory_direction_median"
        entry(pcUncertainty) = "Undated reference, flat seasonality": entry(pcRetrievedAt) = stamp
        If mode = "rail" Then
            Dim observation As Variant
            entry(pcSampleCount) = 1
            entry(pcPriceMethod) = "directory_rail_sample"
            For Each observation In bucket
                entry(pcPrice) = observation
                records.Add entry
            Next observation
        Else
            entry(pcPrice) = WorksheetFunction.Median(CollectionValues(bucket))
            records.Add entry
        End If
    Next key
End Sub

Private Sub AddDirectoryFare(ByVal buckets As Object, ByVal key As String, ByVal value As Variant)
    Dim bucket As Collection
    If Not IsNumeric(value) Then Exit Sub
    If CDbl(value) <= 0 Then Exit Sub
    If Not buckets.Exists(key) Then
        Set bucket = New Collection
        buckets.Add key, bucket
    End If
    Set bucket = buckets(key)
    bucket.Add CDbl(value)
End Sub

Private Function CollectionValues(ByVal items As Collection) As Variant
    Dim values() As Double, item As Variant, i As Long
    ReDim values(1 To items.Count)
    For Each item In items
        i = i + 1
        values(i) = item
    Next item
    CollectionValues = values
End Function

Public Function PlanningCoordinateMatrix(ByVal locations As Object, ByVal countries As Object) As Variant
    Dim matrix() As Variant, city As Variant, point As Variant, row As Long
    ReDim matrix(1 To countries.Count, 1 To 4)
    For Each city In countries.Keys
        If locations.Exists(city) Then
            point = locations(city)
            If IsArray(point) Then
                row = row + 1
                matrix(row, 1) = city: matrix(row, 2) = point(0): matrix(row, 3) = point(1)
                matrix(row, 4) = countries(city)
            End If
        End If
    Next city
    PlanningCoordinateMatrix = matrix
End Function

Private Function SettlementKey(ByVal value As String) As String
    value = Replace(Replace(Replace(value, ChrW(160), " "), vbTab, " "), "_", " ")
    Do While InStr(value, "  ") > 0
        value = Replace(value, "  ", " ")
    Loop
    SettlementKey = Replace(PlanningCityKey(value), "ё", "е")
End Function

Private Function SettlementRows(ByVal folder As String, ByVal prefix As String, ByVal key As String) As Collection
    Dim result As New Collection, shard As Long, ch As Long, i As Long
    Dim path As String, stream As Object, line As Variant, marker As String, contents As String
    For i = 1 To Len(key)
        ch = CLng(AscW(Mid$(key, i, 1))) And &HFFFF&
        shard = (31 * shard + ch) Mod 1024
    Next i
    path = folder & prefix & "-" & Format$(shard, "0000") & ".tsv"
    If Dir$(path) <> "" Then
        Set stream = CreateObject("ADODB.Stream")
        stream.Type = 2: stream.Charset = "utf-8": stream.Open
        stream.LoadFromFile path
        contents = stream.ReadText
        stream.Close
        marker = key & vbTab
        For Each line In Split(contents, vbLf)
            If Left$(CStr(line), Len(marker)) = marker Then result.Add Split(line, vbTab)
        Next line
    End If
    Set SettlementRows = result
End Function

Public Function PlanningLookupEndpoint(ByRef endpoint As String, ByVal countries As Variant, _
    ByVal coordinates As Variant) As Variant
    Dim parts As Variant, siteName As String, siteKey As String, regionKey As String, countryCode As String
    Dim folder As String, i As Long, identity As String, row As Variant, chosen As Variant
    Dim possibleRegions As Object, possibleCountries As Object, matchedRows As Collection, fullName As String
    parts = Split(endpoint, ",")
    siteName = Trim$(CStr(parts(0))): siteKey = SettlementKey(siteName)
    If siteKey = "" Then Exit Function
    If UBound(parts) = 0 Then
        For i = 1 To UBound(countries, 1)
            If PlanningCityKey(CStr(countries(i, 1))) = PlanningCityKey(endpoint) Then Exit Function
        Next i
    ElseIf UBound(parts) <= 2 Then
        regionKey = SettlementKey(CStr(parts(1)))
        If UBound(parts) = 2 Then countryCode = UCase$(Trim$(CStr(parts(2))))
    Else
        Err.Raise 5, , "Введите населённый пункт, регион и при необходимости страну через запятую"
    End If

    folder = ThisWorkbook.Path & Application.PathSeparator & "geonames-offline" & Application.PathSeparator
    If Dir$(folder & "SOURCE.txt") = "" Then Err.Raise 5, , "Рядом с книгой нужна папка geonames-offline для поиска: " & endpoint
    If countryCode <> "" And Not (countryCode Like "[A-Z][A-Z]") Then
        Set possibleCountries = CreateObject("Scripting.Dictionary")
        Set matchedRows = SettlementRows(folder, "r", SettlementKey(countryCode))
        For Each row In matchedRows
            If Len(row(1)) = 2 Then possibleCountries(row(1)) = True
        Next row
        If possibleCountries.Count <> 1 Then Err.Raise 5, , "Укажите двухбуквенный код страны: " & endpoint
        Dim countryKeys As Variant
        countryKeys = possibleCountries.Keys
        countryCode = CStr(countryKeys(0))
    End If
    Set possibleRegions = CreateObject("Scripting.Dictionary")
    If regionKey <> "" Then
        Set matchedRows = SettlementRows(folder, "r", regionKey)
        For Each row In matchedRows
            If Len(row(1)) > 2 And (countryCode = "" Or Left$(CStr(row(1)), 2) = countryCode) Then possibleRegions(row(1)) = True
        Next row
        If possibleRegions.Count = 0 Then Err.Raise 5, , "Регион не найден в офлайн-справочнике: " & endpoint
    End If

    Set matchedRows = SettlementRows(folder, "p", siteKey)
    For Each row In matchedRows
        If (regionKey = "" Or possibleRegions.Exists(row(1))) And (countryCode = "" Or countryCode = row(4)) Then
            If identity <> "" And identity <> row(5) Then
                Err.Raise 5, , "Неоднозначный населённый пункт: " & endpoint & ". Уточните регион и страну"
            End If
            identity = row(5)
            fullName = Trim$(endpoint)
            chosen = Array(fullName, Val(row(3)), Val(row(2)), row(4))
        End If
    Next row
    If identity = "" Then Err.Raise 5, , "В офлайн-справочнике нет населённого пункта с такими параметрами: " & endpoint

    For i = 1 To UBound(coordinates, 1)
        If SettlementKey(CStr(coordinates(i, 1))) = siteKey And CStr(coordinates(i, 4)) = CStr(chosen(3)) Then
            If Abs(CDbl(coordinates(i, 2)) - CDbl(chosen(1))) <= 0.01 And _
               Abs(CDbl(coordinates(i, 3)) - CDbl(chosen(2))) <= 0.01 Then
                endpoint = CStr(coordinates(i, 1))
                Exit Function
            End If
        End If
    Next i
    endpoint = CStr(chosen(0))
    PlanningLookupEndpoint = chosen
End Function
