Attribute VB_Name = "modRoutingRegression"
Option Explicit

Private Sub Check(ByVal condition As Boolean, ByVal message As String, ByRef passed As Long)
    If Not condition Then Err.Raise 5, , "Routing regression: " & message
    passed = passed + 1
End Sub

Public Function RunRoutingRegression(ByVal fixturePath As String) As Variant
    On Error GoTo Failed
    Dim stream As Object, root As Object, samples As Variant, sample As Object, row As Variant
    Dim edges As Collection, edge As Object, result As Object, path As Collection, item As Object
    Dim order As String, signature As String, expected As String, cities As Variant, i As Long, passed As Long
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2: stream.Charset = "utf-8": stream.Open
    stream.LoadFromFile fixturePath
    Set root = JsonParse(stream.ReadText): stream.Close
    samples = root("cases")
    For i = 0 To UBound(samples)
        Set sample = samples(i): Set edges = New Collection
        For Each row In sample("edges")
            Set edge = CreateObject("Scripting.Dictionary")
            edge.Add "origin", CStr(row(0)): edge.Add "destination", CStr(row(1))
            edge.Add "mode", CStr(row(2)): edge.Add "price", CDbl(row(3)): edge.Add "transfers", row(4)
            edges.Add edge
        Next row
        order = Join(sample("preferences"), ",")
        Set result = RoutingFind(edges, CStr(sample("origin")), CStr(sample("destination")), order)
        Check result("status") = sample("status"), CStr(sample("name")) & " status", passed
        If result("status") = "ok" Then
            Check Abs(CDbl(result("price")) - CDbl(sample("price"))) < 0.001, CStr(sample("name")) & " price", passed
            Check result("known_transfers") = sample("known_transfers"), CStr(sample("name")) & " count", passed
            Check result("transfer_limit_verified") = sample("verified"), CStr(sample("name")) & " verified", passed
            Set path = result("legs")
            signature = CStr(path(1)("origin"))
            For Each item In path: signature = signature & "," & CStr(item("destination")): Next item
            cities = sample("cities"): expected = Join(cities, ",")
            Check signature = expected, CStr(sample("name")) & " path", passed
        Else
            Check IsNull(result("price")), CStr(sample("name")) & " missing price", passed
        End If
    Next i
    Dim values(1 To 2, 1 To 20) As Variant, matrix As Variant, failed As Boolean
    values(1, pcQuoteId) = "a": values(1, pcMode) = "air"
    values(2, pcQuoteId) = "b": values(2, pcMode) = "rail"
    Set root = CreateObject("Scripting.Dictionary")
    matrix = RoutingTransfersMatrix(root, values)
    Check matrix(1, 2) = -1 And matrix(2, 2) = 0, "legacy catalog preserves unknown air transfers", passed
    root.Add "transfer_counts", Array(Null, 0)
    matrix = RoutingTransfersMatrix(root, values)
    Check matrix(1, 2) = -1 And matrix(2, 2) = 0, "null is not a known direct flight", passed
    root("transfer_counts") = Array(True, 0)
    On Error Resume Next
    matrix = RoutingTransfersMatrix(root, values): failed = Err.Number <> 0: Err.Clear
    On Error GoTo Failed
    Check failed, "boolean transfer count rejected", passed
    root("transfer_counts") = Array(0)
    On Error Resume Next
    matrix = RoutingTransfersMatrix(root, values): failed = Err.Number <> 0: Err.Clear
    On Error GoTo Failed
    Check failed, "metadata length mismatch rejected", passed
    root("transfer_counts") = Array(0, 1): values(2, pcQuoteId) = "a"
    On Error Resume Next
    matrix = RoutingTransfersMatrix(root, values): failed = Err.Number <> 0: Err.Clear
    On Error GoTo Failed
    Check failed, "one quote cannot have conflicting counts", passed
    CheckAccess passed
    CheckSixthHub passed
    RunRoutingRegression = passed
    Exit Function
Failed:
    RunRoutingRegression = "FAIL: " & Err.Description
End Function

Private Sub CheckAccess(ByRef passed As Long)
    Dim fares(1 To 12, 1 To 20) As Variant, coords(1 To 4, 1 To 4) As Variant, cal(1 To 4, 1 To 1) As Variant
    Dim names As Variant, i As Long, result As Object, path As Collection, firstLeg As Object, lastLeg As Object
    names = Array("Town A", "Hub A", "Hub B", "Town B")
    For i = 1 To 4
        coords(i, 1) = names(i - 1)
        coords(i, 3) = 0
        coords(i, 4) = "RU"
    Next i
    coords(1, 2) = 0: coords(2, 2) = 0.1: coords(3, 2) = 10: coords(4, 2) = 10.1
    cal(1, 1) = 9: cal(2, 1) = 5: cal(3, 1) = 2: cal(4, 1) = 5
    For i = 1 To 12
        fares(i, pcOrigin) = "Hub A": fares(i, pcDestination) = "Hub B": fares(i, pcMode) = "rail"
        fares(i, pcMonth) = i: fares(i, pcBaseYear) = 2027: fares(i, pcPrice) = 1000: fares(i, pcAnnualRate) = 0
        fares(i, pcSource) = "fixture": fares(i, pcRailClass) = "coupe": fares(i, pcSampleCount) = 1
    Next i
    ' The catalog registry still contains towns with no quote.
    Dim registry(1 To 4, 1 To 2) As Variant
    For i = 1 To 4
        registry(i, 1) = names(i - 1): registry(i, 2) = "RU"
    Next i
    Set result = RoutingEstimate("Town A", "Town B", 2027, "1", "1", "rail", "мер", cal, fares, "coupe", _
        registry, -1, -1, Empty, "", "", coords, 20, 1.3)
    Check result("chosen") = "route", "isolated endpoints route via both hubs", passed
    Check Abs(result("prices")("route") - 1578.22) < 0.011, "scenario access is counted twice at 20 RUB/km", passed
    Set path = result("route")("legs")
    Set firstLeg = path(1): Set lastLeg = path(path.Count)
    Check path.Count = 3 And firstLeg("mode") = "access" And lastLeg("mode") = "access", "both access legs are explicit", passed
    Set result = RoutingEstimate("Town B", "Town A", 2027, "1", "1", "rail", "мер", cal, fares, "coupe", _
        registry, -1, -1, Empty, "", "", coords, 20, 1.3)
    Check result("chosen") = "", "scenario does not invent a reverse ticket", passed
    Set result = RoutingEstimate("Hub A", "Hub B", 2027, "1", "1", "rail", "мер", cal, fares, "coupe", _
        registry, -1, -1, Empty, "", "", coords, 20, 1.3)
    Check result("prices")("route") = 1000, "priced route wins without scenario access", passed
    Set result = RoutingEstimate("Town A", "Town B", 2027, "1", "1", "rail", "мер", cal, fares, "coupe", _
        registry, -1, -1, Empty, "", "", coords, 0, 1.3)
    Check result("chosen") = "", "zero rate disables scenario access", passed
    coords(4, 4) = "BY"
    Set result = RoutingEstimate("Town A", "Town B", 2027, "1", "1", "rail", "мер", cal, fares, "coupe", _
        registry, -1, -1, Empty, "", "", coords, 20, 1.3)
    Check result("chosen") = "", "scenario access does not cross country borders", passed
End Sub

Private Sub CheckSixthHub(ByRef passed As Long)
    Dim fares(1 To 6, 1 To pcFieldCount) As Variant, calendar(1 To 4, 1 To 1) As Variant
    Dim coordinates(1 To 9, 1 To 4) As Variant, cities(1 To 9, 1 To 2) As Variant
    Dim i As Long, city As String, result As Object
    For i = 1 To 9
        city = "Hub " & i
        If i = 7 Then city = "Start"
        If i = 8 Then city = "End"
        If i = 9 Then city = "Dead end"
        coordinates(i, 1) = city: coordinates(i, 2) = i * 0.05: coordinates(i, 3) = 0: coordinates(i, 4) = "RU"
        cities(i, 1) = city: cities(i, 2) = "RU"
        If i <= 6 Then
            fares(i, pcOrigin) = city: fares(i, pcDestination) = "Dead end"
            fares(i, pcMode) = "rail": fares(i, pcMonth) = 0: fares(i, pcBaseYear) = 2026
            fares(i, pcPrice) = 200: fares(i, pcAnnualRate) = 0: fares(i, pcSource) = "fixture"
            fares(i, pcRailClass) = "coupe": fares(i, pcSampleCount) = 1
            fares(i, pcRateMethod) = "directory_official_category_scenario": fares(i, pcPriceMethod) = "directory_rail_sample"
        End If
    Next i
    fares(6, pcDestination) = "End"
    coordinates(7, 2) = 0: coordinates(8, 2) = 10: coordinates(9, 2) = 20
    calendar(1, 1) = 9: calendar(2, 1) = 5: calendar(3, 1) = 2: calendar(4, 1) = 5
    Set result = RoutingEstimate("Start", "End", 2027, "1", "1", "rail", "мер", calendar, fares, "coupe", cities, -1, -1, Empty, "", "", coordinates, 20, 1.3)
    Check result("chosen") = "route", "a valid sixth hub survives five dead ends", passed
    Dim path As Collection
    Set path = result("route")("legs")
    Check path(1)("destination_title") = "Hub 6", "uses the only connected hub within radius", passed
    Check Abs(CDbl(result("prices")("route")) - 1067.32) < 0.011, "includes the sixth hub access cost", passed
    Set result = RoutingEstimate("Outside catalogue, Region", "End", 2027, "1", "1", "rail", "мер", calendar, fares, _
                                 "coupe", cities, -1, -1, Empty, "", "", coordinates, 20, 1.3, _
                                 Array("Outside catalogue, Region", 0, 0, "RU"))
    Check result("chosen") = "route", "resolved point can start outside the fare catalogue", passed
    Check Abs(CDbl(result("prices")("route")) - 1067.32) < 0.011, "resolved point prices nearest connecting hub", passed
End Sub
