Option Explicit
' =====================================================================
' UnderbodyExport_v3 (fixed) - SolidWorks VBA macro
'
' SELECT (Ctrl+click in the FeatureManager tree, in this order):
' 1) Inboard Sweep Guide  2) Inboard Strake Profile  3) Vertical Control Plane
' Then: Tools > Macro > Run.
'
' OUTPUT (mm, nearest to inlet first, same row count in every file):
' <guide name>.txt        Dist_from_inlet_mm | Dist_from_midplane_mm
' <VCP name>.txt          Dist_from_inlet_mm | Height_mm
' Underbody_combined.txt  Dist_from_inlet_mm | Dist_from_midplane_mm | Height_mm
' Height: starts at its maximum (nearest inlet) and ends at 0 (furthest from inlet).
'
' FIXES vs v3: file names are sanitized (Run-time error 52), the output
' folder is created safely, and write errors now show the failing path.
' =====================================================================

' ===== SETTINGS =====
Const N_ROWS As Long = 250        ' guide: TOTAL rows in every file (250 rows x 3 values = 750 datapoints)
Const N_DENSE As Long = 1000      ' VCP: dense samples per segment, used only for interpolation
Const VERT_AXIS As Long = 1       ' vertical model axis: 0 = X, 1 = Y, 2 = Z
Const UP_SIGN As Double = 1       ' 1 = that axis points UP, -1 = points DOWN
Const JOIN_TOL As Double = 0.00001 ' metres (0.01 mm): max gap counted as "connected"
Const OUT_DIR As String = "C:\Temp"
' ====================

Dim swApp As SldWorks.SldWorks
Dim swMath As SldWorks.MathUtility

Sub main()
    Set swApp = Application.SldWorks
    Set swMath = swApp.GetMathUtility

    Dim swModel As SldWorks.ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then MsgBox "Open the part first.": Exit Sub

    Dim sm As SldWorks.SelectionMgr
    Set sm = swModel.SelectionManager
    If sm.GetSelectedObjectCount2(-1) <> 3 Then
        MsgBox "Ctrl+click in order: 1) Inboard Sweep Guide, 2) Inboard Strake Profile, 3) Vertical Control Plane."
        Exit Sub
    End If
    If sm.GetSelectedObjectType3(1, -1) <> swSelSKETCHES Then MsgBox "1st selection must be the sweep guide sketch.": Exit Sub
    If sm.GetSelectedObjectType3(3, -1) <> swSelSKETCHES Then MsgBox "3rd selection must be the Vertical Control Plane sketch.": Exit Sub

    Dim gFeat As SldWorks.Feature, vFeat As SldWorks.Feature
    Dim gSketch As SldWorks.Sketch, vSketch As SldWorks.Sketch
    Set gFeat = sm.GetSelectedObject6(1, -1)
    Set vFeat = sm.GetSelectedObject6(3, -1)
    Set gSketch = gFeat.GetSpecificFeature2
    Set vSketch = vFeat.GetSpecificFeature2

    Dim inO(2) As Double, inN(2) As Double, cO(2) As Double, cN(2) As Double
    If Not GetPlane(sm, 2, inO, inN) Then Exit Sub
    If Not GetPlane(sm, 3, cO, cN) Then Exit Sub   ' VCP sketch plane = mid-plane

    ' ---- guide: distance from inlet + distance from mid-plane ----
    Dim gD() As Double, gV() As Double
    If Not SampleSketch(gSketch, 0, N_ROWS, inO, inN, False, cO, cN, gD, gV) Then Exit Sub

    ' ---- VCP: dense distance/height profile ----
    Dim hD() As Double, hV() As Double
    If Not SampleSketch(vSketch, N_DENSE, 0, inO, inN, True, cO, cN, hD, hV) Then Exit Sub

    ' ---- heights at the guide's distances ----
    Dim nRow As Long, r As Long, gH() As Double
    nRow = UBound(gD) + 1
    ReDim gH(0 To nRow - 1)
    For r = 0 To nRow - 1
        gH(r) = Interp(hD, hV, gD(r))
    Next r

    ' ---- re-zero: height = 0 at the last row (furthest from inlet), first row = maximum ----
    Dim h0 As Double, hMin As Double, hMax As Double
    h0 = gH(nRow - 1)
    For r = 0 To nRow - 1
        gH(r) = gH(r) - h0
        If gH(r) < hMin Then hMin = gH(r)
        If gH(r) > hMax Then hMax = gH(r)
    Next r
    If -hMin > hMax Then                ' profile came out upside down: flip it
        For r = 0 To nRow - 1
            gH(r) = -gH(r)
        Next r
    End If
    gH(nRow - 1) = 0#

    ' ---- write files ----
    Dim f As Integer, pG As String, pV As String, pC As String, curPath As String
    Dim gName As String, vName As String

    gName = SafeName(gFeat.Name)
    vName = SafeName(vFeat.Name)
    If LCase$(vName) = LCase$(gName) Then vName = vName & "_2"

    pG = OUT_DIR & "\" & gName & ".txt"
    pV = OUT_DIR & "\" & vName & ".txt"
    pC = OUT_DIR & "\Underbody_combined.txt"

    On Error GoTo wfail
    curPath = OUT_DIR
    EnsureFolder OUT_DIR

    curPath = pG
    f = FreeFile
    Open pG For Output As #f
    Print #f, "Dist_from_inlet_mm" & vbTab & "Dist_from_midplane_mm"
    For r = 0 To nRow - 1
        Print #f, F6(gD(r)) & vbTab & F6(gV(r))
    Next r
    Close #f

    curPath = pV
    f = FreeFile
    Open pV For Output As #f
    Print #f, "Dist_from_inlet_mm" & vbTab & "Height_mm"
    For r = 0 To nRow - 1
        Print #f, F6(gD(r)) & vbTab & F6(gH(r))
    Next r
    Close #f

    curPath = pC
    f = FreeFile
    Open pC For Output As #f
    Print #f, "Dist_from_inlet_mm" & vbTab & "Dist_from_midplane_mm" & vbTab & "Height_mm"
    For r = 0 To nRow - 1
        Print #f, F6(gD(r)) & vbTab & F6(gV(r)) & vbTab & F6(gH(r))
    Next r
    Close #f
    On Error GoTo 0

    MsgBox "UnderbodyExport v3" & vbCrLf & nRow & " rows x 3 columns = " & (nRow * 3) & " datapoints" & _
           " in the combined file." & vbCrLf & "Written to:" & vbCrLf & pG & vbCrLf & pV & vbCrLf & pC
    Exit Sub

wfail:
    Dim errMsg As String
    errMsg = "Could not write file." & vbCrLf & "Path: " & curPath & vbCrLf & _
             "Error " & Err.Number & ": " & Err.Description
    On Error Resume Next
    Close
    On Error GoTo 0
    MsgBox errMsg
End Sub

' Samples a sketch and returns rows sorted nearest-to-inlet first (mm).
' heightMode = True : rV = height, zeroed at the line furthest from the inlet
' heightMode = False: rV = distance from the plane (cO, cN)
Function SampleSketch(swSketch As SldWorks.Sketch, nPts As Long, totalRows As Long, inO() As Double, inN() As Double, _
                      heightMode As Boolean, cO() As Double, cN() As Double, _
                      rD() As Double, rV() As Double) As Boolean
    Dim segs As Variant, k As Long, nSeg As Long
    Dim swSeg As SldWorks.SketchSegment
    Dim col As New Collection

    segs = swSketch.GetSketchSegments
    If IsEmpty(segs) Then MsgBox "A selected sketch has no segments.": Exit Function
    For k = 0 To UBound(segs)
        Set swSeg = segs(k)
        If swSeg.ConstructionGeometry = False Then col.Add swSeg
    Next k
    nSeg = col.Count
    If nSeg = 0 Then MsgBox "A selected sketch has only construction geometry.": Exit Function

    ' points per segment: totalRows is split across segments (extras go to the first ones);
    ' totalRows = 0 means use nPts for every segment
    Dim cnt() As Long, maxN As Long, perSeg As Long, extra As Long
    ReDim cnt(0 To nSeg - 1)
    If totalRows > 0 Then
        perSeg = totalRows \ nSeg
        extra = totalRows - perSeg * nSeg
        If perSeg < 2 Then perSeg = 2: extra = 0
    End If
    For k = 0 To nSeg - 1
        If totalRows > 0 Then
            cnt(k) = perSeg
            If k < extra Then cnt(k) = cnt(k) + 1
        Else
            cnt(k) = nPts
        End If
        If cnt(k) > maxN Then maxN = cnt(k)
    Next k

    Dim dA() As Double, vA() As Double, isLine() As Boolean, ep() As Double
    ReDim dA(0 To nSeg - 1, 0 To maxN - 1)
    ReDim vA(0 To nSeg - 1, 0 To maxN - 1)
    ReDim isLine(0 To nSeg - 1)
    ReDim ep(0 To nSeg - 1, 0 To 1, 0 To 2)

    Dim xf As SldWorks.MathTransform
    Set xf = swSketch.ModelToSketchTransform.Inverse

    Dim s As Long, i As Long, j As Long, t As Double, t0 As Double, t1 As Double
    Dim c As Boolean, pd As Boolean, segType As Long
    Dim swCurve As SldWorks.Curve
    Dim v As Variant, p As Variant, pt(2) As Double, mp As SldWorks.MathPoint
    Dim sp As SldWorks.SketchPoint, fp As SldWorks.SketchPoint
    Dim sl As SldWorks.SketchLine, sa As SldWorks.SketchArc
    Dim pi2 As Double
    pi2 = 8# * Atn(1#)

    ' ---- sample every segment ----
    For s = 0 To nSeg - 1
        Set swSeg = col(s + 1)
        segType = swSeg.GetType
        isLine(s) = (segType = swSketchLINE)
        Set swCurve = swSeg.GetCurve

        If segType = swSketchLINE Then
            Set sl = swSeg
            Set sp = sl.GetStartPoint2
            Set fp = sl.GetEndPoint2
        ElseIf segType = swSketchARC Then
            Set sa = swSeg
            Set sp = sa.GetStartPoint2
            Set fp = sa.GetEndPoint2
            t0 = swCurve.ReverseEvaluate(sp.x, sp.Y, sp.z)
            t1 = swCurve.ReverseEvaluate(fp.x, fp.Y, fp.z)
            If t1 <= t0 Then t1 = t1 + pi2
        Else
            swCurve.GetEndParams t0, t1, c, pd
        End If

        For i = 0 To cnt(s) - 1
            If segType = swSketchLINE Then
                pt(0) = sp.x + (fp.x - sp.x) * i / (cnt(s) - 1)
                pt(1) = sp.Y + (fp.Y - sp.Y) * i / (cnt(s) - 1)
                pt(2) = sp.z + (fp.z - sp.z) * i / (cnt(s) - 1)
            Else
                t = t0 + (t1 - t0) * i / (cnt(s) - 1)
                v = swCurve.Evaluate2(t, 0)
                pt(0) = v(0): pt(1) = v(1): pt(2) = v(2)
            End If
            Set mp = swMath.CreatePoint(pt)
            p = mp.MultiplyTransform(xf).ArrayData

            If i = 0 Then
                For k = 0 To 2: ep(s, 0, k) = p(k): Next k
            ElseIf i = cnt(s) - 1 Then
                For k = 0 To 2: ep(s, 1, k) = p(k): Next k
            End If

            dA(s, i) = Abs(DistToPlane(p, inO, inN)) * 1000#
            If heightMode Then
                vA(s, i) = UP_SIGN * p(VERT_AXIS) * 1000#
            Else
                vA(s, i) = Abs(DistToPlane(p, cO, cN)) * 1000#
            End If
        Next i
    Next s

    ' ---- heights: line furthest from the inlet = 0 ----
    If heightMode Then
        Dim zeroH As Double, farD As Double, avgD As Double, found As Boolean
        For s = 0 To nSeg - 1
            If isLine(s) Then
                avgD = (dA(s, 0) + dA(s, cnt(s) - 1)) / 2
                If (Not found) Or avgD > farD Then
                    farD = avgD
                    zeroH = (vA(s, 0) + vA(s, cnt(s) - 1)) / 2
                    found = True
                End If
            End If
        Next s
        If Not found Then
            farD = -1
            For s = 0 To nSeg - 1
                For i = 0 To cnt(s) - 1
                    If dA(s, i) > farD Then
                        farD = dA(s, i)
                        zeroH = vA(s, i)
                    End If
                Next i
            Next s
        End If
        For s = 0 To nSeg - 1
            For i = 0 To cnt(s) - 1
                vA(s, i) = vA(s, i) - zeroH
            Next i
        Next s
    End If

    ' ---- chain order: start nearest the inlet, follow connected end points ----
    Dim ord() As Long, rev() As Boolean, used() As Boolean
    ReDim ord(0 To nSeg - 1)
    ReDim rev(0 To nSeg - 1)
    ReDim used(0 To nSeg - 1)
    Dim cur(2) As Double, m As Long, best As Long, bestE As Long, e As Long
    Dim bestD As Double, dd As Double

    For m = 0 To nSeg - 1
        best = -1
        If m > 0 Then
            For s = 0 To nSeg - 1
                If Not used(s) Then
                    For e = 0 To 1
                        dd = Sqr((ep(s, e, 0) - cur(0)) ^ 2 + (ep(s, e, 1) - cur(1)) ^ 2 + (ep(s, e, 2) - cur(2)) ^ 2)
                        If best = -1 Or dd < bestD Then
                            best = s
                            bestD = dd
                            bestE = e
                        End If
                    Next e
                End If
            Next s
        End If

        If m > 0 And best <> -1 And bestD <= JOIN_TOL Then
            rev(best) = (bestE = 1)
        Else
            best = -1
            For s = 0 To nSeg - 1
                If Not used(s) Then
                    dd = dA(s, 0)
                    If dA(s, cnt(s) - 1) < dd Then dd = dA(s, cnt(s) - 1)
                    If best = -1 Or dd < bestD Then
                        best = s
                        bestD = dd
                    End If
                End If
            Next s
            rev(best) = (dA(best, cnt(best) - 1) < dA(best, 0))
        End If

        ord(m) = best
        used(best) = True
        If rev(best) Then e = 0 Else e = 1
        For k = 0 To 2: cur(k) = ep(best, e, k): Next k
    Next m

    ' ---- flatten rows in chain order ----
    Dim nRow As Long, r As Long
    nRow = 0
    For s = 0 To nSeg - 1: nRow = nRow + cnt(s): Next s
    ReDim rD(0 To nRow - 1)
    ReDim rV(0 To nRow - 1)
    r = 0
    For m = 0 To nSeg - 1
        s = ord(m)
        For i = 0 To cnt(s) - 1
            If rev(s) Then j = cnt(s) - 1 - i Else j = i
            rD(r) = dA(s, j)
            rV(r) = vA(s, j)
            r = r + 1
        Next i
    Next m

    ' ---- stable sort by distance from inlet (nearest first) ----
    Dim kD As Double, kV As Double
    For r = 1 To nRow - 1
        kD = rD(r)
        kV = rV(r)
        j = r - 1
        Do While j >= 0
            If rD(j) <= kD Then Exit Do
            rD(j + 1) = rD(j)
            rV(j + 1) = rV(j)
            j = j - 1
        Loop
        rD(j + 1) = kD
        rV(j + 1) = kV
    Next r

    SampleSketch = True
End Function

' Linear interpolation of y at x in a table sorted by x (clamped at the ends)
Function Interp(xs() As Double, ys() As Double, x As Double) As Double
    Dim lo As Long, hi As Long, mid As Long, span As Double
    lo = LBound(xs)
    hi = UBound(xs)
    If x <= xs(lo) Then
        Interp = ys(lo)
        Exit Function
    End If
    If x >= xs(hi) Then
        Interp = ys(hi)
        Exit Function
    End If
    Do While hi - lo > 1
        mid = (lo + hi) \ 2
        If xs(mid) <= x Then lo = mid Else hi = mid
    Loop
    span = xs(hi) - xs(lo)
    If span <= 0 Then
        Interp = ys(hi)
    Else
        Interp = ys(lo) + (ys(hi) - ys(lo)) * (x - xs(lo)) / span
    End If
End Function

Function F6(x As Double) As String
    F6 = Format(x, "0.000000")
End Function

' Replaces characters Windows doesn't allow in file names; never returns empty
Function SafeName(ByVal s As String) As String
    Dim bad As Variant, k As Long
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For k = 0 To UBound(bad)
        s = Replace(s, bad(k), "_")
    Next k
    s = Trim$(s)
    Do While Right$(s, 1) = "."
        s = Left$(s, Len(s) - 1)
    Loop
    If s = "" Then s = "unnamed"
    SafeName = s
End Function

' Creates the folder (and any missing parent folders)
Sub EnsureFolder(ByVal path As String)
    Dim parts() As String, k As Long, acc As String
    parts = Split(path, "\")
    acc = parts(0)
    For k = 1 To UBound(parts)
        If parts(k) <> "" Then
            acc = acc & "\" & parts(k)
            If Dir(acc, vbDirectory) = "" Then MkDir acc
        End If
    Next k
End Sub

Function DistToPlane(p As Variant, o() As Double, n() As Double) As Double
    DistToPlane = (p(0) - o(0)) * n(0) + (p(1) - o(1)) * n(1) + (p(2) - o(2)) * n(2)
End Function

' Plane origin = transformed (0,0,0); plane normal = transformed (0,0,1)
Sub PlaneFromXform(xf As SldWorks.MathTransform, o() As Double, n() As Double)
    Dim p0(2) As Double, z(2) As Double, a As Variant, k As Long
    Dim mp As SldWorks.MathPoint, mv As SldWorks.MathVector
    z(2) = 1#
    Set mp = swMath.CreatePoint(p0)
    a = mp.MultiplyTransform(xf).ArrayData
    For k = 0 To 2: o(k) = a(k): Next k
    Set mv = swMath.CreateVector(z)
    a = mv.MultiplyTransform(xf).ArrayData
    For k = 0 To 2: n(k) = a(k): Next k
End Sub

' Reference can be: a 2D sketch (uses its sketch plane), a reference plane, or a flat face
Function GetPlane(sm As SldWorks.SelectionMgr, idx As Long, o() As Double, n() As Double) As Boolean
    Dim obj As Object, a As Variant, L As Double, nm As String, k As Long
    Dim sk As SldWorks.Sketch, rp As SldWorks.RefPlane, sf As SldWorks.Surface

    On Error GoTo bad
    Set obj = sm.GetSelectedObject6(idx, -1)
    If obj Is Nothing Then GoTo bad

    If TypeOf obj Is SldWorks.Feature Then
        nm = obj.GetTypeName2
        If nm = "ProfileFeature" Then
            Set sk = obj.GetSpecificFeature2
            PlaneFromXform sk.ModelToSketchTransform.Inverse, o, n
        ElseIf nm = "RefPlane" Then
            Set rp = obj.GetSpecificFeature2
            PlaneFromXform rp.Transform, o, n
        Else
            GoTo bad
        End If
    ElseIf TypeOf obj Is SldWorks.RefPlane Then
        PlaneFromXform obj.Transform, o, n
    ElseIf TypeOf obj Is SldWorks.Face2 Then
        Set sf = obj.GetSurface
        If Not sf.IsPlane Then
            nm = "non-flat face"
            GoTo bad
        End If
        a = sf.PlaneParams
        For k = 0 To 2
            n(k) = a(k)
            o(k) = a(3 + k)
        Next k
    Else
        GoTo bad
    End If

    L = Sqr(n(0) ^ 2 + n(1) ^ 2 + n(2) ^ 2)
    If L = 0 Then GoTo bad
    For k = 0 To 2: n(k) = n(k) / L: Next k
    GetPlane = True
    Exit Function

bad:
    MsgBox "Selection " & idx & " can't be used as a reference. Selection type = " & _
           sm.GetSelectedObjectType3(idx, -1) & IIf(nm <> "", ", feature type = " & nm, "") & _
           ". Use a 2D sketch, a reference plane, or a flat face (not a 3D sketch)."
End Function
