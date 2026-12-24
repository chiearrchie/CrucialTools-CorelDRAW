Option Explicit

' Entry point untuk tombol toolbar Crucial Tools
Public Sub AutoPowerClipSelected()
    RunDirect
End Sub

Private Sub RunDirect()
    Dim placed As Long
    Dim totalImgs As Long
    Dim totalObjs As Long
    Dim pairCount As Long

    On Error GoTo ErrH
    pairCount = CountPowerClipPairs(totalImgs, totalObjs)
    If pairCount <= 0 Then
        MsgBox "Tidak ada pasangan foto-container yang cocok." & vbCrLf & _
               "Pilih foto (bitmap) dan wadah (shape) sekaligus." & vbCrLf & _
               "(Terdeteksi: Gambar=" & CStr(totalImgs) & ", Objek lain=" & CStr(totalObjs) & ")", vbExclamation, "Super PowerClip"
        Exit Sub
    End If

    placed = ExecuteAutoPowerClip()
    MsgBox "Selesai! " & CStr(placed) & " gambar telah dimasukkan ke wadah." & vbCrLf & _
           "(Gambar: " & CStr(totalImgs) & ", Objek/Wadah: " & CStr(totalObjs) & ", Pasangan: " & CStr(pairCount) & ")", vbInformation, "Super PowerClip"
    Exit Sub
ErrH:
    MsgBox "Error AutoPowerClip: " & Err.Description & " (code " & Err.Number & ")", vbExclamation, "Super PowerClip"
End Sub

Public Function CountPowerClipPairs(ByRef imgCount As Long, ByRef objCount As Long) As Long
    Dim sr As ShapeRange
    Dim n As Long
    Dim sh() As Shape
    Dim zOrder() As Long
    Dim isImg() As Boolean

    imgCount = 0
    objCount = 0

    On Error Resume Next
    Set sr = ActiveSelectionRange
    On Error GoTo 0

    If sr Is Nothing Then
        CountPowerClipPairs = 0
        Exit Function
    End If

    n = sr.Count
    If n < 2 Then
        Dim k As Long
        For k = 1 To n
            If IsImageShape(sr.Item(k)) Then imgCount = imgCount + 1 Else objCount = objCount + 1
        Next k
        CountPowerClipPairs = 0
        Exit Function
    End If

    BuildShapeData sr, sh, zOrder, isImg, imgCount, objCount
    CountPowerClipPairs = CountPairsFromData(sh, zOrder, isImg, n, imgCount, objCount)
End Function

Public Function ExecuteAutoPowerClip() As Long
    Dim sr As ShapeRange
    Dim n As Long
    Dim i As Long, k As Long
    Dim placed As Long
    Dim sh() As Shape
    Dim zOrder() As Long
    Dim isImg() As Boolean
    Dim containerOf() As Long
    Dim isContainer() As Boolean
    Dim imgCount As Long
    Dim objCount As Long
    Dim validPairs As Long

    On Error GoTo ErrH

    Set sr = ActiveSelectionRange
    If sr Is Nothing Then
        MsgBox "Pilih minimal 2 objek: [objek isi] dan [container].", vbExclamation
        ExecuteAutoPowerClip = 0
        Exit Function
    End If
    If sr.Count < 2 Then
        MsgBox "Pilih minimal 2 objek: [objek isi] dan [container].", vbExclamation
        ExecuteAutoPowerClip = 0
        Exit Function
    End If

    n = sr.Count
    BuildShapeData sr, sh, zOrder, isImg, imgCount, objCount
    ReDim containerOf(1 To n)
    ReDim isContainer(1 To n)

    ResolvePairs sh, zOrder, isImg, n, imgCount, objCount, containerOf, isContainer, validPairs

    placed = 0
    For i = 1 To n
        If containerOf(i) > 0 And Not isContainer(i) Then
            FitAndPowerClip sh(i), sh(containerOf(i))
            placed = placed + 1
        End If
    Next i

    If placed = 0 Then
        MsgBox "Tidak ada pasangan objek-container yang cocok.", vbExclamation
    End If

    ExecuteAutoPowerClip = placed
    Exit Function

ErrH:
    MsgBox "Gagal PowerClip: " & Err.Description & " (code " & Err.Number & ")", vbExclamation
    ExecuteAutoPowerClip = placed
End Function

Private Sub BuildShapeData(ByVal sr As ShapeRange, ByRef sh() As Shape, ByRef zOrder() As Long, ByRef isImg() As Boolean, ByRef imgCount As Long, ByRef objCount As Long)
    Dim i As Long, n As Long
    n = sr.Count
    ReDim sh(1 To n)
    ReDim zOrder(1 To n)
    ReDim isImg(1 To n)
    imgCount = 0
    objCount = 0
    For i = 1 To n
        Set sh(i) = sr.Item(i)
        zOrder(i) = GetZOrder(sh(i))
        isImg(i) = IsImageShape(sh(i))
        If isImg(i) Then
            imgCount = imgCount + 1
        Else
            objCount = objCount + 1
        End If
    Next i
End Sub

Private Function CountPairsFromData(ByRef sh() As Shape, ByRef zOrder() As Long, ByRef isImg() As Boolean, ByVal n As Long, ByVal imgCount As Long, ByVal objCount As Long) As Long
    Dim containerOf() As Long
    Dim isContainer() As Boolean
    Dim validPairs As Long
    ReDim containerOf(1 To n)
    ReDim isContainer(1 To n)
    ResolvePairs sh, zOrder, isImg, n, imgCount, objCount, containerOf, isContainer, validPairs
    CountPairsFromData = validPairs
End Function

Private Sub ResolvePairs(ByRef sh() As Shape, ByRef zOrder() As Long, ByRef isImg() As Boolean, ByVal n As Long, ByVal imgCount As Long, ByVal objCount As Long, ByRef containerOf() As Long, ByRef isContainer() As Boolean, ByRef validPairs As Long)
    Dim i As Long, j As Long

    For i = 1 To n
        containerOf(i) = 0
        isContainer(i) = False
    Next i
    validPairs = 0

    ' MODE UTAMA: foto(bitmap) + wadah(shape non-bitmap)
    ' Pasangkan 1-1 berdasarkan urutan objek (z-order), TANPA harus ditata di atas wadah.
    If imgCount > 0 And objCount > 0 Then
        Dim contentIdx() As Long
        Dim containerIdx() As Long
        ReDim contentIdx(1 To imgCount)
        ReDim containerIdx(1 To objCount)

        Dim ci As Long, oi As Long
        ci = 0
        oi = 0
        For i = 1 To n
            If isImg(i) Then
                ci = ci + 1
                contentIdx(ci) = i
            Else
                oi = oi + 1
                containerIdx(oi) = i
            End If
        Next i

        SortByZOrder contentIdx, zOrder, 1, imgCount
        SortByZOrder containerIdx, zOrder, 1, objCount

        Dim pairs As Long
        pairs = imgCount
        If objCount < pairs Then pairs = objCount

        For i = 1 To pairs
            containerOf(contentIdx(i)) = containerIdx(i)
            isContainer(containerIdx(i)) = True
            validPairs = validPairs + 1
        Next i
        Exit Sub
    End If

    ' MODE FALLBACK (semua shape sejenis, bukan bitmap+shape): pasang berdasarkan
    ' pusat content di dalam bbox container + container di belakang content.
    For i = 1 To n
        Dim bestJ As Long
        Dim bestArea As Double
        bestJ = 0
        bestArea = 1E+99

        For j = 1 To n
            If i <> j Then
                If zOrder(j) > zOrder(i) Then
                    Dim cx As Double, cy As Double
                    Dim bx As Double, by As Double, bw As Double, bh As Double
                    cx = sh(i).CenterX
                    cy = sh(i).CenterY
                    sh(j).GetBoundingBox bx, by, bw, bh, False
                    If cx >= bx And cx <= (bx + bw) And cy >= by And cy <= (by + bh) Then
                        Dim area As Double
                        area = Abs(bw * bh)
                        If bestJ = 0 Or area < bestArea Then
                            bestJ = j
                            bestArea = area
                        End If
                    End If
                End If
            End If
        Next j

        If bestJ > 0 Then
            containerOf(i) = bestJ
            isContainer(bestJ) = True
        End If
    Next i

    For i = 1 To n
        If containerOf(i) > 0 And Not isContainer(i) Then validPairs = validPairs + 1
    Next i

    If validPairs = 0 Then
        Dim targetIdx As Long
        targetIdx = 0
        For i = 1 To n
            If zOrder(i) > 0 Then
                If targetIdx = 0 Or zOrder(i) > zOrder(targetIdx) Then targetIdx = i
            End If
        Next i
        If targetIdx > 0 Then
            For i = 1 To n
                If i <> targetIdx Then validPairs = validPairs + 1
            Next i
        End If
    End If
End Sub

Private Sub SortByZOrder(ByRef idx() As Long, ByRef zOrder() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, tmp As Long
    For i = lo To hi - 1
        For j = i + 1 To hi
            If zOrder(idx(j)) < zOrder(idx(i)) Then
                tmp = idx(i)
                idx(i) = idx(j)
                idx(j) = tmp
            End If
        Next j
    Next i
End Sub

Private Function GetZOrder(ByVal s As Shape) As Long
    Dim i As Long
    Dim pg As Page
    On Error Resume Next
    Set pg = s.Page
    If pg Is Nothing Then Set pg = ActivePage
    GetZOrder = 0
    For i = 1 To pg.Shapes.Count
        If pg.Shapes.Item(i).StaticID = s.StaticID Then
            GetZOrder = i
            Exit Function
        End If
    Next i
    On Error GoTo 0
End Function

Private Function IsImageShape(ByVal s As Shape) As Boolean
    On Error Resume Next
    IsImageShape = False
    If s.Type = cdrBitmapShape Then
        IsImageShape = True
        Exit Function
    End If
    If Err.Number <> 0 Then
        Err.Clear
        IsImageShape = False
    End If
    On Error GoTo 0
End Function

Private Sub FitAndPowerClip(ByVal content As Shape, ByVal container As Shape)
    Dim cw As Double, ch As Double, w As Double, h As Double
    Dim ccx As Double, ccy As Double
    Dim s1 As Double, s2 As Double, sc As Double
    Dim arContent As Double, arContainer As Double

    On Error GoTo ErrH

    cw = container.SizeWidth
    ch = container.SizeHeight
    ccx = container.CenterX
    ccy = container.CenterY
    w = content.SizeWidth
    h = content.SizeHeight

    If w <= 0 Or h <= 0 Or cw <= 0 Or ch <= 0 Then
        content.AddToPowerClip container, cdrTrue
        Exit Sub
    End If

    ' Auto-rotate 90 deg when orientation differs (landscape vs portrait)
    ' so the photo fills the container with less crop.
    arContent = w / h
    arContainer = cw / ch
    If (arContent - 1#) * (arContainer - 1#) < -0.01 Then
        content.Rotate 90#
        w = content.SizeWidth
        h = content.SizeHeight
    End If

    s1 = cw / w
    s2 = ch / h
    If s1 > s2 Then sc = s1 Else sc = s2

    content.Stretch sc, sc
    content.SetPositionEx cdrCenter, ccx, ccy
    content.AddToPowerClip container, cdrFalse
    Exit Sub
ErrH:
    On Error Resume Next
    content.AddToPowerClip container, cdrFalse
End Sub