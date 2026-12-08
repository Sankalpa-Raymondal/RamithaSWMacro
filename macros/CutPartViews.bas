Attribute VB_Name = "CutPartViews1"
' CutPartViews - SOLIDWORKS drawing macro
'
' Puts a view of every cut part of a multibody part on the drawing, so the welder can see
' each piece that is welded together.
'   1. Reads the part shown on the drawing. Every cut-list item (sheet metal or weldment)
'      is one cut part; identical bodies are one item with a quantity. A plain multibody
'      part without a cut list gets one picture per solid body.
'   2. For each cut part it adds a view that shows only that body, with hidden lines
'      removed, named "Cut Part 1", "Cut Part 2", ...:
'        sheet metal: the FLAT PATTERN of the body (with its bend lines and bend notes);
'        anything else (weldment members, plain bodies): an isometric view.
'      For a sheet metal body that has no flat pattern configuration yet, SOLIDWORKS adds
'      one to the part (as it does when you make the flat pattern view by hand).
'   3. Each view gets a label that belongs to the view (moves with it):
'        CUT PART 1
'        QTY: 2
'        SCALE 1:3      (only when the view is not at the sheet scale)
'      Century Gothic 13 pt, black, on the "Text" layer.
'   4. The views go into empty space on the current sheet, away from the other views,
'      notes and title block. If they don't fit, a smaller scale is used for all of them;
'      if they still don't fit, they are put beside the sheet for you to place.
' Run it again to rebuild the pictures: it asks before replacing the old "Cut Part" views.
' Works on the current sheet. The drawing is not saved.

Option Explicit

Const TITLE As String = "Cut Part Views"
Const FONT_NAME As String = "Century Gothic"
Const FONT_PTS As Double = 13
Const LAYER_NAME As String = "Text"
Const VIEW_PREFIX As String = "Cut Part "
Const EDGE As Double = 12          ' mm: sheet border, when the sheet format has no border lines
Const GAP As Double = 6            ' mm: space kept around views and notes
Const LINE_H As Double = 5.5       ' mm: height of one label line

Dim swApp As Object, swModel As Object, swPart As Object
Dim bx0 As Double, by0 As Double, bx1 As Double, by1 As Double   ' inside of the border (mm)
Dim obX0() As Double, obY0() As Double, obX1() As Double, obY1() As Double, nob As Long

Sub main()
    On Error GoTo failed
    Set swApp = Application.SldWorks
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Open a drawing first.", vbExclamation, TITLE: Exit Sub
    End If
    If swModel.GetType <> 3 Then
        MsgBox "The active document is not a drawing.", vbExclamation, TITLE: Exit Sub
    End If

    ' ---- old cut part views: replace them? ----
    Dim v As Object, old() As String, nold As Long, i As Long
    ReDim old(0)
    Set v = swModel.GetFirstView.GetNextView
    Do While Not v Is Nothing
        If Left(v.Name, Len(VIEW_PREFIX)) = VIEW_PREFIX Then
            ReDim Preserve old(nold): old(nold) = v.Name: nold = nold + 1
        End If
        Set v = v.GetNextView
    Loop
    If nold > 0 Then
        If MsgBox("This sheet already has " & nold & " cut part view(s)." & vbCrLf & _
                  "Delete them and make new ones?", vbYesNo + vbQuestion, TITLE) <> vbYes Then Exit Sub
        For i = 0 To nold - 1
            swModel.ClearSelection2 True
            If swModel.Extension.SelectByID2(old(i), "DRAWINGVIEW", 0, 0, 0, False, 0, Nothing, 0) Then
                swModel.EditDelete
            End If
        Next i
        swModel.ClearSelection2 True
    End If

    ' ---- the part shown on the drawing, and a (folded) view of it to pick bodies in ----
    Dim baseView As Object
    Set swPart = Nothing
    Set v = swModel.GetFirstView.GetNextView
    Do While Not v Is Nothing
        If Not v.ReferencedDocument Is Nothing Then
            If swPart Is Nothing Then Set swPart = v.ReferencedDocument
            If Not v.IsFlatPatternView Then Set baseView = v: Exit Do
        End If
        Set v = v.GetNextView
    Loop
    If swPart Is Nothing Then
        MsgBox "No part found: add a view of the part to the drawing first.", vbExclamation, TITLE: Exit Sub
    End If
    If swPart.GetType <> 1 Then
        MsgBox "The drawing shows an assembly. This macro works on a multibody part " & _
               "(weldment or sheet metal).", vbExclamation, TITLE: Exit Sub
    End If

    ' ---- cut parts: one body to show + quantity ----
    Dim body() As Object, qty() As Long, desc() As String, n As Long
    n = CutParts(body, qty, desc)
    If n = 0 Then
        MsgBox "The part " & swPart.GetTitle & " has no solid bodies.", vbExclamation, TITLE: Exit Sub
    End If

    ' ---- sheet ----
    Dim sp As Variant, sw As Double, sh As Double, sheetScale As Double
    sp = swModel.GetCurrentSheet.GetProperties2
    sheetScale = sp(2) / sp(3)
    sw = sp(5) * 1000: sh = sp(6) * 1000
    FindBorder sw, sh, sheetScale
    CollectObstacles sw, sh

    ' ---- one view per cut part, made beside the sheet ----
    Dim vw() As Object, w0() As Double, h0() As Double, nl() As Long, o As Variant, arr(0) As Object
    Dim ox() As Double, oy() As Double, flat() As Boolean, sd As Object, x As Double
    ReDim vw(n - 1): ReDim w0(n - 1): ReDim h0(n - 1): ReDim nl(n - 1)
    ReDim ox(n - 1): ReDim oy(n - 1): ReDim flat(n - 1)
    For i = 0 To n - 1
        x = (sw + 100 + i * 150) / 1000
        Set vw(i) = Nothing
        If body(i).IsSheetMetal And Not baseView Is Nothing Then
            ' flat pattern of this body: select the body in a folded view first, as in the UI
            swModel.ClearSelection2 True
            Set sd = swModel.SelectionManager.CreateSelectData
            Set sd.View = baseView
            body(i).Select2 False, sd
            Set vw(i) = swModel.CreateFlatPatternViewFromModelView3(swPart.GetPathName, "", x, sh / 2000, 0, False, False)
            swModel.ClearSelection2 True
            flat(i) = Not vw(i) Is Nothing
        End If
        If vw(i) Is Nothing Then
            Set vw(i) = swModel.CreateDrawViewFromModelView3(swPart.GetPathName, "*Isometric", x, sh / 2000, 0)
            If vw(i) Is Nothing Then
                MsgBox "Could not make a view of " & swPart.GetTitle & ".", vbExclamation, TITLE: Exit Sub
            End If
            Set arr(0) = body(i)
            vw(i).Bodies = arr
        End If
        vw(i).SetDisplayMode3 False, 2, False, False      ' hidden lines removed
        vw(i).UseSheetScale = True
        vw(i).SetName2 VIEW_PREFIX & (i + 1)
    Next i
    swModel.ForceRebuild3 False
    ' size of each view including its bend notes; ox, oy = outline centre - box centre (mm)
    Dim bb As Variant
    For i = 0 To n - 1
        bb = ViewBox(vw(i))
        o = vw(i).GetOutline
        w0(i) = bb(2) - bb(0): h0(i) = bb(3) - bb(1)
        ox(i) = (o(0) + o(2)) * 500 - (bb(0) + bb(2)) / 2
        oy(i) = (o(1) + o(3)) * 500 - (bb(1) + bb(3)) / 2
    Next i

    ' ---- find room: the sheet scale first, then smaller scales ----
    Dim scales As Variant, k As Long, f As Double, px() As Double, py() As Double, fits As Boolean
    Dim usedScale As Double, lines As Long
    scales = Array(1, 2, 2.5, 3, 4, 5, 6, 8, 10, 15, 20, 25, 50, 100)
    ReDim px(n - 1): ReDim py(n - 1)
    For k = 0 To UBound(scales)
        If 1 / scales(k) <= sheetScale + 0.000001 Then
            usedScale = 1 / scales(k)
            f = usedScale / sheetScale
            For i = 0 To n - 1
                nl(i) = IIf(Abs(usedScale - sheetScale) > 0.000001, 3, 2)
            Next i
            fits = PlaceAll(n, w0, h0, nl, f, sw, sh, px, py)
            If fits Then Exit For
        End If
    Next k

    ' ---- scale and move the views ----
    Dim cx As Double, cy As Double, pos As Variant, pt(1) As Double, sr(1) As Double
    If fits Then
        For i = 0 To n - 1
            If Abs(usedScale - sheetScale) > 0.000001 Then
                vw(i).UseSheetScale = False
                sr(0) = 1: sr(1) = 1 / usedScale
                vw(i).ScaleRatio = sr                            ' needs a Double array
            End If
            o = vw(i).GetOutline: pos = vw(i).Position
            cx = (o(0) + o(2)) / 2: cy = (o(1) + o(3)) / 2       ' outline centre (m)
            ' px, py = bottom-left of the view's box (mm)
            pt(0) = pos(0) - cx + (px(i) + w0(i) * f / 2 + ox(i) * f) / 1000
            pt(1) = pos(1) - cy + (py(i) + h0(i) * f / 2 + oy(i) * f) / 1000
            vw(i).Position = pt                                  ' needs a Double array
        Next i
    End If                                                       ' else: left beside the sheet
    swModel.GraphicsRedraw2

    ' ---- labels ----
    Dim report As String, lbl As String
    For i = 0 To n - 1
        lbl = "CUT PART " & (i + 1) & vbCrLf & "QTY: " & qty(i)
        If Abs(vw(i).ScaleDecimal - sheetScale) > 0.000001 Then lbl = lbl & vbCrLf & ScaleText(vw(i))
        AddLabel vw(i), lbl
        report = report & vbCrLf & "  Cut Part " & (i + 1) & ":  " & desc(i) & "   QTY " & qty(i) & _
                 IIf(flat(i), "   (flat pattern)", "   (isometric)")
    Next i

    swModel.ClearSelection2 True
    swModel.GraphicsRedraw2
    Dim where As String
    If Not fits Then
        where = vbCrLf & vbCrLf & "There was not enough empty space on the sheet, so the views are " & _
                "to the RIGHT of the sheet: drag them where you want them (labels move with them)."
    ElseIf Abs(usedScale - sheetScale) > 0.000001 Then
        where = vbCrLf & vbCrLf & ScaleText(vw(0)) & " was used so the views fit on the sheet."
    End If
    MsgBox n & " cut part view(s) added:" & report & where & vbCrLf & vbCrLf & _
           "Save the drawing to keep them.", vbInformation, TITLE
    Exit Sub
failed:
    MsgBox "Stopped by an error: " & Err.Description & " (" & Err.Number & ")", vbExclamation, TITLE
End Sub

' ---------------------------------------------------------------------------------------
' Cut-list items of the part (top-level cut-list folders with bodies in them). Falls back to
' one item per solid body when there is no cut list. Returns the number of items.
Private Function CutParts(body() As Object, qty() As Long, desc() As String) As Long
    Dim f As Object, bf As Object, bs As Variant, n As Long
    ReDim body(0): ReDim qty(0): ReDim desc(0)
    Set f = swPart.FirstFeature
    Do While Not f Is Nothing
        If f.GetTypeName2 = "CutListFolder" Then
            Set bf = f.GetSpecificFeature2
            If Not bf Is Nothing Then
                If bf.GetBodyCount > 0 Then
                    bs = bf.GetBodies
                    If Not IsEmpty(bs) Then
                        ReDim Preserve body(n): ReDim Preserve qty(n): ReDim Preserve desc(n)
                        Set body(n) = bs(LBound(bs))
                        qty(n) = bf.GetBodyCount
                        desc(n) = f.Name
                        n = n + 1
                    End If
                End If
            End If
        End If
        Set f = f.GetNextFeature
    Loop
    If n = 0 Then
        bs = swPart.GetBodies2(0, True)                   ' visible solid bodies
        If Not IsEmpty(bs) Then
            Dim i As Long
            For i = LBound(bs) To UBound(bs)
                ReDim Preserve body(n): ReDim Preserve qty(n): ReDim Preserve desc(n)
                Set body(n) = bs(i): qty(n) = 1: desc(n) = bs(i).Name
                n = n + 1
            Next i
        End If
    End If
    CutParts = n
End Function

' ---------------------------------------------------------------------------------------
' Everything already on the sheet that the new views must keep clear of (mm):
' views (with room for their dimensions), notes, and the title block.
Private Sub CollectObstacles(sw As Double, sh As Double)
    nob = 0
    ReDim obX0(0): ReDim obY0(0): ReDim obX1(0): ReDim obY1(0)
    Dim v As Object, o As Variant, nt As Object, ex As Variant, p As Variant
    Dim tbX As Double, tbY As Double, hasTb As Boolean, ann As Variant, i As Long

    Set v = swModel.GetFirstView.GetNextView
    Do While Not v Is Nothing
        If Left(v.Name, Len(VIEW_PREFIX)) <> VIEW_PREFIX Then
            o = v.GetOutline
            AddOb o(0) * 1000 - 10, o(1) * 1000 - 10, o(2) * 1000 + 10, o(3) * 1000 + 10
            ann = v.GetAnnotations                         ' dimensions, notes, ... of the view
            If Not IsEmpty(ann) Then
                For i = LBound(ann) To UBound(ann)
                    p = ann(i).GetPosition
                    If Not IsEmpty(p) Then AddOb p(0) * 1000 - 8, p(1) * 1000 - 6, p(0) * 1000 + 8, p(1) * 1000 + 6
                Next i
            End If
        End If
        Set v = v.GetNextView
    Loop

    ' notes on the sheet (and in the sheet format); the title block = the notes in the lower
    ' part of the sheet that are inside the border
    tbX = sw: tbY = 0
    Set nt = swModel.GetFirstView.GetFirstNote
    Do While Not nt Is Nothing
        p = nt.GetTextPoint2
        If Not IsEmpty(p) Then
            ex = nt.GetExtent
            If Not IsEmpty(ex) Then
                AddOb ex(0) * 1000, ex(1) * 1000, ex(3) * 1000, ex(4) * 1000
            Else
                AddOb p(0) * 1000 - 10, p(1) * 1000 - 6, p(0) * 1000 + 10, p(1) * 1000 + 2
            End If
            If p(1) * 1000 < sh * 0.45 And p(1) * 1000 > by0 And p(0) * 1000 > bx0 And p(0) * 1000 < bx1 Then
                hasTb = True
                If p(0) * 1000 < tbX Then tbX = p(0) * 1000
                If p(1) * 1000 > tbY Then tbY = p(1) * 1000
            End If
        End If
        Set nt = nt.GetNext
    Loop
    If hasTb Then AddOb tbX - 4, 0, sw, tbY + 6
End Sub

' Inside of the sheet border (mm): the innermost lines of the sheet format that run along most
' of the sheet, plus 3 mm.
' Sheet format lines come in sheet units divided by the sheet scale.
Private Sub FindBorder(sw As Double, sh As Double, sheetScale As Double)
    bx0 = EDGE: by0 = EDGE: bx1 = sw - EDGE: by1 = sh - EDGE
    Dim ln As Variant, i As Long, x1 As Double, y1 As Double, x2 As Double, y2 As Double
    Dim l0 As Double, r0 As Double, b0 As Double, t0 As Double
    l0 = -1: r0 = sw + 1: b0 = -1: t0 = sh + 1
    On Error Resume Next
    ln = swModel.GetFirstView.GetLines4(1)
    On Error GoTo 0
    If IsEmpty(ln) Then Exit Sub
    For i = LBound(ln) To UBound(ln) - 11 Step 12           ' 12 numbers per line, ends at 6..11
        x1 = ln(i + 6) * sheetScale * 1000: y1 = ln(i + 7) * sheetScale * 1000
        x2 = ln(i + 9) * sheetScale * 1000: y2 = ln(i + 10) * sheetScale * 1000
        If Abs(x1 - x2) < 0.1 And Abs(y1 - y2) > sh * 0.75 Then         ' long vertical line
            If x1 < sw / 2 And x1 > l0 Then l0 = x1
            If x1 > sw / 2 And x1 < r0 Then r0 = x1
        ElseIf Abs(y1 - y2) < 0.1 And Abs(x1 - x2) > sw * 0.75 Then     ' long horizontal line (not the title block's)
            If y1 < sh / 2 And y1 > b0 Then b0 = y1
            If y1 > sh / 2 And y1 < t0 Then t0 = y1
        End If
    Next i
    If l0 >= 0 Then bx0 = l0 + 3
    If r0 <= sw Then bx1 = r0 - 3
    If b0 >= 0 Then by0 = b0 + 3
    If t0 <= sh Then by1 = t0 - 3
End Sub

Private Sub AddOb(x0 As Double, y0 As Double, x1 As Double, y1 As Double)
    ReDim Preserve obX0(nob): ReDim Preserve obY0(nob): ReDim Preserve obX1(nob): ReDim Preserve obY1(nob)
    obX0(nob) = x0: obY0(nob) = y0: obX1(nob) = x1: obY1(nob) = y1
    nob = nob + 1
End Sub

' Places every view (size w0*f x h0*f, label above it) in empty space, scanning from the top
' left of the sheet. px, py = bottom-left of each view (mm). False if one does not fit.
Private Function PlaceAll(n As Long, w0() As Double, h0() As Double, nl() As Long, f As Double, _
                          sw As Double, sh As Double, px() As Double, py() As Double) As Boolean
    Dim keep As Long, i As Long, w As Double, h As Double, lh As Double, x As Double, y As Double, ok As Boolean
    keep = nob
    For i = 0 To n - 1
        w = w0(i) * f: h = h0(i) * f: lh = nl(i) * LINE_H + 4
        ok = False
        y = by1 - lh - h
        Do While y >= by0 And Not ok
            x = bx0
            Do While x + w <= bx1 And Not ok
                If Free(x - GAP, y - GAP, x + w + GAP, y + h + lh + GAP) Then
                    ok = True
                Else
                    x = x + 2
                End If
            Loop
            If Not ok Then y = y - 2
        Loop
        If Not ok Then
            nob = keep: PlaceAll = False: Exit Function
        End If
        px(i) = x: py(i) = y
        AddOb x, y, x + w, y + h + lh                      ' the next view keeps clear of this one
    Next i
    nob = keep
    PlaceAll = True
End Function

Private Function Free(x0 As Double, y0 As Double, x1 As Double, y1 As Double) As Boolean
    Dim i As Long
    For i = 0 To nob - 1
        If x0 < obX1(i) And x1 > obX0(i) And y0 < obY1(i) And y1 > obY0(i) Then Exit Function
    Next i
    Free = True
End Function

' ---------------------------------------------------------------------------------------
' Label centred above the view; it belongs to the view, so it moves with it.
Private Sub AddLabel(v As Object, txt As String)
    Dim o As Variant, bb As Variant, lines As Long
    o = v.GetOutline
    bb = ViewBox(v)                                 ' above the bend notes too (mm)
    lines = UBound(Split(txt, vbCrLf)) + 1
    swModel.ClearSelection2 True
    swModel.ActivateView v.Name
    Dim nt As Object, a As Object, tf As Object
    Set nt = swModel.InsertNote(txt)
    If nt Is Nothing Then Exit Sub
    Set a = nt.GetAnnotation
    Set tf = a.GetTextFormat(0)
    tf.TypeFaceName = FONT_NAME
    tf.CharHeightInPts = FONT_PTS
    a.SetTextFormat 0, False, tf
    nt.SetTextJustification 2                       ' centred
    On Error Resume Next
    If Not swModel.GetLayerManager.GetLayer(LAYER_NAME) Is Nothing Then a.Layer = LAYER_NAME
    a.Color = 0
    On Error GoTo 0
    ' note position = top centre of the text
    a.SetPosition2 (o(0) + o(2)) / 2, (bb(3) + 3 + lines * LINE_H) / 1000, 0
    swModel.ClearSelection2 True
End Sub

' Box around a view and the notes it owns (bend notes), in sheet mm: x0, y0, x1, y1
Private Function ViewBox(v As Object) As Variant
    Dim o As Variant, b(3) As Double, nt As Object, ex As Variant
    o = v.GetOutline
    b(0) = o(0) * 1000: b(1) = o(1) * 1000: b(2) = o(2) * 1000: b(3) = o(3) * 1000
    Set nt = v.GetFirstNote
    Do While Not nt Is Nothing
        ex = nt.GetExtent
        If Not IsEmpty(ex) Then
            If ex(0) * 1000 < b(0) Then b(0) = ex(0) * 1000
            If ex(1) * 1000 < b(1) Then b(1) = ex(1) * 1000
            If ex(3) * 1000 > b(2) Then b(2) = ex(3) * 1000
            If ex(4) * 1000 > b(3) Then b(3) = ex(4) * 1000
        End If
        Set nt = nt.GetNext
    Loop
    ViewBox = b
End Function

Private Function ScaleText(v As Object) As String
    Dim r As Variant
    r = v.ScaleRatio
    ScaleText = "SCALE " & NumText(r(0)) & ":" & NumText(r(1))
End Function

Private Function NumText(x As Variant) As String
    If Abs(x - Round(x)) < 0.000001 Then NumText = CStr(Round(x)) Else NumText = CStr(x)
End Function
