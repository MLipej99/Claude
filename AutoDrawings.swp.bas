Attribute VB_Name = "AutoDrawings"
'===============================================================================
' AutoDrawings - SolidWorks 2022 makro
'-------------------------------------------------------------------------------
' Iz aktivnog assemblya generira jedan SLDDRW dokument koji za svaki jedinstveni
' part i podsklop sadrzi zaseban sheet sa:
'   - 3 osnovna pogleda: Front, Top, Right
'   - Isometric pogled
'   - Flat Pattern pogled (samo ako je part sheet metal)
' Svaki "ravni" pogled dobiva sirinu i visinu kao kote (preko bounding boxa
' pogleda), a sheet scale se prilagodi tako da pogledi popune A4 list.
'
' Koristenje:
'   1. Otvori glavni assembly u SolidWorks 2022.
'   2. Tools > Macro > New... i spremi prazan makro npr. AutoDrawings.swp
'   3. U editoru: File > Import File... ucitaj ovaj .bas u modul
'      (ili kopiraj cijeli sadrzaj u prazan modul).
'   4. F5 / Run > Sub main.
'
' Izlaz: "<assembly>_Drawings.SLDDRW" pored fajla assemblya.
'===============================================================================
Option Explicit

Dim swApp                       As SldWorks.SldWorks
Dim processedFiles              As Object   ' Scripting.Dictionary za dedup

' --- A4 list u metrima (SolidWorks API koristi SI) ---
Const SHEET_W                   As Double = 0.297
Const SHEET_H                   As Double = 0.21
Const MARGIN                    As Double = 0.015

'===============================================================================
Sub main()
    Set swApp = Application.SldWorks

    Dim swModel As ModelDoc2
    Set swModel = swApp.ActiveDoc
    If swModel Is Nothing Then
        MsgBox "Nema otvorenog dokumenta.", vbExclamation
        Exit Sub
    End If
    If swModel.GetType <> swDocASSEMBLY Then
        MsgBox "Aktivni dokument mora biti assembly (.SLDASM).", vbExclamation
        Exit Sub
    End If

    Dim assemblyPath As String
    assemblyPath = swModel.GetPathName
    If Len(assemblyPath) = 0 Then
        MsgBox "Spremi assembly prije pokretanja makroa.", vbExclamation
        Exit Sub
    End If

    Set processedFiles = CreateObject("Scripting.Dictionary")

    Dim items As Collection
    Set items = New Collection

    ' top-level assembly ide na prvi sheet
    AddItem items, assemblyPath, True
    CollectComponents swModel, items

    ' --- novi drawing dokument ---
    Dim drwTemplate As String
    drwTemplate = swApp.GetUserPreferenceStringValue(swDefaultTemplateDrawing)
    If Len(drwTemplate) = 0 Then
        MsgBox "Nije postavljen drawing template (Tools > Options > File Locations).", vbExclamation
        Exit Sub
    End If

    Dim swDrwModel As ModelDoc2
    Set swDrwModel = swApp.NewDocument(drwTemplate, swDwgPaperA4size, SHEET_W, SHEET_H)
    If swDrwModel Is Nothing Then
        MsgBox "Neuspjelo kreiranje drawing dokumenta.", vbCritical
        Exit Sub
    End If

    Dim swDraw As DrawingDoc
    Set swDraw = swDrwModel

    ' --- redom kroz stavke ---
    Dim isFirstSheet As Boolean
    isFirstSheet = True

    Dim it As Variant
    For Each it In items
        ProcessItem swDraw, CStr(it("path")), CBool(it("isAsm")), isFirstSheet
        isFirstSheet = False
    Next it

    ' --- spremi ---
    Dim savePath As String
    savePath = Left$(assemblyPath, InStrRev(assemblyPath, ".") - 1) & "_Drawings.SLDDRW"
    swDrwModel.SaveAs3 savePath, 0, 0

    MsgBox "Generirano " & items.Count & " sheet-ova." & vbCrLf & _
           "Spremljeno: " & savePath, vbInformation
End Sub

'===============================================================================
' Rekurzivno (False = sve razine) prikupi unique part/subassembly fajlove.
'===============================================================================
Sub CollectComponents(swAsmModel As ModelDoc2, ByRef items As Collection)
    Dim swAsm As AssemblyDoc
    Set swAsm = swAsmModel

    Dim vComps As Variant
    vComps = swAsm.GetComponents(False)
    If IsEmpty(vComps) Then Exit Sub

    Dim i As Long
    For i = 0 To UBound(vComps)
        Dim swComp As Component2
        Set swComp = vComps(i)
        If swComp Is Nothing Then GoTo NextI
        If swComp.IsSuppressed Then GoTo NextI
        If swComp.ExcludeFromBOM Then GoTo NextI

        Dim mdl As ModelDoc2
        Set mdl = swComp.GetModelDoc2
        If mdl Is Nothing Then GoTo NextI

        Dim p As String
        p = mdl.GetPathName
        If Len(p) = 0 Then GoTo NextI

        AddItem items, p, (mdl.GetType = swDocASSEMBLY)
NextI:
    Next i
End Sub

'-------------------------------------------------------------------------------
Sub AddItem(ByRef items As Collection, ByVal path As String, ByVal isAsm As Boolean)
    Dim key As String
    key = LCase$(path)
    If processedFiles.Exists(key) Then Exit Sub
    processedFiles.Add key, True

    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("path") = path
    d("isAsm") = isAsm
    items.Add d
End Sub

'===============================================================================
' Kreira sheet i sve poglede za jednu komponentu.
'===============================================================================
Sub ProcessItem(swDraw As DrawingDoc, ByVal modelPath As String, _
                ByVal isAsm As Boolean, ByVal isFirstSheet As Boolean)

    Dim swDrwModel As ModelDoc2
    Set swDrwModel = swDraw

    Dim baseName As String
    baseName = GetFileNameNoExt(modelPath)

    Dim sheetName As String
    sheetName = SanitizeName(baseName)

    ' --- sheet ---
    If isFirstSheet Then
        swDraw.GetCurrentSheet.SetName sheetName
    Else
        swDraw.NewSheet4 sheetName, swDwgPaperA4size, swDwgTemplateNone, _
                         1#, 1#, True, "", SHEET_W, SHEET_H, "Default", False
        swDraw.ActivateSheet sheetName
    End If

    ' --- otvori model da view-i mogu povuci geometriju ---
    Dim docType As Long
    If isAsm Then docType = swDocASSEMBLY Else docType = swDocPART
    Dim errs As Long, warns As Long
    Dim mdl As ModelDoc2
    Set mdl = swApp.OpenDoc6(modelPath, docType, swOpenDocOptions_Silent, "", errs, warns)

    ' nazad na drawing
    swApp.ActivateDoc3 swDrwModel.GetTitle, False, swDontRebuildActiveDoc, errs

    ' --- privremene pozicije; LayoutAndScale ce ih kasnije premjestiti ---
    Dim tmpX As Double, tmpY As Double
    tmpX = SHEET_W * 0.5
    tmpY = SHEET_H * 0.5

    Dim frontView As view, topView As view, rightView As view
    Dim isoView As view, flatView As view

    Set frontView = swDraw.CreateDrawViewFromModelView3(modelPath, "*Front", tmpX, tmpY, 0#)
    If Not frontView Is Nothing Then frontView.SetName2 baseName & "_FRONT"

    Set topView = swDraw.CreateDrawViewFromModelView3(modelPath, "*Top", tmpX, tmpY + 0.08, 0#)
    If Not topView Is Nothing Then topView.SetName2 baseName & "_TOP"

    Set rightView = swDraw.CreateDrawViewFromModelView3(modelPath, "*Right", tmpX + 0.08, tmpY, 0#)
    If Not rightView Is Nothing Then rightView.SetName2 baseName & "_RIGHT"

    Set isoView = swDraw.CreateDrawViewFromModelView3(modelPath, "*Isometric", _
                  SHEET_W * 0.8, SHEET_H * 0.72, 0#)
    If Not isoView Is Nothing Then isoView.SetName2 baseName & "_ISO"

    If (Not isAsm) And IsSheetMetal(mdl) Then
        Set flatView = swDraw.CreateFlatPatternViewFromModelView3( _
                       modelPath, "", SHEET_W * 0.8, SHEET_H * 0.28, 0#, False, False)
        If Not flatView Is Nothing Then flatView.SetName2 baseName & "_FLAT"
    End If

    ' --- skaliraj i posloži ---
    LayoutAndScale swDraw, frontView, topView, rightView, isoView, flatView

    ' --- kotiraj poglede (sirina + visina) ---
    DimensionView swDraw, frontView, "Front"
    DimensionView swDraw, topView, "Top"
    DimensionView swDraw, rightView, "Right"
    DimensionView swDraw, flatView, "Flat"
    ' iso pogled namjerno ne kotiramo

    swDrwModel.ForceRebuild3 False
    swDrwModel.GraphicsRedraw2
End Sub

'===============================================================================
' Provjeri sadrzi li part sheet metal feature.
'===============================================================================
Function IsSheetMetal(mdl As ModelDoc2) As Boolean
    IsSheetMetal = False
    If mdl Is Nothing Then Exit Function
    If mdl.GetType <> swDocPART Then Exit Function

    Dim swFeat As Feature
    Set swFeat = mdl.FirstFeature
    Do While Not swFeat Is Nothing
        Dim t As String
        t = swFeat.GetTypeName2
        Select Case t
            Case "SheetMetal", "FlatPattern", "SMBaseFlange", "UiSheetMetal"
                IsSheetMetal = True
                Exit Function
        End Select
        Set swFeat = swFeat.GetNextFeature
    Loop
End Function

'===============================================================================
' Postavi sheet scale i pozicioniraj poglede u L-rasporedu unutar A4 lista.
'===============================================================================
Sub LayoutAndScale(swDraw As DrawingDoc, _
                   frontView As view, topView As view, rightView As view, _
                   isoView As view, flatView As view)

    If frontView Is Nothing Then Exit Sub

    ' Stvarne (model) sirine/visine pogleda u metrima
    Dim fW As Double, fH As Double
    GetModelExtent frontView, fW, fH

    Dim tW As Double, tH As Double
    tW = fW: tH = fH
    If Not topView Is Nothing Then GetModelExtent topView, tW, tH

    Dim rW As Double, rH As Double
    rW = fW: rH = fH
    If Not rightView Is Nothing Then GetModelExtent rightView, rW, rH

    Dim isoW As Double, isoH As Double
    isoW = fW: isoH = fH
    If Not isoView Is Nothing Then GetModelExtent isoView, isoW, isoH

    Dim flW As Double, flH As Double
    flW = 0: flH = 0
    If Not flatView Is Nothing Then GetModelExtent flatView, flW, flH

    ' Lijevi blok (3 standardna pogleda) zauzima ~65% sirine lista
    Dim leftAreaW As Double, leftAreaH As Double
    leftAreaW = SHEET_W * 0.62 - 2 * MARGIN
    leftAreaH = SHEET_H - 2 * MARGIN

    Dim leftTotalW As Double, leftTotalH As Double
    leftTotalW = fW + rW + 0.04
    leftTotalH = fH + tH + 0.04
    If leftTotalW <= 0 Then leftTotalW = 0.001
    If leftTotalH <= 0 Then leftTotalH = 0.001

    Dim sxL As Double, syL As Double
    sxL = leftAreaW / leftTotalW
    syL = leftAreaH / leftTotalH

    ' Desni blok (iso + opcionalno flat) zauzima ~35%
    Dim rightAreaW As Double, rightAreaH As Double
    rightAreaW = SHEET_W * 0.35 - MARGIN
    rightAreaH = SHEET_H - 2 * MARGIN

    Dim rightTotalW As Double, rightTotalH As Double
    rightTotalW = MaxD(isoW, flW)
    If rightTotalW <= 0 Then rightTotalW = 0.001
    rightTotalH = isoH + flH + 0.04
    If rightTotalH <= 0 Then rightTotalH = 0.001

    Dim sxR As Double, syR As Double
    sxR = rightAreaW / rightTotalW
    syR = rightAreaH / rightTotalH

    Dim sheetScale As Double
    sheetScale = MinD(MinD(sxL, syL), MinD(sxR, syR))
    sheetScale = NiceScale(sheetScale)
    If sheetScale <= 0 Then sheetScale = 1#

    ' --- postavi sheet scale ---
    Dim swSheet As sheet
    Set swSheet = swDraw.GetCurrentSheet
    Dim props As Variant
    props = swSheet.GetProperties2
    swSheet.SetProperties2 props(0), props(1), sheetScale, 1#, _
                           props(4), CStr(props(5)), CStr(props(6)), _
                           props(7), props(8)

    ' --- pozicioniraj sve poglede ---
    Dim frontX As Double, frontY As Double
    frontX = MARGIN + (fW * sheetScale) / 2 + 0.02
    frontY = MARGIN + (fH * sheetScale) / 2 + 0.02
    SetViewPos frontView, frontX, frontY

    If Not topView Is Nothing Then
        SetViewPos topView, frontX, frontY + ((fH + tH) * sheetScale) / 2 + 0.015
    End If
    If Not rightView Is Nothing Then
        SetViewPos rightView, frontX + ((fW + rW) * sheetScale) / 2 + 0.015, frontY
    End If

    Dim rightColX As Double
    rightColX = SHEET_W - rightAreaW / 2 - MARGIN

    If Not isoView Is Nothing Then
        SetViewPos isoView, rightColX, SHEET_H - MARGIN - (isoH * sheetScale) / 2 - 0.01
    End If
    If Not flatView Is Nothing Then
        SetViewPos flatView, rightColX, MARGIN + (flH * sheetScale) / 2 + 0.01
    End If
End Sub

'-------------------------------------------------------------------------------
' Vrati stvarne (model) dimenzije pogleda u metrima.
'-------------------------------------------------------------------------------
Sub GetModelExtent(swView As view, ByRef w As Double, ByRef h As Double)
    Dim outline As Variant
    outline = swView.GetOutline   ' u m, u sheet space (uz scale)
    Dim s As Double
    s = GetViewScale(swView)
    If s <= 0 Then s = 1#
    w = (outline(2) - outline(0)) / s
    h = (outline(3) - outline(1)) / s
End Sub

'-------------------------------------------------------------------------------
Sub SetViewPos(swView As view, ByVal x As Double, ByVal y As Double)
    If swView Is Nothing Then Exit Sub
    swView.Position = Array(x, y)
End Sub

'-------------------------------------------------------------------------------
Function GetViewScale(swView As view) As Double
    On Error Resume Next
    GetViewScale = CDbl(swView.ScaleDecimal)
    If Err.Number <> 0 Or GetViewScale <= 0 Then GetViewScale = 1#
    On Error GoTo 0
End Function

'-------------------------------------------------------------------------------
Function MinD(a As Double, b As Double) As Double
    If a < b Then MinD = a Else MinD = b
End Function
Function MaxD(a As Double, b As Double) As Double
    If a > b Then MaxD = a Else MaxD = b
End Function

'-------------------------------------------------------------------------------
' Standardni masinski scale-ovi.
'-------------------------------------------------------------------------------
Function NiceScale(s As Double) As Double
    Dim nice As Variant
    nice = Array(0.005, 0.01, 0.02, 0.025, 0.05, 0.1, 0.2, 0.25, 0.5, 1#, 2#, 2.5, 5#, 10#)
    Dim best As Double
    best = nice(0)
    Dim i As Long
    For i = 0 To UBound(nice)
        If nice(i) <= s Then best = nice(i)
    Next i
    NiceScale = best
End Function

'===============================================================================
' Dodaj sirinu i visinu kao kote (overall dimensions) na pogledu.
' Prvo pokusava AutoDimension scheme=Baseline + AllExtremes (pravi pravu kotu).
' Ako AutoDimension ne uspije, fallback su note s tekstom "W = ..., H = ...".
'===============================================================================
Sub DimensionView(swDraw As DrawingDoc, swView As view, ByVal label As String)
    If swView Is Nothing Then Exit Sub

    Dim swDrwModel As ModelDoc2
    Set swDrwModel = swDraw

    swDrwModel.ClearSelection2 True
    swDraw.ActivateView swView.GetName2

    Dim usedAutoDim As Boolean
    usedAutoDim = False

    On Error Resume Next
    Dim selOk As Boolean
    selOk = swView.SelectEntity(Nothing, False)
    If selOk Then
        Dim ok As Boolean
        ok = swDraw.AutoDimension(swAutodimSchemeBaseline, _
                                  swAutodimHorPlacementBelowView, _
                                  swAutodimSchemeBaseline, _
                                  swAutodimVertPlacementLeftOfView, _
                                  swAutodimEntitiesAllExtremes, Nothing, _
                                  swAutodimEntitiesAllExtremes, Nothing)
        If ok Then usedAutoDim = True
    End If
    On Error GoTo 0

    swDrwModel.ClearSelection2 True

    ' fallback - tekstualne note s W i H ako AutoDimension nije uspio
    If Not usedAutoDim Then
        Dim outline As Variant
        outline = swView.GetOutline
        Dim viewScale As Double
        viewScale = GetViewScale(swView)
        If viewScale <= 0 Then viewScale = 1#

        Dim widthMM As Double, heightMM As Double
        widthMM = ((outline(2) - outline(0)) / viewScale) * 1000#
        heightMM = ((outline(3) - outline(1)) / viewScale) * 1000#

        Dim midX As Double, midY As Double
        midX = (outline(0) + outline(2)) / 2
        midY = (outline(1) + outline(3)) / 2

        AddNoteAt swDrwModel, "W = " & FormatNumber(widthMM, 2) & " mm", _
                  midX, outline(1) - 0.012
        AddNoteAt swDrwModel, "H = " & FormatNumber(heightMM, 2) & " mm", _
                  outline(0) - 0.022, midY
    End If

    swDrwModel.ClearSelection2 True
End Sub

'-------------------------------------------------------------------------------
Sub AddNoteAt(swModel As ModelDoc2, ByVal text As String, _
              ByVal x As Double, ByVal y As Double)
    On Error Resume Next
    Dim n As Note
    Set n = swModel.InsertNote(text)
    If Not n Is Nothing Then
        Dim ann As Annotation
        Set ann = n.GetAnnotation
        ann.SetPosition x, y, 0#
    End If
    swModel.ClearSelection2 True
    On Error GoTo 0
End Sub

'-------------------------------------------------------------------------------
Function GetFileNameNoExt(ByVal path As String) As String
    Dim s As String
    Dim p As Long
    p = InStrRev(path, "\")
    If p = 0 Then s = path Else s = Mid$(path, p + 1)
    p = InStrRev(s, ".")
    If p > 0 Then s = Left$(s, p - 1)
    GetFileNameNoExt = s
End Function

'-------------------------------------------------------------------------------
Function SanitizeName(ByVal s As String) As String
    Dim bad As String
    bad = "\/:*?""<>|"
    Dim i As Long, c As String, out As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If InStr(bad, c) > 0 Then out = out & "_" Else out = out & c
    Next i
    SanitizeName = out
End Function
