Attribute VB_Name = "MacroSAPMillorada"
Option Explicit

' Macro principal: neteja dades exportades de SAP, converteix rang a taula
' i crea filtres desplegables de forma robusta i ràpida.
Public Sub ProcessarExportSAP()
    Dim ws As Worksheet
    Dim lastRow As Long, lastCol As Long
    Dim dataRange As Range
    Dim tbl As ListObject
    Dim i As Long
    Dim previousCalc As XlCalculation
    
    On Error GoTo GestioError
    
    Set ws = ActiveSheet
    
    ' Millora de rendiment
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    previousCalc = Application.Calculation
    Application.Calculation = xlCalculationManual
    Application.DisplayStatusBar = True
    Application.StatusBar = "Processant exportació SAP..."
    
    ' Elimina files totalment buides al final
    lastRow = UltimaFilaUtil(ws)
    lastCol = UltimaColumnaUtil(ws)
    
    If lastRow < 2 Or lastCol < 1 Then
        MsgBox "No s'han trobat dades per processar.", vbExclamation
        GoTo SortidaNeta
    End If
    
    Set dataRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    
    ' Neteja d'espais i caràcters no imprimibles
    Application.StatusBar = "Netejant valors..."
    NetejarRang dataRange
    
    ' Elimina files buides internes
    Application.StatusBar = "Eliminant files buides..."
    EliminarFilesBuides ws, 2, lastRow, lastCol
    
    ' Recalcula límits després de la neteja
    lastRow = UltimaFilaUtil(ws)
    lastCol = UltimaColumnaUtil(ws)
    Set dataRange = ws.Range(ws.Cells(1, 1), ws.Cells(lastRow, lastCol))
    
    ' Treu taula anterior si existeix
    For i = ws.ListObjects.Count To 1 Step -1
        ws.ListObjects(i).Unlist
    Next i
    
    ' Converteix rang en taula amb estil
    Application.StatusBar = "Creant taula i filtres..."
    Set tbl = ws.ListObjects.Add(xlSrcRange, dataRange, , xlYes)
    tbl.Name = NomTaulaValid(ws, "TaulaSAP")
    tbl.TableStyle = "TableStyleMedium2"
    
    ' Ajust automàtic de columnes
    dataRange.Columns.AutoFit
    
    ' Congela capçalera
    ws.Activate
    ws.Range("A2").Select
    ActiveWindow.FreezePanes = False
    ActiveWindow.FreezePanes = True
    
    MsgBox "Procés completat correctament. Dades netes i filtres actius.", vbInformation

SortidaNeta:
    Application.StatusBar = False
    Application.Calculation = previousCalc
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub

GestioError:
    MsgBox "S'ha produït un error: " & Err.Number & " - " & Err.Description, vbCritical
    Resume SortidaNeta
End Sub

Private Function UltimaFilaUtil(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", LookIn:=xlFormulas, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If r Is Nothing Then
        UltimaFilaUtil = 1
    Else
        UltimaFilaUtil = r.Row
    End If
End Function

Private Function UltimaColumnaUtil(ByVal ws As Worksheet) As Long
    Dim r As Range
    On Error Resume Next
    Set r = ws.Cells.Find(What:="*", LookIn:=xlFormulas, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    On Error GoTo 0
    If r Is Nothing Then
        UltimaColumnaUtil = 1
    Else
        UltimaColumnaUtil = r.Column
    End If
End Function

Private Sub NetejarRang(ByVal rng As Range)
    Dim c As Range
    For Each c In rng.Cells
        If Not IsError(c.Value2) Then
            If VarType(c.Value2) = vbString Then
                c.Value = WorksheetFunction.Trim(WorksheetFunction.Clean(c.Value2))
            End If
        End If
    Next c
End Sub

Private Sub EliminarFilesBuides(ByVal ws As Worksheet, ByVal startRow As Long, ByVal endRow As Long, ByVal endCol As Long)
    Dim i As Long
    Dim rowRange As Range
    
    For i = endRow To startRow Step -1
        Set rowRange = ws.Range(ws.Cells(i, 1), ws.Cells(i, endCol))
        If WorksheetFunction.CountA(rowRange) = 0 Then
            rowRange.EntireRow.Delete
        End If
    Next i
End Sub

Private Function NomTaulaValid(ByVal ws As Worksheet, ByVal baseName As String) As String
    Dim nom As String
    Dim idx As Long
    
    nom = baseName
    idx = 1
    
    Do While ExisteixTaula(ws, nom)
        idx = idx + 1
        nom = baseName & CStr(idx)
    Loop
    
    NomTaulaValid = nom
End Function

Private Function ExisteixTaula(ByVal ws As Worksheet, ByVal nom As String) As Boolean
    Dim lo As ListObject
    ExisteixTaula = False
    For Each lo In ws.ListObjects
        If StrComp(lo.Name, nom, vbTextCompare) = 0 Then
            ExisteixTaula = True
            Exit For
        End If
    Next lo
End Function
