Attribute VB_Name = "modUtilidades"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modUtilidades
'=========================================================

'------------------------------------------
' Devuelve una hoja por su nombre
'------------------------------------------
Public Function ObtenerHoja(NombreHoja As String) As Worksheet

    On Error GoTo ErrorHandler

    Set ObtenerHoja = ThisWorkbook.Worksheets(NombreHoja)
    Exit Function

ErrorHandler:

    MsgBox "No existe la hoja: " & NombreHoja, vbCritical

End Function

'------------------------------------------
' Devuelve una tabla
'------------------------------------------
Public Function ObtenerTabla(NombreHoja As String, _
                             NombreTabla As String) As ListObject

    Dim ws As Worksheet

    Set ws = ObtenerHoja(NombreHoja)

    On Error GoTo ErrorHandler

    Set ObtenerTabla = ws.ListObjects(NombreTabla)

    Exit Function

ErrorHandler:

    MsgBox "No existe la tabla: " & NombreTabla, vbCritical

End Function

'------------------------------------------
' Verifica si una hoja existe
'------------------------------------------
Public Function ExisteHoja(NombreHoja As String) As Boolean

    Dim ws As Worksheet

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(NombreHoja)
    On Error GoTo 0

    ExisteHoja = Not ws Is Nothing

End Function

'------------------------------------------
' Verifica si una tabla existe
'------------------------------------------
Public Function ExisteTabla(NombreHoja As String, _
                            NombreTabla As String) As Boolean

    Dim ws As Worksheet

    If Not ExisteHoja(NombreHoja) Then Exit Function

    Set ws = ThisWorkbook.Worksheets(NombreHoja)

    On Error Resume Next
    ExisteTabla = Not ws.ListObjects(NombreTabla) Is Nothing
    On Error GoTo 0

End Function

'------------------------------------------
' Devuelve un rango con nombre
'------------------------------------------
Public Function ObtenerNombre(Nombre As String) As Range

    On Error GoTo ErrorHandler

    Set ObtenerNombre = ThisWorkbook.Names(Nombre).RefersToRange

    Exit Function

ErrorHandler:

    MsgBox "No existe el nombre: " & Nombre, vbCritical

End Function

'------------------------------------------
' Última fila utilizada
'------------------------------------------
Public Function ultimaFila(ws As Worksheet, Columna As Variant) As Long

    ultimaFila = ws.Cells(ws.Rows.Count, Columna).End(xlUp).Row

End Function

'------------------------------------------
' Desactivar Excel
'------------------------------------------
Public Sub DesactivarExcel()

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual

End Sub

'------------------------------------------
' Activar Excel
'------------------------------------------
Public Sub ActivarExcel()

    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Application.DisplayAlerts = True
    Application.Calculation = xlCalculationAutomatic

End Sub


