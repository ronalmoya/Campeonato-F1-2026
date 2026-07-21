Attribute VB_Name = "modResultados"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modResultados
'=========================================================

'---------------------------------------------------------
' Devuelve la tabla de resultados
'---------------------------------------------------------
Public Function TablaResultados() As ListObject

    Set TablaResultados = ObtenerTabla(SH_RESULTADOS, TB_RESULTADOS)

End Function

'---------------------------------------------------------
' Agrega una nueva fila a la tabla de resultados
'---------------------------------------------------------
Public Function NuevaFilaResultado() As ListRow

    Set NuevaFilaResultado = TablaResultados.ListRows.Add

End Function

'---------------------------------------------------------
' Elimina todos los resultados registrados
'---------------------------------------------------------
Public Sub LimpiarResultados()

    Dim tbl As ListObject

    Set tbl = TablaResultados

    If tbl.ListRows.Count > 0 Then
        tbl.DataBodyRange.Delete
    End If

End Sub

'---------------------------------------------------------
' Devuelve la cantidad de resultados registrados
'---------------------------------------------------------
Public Function TotalResultados() As Long

    TotalResultados = TablaResultados.ListRows.Count

End Function

