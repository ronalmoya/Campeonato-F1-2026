Attribute VB_Name = "modPilotos"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modPilotos
'=========================================================

'---------------------------------------------------------
' Devuelve la tabla de pilotos
'---------------------------------------------------------
Public Function TablaPilotos() As ListObject

    Set TablaPilotos = ObtenerTabla(SH_PILOTOS, TB_PILOTOS)

End Function

'---------------------------------------------------------
' Total de pilotos registrados
'---------------------------------------------------------
Public Function TotalPilotos() As Long

    TotalPilotos = TablaPilotos.ListRows.Count

End Function

'---------------------------------------------------------
' Buscar un piloto por número
'---------------------------------------------------------
Public Function BuscarPilotoPorNumero(Numero As Long) As Long

    Dim tbl As ListObject
    Dim i As Long

    Set tbl = TablaPilotos

    BuscarPilotoPorNumero = 0

    For i = 1 To tbl.ListRows.Count

        If tbl.DataBodyRange(i, 2).Value = Numero Then

            BuscarPilotoPorNumero = i
            Exit Function

        End If

    Next i

End Function

'---------------------------------------------------------
' Obtener nombre del piloto
'---------------------------------------------------------
Public Function NombrePiloto(fila As Long) As String

    NombrePiloto = TablaPilotos.DataBodyRange(fila, 3).Value

End Function

'---------------------------------------------------------
' Obtener escudería
'---------------------------------------------------------
Public Function EscuderiaPiloto(fila As Long) As String

    EscuderiaPiloto = TablaPilotos.DataBodyRange(fila, 5).Value

End Function

'---------------------------------------------------------
' Saber si el piloto está activo
'---------------------------------------------------------
Public Function PilotoActivo(fila As Long) As Boolean

    PilotoActivo = (UCase(Trim(TablaPilotos.DataBodyRange(fila, 9).Value)) = "ACTIVO")

End Function
Public Sub CompletarPiloto(ByVal Numero As Variant, ByVal FilaControl As Long)

    Dim tblPil As ListObject
    Dim tblCtrl As ListObject
    Dim i As Long

    Set tblPil = TablaPilotos
    Set tblCtrl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)

    If Numero = "" Then Exit Sub

    For i = 1 To tblPil.ListRows.Count

        If tblPil.DataBodyRange(i, 2).Value = Numero Then

            tblCtrl.DataBodyRange(FilaControl, 3).Value = tblPil.DataBodyRange(i, 3).Value
            tblCtrl.DataBodyRange(FilaControl, 4).Value = tblPil.DataBodyRange(i, 5).Value
            tblCtrl.DataBodyRange(FilaControl, 5).Value = "Finalizó"

            Exit For

        End If

    Next i

End Sub
'---------------------------------------------------------
' Completa los datos del piloto seleccionado
'---------------------------------------------------------
Public Sub CompletarDatosPiloto(ByVal NombrePiloto As String, _
                                ByVal FilaControl As Long)

    Dim tblPil As ListObject
    Dim tblCtrl As ListObject
    Dim i As Long

    Set tblPil = TablaPilotos
    Set tblCtrl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)

    If Trim(NombrePiloto) = "" Then

        tblCtrl.DataBodyRange(FilaControl, 2).ClearContents
        tblCtrl.DataBodyRange(FilaControl, 4).ClearContents
        tblCtrl.DataBodyRange(FilaControl, 5).ClearContents
        Exit Sub

    End If

    For i = 1 To tblPil.ListRows.Count

        If tblPil.DataBodyRange(i, 3).Value = NombrePiloto Then

            'Número
            tblCtrl.DataBodyRange(FilaControl, 2).Value = _
                tblPil.DataBodyRange(i, 2).Value

            'Escudería
            tblCtrl.DataBodyRange(FilaControl, 4).Value = _
                tblPil.DataBodyRange(i, 5).Value

            'Estado
            tblCtrl.DataBodyRange(FilaControl, 5).Value = "Finalizó"

            Exit For

        End If

    Next i

End Sub
