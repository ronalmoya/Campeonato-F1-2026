Attribute VB_Name = "modClasificacion"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modClasificacion
'=========================================================

'---------------------------------------------------------
' Devuelve la hoja de clasificación
'---------------------------------------------------------
Public Function HojaClasificacion() As Worksheet

    Set HojaClasificacion = ObtenerHoja(SH_CLASIFICACION)

End Function

'---------------------------------------------------------
' Limpia la clasificación
'---------------------------------------------------------
Public Sub LimpiarClasificacion()

    Dim ws As Worksheet

    Set ws = HojaClasificacion

    'Pilotos
    ws.Range("A3:I100").ClearContents

    'Constructores
    ws.Range("M3:S100").ClearContents

End Sub

Public Sub ActualizarClasificacion()

    Dim wsRes As Worksheet
    Dim wsCla As Worksheet
    Dim UltFila As Long
    Dim i As Long
    Dim fila As Long

    Dim Dic As Object
    Dim piloto As String
    Dim datos As Variant

    Set wsRes = ObtenerHoja(SH_RESULTADOS)
    Set wsCla = HojaClasificacion

    LimpiarClasificacion

    Set Dic = CreateObject("Scripting.Dictionary")

    UltFila = ultimaFila(wsRes, "A")

    If UltFila < 2 Then Exit Sub

    For i = 2 To UltFila

        piloto = Trim(CStr(wsRes.Cells(i, "E").Value))

        If piloto <> "" Then

            If Not Dic.Exists(piloto) Then

                Dic.Add piloto, Array( _
                    CStr(wsRes.Cells(i, "F").Value), _
                    Val(wsRes.Cells(i, "G").Value), _
                    IIf(Val(wsRes.Cells(i, "D").Value) = 1, 1, 0), _
                    IIf(Val(wsRes.Cells(i, "D").Value) <= 3 And Val(wsRes.Cells(i, "D").Value) > 0, 1, 0), _
                    Val(wsRes.Cells(i, "I").Value), _
                    Val(wsRes.Cells(i, "J").Value), _
                    1)

            Else

                datos = Dic(piloto)

                datos(1) = datos(1) + Val(wsRes.Cells(i, "G").Value)

                If Val(wsRes.Cells(i, "D").Value) = 1 Then datos(2) = datos(2) + 1

                If Val(wsRes.Cells(i, "D").Value) <= 3 And Val(wsRes.Cells(i, "D").Value) > 0 Then
                    datos(3) = datos(3) + 1
                End If

                datos(4) = datos(4) + Val(wsRes.Cells(i, "I").Value)
                datos(5) = datos(5) + Val(wsRes.Cells(i, "J").Value)
                datos(6) = datos(6) + 1

                Dic(piloto) = datos

            End If

        End If

    Next i

    fila = 3

    Dim clave As Variant

    For Each clave In Dic.Keys

        datos = Dic(clave)

        Static Pos As Long

If fila = 3 Then Pos = 1

wsCla.Cells(fila, "A").Value = Pos
wsCla.Cells(fila, "B").Value = clave
wsCla.Cells(fila, "C").Value = datos(0)
wsCla.Cells(fila, "D").Value = datos(1)
wsCla.Cells(fila, "E").Value = datos(2)
wsCla.Cells(fila, "F").Value = datos(3)
wsCla.Cells(fila, "G").Value = datos(4)
wsCla.Cells(fila, "H").Value = datos(5)
wsCla.Cells(fila, "I").Value = datos(6)

Pos = Pos + 1

    Next clave

End Sub

