Attribute VB_Name = "modCampeonato"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modCampeonato
'=========================================================

Public Sub RegistrarGranPremio()

    On Error GoTo ErrorHandler

    DesactivarExcel

    ValidarGP

    GuardarGP

    ActualizarClasificacion

    ActualizarDashboard

    ActivarExcel

    MsgBox "Gran Premio registrado correctamente.", vbInformation

    Exit Sub

ErrorHandler:

    ActivarExcel

    MsgBox "Error: " & Err.Description, vbCritical

End Sub
Private Sub ValidarGP()

    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim i As Long
    Dim Numero As Variant
    Dim piloto As String

    Set ws = ObtenerHoja(SH_CONTROLGP)
    Set tbl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)

    '---------------------------------
    ' Validar datos generales
    '---------------------------------

    If Trim(ws.Range("B3").Value) = "" Then
        Err.Raise vbObjectError + 1000, , "Debe indicar la temporada."
    End If

    If Trim(ws.Range("B4").Value) = "" Then
        Err.Raise vbObjectError + 1001, , "Debe indicar la ronda."
    End If

    If Trim(ws.Range("B5").Value) = "" Then
        Err.Raise vbObjectError + 1002, , "Debe seleccionar el Gran Premio."
    End If

    '---------------------------------
    ' Validar la parrilla
    '---------------------------------

    For i = 1 To tbl.ListRows.Count

        Numero = tbl.DataBodyRange(i, 2).Value
        piloto = Trim(tbl.DataBodyRange(i, 3).Value)

        If Numero = "" And piloto = "" Then
            GoTo SiguienteFila
        End If

        If Numero = "" Then
            Err.Raise vbObjectError + 1003, , _
            "Falta el número del piloto en la posición " & i
        End If

        If piloto = "" Then
            Err.Raise vbObjectError + 1004, , _
            "Falta el nombre del piloto en la posición " & i
        End If

SiguienteFila:

    Next i
        '---------------------------------
    ' Validar números repetidos
    '---------------------------------

    Dim DicNumeros As Object
    Dim DicPilotos As Object

    Set DicNumeros = CreateObject("Scripting.Dictionary")
    Set DicPilotos = CreateObject("Scripting.Dictionary")

    For i = 1 To tbl.ListRows.Count

        Numero = Trim(tbl.DataBodyRange(i, 2).Value)
        piloto = Trim(tbl.DataBodyRange(i, 3).Value)

        If Numero <> "" Then

            If DicNumeros.Exists(Numero) Then

                Err.Raise vbObjectError + 1005, , _
                "El número " & Numero & " está repetido."

            Else

                DicNumeros.Add Numero, True

            End If

        End If

        If piloto <> "" Then

            If DicPilotos.Exists(UCase(piloto)) Then

                Err.Raise vbObjectError + 1006, , _
                "El piloto " & piloto & " está repetido."

            Else

                DicPilotos.Add UCase(piloto), True

            End If

        End If

    Next i

End Sub
'=========================================================
' Puntos de carrera
'=========================================================
Private Function PuntosCarrera(posicion As Long) As Integer

    Select Case posicion
        Case 1: PuntosCarrera = 18
        Case 2: PuntosCarrera = 16
        Case 3: PuntosCarrera = 14
        Case 4: PuntosCarrera = 12
        Case 5: PuntosCarrera = 10
        Case 6: PuntosCarrera = 9
        Case 7: PuntosCarrera = 8
        Case 8: PuntosCarrera = 7
        Case 9: PuntosCarrera = 6
        Case 10: PuntosCarrera = 5
        Case 11: PuntosCarrera = 4
        Case 12: PuntosCarrera = 3
        Case 13: PuntosCarrera = 2
        Case 14: PuntosCarrera = 1
        Case Else
            PuntosCarrera = 0
    End Select

End Function

'=========================================================
' Puntos Sprint
'=========================================================
Private Function PuntosSprint(posicion As Long) As Integer

    Select Case posicion
        Case 1: PuntosSprint = 9
        Case 2: PuntosSprint = 8
        Case 3: PuntosSprint = 7
        Case 4: PuntosSprint = 6
        Case 5: PuntosSprint = 5
        Case 6: PuntosSprint = 4
        Case 7: PuntosSprint = 3
        Case 8: PuntosSprint = 2
        Case 9 To 14: PuntosSprint = 1
        Case Else
            PuntosSprint = 0
    End Select

End Function
'=========================================================
' Devuelve el ID del Gran Premio
' Formato: 2026-01
'=========================================================
Private Function ObtenerIDGP() As String

    Dim ws As Worksheet

    Set ws = ObtenerHoja(SH_CONTROLGP)

    ObtenerIDGP = CStr(ws.Range("B3").Value) & "-" & _
                  Format(ws.Range("B4").Value, "00")

End Function

'=========================================================
' Verifica si el GP ya fue registrado
'=========================================================
Private Function GPYaRegistrado() As Boolean

    Dim tbl As ListObject
    Dim c As Range

    Set tbl = TablaResultados

    If tbl.ListRows.Count = 0 Then Exit Function

    For Each c In tbl.ListColumns("ID GP").DataBodyRange

        If Trim(c.Value) = ObtenerIDGP() Then

            GPYaRegistrado = True
            Exit Function

        End If

    Next c

End Function

Private Sub GuardarGP()

    Dim ws As Worksheet
    Dim tblControl As ListObject
    Dim tblRes As ListObject
    Dim nuevaFila As ListRow

    Dim i As Long
    Dim posicion As Long
    Dim puntos As Long

    Dim piloto As String
    Dim escuderia As String
    Dim estado As String

    Dim pole As String
    Dim vueltaRapida As String
    Dim ganadorSprint As String

    Set ws = ObtenerHoja(SH_CONTROLGP)
    Set tblControl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)
    Set tblRes = TablaResultados
    If GPYaRegistrado Then

    Err.Raise vbObjectError + 1010, , _
    "Este Gran Premio ya fue registrado."

End If

    pole = Trim(ws.Range("K4").Value)
    vueltaRapida = Trim(ws.Range("K5").Value)
    ganadorSprint = Trim(ws.Range("K6").Value)

    For i = 1 To tblControl.ListRows.Count

        piloto = Trim(tblControl.DataBodyRange(i, 3).Value)

        If piloto <> "" Then

            posicion = tblControl.DataBodyRange(i, 1).Value
            escuderia = tblControl.DataBodyRange(i, 4).Value
            estado = tblControl.DataBodyRange(i, 5).Value

            puntos = PuntosCarrera(posicion)

            If piloto = pole Then
                puntos = puntos + PUNTOS_POLE
            End If

            If piloto = vueltaRapida Then
                puntos = puntos + PUNTOS_VR
            End If

            If UCase(Trim(ws.Range("B6").Value)) = "SI" Then

                If piloto = ganadorSprint Then
                    puntos = puntos + PUNTOS_SPRINT_GANADOR
                End If

            End If

            Set nuevaFila = tblRes.ListRows.Add

            With nuevaFila.Range

                .Cells(1, 1).Value = ws.Range("B3").Value
                .Cells(1, 2).Value = ws.Range("B4").Value
                .Cells(1, 3).Value = ws.Range("B5").Value

                .Cells(1, 4).Value = posicion
                .Cells(1, 5).Value = piloto
                .Cells(1, 6).Value = escuderia
                .Cells(1, 7).Value = puntos

                .Cells(1, 8).Value = IIf(piloto = ganadorSprint, PUNTOS_SPRINT_GANADOR, 0)
                .Cells(1, 9).Value = IIf(piloto = pole, PUNTOS_POLE, 0)
                .Cells(1, 10).Value = IIf(piloto = vueltaRapida, PUNTOS_VR, 0)

                .Cells(1, 11).Value = estado
                .Cells(1, 12).Value = ""
                .Cells(1, 13).Value = ""
                .Cells(1, 14).Value = ""
                .Cells(1, 15).Value = ObtenerIDGP()

            End With

        End If

    Next i

End Sub
'=========================================================
' Limpiar Control GP
'=========================================================
Public Sub LimpiarGP()

    Dim ws As Worksheet
    Dim tbl As ListObject

    Set ws = ObtenerHoja(SH_CONTROLGP)
    Set tbl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)

    Application.ScreenUpdating = False

    'Limpiar la tabla (excepto la columna Posición)
    If tbl.ListRows.Count > 0 Then
        tbl.DataBodyRange.Columns(2).Resize(, 4).ClearContents
    End If

    'Limpiar datos generales
    ws.Range("K4").ClearContents   'Pole Position
    ws.Range("K5").ClearContents   'Vuelta Rápida
    ws.Range("K6").ClearContents   'Ganador Sprint

    Application.ScreenUpdating = True

    MsgBox "El formulario del Gran Premio quedó listo para un nuevo registro.", vbInformation

End Sub
Public Sub CargarParrilla()

    Dim tblPil As ListObject
    Dim tblCtrl As ListObject
    Dim filaPil As ListRow
    Dim i As Long

    Set tblPil = ObtenerTabla(SH_PILOTOS, TB_PILOTOS)
    Set tblCtrl = ObtenerTabla(SH_CONTROLGP, TB_CONTROLGP)

    'Limpiar datos anteriores
    If tblCtrl.ListRows.Count > 0 Then
        tblCtrl.DataBodyRange.Columns(2).Resize(, 4).ClearContents
    End If

    i = 1

    For Each filaPil In tblPil.ListRows

        If UCase(Trim(filaPil.Range.Cells(1, 9).Value)) = "ACTIVO" Then

            If i <= tblCtrl.ListRows.Count Then

                tblCtrl.DataBodyRange.Cells(i, 2).Value = filaPil.Range.Cells(1, 2).Value
                tblCtrl.DataBodyRange.Cells(i, 3).Value = filaPil.Range.Cells(1, 3).Value
                tblCtrl.DataBodyRange.Cells(i, 4).Value = filaPil.Range.Cells(1, 5).Value
                tblCtrl.DataBodyRange.Cells(i, 5).Value = "Finalizó"

                i = i + 1

            End If

        End If

    Next filaPil

    MsgBox "Parrilla cargada correctamente.", vbInformation

End Sub
