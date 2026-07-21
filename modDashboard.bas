Attribute VB_Name = "modDashboard"
Option Explicit

'=========================================================
' F1 Championship Manager
' Módulo: modDashboard
'=========================================================

'---------------------------------------------------------
' Devuelve la hoja Inicio (Dashboard)
'---------------------------------------------------------
Public Function HojaDashboard() As Worksheet

    Set HojaDashboard = ObtenerHoja(SH_INICIO)

End Function

'---------------------------------------------------------
' Actualizar Dashboard
'---------------------------------------------------------
Public Sub ActualizarDashboard()

    'Este procedimiento se desarrollará cuando
    'terminemos el registro del Gran Premio.

End Sub

'---------------------------------------------------------
' Limpiar Dashboard
'---------------------------------------------------------
Public Sub LimpiarDashboard()

    'Aquí agregaremos la limpieza de gráficos,
    'estadísticas y paneles cuando sea necesario.

End Sub

