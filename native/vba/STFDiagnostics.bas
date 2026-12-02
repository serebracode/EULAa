Option Explicit

Public Sub STF_Diagnose()
    MsgBox "VBA надстройки License Builder запущен. Версия 2.3.0." & vbCrLf & _
        "Теперь можно запустить самопроверку в Word.", vbInformation, "Диагностика VBA"
End Sub

Public Sub STF_DiagnosticAction(ByVal control As Object)
    STF_Diagnose
End Sub
