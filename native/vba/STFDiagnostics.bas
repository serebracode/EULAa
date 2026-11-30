Option Explicit

Public Sub STF_Diagnose()
    MsgBox "VBA надстройки STF запущен. Версия 2.0.2." & vbCrLf & _
        "Теперь можно запустить самопроверку в Word.", vbInformation, "Диагностика VBA"
End Sub

Public Sub STF_DiagnosticAction(ByVal control As Object)
    STF_Diagnose
End Sub
