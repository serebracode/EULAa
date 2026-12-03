use framework "Foundation"
use scripting additions
set replyValue to display dialog "Закройте Word перед удалением надстройки STF. Договоры, шаблоны, история и токен Keychain сохранятся. Удалить надстройку для текущей учётной записи?" buttons {"Отмена", "Удалить"} default button "Отмена" with icon caution
if button returned of replyValue is not "Удалить" then return
set userHome to POSIX path of (path to home folder)
set startupBase to userHome & "Library/Group Containers/UBF8T346G9.Office/"
set startupFiles to {startupBase & "User Content/Startup/Word/STFLicenseBuilder.dotm", startupBase & "User Content.localized/Startup/Word/STFLicenseBuilder.dotm", startupBase & "User Content/Startup.localized/Word/STFLicenseBuilder.dotm", startupBase & "User Content.localized/Startup.localized/Word/STFLicenseBuilder.dotm"}
set scriptFile to userHome & "Library/Application Scripts/com.microsoft.Word/STFSync.scpt"
set managerObject to current application's NSFileManager's defaultManager()
set end of startupFiles to scriptFile
set end of startupFiles to userHome & "Library/Application Scripts/com.microsoft.Word/STFNativeUI.scpt"
repeat with filePath in startupFiles
    set existsValue to managerObject's fileExistsAtPath:filePath
    if existsValue as boolean then
        set removedValue to managerObject's removeItemAtPath:filePath |error|:(missing value)
        if not (removedValue as boolean) then error "Не удалось удалить файл. Проверьте, что Word закрыт."
    end if
end repeat
display dialog "Надстройка удалена. Документы и настройки сохранены. При необходимости удалите элемент STF License Builder GitHub в Связке ключей." buttons {"Готово"} default button "Готово"
