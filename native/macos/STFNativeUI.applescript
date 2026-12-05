use AppleScript version "2.4"
use framework "Foundation"
use scripting additions

on editCard(requestText)
    set managerObject to current application's NSFileManager's defaultManager()
    set helperPath to "/Library/Application Support/STFLicenseBuilder/License Builder UI.app"
    if not (managerObject's fileExistsAtPath:helperPath) then error "Нативное окно не установлено. Закройте Word и переустановите обновление License Builder."
    set folderPath to (current application's NSTemporaryDirectory() as text) & "licensebuilder-" & (current application's NSUUID's UUID()'s UUIDString() as text)
    set permissions to current application's NSDictionary's dictionaryWithObject:448 forKey:(current application's NSFilePosixPermissions)
    if not (managerObject's createDirectoryAtPath:folderPath withIntermediateDirectories:false attributes:permissions |error|:(missing value)) then error "Не удалось создать защищённый сеанс."
    set requestPath to folderPath & "/request.txt"
    set responsePath to folderPath & "/response.txt"
    try
        set inputValue to current application's NSString's stringWithString:requestText
        if not (inputValue's writeToFile:requestPath atomically:true encoding:4 |error|:(missing value)) then error "Не удалось подготовить данные окна."
        set filePermissions to current application's NSDictionary's dictionaryWithObject:384 forKey:(current application's NSFilePosixPermissions)
        managerObject's setAttributes:filePermissions ofItemAtPath:requestPath |error|:(missing value)
        -- Only fixed executable and quoted private paths enter the shell. No field values, tokens or commands.
        with timeout of 86400 seconds
            do shell script "/usr/bin/open -W -n " & quoted form of helperPath & " --args " & quoted form of requestPath & " " & quoted form of responsePath
        end timeout
        set resultValue to current application's NSString's stringWithContentsOfFile:responsePath encoding:4 |error|:(missing value)
        if resultValue is missing value then error "Окно завершилось без сохранения. Прежняя карточка Word не изменена."
        set resultText to resultValue as text
        managerObject's removeItemAtPath:folderPath |error|:(missing value)
        return resultText
    on error errorText number errorNumber
        managerObject's removeItemAtPath:folderPath |error|:(missing value)
        error errorText number errorNumber
    end try
end editCard


on chooseVisualField(labelsText)
    set choices to (current application's NSString's stringWithString:labelsText)'s componentsSeparatedByString:linefeed
    set resultValue to choose from list (choices as list) with title "Связать с полем" with prompt "Выберите поле" multiple selections allowed false
    if resultValue is false then return ""
    return item 1 of resultValue as text
end chooseVisualField
