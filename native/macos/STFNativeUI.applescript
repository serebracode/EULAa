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

-- Modeless manager: launch returns immediately, Word is free to edit selections.
on managerStart(requestText)
    set fm to current application's NSFileManager's defaultManager()
    set helperPath to "/Library/Application Support/STFLicenseBuilder/License Builder UI.app"
    if not (fm's fileExistsAtPath:helperPath) then error "Переустановите License Builder: нативный помощник не найден."
    set folderPath to (current application's NSTemporaryDirectory() as text) & "licensebuilder-tags-" & (current application's NSUUID's UUID()'s UUIDString() as text)
    set permissions to current application's NSDictionary's dictionaryWithObject:448 forKey:(current application's NSFilePosixPermissions)
    if not (fm's createDirectoryAtPath:folderPath withIntermediateDirectories:false attributes:permissions |error|:(missing value)) then error "Не удалось открыть сеанс."
    set splitAt to offset of linefeed in requestText
    set nonceText to text 1 thru (splitAt - 1) of requestText
    set snapshotText to text (splitAt + 1) thru -1 of requestText
    (current application's NSString's stringWithString:nonceText)'s writeToFile:(folderPath & "/nonce") atomically:true encoding:4 |error|:(missing value)
    (current application's NSString's stringWithString:snapshotText)'s writeToFile:(folderPath & "/snapshot") atomically:true encoding:4 |error|:(missing value)
    do shell script "/usr/bin/open -n " & quoted form of helperPath & " --args --manager " & quoted form of folderPath
    return folderPath
end managerStart

on checkedManager(folderPath)
    set basePath to (current application's NSTemporaryDirectory() as text) & "licensebuilder-tags-"
    if folderPath does not start with basePath or folderPath contains "/../" then error "Некорректный сеанс."
    set suffixText to text ((length of basePath) + 1) thru -1 of folderPath
    if suffixText contains "/" or (length of suffixText) is not 36 then error "Некорректный сеанс."
    return folderPath
end checkedManager

on managerAlive(folderPath)
    set folderPath to checkedManager(folderPath)
    set fm to current application's NSFileManager's defaultManager()
    if not (fm's fileExistsAtPath:(folderPath & "/alive")) then
        set attrs to fm's attributesOfItemAtPath:folderPath |error|:(missing value)
        if attrs is not missing value then
            set createdAt to attrs's objectForKey:(current application's NSFileCreationDate)
            if (createdAt's timeIntervalSinceNow() as real) > -15 then return "yes"
        end if
    end if
    if (fm's fileExistsAtPath:(folderPath & "/alive")) then
        set pidText to (current application's NSString's stringWithContentsOfFile:(folderPath & "/alive") encoding:4 |error|:(missing value)) as text
        if (length of pidText) > 0 and (length of pidText) < 12 then
            set validPID to true
            repeat with ch in characters of pidText
                if "0123456789" does not contain (ch as text) then set validPID to false
            end repeat
            if validPID then
                try
                    do shell script "/bin/kill -0 " & quoted form of pidText
                    return "yes"
                end try
            end if
        end if
    end if
    -- A crashed helper's session is left for OS temporary-file cleanup.
    return "no"
end managerAlive

on managerFocus(folderPath)
    set folderPath to checkedManager(folderPath)
    (current application's NSString's stringWithString:"focus")'s writeToFile:(folderPath & "/focus") atomically:true encoding:4 |error|:(missing value)
    return "ok"
end managerFocus

on managerRead(folderPath)
    set folderPath to checkedManager(folderPath)
    set resultValue to current application's NSString's stringWithContentsOfFile:(folderPath & "/command") encoding:4 |error|:(missing value)
    if resultValue is missing value then error "Запрос менеджера не найден."
    (current application's NSFileManager's defaultManager())'s removeItemAtPath:(folderPath & "/command") |error|:(missing value)
    return resultValue as text
end managerRead

on managerWrite(payloadText)
    set splitAt to offset of tab in payloadText
    set folderPath to checkedManager(text 1 thru (splitAt - 1) of payloadText)
    set snapshotText to text (splitAt + 1) thru -1 of payloadText
    if not ((current application's NSString's stringWithString:snapshotText)'s writeToFile:(folderPath & "/snapshot") atomically:true encoding:4 |error|:(missing value)) then error "Не удалось обновить список."
    return "ok"
end managerWrite
