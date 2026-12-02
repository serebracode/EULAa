use AppleScript version "2.4"
use framework "Foundation"
use scripting additions

property serviceName : "STF License Builder GitHub"

on validID(value)
    if value = "" or (length of value) > 80 then return false
    repeat with c in characters of value
        if "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_-" does not contain (c as text) then return false
    end repeat
    return true
end validID

on readText(filePath)
    set value to current application's NSString's stringWithContentsOfFile:filePath encoding:4 |error|:(missing value)
    if value is missing value then return ""
    return value as text
end readText

on writeText(filePath, value)
    set valueString to current application's NSString's stringWithString:value
    if not (valueString's writeToFile:filePath atomically:false encoding:4 |error|:(missing value)) then error "Не удалось записать локальный файл."
end writeText

on parseJSON(value)
    set bytes to (current application's NSString's stringWithString:value)'s dataUsingEncoding:4
    set resultObject to current application's NSJSONSerialization's JSONObjectWithData:bytes options:1 |error|:(missing value)
    if resultObject is missing value then error "Некорректный ответ JSON."
    return resultObject
end parseJSON

on jsonText(value)
    set bytes to current application's NSJSONSerialization's dataWithJSONObject:value options:0 |error|:(missing value)
    if bytes is missing value then error "Не удалось сформировать JSON."
    return ((current application's NSString's alloc()'s initWithData:bytes encoding:4) as text)
end jsonText

on dictionary()
    return current application's NSMutableDictionary's dictionary()
end dictionary

on fileExists(filePath)
    set managerObject to current application's NSFileManager's defaultManager()
    set answerValue to managerObject's fileExistsAtPath:filePath
    return answerValue as boolean
end fileExists

on temporaryFolder()
    return do shell script "/usr/bin/mktemp -d -t stf-word"
end temporaryFolder

on cleanTemp(tempPath)
    if tempPath starts with "/" and tempPath contains "/stf-word." then do shell script "/bin/rm -rf -- " & quoted form of tempPath
end cleanTemp

on getToken()
    try
        set tokenValue to do shell script "/usr/bin/security find-generic-password -s " & quoted form of serviceName & " -a " & quoted form of (short user name of (system info)) & " -w"
        if tokenValue = "" or (length of tokenValue) > 512 then error "Некорректный токен."
        repeat with c in characters of tokenValue
            if "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_" does not contain (c as text) then error "Некорректный токен."
        end repeat
        return tokenValue
    on error
        error "Добавьте GitHub-токен кнопкой надстройки. Токен должен иметь Contents read/write только для выбранного приватного репозитория."
    end try
end getToken

on storeToken(ignored)
    set answer to display dialog "Fine-grained GitHub-токен. Он будет сохранён в Связке ключей этой учётной записи. Contents read/write только для нужного приватного репозитория." default answer "" with hidden answer buttons {"Отмена", "Сохранить"} default button "Сохранить"
    set tokenValue to text returned of answer
    if tokenValue = "" or (length of tokenValue) > 512 then error "Некорректный токен."
    repeat with c in characters of tokenValue
        if "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789_" does not contain (c as text) then error "Некорректный формат GitHub-токена."
    end repeat
    set tempPath to temporaryFolder()
    try
        set commandFile to tempPath & "/keychain-input"
        do shell script "/usr/bin/touch " & quoted form of commandFile & "; /bin/chmod 600 " & quoted form of commandFile
        -- No credential in argv, plist, DOCX, log or persistent plaintext file.
        writeText(commandFile, "add-generic-password -U -s \"" & serviceName & "\" -a \"" & (short user name of (system info)) & "\" -w \"" & tokenValue & "\"" & linefeed)
        do shell script "/usr/bin/security -i < " & quoted form of commandFile & " >/dev/null 2>&1"
        cleanTemp(tempPath)
        return "Токен сохранён в Связке ключей."
    on error messageText number errorNumber
        cleanTemp(tempPath)
        error messageText number errorNumber
    end try
end storeToken

on deleteToken(ignored)
    try
        do shell script "/usr/bin/security delete-generic-password -s " & quoted form of serviceName & " -a " & quoted form of (short user name of (system info))
    end try
    return "Токен удалён из Связки ключей."
end deleteToken

on requestJSON(methodName, route, bodyObject, tokenValue, tempPath)
    if route does not start with "/repos/" then error "Запрещённый адрес GitHub."
    set configPath to tempPath & "/curl-config"
    set bodyPath to tempPath & "/request.json"
    set responsePath to tempPath & "/response.json"
    do shell script "/usr/bin/touch " & quoted form of configPath & " " & quoted form of bodyPath & " " & quoted form of responsePath & "; /bin/chmod 600 " & quoted form of configPath & " " & quoted form of bodyPath & " " & quoted form of responsePath
    writeText(configPath, "header = \"Authorization: Bearer " & tokenValue & "\"" & linefeed & "header = \"Accept: application/vnd.github+json\"" & linefeed & "header = \"X-GitHub-Api-Version: 2022-11-28\"" & linefeed & "header = \"Content-Type: application/json\"" & linefeed)
    set commandText to "/usr/bin/curl --silent --show-error --proto '=https' --tlsv1.2 --connect-timeout 10 --max-time 45 --max-filesize 83886080 --config " & quoted form of configPath & " --request " & quoted form of methodName & " --output " & quoted form of responsePath & " --write-out '%{http_code}' "
    if bodyObject is not missing value then
        writeText(bodyPath, jsonText(bodyObject))
        set commandText to commandText & " --data-binary @" & quoted form of bodyPath
    end if
    set statusCode to (do shell script commandText & " --url " & quoted form of ("https://api.github.com" & route)) as integer
    set responseText to readText(responsePath)
    if responseText = "" then set responseText to "{}"
    return {statusCode, parseJSON(responseText)}
end requestJSON

on checkedGET(route, tokenValue, tempPath)
    set response to requestJSON("GET", route, missing value, tokenValue, tempPath)
    if item 1 of response is not 200 then error "GitHub: HTTP " & (item 1 of response) & ". Локальные документы сохранены."
    return item 2 of response
end checkedGET

on splitText(value, separator)
    set oldDelimiter to AppleScript's text item delimiters
    set AppleScript's text item delimiters to separator
    set parts to text items of value
    set AppleScript's text item delimiters to oldDelimiter
    return parts
end splitText

on localManifest(rootPath)
    set resultObject to dictionary()
    repeat with lineText in paragraphs of readText(rootPath & "/sync-manifest.tsv")
        if (lineText as text) is not "" then
            set parts to splitText(lineText as text, tab)
            if (count parts) is not 3 then error "Некорректный локальный список файлов."
            set category to item 1 of parts
            set recordID to item 2 of parts
            if category is not in {"templates", "modules", "documents"} or not validID(recordID) then error "Некорректный код записи."
            set relativePath to item 3 of parts
            if relativePath contains ".." or relativePath starts with "/" or relativePath contains (character id 92) then error "Недопустимый путь."
            resultObject's setObject:relativePath forKey:("library/" & category & "/" & recordID & ".docx")
        end if
    end repeat
    return resultObject
end localManifest

on hashFile(filePath)
    set resultText to do shell script "/usr/bin/shasum -a 256 -- " & quoted form of filePath
    return word 1 of resultText
end hashFile

on downloadBlob(baseRoute, sha, targetPath, tokenValue, tempPath)
    set blob to checkedGET(baseRoute & "/git/blobs/" & sha, tokenValue, tempPath)
    if (blob's objectForKey:"encoding") as text is not "base64" then error "Некорректный формат файла GitHub."
    writeText(tempPath & "/blob.base64", (blob's objectForKey:"content") as text)
    do shell script "/usr/bin/base64 -D -i " & quoted form of (tempPath & "/blob.base64") & " -o " & quoted form of (tempPath & "/document.docx")
    -- Validate package before it can enter the user's library. No extracted archive paths are written.
    do shell script "/usr/bin/unzip -t " & quoted form of (tempPath & "/document.docx") & " >/dev/null && /usr/bin/unzip -Z -1 " & quoted form of (tempPath & "/document.docx") & " | /usr/bin/grep -Fx 'word/document.xml' >/dev/null"
    set packageNames to do shell script "/usr/bin/unzip -Z -1 " & quoted form of (tempPath & "/document.docx")
    if packageNames contains "vbaProject.bin" then error "Получен файл с макросами вместо обычного DOCX."
    do shell script "/bin/cp " & quoted form of (tempPath & "/document.docx") & " " & quoted form of targetPath
end downloadBlob

on loadState(rootPath, scope)
    set statePath to rootPath & "/sync-state.json"
    if fileExists(statePath) then
        set stateObject to parseJSON(readText(statePath))
        if (stateObject's objectForKey:"scope") as text is not scope then error "Библиотека связана с другим репозиторием или веткой. Выберите отдельную локальную папку; смена адреса не должна переносить договоры автоматически."
    else
        set stateObject to dictionary()
        stateObject's setObject:scope forKey:"scope"
        stateObject's setObject:(dictionary()) forKey:"records"
    end if
    return stateObject
end loadState

on syncLibrary(parameterText)
    set tempPath to ""
    try
        set parts to splitText(parameterText, tab)
        if (count parts) is not 4 then error "Некорректные параметры синхронизации."
        set rootPath to item 1 of parts
        set owner to item 2 of parts
        set repo to item 3 of parts
        set branch to item 4 of parts
        if not validID(owner) or not validID(repo) or not validBranch(branch) then error "Некорректный репозиторий или ветка."
        if branch is in {"main", "master"} then error "Основная ветка запрещена."
        set scope to owner & "/" & repo & "@" & branch
        set stateObject to loadState(rootPath, scope)
        set recordMap to stateObject's objectForKey:"records"
        set localFiles to localManifest(rootPath)
        set tokenValue to getToken()
        set tempPath to temporaryFolder()
        set baseRoute to "/repos/" & owner & "/" & repo
        set repoInfo to checkedGET(baseRoute, tokenValue, tempPath)
        if not ((repoInfo's objectForKey:"private") as boolean) then error "Разрешён только приватный репозиторий."
        if owner is "serebracode" and repo is "licensebuilder" then error "Это репозиторий кода. Используйте отдельный архив лицензий."
        set refInfo to checkedGET(baseRoute & "/git/ref/heads/" & branch, tokenValue, tempPath)
        set commitSHA to ((refInfo's objectForKey:"object")'s objectForKey:"sha") as text
        set commitInfo to checkedGET(baseRoute & "/git/commits/" & commitSHA, tokenValue, tempPath)
        set treeSHA to ((commitInfo's objectForKey:"tree")'s objectForKey:"sha") as text
        set treeInfo to checkedGET(baseRoute & "/git/trees/" & treeSHA & "?recursive=1", tokenValue, tempPath)
        if (treeInfo's objectForKey:"truncated") as boolean then error "Библиотека GitHub слишком велика. Данные не перезаписаны."
        set remoteFiles to dictionary()
        set treeEntries to treeInfo's objectForKey:"tree"
        repeat with entryIndex from 0 to ((treeEntries's |count|()) as integer) - 1
            set entryObject to treeEntries's objectAtIndex:entryIndex
            set remotePath to (entryObject's objectForKey:"path") as text
            set segments to splitText(remotePath, "/")
            if (count segments) is 3 then
                if item 1 of segments is "library" and item 2 of segments is in {"templates", "modules", "documents"} and remotePath ends with ".docx" then
                    set recordID to text 1 thru -6 of (item 3 of segments)
                    if validID(recordID) and (entryObject's objectForKey:"type") as text is "blob" then remoteFiles's setObject:(entryObject's objectForKey:"sha") forKey:remotePath
                end if
            end if
        end repeat
        set allPaths to current application's NSMutableSet's setWithArray:(localFiles's allKeys())
        allPaths's addObjectsFromArray:(remoteFiles's allKeys())
        allPaths's addObjectsFromArray:(recordMap's allKeys())
        set reportText to ""
        set incomingText to ""
        repeat with pathValue in (allPaths's allObjects() as list)
            set remotePath to pathValue as text
            set segments to splitText(remotePath, "/")
            set category to item 2 of segments
            set recordID to text 1 thru -6 of (item 3 of segments)
            set baseline to recordMap's objectForKey:remotePath
            if baseline is missing value then set baseline to dictionary()
            set oldSHA to baseline's objectForKey:"sha"
            if oldSHA is missing value then set oldSHA to ""
            set oldHash to baseline's objectForKey:"hash"
            if oldHash is missing value then set oldHash to ""
            set remoteSHA to remoteFiles's objectForKey:remotePath
            if remoteSHA is missing value then set remoteSHA to ""
            set relativePath to localFiles's objectForKey:remotePath
            set localHash to ""
            if relativePath is not missing value then set localHash to hashFile(rootPath & "/" & (relativePath as text))
            set pending to baseline's objectForKey:"pending"
            if pending is not missing value and (pending as boolean) then
                set incomingName to (baseline's objectForKey:"incoming") as text
                set incomingText to incomingText & category & tab & recordID & tab & incomingName & linefeed
            else if (remoteSHA as text) is not (oldSHA as text) and localHash is not "" and localHash is not (oldHash as text) then
                if (remoteSHA as text) is not "" then
                    downloadBlob(baseRoute, remoteSHA as text, rootPath & "/conflicts/" & category & "__" & recordID & "__" & (remoteSHA as text) & ".docx", tokenValue, tempPath)
                end if
                set reportText to reportText & "Конфликт: " & category & "/" & recordID & ". Локальная версия не перезаписана." & linefeed
            else if (remoteSHA as text) is "" and (oldSHA as text) is not "" then
                set reportText to reportText & "Удалённая запись удалена: " & recordID & ". Локальная версия сохранена." & linefeed
            else if localHash is not "" and localHash is not (oldHash as text) then
                set payload to dictionary()
                set encoded to do shell script "/usr/bin/base64 -i " & quoted form of (rootPath & "/" & (relativePath as text))
                payload's setObject:encoded forKey:"content"
                payload's setObject:branch forKey:"branch"
                payload's setObject:("Save STF " & category & "/" & recordID) forKey:"message"
                if (remoteSHA as text) is not "" then payload's setObject:remoteSHA forKey:"sha"
                set response to requestJSON("PUT", baseRoute & "/contents/" & remotePath, payload, tokenValue, tempPath)
                if item 1 of response is in {200, 201} then
                    set newSHA to (((item 2 of response)'s objectForKey:"content")'s objectForKey:"sha") as text
                    baseline's setObject:newSHA forKey:"sha"
                    baseline's setObject:localHash forKey:"hash"
                    recordMap's setObject:baseline forKey:remotePath
                    set reportText to reportText & "Отправлено: " & category & "/" & recordID & linefeed
                else
                    set reportText to reportText & "GitHub HTTP " & (item 1 of response) & ": " & recordID & ". Локальная версия сохранена." & linefeed
                end if
            else if (remoteSHA as text) is not "" and ((remoteSHA as text) is not (oldSHA as text) or localHash is "") then
                set incomingName to category & "__" & recordID & "__" & (remoteSHA as text) & ".docx"
                set targetPath to rootPath & "/incoming/" & incomingName
                downloadBlob(baseRoute, remoteSHA as text, targetPath, tokenValue, tempPath)
                baseline's setObject:remoteSHA forKey:"sha"
                baseline's setObject:(hashFile(targetPath)) forKey:"hash"
                baseline's setObject:true forKey:"pending"
                baseline's setObject:incomingName forKey:"incoming"
                recordMap's setObject:baseline forKey:remotePath
                set incomingText to incomingText & category & tab & recordID & tab & incomingName & linefeed
                set reportText to reportText & "Получено: " & category & "/" & recordID & linefeed
            end if
        end repeat
        -- State is written before the inbox list. Pending downloads never upload until Word acknowledges them.
        writeText(rootPath & "/sync-state.json", jsonText(stateObject))
        writeText(rootPath & "/incoming-list.tsv", incomingText)
        cleanTemp(tempPath)
        if reportText is "" then return "Синхронизация: изменений нет."
        return reportText
    on error messageText
        if tempPath is not "" then cleanTemp(tempPath)
        return "ERROR:" & messageText
    end try
end syncLibrary

on ackIncoming(rootPath)
    set statePath to rootPath & "/sync-state.json"
    if not fileExists(statePath) then return "OK"
    set stateObject to parseJSON(readText(statePath))
    set recordMap to stateObject's objectForKey:"records"
    repeat with lineText in paragraphs of readText(rootPath & "/incoming-list.tsv")
        if (lineText as text) is not "" then
            set parts to splitText(lineText as text, tab)
            if (count parts) is not 3 then error "Повреждён список подтверждённых файлов."
            set remotePath to "library/" & (item 1 of parts) & "/" & (item 2 of parts) & ".docx"
            set recordObject to recordMap's objectForKey:remotePath
            if recordObject is not missing value then
                set incomingName to recordObject's objectForKey:"incoming"
                if incomingName is not missing value and (incomingName as text) is (item 3 of parts) then
                    recordObject's removeObjectForKey:"pending"
                    recordObject's removeObjectForKey:"incoming"
                end if
            end if
        end if
    end repeat
    writeText(statePath, jsonText(stateObject))
    writeText(rootPath & "/incoming-list.tsv", "")
    return "OK"
end ackIncoming

on backupLibrary(rootPath)
    set target to choose file name with prompt "Сохранить резервную копию библиотеки STF" default name "STF-Library.zip"
    do shell script "/usr/bin/ditto -c -k --keepParent " & quoted form of rootPath & " " & quoted form of POSIX path of target
    return "Резервная копия сохранена. Она содержит договоры и локальные редакции, но не токен Keychain."
end backupLibrary

on resolveConflict(parameterText)
    set tempPath to ""
    try
        set parts to splitText(parameterText, tab)
        if (count parts) is not 8 then error "Некорректные параметры разрешения конфликта."
        set rootPath to item 1 of parts
        set owner to item 2 of parts
        set repo to item 3 of parts
        set branch to item 4 of parts
        set category to item 5 of parts
        set recordID to item 6 of parts
        set expectedSHA to item 7 of parts
        set choice to item 8 of parts
        if not validID(owner) or not validID(repo) or not validBranch(branch) or not validID(recordID) then error "Некорректные параметры."
        if branch is in {"main", "master"} or category is not in {"documents", "templates", "modules"} or choice is not in {"local", "remote"} then error "Недопустимый выбор."
        if (length of expectedSHA) is not 40 or not validID(expectedSHA) then error "Некорректная редакция GitHub."
        set tokenValue to getToken()
        set tempPath to temporaryFolder()
        set baseRoute to "/repos/" & owner & "/" & repo
        set repoInfo to checkedGET(baseRoute, tokenValue, tempPath)
        if not ((repoInfo's objectForKey:"private") as boolean) then error "Только приватный репозиторий."
        if (repoInfo's objectForKey:"default_branch") as text is branch then error "Основная ветка запрещена."
        set remotePath to "library/" & category & "/" & recordID & ".docx"
        set remoteInfo to checkedGET(baseRoute & "/contents/" & remotePath & "?ref=" & branch, tokenValue, tempPath)
        if (remoteInfo's objectForKey:"sha") as text is not expectedSHA then error "GitHub изменился после сравнения. Запустите синхронизацию и сравните версии заново."
        set localFiles to localManifest(rootPath)
        set relativePath to localFiles's objectForKey:remotePath
        if relativePath is missing value then error "Локальная запись не найдена."
        set remoteCopy to rootPath & "/conflicts/" & category & "__" & recordID & "__" & expectedSHA & ".docx"
        downloadBlob(baseRoute, expectedSHA, remoteCopy, tokenValue, tempPath)
        set scope to owner & "/" & repo & "@" & branch
        set stateObject to loadState(rootPath, scope)
        set recordMap to stateObject's objectForKey:"records"
        set baseline to dictionary()
        baseline's setObject:expectedSHA forKey:"sha"
        if choice is "local" then
            -- Empty baseline hash deliberately marks the reviewed local version for a SHA-checked upload.
            baseline's setObject:"" forKey:"hash"
        else
            set suffix to do shell script "/bin/date +%Y%m%d-%H%M%S"
            do shell script "/bin/cp " & quoted form of (rootPath & "/" & (relativePath as text)) & " " & quoted form of (rootPath & "/conflicts/" & category & "__" & recordID & "__local-" & suffix & ".docx")
            set incomingName to category & "__" & recordID & "__" & expectedSHA & ".docx"
            do shell script "/bin/cp " & quoted form of remoteCopy & " " & quoted form of (rootPath & "/incoming/" & incomingName)
            baseline's setObject:(hashFile(remoteCopy)) forKey:"hash"
            baseline's setObject:true forKey:"pending"
            baseline's setObject:incomingName forKey:"incoming"
            writeText(rootPath & "/incoming-list.tsv", category & tab & recordID & tab & incomingName & linefeed)
        end if
        recordMap's setObject:baseline forKey:remotePath
        writeText(rootPath & "/sync-state.json", jsonText(stateObject))
        cleanTemp(tempPath)
        return "Выбор сохранён. Обе версии оставлены в локальной библиотеке."
    on error messageText
        if tempPath is not "" then cleanTemp(tempPath)
        return "ERROR:" & messageText
    end try
end resolveConflict

on validBranch(value)
    if value = "" or (length of value) > 200 or value is in {"main", "master"} then return false
    repeat with part in splitText(value, "/")
        if not validID(part as text) then return false
    end repeat
    return true
end validBranch

-- Native pickers run only when the user explicitly invokes an import/folder command.
on pickerInitialFolder(initialPath)
    if initialPath is "" then return missing value
    try
        set candidate to (POSIX file initialPath) as alias
        if folder of (info for candidate) then return candidate
    end try
    return missing value
end pickerInitialFolder

on chooseDocxPath(promptText, initialFolder)
    if initialFolder is missing value then
        set chosen to choose file with prompt promptText of type {"org.openxmlformats.wordprocessingml.document", "docx"} multiple selections allowed false
    else
        set chosen to choose file with prompt promptText of type {"org.openxmlformats.wordprocessingml.document", "docx"} default location initialFolder multiple selections allowed false
    end if
    return POSIX path of chosen
end chooseDocxPath

on pickDocx(parameterText)
    try
        set parts to splitText(parameterText, tab)
        set promptText to item 1 of parts
        set initialPath to ""
        if (count of parts) > 1 then set initialPath to item 2 of parts
        set selectedPath to chooseDocxPath(promptText, pickerInitialFolder(initialPath))
        set extensionText to ((current application's NSString's stringWithString:selectedPath)'s pathExtension()'s lowercaseString()) as text
        if extensionText is not "docx" then error "Выберите документ в формате DOCX."
        return selectedPath
    on error messageText number errorNumber
        if errorNumber is -128 then return ""
        return "ERROR:" & messageText
    end try
end pickDocx

on chooseLibraryFolderPath()
    set chosen to choose folder with prompt "Папка локальной библиотеки License Builder"
    return POSIX path of chosen
end chooseLibraryFolderPath

on pickLibraryFolder(ignored)
    try
        set selectedPath to chooseLibraryFolderPath()
        if (length of selectedPath) > 1 and selectedPath ends with "/" then set selectedPath to text 1 thru -2 of selectedPath
        return selectedPath
    on error messageText number errorNumber
        if errorNumber is -128 then return ""
        return "ERROR:" & messageText
    end try
end pickLibraryFolder
