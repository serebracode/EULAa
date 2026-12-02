-- Manual launcher only. Does not create a Word document or install a background agent.
on run
    try
        with timeout of 86400 seconds
            tell application "Microsoft Word"
                activate
                run VB macro macro name "STFLicenseBuilder.STFForm.STF_OpenForm"
            end tell
        end timeout
    on error messageText number errorNumber
        display dialog "Не удалось открыть License Builder в Word: " & messageText & return & "Проверьте установку надстройки и разрешение макросов." buttons {"OK"} default button "OK" with icon caution
    end try
end run
