# Clear unwanted shortcut hotkeys and remove desktop shortcut icons
# created by application installers (Kindle, Claude, Zoom, Postman, etc.).

function Remove-DesktopShortcut {
    param(
        [string[]]$Names
    )
    foreach ($name in $Names) {
        $shortcutPath = "$env:USERPROFILE\Desktop\$name.lnk"
        if (Test-Path -Path $shortcutPath) {
            Write-Host "Remove desktop shortcut: $shortcutPath"
            Remove-Item -Path $shortcutPath -Force
        }
    }
}

function Clear-KindleShortcuts {
    $searchPaths = @(
        "$env:APPDATA\Microsoft\Windows\Start Menu\Programs\Amazon\Amazon Kindle",
        "$env:USERPROFILE\Desktop"
    )

    $shell = New-Object -ComObject WScript.Shell

    foreach ($path in $searchPaths) {
        Get-ChildItem -Path $path -Recurse -Filter "*Kindle*.lnk" -ErrorAction SilentlyContinue | ForEach-Object {
            $shortcut = $shell.CreateShortcut($_.FullName)

            if ($shortcut.Hotkey -ne "") {
                Write-Host "Remove hot key: $($_.FullName) [$($shortcut.Hotkey)]"
                $shortcut.Hotkey = ""
                $shortcut.Save()
            }
        }
    }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell) | Out-Null
}

Clear-KindleShortcuts
Remove-DesktopShortcut -Names @("Kindle", "Claude", "Zoom Workplace", "Postman")
Write-Host "Finished"
