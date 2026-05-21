@echo off
setlocal EnableExtensions
title Excel Repair

cls

:: Check admin rights
net session >nul 2>&1
if %errorlevel% neq 0 (
    echo [!] Administrator privileges required.
    echo Right-click and select "Run as administrator".
    echo.
    pause
    exit /b 1
)

set "LOGDIR=%USERPROFILE%\Desktop\Excel_Repair_Logs"
if not exist "%LOGDIR%" mkdir "%LOGDIR%"
set "LOGFILE=%LOGDIR%\Excel_Repair_Log.txt"
set "PSHELPER=%TEMP%\Excel_Repair_Progress_Helper.ps1"

echo Repair started: %date% %time% > "%LOGFILE%"
echo Log file: %LOGFILE% >> "%LOGFILE%"
echo. >> "%LOGFILE%"

echo Closing Excel and Office background processes...
taskkill /f /im excel.exe >> "%LOGFILE%" 2>&1
taskkill /f /im msosync.exe >> "%LOGFILE%" 2>&1
taskkill /f /im officeclicktorun.exe >> "%LOGFILE%" 2>&1

echo.
echo [1/5] Disabling Office hardware graphics acceleration...
reg add "HKCU\Software\Microsoft\Office\16.0\Common\Graphics" /v DisableHardwareAcceleration /t REG_DWORD /d 1 /f >> "%LOGFILE%" 2>&1

if %errorlevel% neq 0 (
    echo [!] Registry change failed.
    echo [!] Registry change failed. >> "%LOGFILE%"
) else (
    echo [+] Registry change completed.
    echo [+] Registry change completed. >> "%LOGFILE%"
)

echo.
echo [2/5] Clearing Office Document Cache...
if exist "%LOCALAPPDATA%\Microsoft\Office\16.0\OfficeFileCache" (
    rmdir /s /q "%LOCALAPPDATA%\Microsoft\Office\16.0\OfficeFileCache" >> "%LOGFILE%" 2>&1
    if %errorlevel% neq 0 (
        echo [!] Office cache removal failed.
        echo [!] Office cache removal failed. >> "%LOGFILE%"
    ) else (
        echo [+] Office cache removed.
        echo [+] Office cache removed. >> "%LOGFILE%"
    )
) else (
    echo [-] Office cache folder not found. Skipped.
    echo [-] Office cache folder not found. Skipped. >> "%LOGFILE%"
)

echo.
echo [3/5] Running Office Online Repair...
if exist "%ProgramFiles%\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe" (
    "%ProgramFiles%\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe" scenario=Repair platform=x64 culture=en-us RepairType=FullRepair DisplayLevel=True >> "%LOGFILE%" 2>&1
) else (
    echo [!] OfficeClickToRun.exe not found.
    echo [!] OfficeClickToRun.exe not found. >> "%LOGFILE%"
)

:: Create temporary PowerShell helper for progress bars
> "%PSHELPER%" echo param(
>> "%PSHELPER%" echo     [Parameter(Mandatory=$true)][string]$Name,
>> "%PSHELPER%" echo     [Parameter(Mandatory=$true)][string]$FilePath,
>> "%PSHELPER%" echo     [Parameter(Mandatory=$true)][string[]]$Arguments,
>> "%PSHELPER%" echo     [Parameter(Mandatory=$true)][string]$LogFile
>> "%PSHELPER%" echo ^)
>> "%PSHELPER%" echo.
>> "%PSHELPER%" echo Add-Content -Path $LogFile -Value ""
>> "%PSHELPER%" echo Add-Content -Path $LogFile -Value "===== $Name started: $(Get-Date) ====="
>> "%PSHELPER%" echo.
>> "%PSHELPER%" echo $psi = New-Object System.Diagnostics.ProcessStartInfo
>> "%PSHELPER%" echo $psi.FileName = $FilePath
>> "%PSHELPER%" echo foreach ($arg in $Arguments^) { [void]$psi.ArgumentList.Add($arg^) }
>> "%PSHELPER%" echo $psi.RedirectStandardOutput = $true
>> "%PSHELPER%" echo $psi.RedirectStandardError = $true
>> "%PSHELPER%" echo $psi.UseShellExecute = $false
>> "%PSHELPER%" echo $psi.CreateNoWindow = $true
>> "%PSHELPER%" echo $p = New-Object System.Diagnostics.Process
>> "%PSHELPER%" echo $p.StartInfo = $psi
>> "%PSHELPER%" echo [void]$p.Start(^)
>> "%PSHELPER%" echo $percent = 0
>> "%PSHELPER%" echo while (-not $p.StandardOutput.EndOfStream^) {
>> "%PSHELPER%" echo     $line = $p.StandardOutput.ReadLine(^)
>> "%PSHELPER%" echo     Add-Content -Path $LogFile -Value $line
>> "%PSHELPER%" echo     if ($line -match '(\d{1,3}(?:\.\d+)?)\s*%%'^) {
>> "%PSHELPER%" echo         $percent = [int][math]::Min(100, [math]::Round([double]$matches[1]^)^)
>> "%PSHELPER%" echo         Write-Progress -Activity $Name -Status "$percent%% complete" -PercentComplete $percent
>> "%PSHELPER%" echo     } elseif ($line -match 'Verification\s+(\d{1,3})%%\s+complete'^) {
>> "%PSHELPER%" echo         $percent = [int]$matches[1]
>> "%PSHELPER%" echo         Write-Progress -Activity $Name -Status "$percent%% complete" -PercentComplete $percent
>> "%PSHELPER%" echo     }
>> "%PSHELPER%" echo     Write-Host $line
>> "%PSHELPER%" echo }
>> "%PSHELPER%" echo $err = $p.StandardError.ReadToEnd(^)
>> "%PSHELPER%" echo if ($err^) { Add-Content -Path $LogFile -Value $err; Write-Host $err }
>> "%PSHELPER%" echo $p.WaitForExit(^)
>> "%PSHELPER%" echo Write-Progress -Activity $Name -Completed
>> "%PSHELPER%" echo Add-Content -Path $LogFile -Value "===== $Name finished: $(Get-Date^) ExitCode: $($p.ExitCode^) ====="
>> "%PSHELPER%" echo exit $p.ExitCode

echo.
echo [4/5] Running DISM RestoreHealth...
powershell -NoProfile -ExecutionPolicy Bypass -File "%PSHELPER%" -Name "DISM RestoreHealth" -FilePath "DISM.exe" -Arguments "/Online","/Cleanup-Image","/RestoreHealth" -LogFile "%LOGFILE%"

if %errorlevel% neq 0 (
    echo [!] DISM finished with errors. Check the log.
    echo [!] DISM finished with errors. >> "%LOGFILE%"
) else (
    echo [+] DISM completed.
    echo [+] DISM completed. >> "%LOGFILE%"
)

echo.
echo [5/5] Running SFC ScanNow...
powershell -NoProfile -ExecutionPolicy Bypass -File "%PSHELPER%" -Name "SFC ScanNow" -FilePath "sfc.exe" -Arguments "/scannow" -LogFile "%LOGFILE%"

if %errorlevel% neq 0 (
    echo [!] SFC finished with errors or repair required. Check the log.
    echo [!] SFC finished with errors or repair required. >> "%LOGFILE%"
) else (
    echo [+] SFC completed.
    echo [+] SFC completed. >> "%LOGFILE%"
)

del "%PSHELPER%" >nul 2>&1

echo.
echo ==========================================
echo Complete
echo ==========================================
echo.
echo Log saved here:
echo %LOGFILE%
echo.

echo DISM Summary:
findstr /i /c:"The restore operation completed successfully" /c:"The component store corruption was repaired" /c:"No component store corruption detected" /c:"Error:" "%LOGFILE%"
echo.

echo SFC Summary:
findstr /i /c:"Windows Resource Protection" "%LOGFILE%"
echo.

choice /m "Restart laptop now"

if %errorlevel% equ 1 (
    shutdown /r /t 10
) else (
    echo Restart skipped. Manual reboot recommended later.
)

echo.
pause
endlocal
