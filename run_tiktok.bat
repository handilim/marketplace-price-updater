@echo off
echo Drag your TikTok Excel file here:
set /p EXCEL=
echo Drag your vendor CSV file here:
set /p CSV=
marketplace_price_updater --marketplace tiktok --excel "%EXCEL%" --csv "%CSV%" --dry-run
echo.
echo If the preview looks correct, press any key to run for real.
pause
marketplace_price_updater --marketplace tiktok --excel "%EXCEL%" --csv "%CSV%"
pause
