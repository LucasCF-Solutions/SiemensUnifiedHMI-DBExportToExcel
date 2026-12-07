Until the unified version of Wincc and HMI all arquives were store in .csv file, it was easy to open them in excel.
Now with Unified it uses SQLite and it's harder to get this data.

This programs exports most field in the alarm database and TagLogging.

---------------HOW TO USE IT?-------------------------
If you just want to export this to excel download the arquives in "dist" folder.

-----Exporting Alarms list ----
1-Find the folder "ALGDB" from the SD Card or WinCC;
2-Copy the folder from SD card or WinCC to your prefereble folder in your PC;
3-Executes the ExportAlarms.exe;
4-Select the main database(usually is HMI_RT_1-AlarmLoggingDatabase.db3);
5-Select the columns/fields that you want;
6-click in Export;
7-wait some seconds, it usually takes 1 minute or more when there is a lot of dat;
8-a pop-up should appear when it finishes;
9-go to the "ALGDB" folder and a Excel file will be there with the data.

-----Exporting TagLogging list ----
1-Find the folder "TLGDB" from the SD Card or WinCC;
2-Copy the folder from SD card or WinCC to your prefereble folder in your PC;
3-Executes the ExportTagLogging.exe;
4-Select the main database(usually is HMI_RT_1-TagLoggingDatabase.db3);
5-The Tags will appear then select what you want(press ctrl to select more the one);
6-click in Export;
7-wait some seconds, it usually takes 1 minute or more when there is a lot of dat;
8-a pop-up should appear when it finishes;
9-go to the "TLGDB" folder and a Excel file will be there with the data.
