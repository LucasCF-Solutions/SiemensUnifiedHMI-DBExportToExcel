#Before the Unified of Wincc and HMI all data from alarms and logging were store in .csv file, it was easy to open them in excel.
#Now with Unified it uses SQLite and it's harder to get this data.
#
#This programs exports most field in the alarm database and TagLogging.
#
#---------------HOW TO USE IT?-------------------------
#If you just want to export this to excel download the arquives in "dist" folder.
#
#-----Exporting Alarms list ----
#1-Find the folder "ALGDB" from the SD Card or WinCC;
#2-Copy the folder from SD card or WinCC to your prefereble folder in your PC;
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

------------HOW DO I CHANGE OR MODIFY THE PROGRAM --------------------
Everything was made in python 3.15 with help of Copilot.
Download the VS Code and install python envoriment
1-clone the program folder, inside are the two files with the scripts;
2-install al the libraries and packages necessary;
3-have fun doing the changes and testing;
4-When you have finish and have tested everything, Use PyInstaller to generate the .exe file.

Hope it helps you!

