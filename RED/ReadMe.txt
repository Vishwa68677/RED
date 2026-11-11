1) Project Title: ReadBack Error Detection System.

2) Description: The "Readback error detection" application is a specialized Generative AI based software application designed to detect the mismatch in conversations between the train controller and the field technician or the field operators. Communication between the 2 parties is carried out over radio and the application monitors this conversation and looks for targeted information to compare between the conversations. In case of a mismatch an alert needs to be triggered to the train controller and this desktop application responsible for displaying Notification on the desktop app.

3) Installation:
	A) Extract the Provided "ReadbackErrorDetection.zip" file.
	B) Update the "ReadbackErrorDetection.bat" batch file with "MVVMWPFCRUD.exe" file full path in like C:\XXX\XXX\ReadbackErrorDetection\RED\MVVMWPFCRUD.exe.
	C) Update "SharedFolderPath" & "PopupSound" file full paths in "MVVMWPFCRUD.exe.config".
	   SharedFolderPath: Full path of the The folder which consists of mismatch alerts json files.
 	   PopupSound: Full path of the wav file which will be played along with the Mismatch popup.

4) Usage: 
	A) Whenever a new mismatch json file placed inside the "SharedFolder", mismatch popup will appear with blinking and sound, mouse over on the popup to stop the blinking.
	B) The popup contains "View" & "Dismiss" buttons. On clicking view button mismatch details will be displayed in the main application window & from there user can resolve it 		   by clicking on the "Resolve" button & the mismatch will be moved to "Past" tab
	C) On clicking "Dismiss" button mismatch alert will stay in the "Current" tab on the main window, user can resolve it later.
	D) User can filter the Comarision table to see only Errors by clicking on the "Show Errors" button & "Show All" to clear the filter.	

5) Contact Information: For Desktop application related queries please reach out to below mail ids
   To: Vishwanath Inamati "vishwanath.inamati@cyient.com"
   CC: Shanthan Kesera "shanthan.kesera@cyient.com"