Attribute VB_Name = "DemoLibFileTools"
'''=============================================================================
''' VBA FileTools - Usage Demos
''' ---------------------------------------------
''' https://github.com/cristianbuse/VBA-FileTools
''' ---------------------------------------------
''' Open the Immediate Window (Ctrl+G on Windows / Cmd+Ctrl+G on Mac) and run:
'''   - RunAllDemos               : Runs every non-interactive demo in one go
'''   - Demo_PathFormatting       : BuildPath, FixPathSeparators, ParentFolder,
'''                                 GetRelativePath, FixFileName, DecodeURL
'''   - Demo_FileAndFolderOps     : Create/Copy/Move/Delete files & folders,
'''                                 GetFiles, GetFolders, IsFile/IsFolder, etc.
'''   - Demo_OneDriveAndRemote    : GetLocalPath, GetRemotePath,
'''                                 GetMainBusinessURLs (OneDrive/SharePoint/UNC)
'''   - Demo_SystemFolders        : GetKnownFolderPath (Win) /
'''                                 GetSpecialFolderPath (Mac)
'''   - Demo_TextAndBytes         : ConvertText (UTF-8 <-> UTF-16) and ReadBytes
'''   - Demo_InteractiveDialogs   : BrowseForFolder and BrowseForFiles (UI)
'''=============================================================================
Option Explicit

#Const Windows = (Mac = 0)

'*******************************************************************************
'Runs all non-interactive demos and prints results to the Immediate Window
'*******************************************************************************
Public Sub RunAllDemos()
    Debug.Print String$(76, "=")
    Debug.Print "VBA-FileTools - Complete Demo Walkthrough"
    Debug.Print String$(76, "=")
    Debug.Print
    '
    Demo_PathFormatting
    Demo_FileAndFolderOps
    Demo_SystemFolders
    Demo_OneDriveAndRemote
    Demo_TextAndBytes
    '
    Debug.Print String$(76, "=")
    Debug.Print "Done! Tip: Run 'Demo_InteractiveDialogs' to try the file/folder pickers."
    Debug.Print String$(76, "=")
End Sub

'*******************************************************************************
'1. Path Formatting, Sanitization, Relative Paths, and URL Decoding
'   (Pure string operations - does not touch the file system)
'*******************************************************************************
Public Sub Demo_PathFormatting()
    PrintHeader "1. Path Formatting & Sanitization"
    '
    Debug.Print "Platform path separator (PATH_SEPARATOR): " & PATH_SEPARATOR
    Debug.Print
    '
    'BuildPath & FixPathSeparators
    #If Mac Then
        Debug.Print "BuildPath:"
        Debug.Print "  -> " & BuildPath("/Users/Alex/Projects", "2026/Q4", "Budget.xlsx")
        Debug.Print "FixPathSeparators (mixed slashes, '.', and '..'):"
        Debug.Print "  -> " & FixPathSeparators("//Users\\Alex/Projects/./Drafts/../Budget.xlsx")
        Debug.Print "ParentFolder:"
        Debug.Print "  -> " & ParentFolder("/Users/Alex/Projects/Budget.xlsx")
        Debug.Print "GetRelativePath:"
        Debug.Print "  -> " & GetRelativePath("/Users/Alex/Projects/Data/input.csv", "/Users/Alex/Projects/Reports/")
    #Else
        Debug.Print "BuildPath:"
        Debug.Print "  -> " & BuildPath("C:\Users\Alex\Projects", "2026/Q4", "Budget.xlsx")
        Debug.Print "FixPathSeparators (mixed slashes, '.', and '..'):"
        Debug.Print "  -> " & FixPathSeparators("C://\Users/\Alex/Projects/./Drafts/../Budget.xlsx")
        Debug.Print "FixPathSeparators (file:// URI and UNC path):"
        Debug.Print "  -> " & FixPathSeparators("file:///C:/Users/Alex/Report.pdf")
        Debug.Print "  -> " & FixPathSeparators("\\\\TeamServer\\Shared///Dept\\Summary.xlsx")
        Debug.Print "ParentFolder:"
        Debug.Print "  -> " & ParentFolder("C:\Users\Alex\Projects\Budget.xlsx")
        Debug.Print "GetRelativePath (between sibling folders):"
        Debug.Print "  -> " & GetRelativePath("C:\Projects\Data\input.csv", "C:\Projects\Reports\")
    #End If
    Debug.Print
    '
    'FixFileName
    Dim rawName As String
    #If Mac Then
        rawName = "...Draft: Q4 / Summary"
    #Else
        rawName = "Draft: Q4 * Summary? <Final> | v1 . . "
    #End If
    Debug.Print "FixFileName:"
    Debug.Print "  Raw   : [" & rawName & "]"
    Debug.Print "  Fixed : [" & FixFileName(rawName) & "]"
    #If Windows Then
        Debug.Print "  Reserved 'CON.txt' -> [" & FixFileName("CON.txt") & "] (empty = rejected)"
    #End If
    Debug.Print
    '
    'DecodeURL (useful for Word's ActiveDocument.Path or browser-copied SharePoint URLs)
    Const encodedURL As String = "https://contoso.sharepoint.com/sites/Finance/Shared%20Documents/Caf%C3%A9%20%26%202026%20Plan.xlsx"
    Debug.Print "DecodeURL:"
    Debug.Print "  Encoded : " & encodedURL
    Debug.Print "  Decoded : " & DecodeURL(encodedURL)
    Debug.Print
End Sub

'*******************************************************************************
'2. File & Folder Operations in a Safe Temporary Sandbox
'   Creates a temporary folder, exercises file/folder methods, and cleans up
'*******************************************************************************
Public Sub Demo_FileAndFolderOps()
    PrintHeader "2. File & Folder Operations (Self-Cleaning Temp Sandbox)"
    '
    Dim demoRoot As String: demoRoot = BuildPath(GetDemoTempDir(), "VBA_FileTools_Demo")
    DeleteFolder demoRoot, deleteContents:=True 'Ensure clean start
    '
    'CreateFolder (automatically creates all missing intermediate folders)
    Dim reportsDir As String: reportsDir = BuildPath(demoRoot, "Reports", "2026", "Active")
    Dim archiveDir As String: archiveDir = BuildPath(demoRoot, "Reports", "2026", "Archive")
    Dim unicodeDir As String: unicodeDir = BuildPath(demoRoot, "Caf" & ChrW$(&HE9) & " Notes")
    '
    Debug.Print "Creating nested folders..."
    Debug.Print "  CreateFolder(Active)  : " & CreateFolder(reportsDir)
    Debug.Print "  CreateFolder(Archive) : " & CreateFolder(archiveDir)
    Debug.Print "  CreateFolder(Unicode) : " & CreateFolder(unicodeDir)
    Debug.Print "  IsFolder(demoRoot)    : " & IsFolder(demoRoot)
    Debug.Print "  IsFolderEditable      : " & IsFolderEditable(demoRoot)
    Debug.Print
    '
    'Create a sample text file and demonstrate CopyFile / MoveFile / IsFile / GetFileOwner
    Dim originalFile As String: originalFile = BuildPath(reportsDir, "Q1_Notes.txt")
    Dim copiedFile As String:   copiedFile = BuildPath(unicodeDir, "Q1_Notes_Copy.txt")
    Dim archivedFile As String: archivedFile = BuildPath(archiveDir, "Q1_Notes_Archived.txt")
    '
    WriteSampleTextFile originalFile, "Sample report generated at " & Format$(Now(), "yyyy-mm-dd hh:nn:ss")
    Debug.Print "Working with files..."
    Debug.Print "  IsFile(Q1_Notes.txt)  : " & IsFile(originalFile)
    #If Windows Then
        Debug.Print "  GetFileOwner          : " & GetFileOwner(originalFile)
    #End If
    Debug.Print "  CopyFile to Unicode   : " & CopyFile(originalFile, copiedFile)
    '
    'Demonstrate overwriting a ReadOnly file when failIfExists:=False
    SetAttr copiedFile, vbReadOnly
    Debug.Print "  CopyFile (failIfExists:=True on existing)  : " & CopyFile(originalFile, copiedFile, failIfExists:=True)
    Debug.Print "  CopyFile (failIfExists:=False on ReadOnly) : " & CopyFile(originalFile, copiedFile, failIfExists:=False)
    Debug.Print "  MoveFile to Archive   : " & MoveFile(originalFile, archivedFile)
    Debug.Print
    '
    'CopyFolder & MoveFolder
    Dim backupDir As String:  backupDir = BuildPath(demoRoot, "Reports_Backup")
    Dim renamedDir As String: renamedDir = BuildPath(demoRoot, "Reports_2026_Snapshot")
    Debug.Print "Working with folders..."
    Debug.Print "  CopyFolder -> Backup  : " & CopyFolder(BuildPath(demoRoot, "Reports"), backupDir, includeSubFolders:=True)
    Debug.Print "  MoveFolder -> Renamed : " & MoveFolder(backupDir, renamedDir)
    Debug.Print
    '
    'Enumerate folders and files with GetFolders / GetFiles
    Dim item As Variant
    Debug.Print "Subfolders inside demo workspace (" & GetFolders(demoRoot, includeSubFolders:=True).Count & "):"
    For Each item In GetFolders(demoRoot, includeSubFolders:=True)
        Debug.Print "  [Dir]  " & GetRelativePath(CStr(item), demoRoot)
    Next item
    Debug.Print "Files inside demo workspace (" & GetFiles(demoRoot, includeSubFolders:=True, includeHidden:=True).Count & "):"
    For Each item In GetFiles(demoRoot, includeSubFolders:=True, includeHidden:=True)
        Debug.Print "  [File] " & GetRelativePath(CStr(item), demoRoot)
    Next item
    Debug.Print
    '
    'Clean up with DeleteFile and DeleteFolder
    Debug.Print "Cleaning up temporary demo workspace..."
    Debug.Print "  DeleteFile(Copy)      : " & DeleteFile(copiedFile)
    Debug.Print "  DeleteFolder(All)     : " & DeleteFolder(demoRoot, deleteContents:=True)
    Debug.Print "  Workspace exists now? : " & IsFolder(demoRoot)
    Debug.Print
End Sub

'*******************************************************************************
'3. Discovering Standard OS Folders (Windows KnownFolders / Mac SpecialFolders)
'*******************************************************************************
Public Sub Demo_SystemFolders()
    PrintHeader "3. Standard Operating System Folders"
    '
    #If Mac Then
        Debug.Print "Desktop            : " & GetSpecialFolderPath(sfc_Desktop)
        Debug.Print "Documents          : " & GetSpecialFolderPath(sfc_DocumentsFolder)
        Debug.Print "Downloads          : " & GetSpecialFolderPath(sfc_DownloadsFolder)
        Debug.Print "ApplicationSupport : " & GetSpecialFolderPath(sfc_ApplicationSupport, sfd_User)
    #Else
        Debug.Print "Desktop CLSID      : " & GetKnownFolderCLSID(kfID_Desktop)
        Debug.Print "Desktop Path       : " & GetKnownFolderPath(kfID_Desktop)
        Debug.Print "Documents Path     : " & GetKnownFolderPath(kfID_Documents)
        Debug.Print "Downloads Path     : " & GetKnownFolderPath(kfID_Downloads)
        Debug.Print "LocalAppData Path  : " & GetKnownFolderPath(kfID_LocalAppData)
    #End If
    Debug.Print
End Sub

'*******************************************************************************
'4. OneDrive / SharePoint / UNC Local <-> Remote Path Conversion
'*******************************************************************************
Public Sub Demo_OneDriveAndRemote()
    PrintHeader "4. OneDrive, SharePoint & UNC Path Conversion"
    '
    Dim urls As Collection: Set urls = GetMainBusinessURLs()
    Debug.Print "Synced OneDrive for Business account(s) detected: " & urls.Count
    '
    If urls.Count > 0 Then
        Dim mainURL As String:   mainURL = CStr(urls(1))
        Dim localRoot As String: localRoot = GetLocalPath(mainURL)
        Dim sampleWeb As String: sampleWeb = mainURL & "Projects/Quarterly%20Review.xlsx"
        Dim sampleLoc As String: sampleLoc = GetLocalPath(DecodeURL(sampleWeb))
        '
        Debug.Print "  Main Web Root   : " & mainURL
        Debug.Print "  Main Local Root : " & localRoot
        Debug.Print "  Sample URL (decoded -> local):"
        Debug.Print "    Web   : " & sampleWeb
        Debug.Print "    Local : " & sampleLoc
        Debug.Print "    Back  : " & GetRemotePath(sampleLoc)
    Else
        Debug.Print "  (No Business OneDrive accounts synced on this machine)"
    End If
    Debug.Print
    '
    'Check the host document/workbook path if running inside Excel or Word
    Dim hostPath As String: hostPath = GetHostDocumentPath()
    If LenB(hostPath) > 0 Then
        Debug.Print "Current host file/folder:"
        Debug.Print "  Raw Path    : " & hostPath
        Debug.Print "  Local Path  : " & GetLocalPath(DecodeURL(hostPath), returnInputOnFail:=True)
        Debug.Print "  Remote Path : " & GetRemotePath(GetLocalPath(DecodeURL(hostPath), returnInputOnFail:=True), returnInputOnFail:=False)
        Debug.Print
    End If
    '
    'Demonstrate safe fallback with returnInputOnFail:=True
    Const externalURL As String = "https://unmapped.example.com/shared/Report.xlsx"
    Debug.Print "Unmapped path fallback:"
    Debug.Print "  Strict (default)          : [" & GetLocalPath(externalURL) & "]"
    Debug.Print "  returnInputOnFail := True : [" & GetLocalPath(externalURL, returnInputOnFail:=True) & "]"
    Debug.Print
End Sub

'*******************************************************************************
'5. Text Encoding Conversion (UTF-8 <-> UTF-16) and Binary ReadBytes
'*******************************************************************************
Public Sub Demo_TextAndBytes()
    PrintHeader "5. Text Encoding (ConvertText) & Binary File Reading (ReadBytes)"
    '
    Dim sampleText As String
    sampleText = "Caf" & ChrW$(&HE9) & " " & ChrW$(&H2014) & " 100" & ChrW$(&H20AC)
    '
    'Encode VBA's native UTF-16LE String into UTF-8 bytes
    Dim utf8BytesAsStr As String
    utf8BytesAsStr = ConvertText(sampleText, toCode:=codeUTF8, fromCode:=codeUTF16LE)
    Debug.Print "Original text   : " & sampleText & " (" & Len(sampleText) & " chars, " & LenB(sampleText) & " UTF-16LE bytes)"
    Debug.Print "Encoded UTF-8   : " & LenB(utf8BytesAsStr) & " bytes"
    '
    'Write raw UTF-8 bytes to a temporary file, read back with ReadBytes, and decode
    Dim tempFile As String: tempFile = BuildPath(GetDemoTempDir(), "VBA_FileTools_UTF8_Demo.txt")
    Dim fn As Long: fn = FreeFile()
    Dim outBytes() As Byte: outBytes = utf8BytesAsStr
    '
    DeleteFile tempFile
    Open tempFile For Binary Access Write As #fn
    Put #fn, 1, outBytes
    Close #fn
    '
    Dim inBytes() As Byte
    ReadBytes tempFile, inBytes
    Dim rawReadStr As String: rawReadStr = inBytes
    Dim decodedText As String: decodedText = ConvertText(rawReadStr, toCode:=codeUTF16LE, fromCode:=codeUTF8)
    '
    Debug.Print "ReadBytes count : " & (UBound(inBytes) - LBound(inBytes) + 1) & " bytes"
    Debug.Print "Decoded back    : " & decodedText & " (matches original: " & (decodedText = sampleText) & ")"
    '
    #If Mac Then
        ClearConversionDescriptors
    #End If
    DeleteFile tempFile
    Debug.Print
End Sub

'*******************************************************************************
'6. Interactive File & Folder Picker Dialogs (Run Manually)
'*******************************************************************************
Public Sub Demo_InteractiveDialogs()
    PrintHeader "6. Interactive Dialogs (BrowseForFolder & BrowseForFiles)"
    '
    Dim chosenFolder As String
    chosenFolder = BrowseForFolder(dialogTitle:="Select any folder (or Cancel)")
    If LenB(chosenFolder) = 0 Then
        Debug.Print "BrowseForFolder: Cancelled by user."
        Exit Sub
    End If
    Debug.Print "Selected folder: " & chosenFolder
    '
    #If Mac Then
        Debug.Print "Note: BrowseForFiles is Windows-only (returns an empty Collection on Mac)."
    #Else
        Dim files As Collection
        Set files = BrowseForFiles(initialPath:=chosenFolder _
                                 , dialogTitle:="Select one or more files (or Cancel)" _
                                 , filterDesc:="All Files" _
                                 , filterExtensions:="*.*" _
                                 , allowMultiFiles:=True)
        If files.Count = 0 Then
            Debug.Print "BrowseForFiles: Cancelled by user."
        Else
            Dim f As Variant
            Debug.Print "Selected " & files.Count & " file(s):"
            For Each f In files
                Debug.Print "  -> " & f
            Next f
        End If
    #End If
    Debug.Print
End Sub

'===============================================================================
' Private Demo Helpers
'===============================================================================
Private Sub PrintHeader(ByRef title As String)
    Debug.Print String$(76, "-")
    Debug.Print title
    Debug.Print String$(76, "-")
End Sub

Private Function GetDemoTempDir() As String
    #If Mac Then
        GetDemoTempDir = "/tmp"
    #Else
        GetDemoTempDir = Environ$("TEMP")
        If LenB(GetDemoTempDir) = 0 Then GetDemoTempDir = Environ$("TMP")
    #End If
End Function

Private Sub WriteSampleTextFile(ByRef filePath As String, ByRef textContent As String)
    Dim fn As Long: fn = FreeFile()
    Open filePath For Output Access Write As #fn
    Print #fn, textContent
    Close #fn
End Sub

Private Function GetHostDocumentPath() As String
    On Error Resume Next
    Dim app As Object: Set app = Application
    If Not app Is Nothing Then
        GetHostDocumentPath = app.ThisWorkbook.FullName
        If LenB(GetHostDocumentPath) = 0 Then GetHostDocumentPath = app.ThisDocument.FullName
    End If
    On Error GoTo 0
End Function
