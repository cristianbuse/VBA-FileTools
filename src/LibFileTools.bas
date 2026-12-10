Attribute VB_Name = "LibFileTools"
'''=============================================================================
''' VBA FileTools
''' ---------------------------------------------
''' https://github.com/cristianbuse/VBA-FileTools
''' ---------------------------------------------
''' MIT License
'''
''' Copyright (c) 2012 Ion Cristian Buse
'''
''' Permission is hereby granted, free of charge, to any person obtaining a copy
''' of this software and associated documentation files (the "Software"), to
''' deal in the Software without restriction, including without limitation the
''' rights to use, copy, modify, merge, publish, distribute, sublicense, and/or
''' sell copies of the Software, and to permit persons to whom the Software is
''' furnished to do so, subject to the following conditions:
'''
''' The above copyright notice and this permission notice shall be included in
''' all copies or substantial portions of the Software.
'''
''' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
''' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
''' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
''' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
''' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING
''' FROM, OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS
''' IN THE SOFTWARE.
'''=============================================================================

'*******************************************************************************
'' Functions in this library module allow easy file system manipulation in VBA
'' regardless of:
''  - the host Application (Excel, Word, AutoCAD etc.)
''  - the operating system (Mac, Windows)
''  - application environment (x32, x64)
'' No extra library references are needed (e.g. Microsoft Scripting Runtime)
''
'' Public/Exposed methods:
''    - BrowseForFiles             (Windows only)
''    - BrowseForFolder
''    - BuildPath
''    - ClearConversionDescriptors (Mac only)
''    - ConvertText
''    - CopyFile
''    - CopyFolder
''    - CreateFolder
''    - DecodeURL
''    - DeleteFile
''    - DeleteFolder
''    - FixFileName
''    - FixPathSeparators
''    - GetFileOwner               (Windows only)
''    - GetFiles
''    - GetFolders
''    - GetKnownFolderCLSID        (Windows only)
''    - GetKnownFolderPath         (Windows only)
''    - GetLocalPath
''    - GetMainBusinessURLs
''    - GetRelativePath
''    - GetRemotePath
''    - GetSpecialFolderConstant   (Mac only)
''    - GetSpecialFolderDomain     (Mac only)
''    - GetSpecialFolderPath       (Mac only)
''    - IsFile
''    - IsFolder
''    - IsFolderEditable
''    - MoveFile
''    - MoveFolder
''    - ParentFolder
''    - ReadBytes
'*******************************************************************************

Option Explicit
Option Private Module

#Const Windows = (Mac = 0)

#If Mac Then
    #If VBA7 Then 'https://developer.apple.com/library/archive/documentation/System/Conceptual/ManPages_iPhoneOS/man3/iconv.3.html
        Private Declare PtrSafe Function iconv Lib "/usr/lib/libiconv.dylib" (ByVal cd As LongPtr, ByRef inBuf As LongPtr, ByRef inBytesLeft As LongPtr, ByRef outBuf As LongPtr, ByRef outBytesLeft As LongPtr) As LongPtr
        Private Declare PtrSafe Function iconv_open Lib "/usr/lib/libiconv.dylib" (ByVal toCode As LongPtr, ByVal fromCode As LongPtr) As LongPtr
        Private Declare PtrSafe Function iconv_close Lib "/usr/lib/libiconv.dylib" (ByVal cd As LongPtr) As Long
    #Else
        Private Declare Function iconv Lib "/usr/lib/libiconv.dylib" (ByVal cd As Long, ByRef inBuf As Long, ByRef inBytesLeft As Long, ByRef outBuf As Long, ByRef outBytesLeft As Long) As Long
        Private Declare Function iconv_open Lib "/usr/lib/libiconv.dylib" (ByVal toCode As Long, ByVal fromCode As Long) As Long
        Private Declare Function iconv_close Lib "/usr/lib/libiconv.dylib" (ByVal cd As Long) As Long
    #End If
#Else
    #If VBA7 Then
        Private Declare PtrSafe Function CommDlgExtendedError Lib "comdlg32.dll" () As Long
        Private Declare PtrSafe Function GetOpenFileNameW Lib "comdlg32.dll" (pOpenfilename As OPENFILENAME) As Long
        Private Declare PtrSafe Function CopyFileW Lib "kernel32" (ByVal lpExistingFileName As LongPtr, ByVal lpNewFileName As LongPtr, ByVal bFailIfExists As Long) As Long
        Private Declare PtrSafe Function DeleteFileW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
        Private Declare PtrSafe Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As LongPtr) As Long
        Private Declare PtrSafe Function GetFileSecurityW Lib "advapi32.dll" (ByVal lpFileName As LongPtr, ByVal RequestedInformation As Long, ByVal pSecurityDescriptor As LongPtr, ByVal nLength As Long, ByRef lpnLengthNeeded As Long) As Long
        Private Declare PtrSafe Function GetSecurityDescriptorOwner Lib "advapi32.dll" (ByVal pSecurityDescriptor As LongPtr, ByRef pOwner As LongPtr, ByRef lpbOwnerDefaulted As Long) As Long
        Private Declare PtrSafe Function LookupAccountSidW Lib "advapi32.dll" (ByVal lpSystemName As LongPtr, ByVal Sid As LongPtr, ByVal Name As LongPtr, ByRef cchName As Long, ByVal ReferencedDomainName As LongPtr, ByRef cchReferencedDomainName As Long, ByRef peUse As Long) As Long
        Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal codePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
        Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal codePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
        Private Declare PtrSafe Function SHGetKnownFolderPath Lib "shell32" (ByRef rfID As GUID, ByVal dwFlags As Long, ByVal hToken As LongPtr, ByRef pszPath As LongPtr) As Long
        Private Declare PtrSafe Function CLSIDFromString Lib "ole32" (ByVal lpszGuid As LongPtr, ByRef pGuid As GUID) As Long
        Private Declare PtrSafe Function lstrlenW Lib "kernel32" (ByVal lpString As LongPtr) As Long
        Private Declare PtrSafe Sub CoTaskMemFree Lib "ole32" (ByVal hMem As LongPtr)
        Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As LongPtr, ByVal Source As LongPtr, ByVal Length As LongPtr)
    #Else
        Private Declare Function CommDlgExtendedError Lib "comdlg32.dll" () As Long
        Private Declare Function GetOpenFileNameW Lib "comdlg32.dll" (pOpenfilename As OPENFILENAME) As Long
        Private Declare Function CopyFileW Lib "kernel32" (ByVal lpExistingFileName As Long, ByVal lpNewFileName As Long, ByVal bFailIfExists As Long) As Long
        Private Declare Function DeleteFileW Lib "kernel32" (ByVal lpFileName As Long) As Long
        Private Declare Function RemoveDirectoryW Lib "kernel32" (ByVal lpPathName As Long) As Long
        Private Declare Function GetFileSecurityW Lib "advapi32.dll" (ByVal lpFileName As Long, ByVal RequestedInformation As Long, ByVal pSecurityDescriptor As Long, ByVal nLength As Long, ByRef lpnLengthNeeded As Long) As Long
        Private Declare Function GetSecurityDescriptorOwner Lib "advapi32.dll" (ByVal pSecurityDescriptor As Long, ByRef pOwner As Long, ByRef lpbOwnerDefaulted As Long) As Long
        Private Declare Function LookupAccountSidW Lib "advapi32.dll" (ByVal lpSystemName As Long, ByVal Sid As Long, ByVal Name As Long, ByRef cchName As Long, ByVal ReferencedDomainName As Long, ByRef cchReferencedDomainName As Long, ByRef peUse As Long) As Long
        Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal codePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cchMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
        Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal codePage As Long, ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, ByVal lpMultiByteStr As Long, ByVal cchMultiByte As Long, ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
        Private Declare Function SHGetKnownFolderPath Lib "shell32" (rfID As Any, ByVal dwFlags As Long, ByVal hToken As Long, ppszPath As Long) As Long
        Private Declare Function CLSIDFromString Lib "ole32" (ByVal lpszGuid As Long, pGuid As Any) As Long
        Private Declare Function lstrlenW Lib "kernel32" (ByVal lpString As Long) As Long
        Private Declare Sub CoTaskMemFree Lib "ole32" (ByVal pv As Long)
        Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal Destination As Long, ByVal Source As Long, ByVal Length As Long)
    #End If
#End If

#If VBA7 = 0 Then
    Private Enum LongPtr
        [_]
    End Enum
#End If

Public Enum PageCode
    codeUTF8 = 65001
    codeUTF16LE = 1200
    codeUTF16BE = 1201
#If Mac Then
    codeUTF32LE = 12000
    codeUTF32BE = 12001
#End If
End Enum

#If Mac Then
    Public Enum SpecialFolderConstant 'See 'GetSpecialFolderConstant'
        sfc_ApplicationSupport
        [_minSFC] = sfc_ApplicationSupport
        sfc_ApplicationsFolder
        sfc_Desktop
        sfc_DesktopPicturesFolder
        sfc_DocumentsFolder
        sfc_DownloadsFolder
        sfc_FavoritesFolder
        sfc_FolderActionScripts
        sfc_Fonts
        sfc_Help
        sfc_HomeFolder
        sfc_InternetPlugins
        sfc_KeychainFolder
        sfc_LibraryFolder
        sfc_ModemScripts
        sfc_MoviesFolder
        sfc_MusicFolder
        sfc_PicturesFolder
        sfc_Preferences
        sfc_PrinterDescriptions
        sfc_PublicFolder
        sfc_ScriptingAdditions
        sfc_ScriptsFolder
        sfc_ServicesFolder
        sfc_SharedDocuments
        sfc_SharedLibraries
        sfc_SitesFolder
        sfc_StartupDisk
        sfc_StartupItems
        sfc_SystemFolder
        sfc_SystemPreferences
        sfc_TemporaryItems
        sfc_Trash
        sfc_UsersFolder
        sfc_UtilitiesFolder
        sfc_WorkflowsFolder
        '
        'Classic domain only
        sfc_AppleMenu
        sfc_ControlPanels
        sfc_ControlStripModules
        sfc_Extensions
        sfc_LauncherItemsFolder
        sfc_PrinterDrivers
        sfc_Printmonitor
        sfc_ShutdownFolder
        sfc_SpeakableItems
        sfc_Stationery
        sfc_Voices
        [_maxSFC] = sfc_Voices
    End Enum
    Public Enum SpecialFolderDomain 'See 'GetSpecialFolderDomain
        [_sfdNone] = 0
        [_minSFD] = [_sfdNone]
        sfd_System
        sfd_Local
        sfd_Network
        sfd_User
        sfd_Classic
        [_maxSFD] = sfd_Classic
    End Enum
#Else
    Public Enum KnownFolderID 'See 'GetKnownFolderCLSID' method
        kfID_AccountPictures = 0
        [_minKfID] = kfID_AccountPictures
        kfID_AddNewPrograms
        kfID_AdminTools
        kfID_AllAppMods
        kfID_AppCaptures
        kfID_AppDataDesktop
        kfID_AppDataDocuments
        kfID_AppDataFavorites
        kfID_AppDataProgramData
        kfID_ApplicationShortcuts
        kfID_AppsFolder
        kfID_AppUpdates
        kfID_CameraRoll
        kfID_CameraRollLibrary
        kfID_CDBurning
        kfID_ChangeRemovePrograms
        kfID_CommonAdminTools
        kfID_CommonOEMLinks
        kfID_CommonPrograms
        kfID_CommonStartMenu
        kfID_CommonStartMenuPlaces
        kfID_CommonStartup
        kfID_CommonTemplates
        kfID_ComputerFolder
        kfID_ConflictFolder
        kfID_ConnectionsFolder
        kfID_Contacts
        kfID_ControlPanelFolder
        kfID_Cookies
        kfID_CurrentAppMods
        kfID_Desktop
        kfID_DevelopmentFiles
        kfID_Device
        kfID_DeviceMetadataStore
        kfID_Documents
        kfID_DocumentsLibrary
        kfID_Downloads
        kfID_Favorites
        kfID_Fonts
        kfID_Games
        kfID_GameTasks
        kfID_History
        kfID_HomeGroup
        kfID_HomeGroupCurrentUser
        kfID_ImplicitAppShortcuts
        kfID_InternetCache
        kfID_InternetFolder
        kfID_Libraries
        kfID_Links
        kfID_LocalAppData
        kfID_LocalAppDataLow
        kfID_LocalDocuments
        kfID_LocalDownloads
        kfID_LocalizedResourcesDir
        kfID_LocalMusic
        kfID_LocalPictures
        kfID_LocalStorage
        kfID_LocalVideos
        kfID_Music
        kfID_MusicLibrary
        kfID_NetHood
        kfID_NetworkFolder
        kfID_Objects3D
        kfID_OneDrive
        kfID_OriginalImages
        kfID_PhotoAlbums
        kfID_Pictures
        kfID_PicturesLibrary
        kfID_Playlists
        kfID_PrintersFolder
        kfID_PrintHood
        kfID_Profile
        kfID_ProgramData
        kfID_ProgramFiles
        kfID_ProgramFilesCommon
        kfID_ProgramFilesCommonX64
        kfID_ProgramFilesCommonX86
        kfID_ProgramFilesX64
        kfID_ProgramFilesX86
        kfID_Programs
        kfID_Public
        kfID_PublicDesktop
        kfID_PublicDocuments
        kfID_PublicDownloads
        kfID_PublicGameTasks
        kfID_PublicLibraries
        kfID_PublicMusic
        kfID_PublicPictures
        kfID_PublicRingtones
        kfID_PublicUserTiles
        kfID_PublicVideos
        kfID_QuickLaunch
        kfID_Recent
        kfID_RecordedCalls
        kfID_RecordedTVLibrary
        kfID_RecycleBinFolder
        kfID_ResourceDir
        kfID_RetailDemo
        kfID_Ringtones
        kfID_RoamedTileImages
        kfID_RoamingAppData
        kfID_RoamingTiles
        kfID_SampleMusic
        kfID_SamplePictures
        kfID_SamplePlaylists
        kfID_SampleVideos
        kfID_SavedGames
        kfID_SavedPictures
        kfID_SavedPicturesLibrary
        kfID_SavedSearches
        kfID_Screenshots
        kfID_SEARCH_CSC
        kfID_SEARCH_MAPI
        kfID_SearchHistory
        kfID_SearchHome
        kfID_SearchTemplates
        kfID_SendTo
        kfID_SidebarDefaultParts
        kfID_SidebarParts
        kfID_SkyDrive
        kfID_SkyDriveCameraRoll
        kfID_SkyDriveDocuments
        kfID_SkyDriveMusic
        kfID_SkyDrivePictures
        kfID_StartMenu
        kfID_StartMenuAllPrograms
        kfID_Startup
        kfID_SyncManagerFolder
        kfID_SyncResultsFolder
        kfID_SyncSetupFolder
        kfID_System
        kfID_SystemX86
        kfID_Templates
        kfID_UserPinned
        kfID_UserProfiles
        kfID_UserProgramFiles
        kfID_UserProgramFilesCommon
        kfID_UsersFiles
        kfID_UsersLibraries
        kfID_Videos
        kfID_VideosLibrary
        kfID_Windows
        [_maxKfID] = kfID_Windows
    End Enum
#End If

Private Type DRIVE_INFO
    driveName As String
    driveLetter As String
    shareName As String
End Type

#If Windows Then
    Private Type GUID
        data1 As Long
        data2 As Integer
        data3 As Integer
        data4(0 To 7) As Byte
    End Type
    '
    'https://docs.microsoft.com/en-gb/windows/win32/api/commdlg/ns-commdlg-openfilenamea
    Private Type OPENFILENAME
        lStructSize As Long
        hwndOwner As LongPtr
        hInstance As LongPtr
        lpstrFilter As LongPtr
        lpstrCustomFilter As LongPtr
        nMaxCustFilter As Long
        nFilterIndex As Long
        lpstrFile As LongPtr
        nMaxFile As Long
        lpstrFileTitle As LongPtr
        nMaxFileTitle As Long
        lpstrInitialDir As LongPtr
        lpstrTitle As LongPtr
        flags As Long
        nFileOffset As Integer
        nFileExtension As Integer
        lpstrDefExt As LongPtr
        lCustData As LongPtr
        lpfnHook As LongPtr
        lpTemplateName As LongPtr
        pvReserved As LongPtr
        dwReserved As Long
        flagsEx As Long
    End Type
#End If

Private Type ONEDRIVE_PROVIDER
    webPath As String
    mountPoint As String
    isBusiness As Boolean
    isMain As Boolean
    accountIndex As Long
    baseMount As String
    syncID As String
    #If Mac Then
        syncDir As String
    #End If
End Type
Private Type ONEDRIVE_PROVIDERS
    arr() As ONEDRIVE_PROVIDER
    pCount As Long
    isSet As Boolean
    lastCacheUpdate As Date
End Type

Private Type ONEDRIVE_ACCOUNT_INFO
    accountIndex As Long
    accountName As String
    cID As String
    clientPath As String
    datPath As String
    dbPath As String
    walPath As String
    folderPath As String
    globalPath As String
    groupPath As String
    iniDateTime As Date
    iniPath As String
    isPersonal As Boolean
    isValid As Boolean
    hasDatFile As Boolean
End Type
Private Type ONEDRIVE_ACCOUNTS_INFO
    arr() As ONEDRIVE_ACCOUNT_INFO
    pCount As Long
    isSet As Boolean
End Type
Private Type INI_SCOPE_LINE
    tagGroup As Long
    scopeKey As Long
    lineText As String
End Type

Private Type DirInfo
    dirID As String
    parentID As String
    dirName As String
End Type
Private Type DirsInfo
    idToIndex As Collection
    arrDirs() As DirInfo
    dirCount As Long
    dirUBound As Long
End Type

Private Type SQLITE_DB_READER
    dbFileNum As Long
    walFileNum As Long
    dbTempPath As String
    walTempPath As String
    pageSize As Long
    usableSize As Long
    dbMaxPage As Long
    maxVisitPages As Long
    walOffsets() As Long
    walMaxPage As Long
    walCount As Long
    bPage() As Byte
    bOvf() As Byte
    colST() As Long
    colOff() As Long
    colLen() As Long
End Type

#If Mac Then
    Public Const PATH_SEPARATOR = "/"
#Else
    Public Const PATH_SEPARATOR = "\"
    Private Const MAX_FILE_PATH_LEN As Long = 259
    Private Const MAX_DIR_PATH_LEN  As Long = 247
    Private Const NON_ASCII_PATTERN As String = "*[! -~]*"
#End If

Private Const MAX_TESTED_OD_VERSION As String = "26.212.1029.0006"
Private Const REPO_ISSUES_URL As String = _
    "https://github.com/cristianbuse/VBA-FileTools/issues"

Private Const vbErrInvalidProcedureCall        As Long = 5
Private Const vbErrInternalError               As Long = 51
Private Const vbErrPathFileAccessError         As Long = 75
Private Const vbErrPathNotFound                As Long = 76
Private Const vbErrInvalidFormatInResourceFile As Long = 325
Private Const vbErrComponentNotRegistered      As Long = 336

Private m_providers As ONEDRIVE_PROVIDERS
#If Mac Then
    Private m_conversionDescriptors As New Collection
#End If

'*******************************************************************************
'Returns a Collection of file paths by using a FilePicker FileDialog
'Always returns an instantiated Collection
'
'More than one file extension may be specified in the 'filterExtensions' param
'   and each must be separated by a semi-colon. For example: "*.txt;*.csv".
'   Spaces will be ignored
'*******************************************************************************
Public Function BrowseForFiles(Optional ByRef initialPath As String _
                             , Optional ByRef dialogTitle As String _
                             , Optional ByRef filterDesc As String _
                             , Optional ByRef filterExtensions As String _
                             , Optional ByVal allowMultiFiles As Boolean = True) As Collection
    'msoFileDialogFilePicker = 3 - only available for some Microsoft apps
    Const dialogTypeFilePicker As Long = 3
    Const actionButton As Long = -1
    Dim filePicker As Object: Set filePicker = GetAppFileDialog(dialogTypeFilePicker)
    '
    If filePicker Is Nothing Then
    #If Mac Then
        Set BrowseForFiles = New Collection
        'Not implemented
        'Seems achievable via script:
        '   - https://stackoverflow.com/a/15546518/8488913
        '   - https://stackoverflow.com/a/37411960/8488913
    #Else
        Set BrowseForFiles = BrowseFilesAPI(initialPath, dialogTitle, filterDesc _
                                          , filterExtensions, allowMultiFiles)
    #End If
        Exit Function
    End If
    '
    With filePicker
        If LenB(dialogTitle) > 0 Then .Title = dialogTitle Else .Title = vbNullString
        If LenB(initialPath) > 0 Then
            If IsFolder(initialPath) Then
                .InitialFileName = BuildPath(initialPath, vbNullString)
            Else
                .InitialFileName = initialPath
            End If
        End If
        .allowMultiSelect = allowMultiFiles
        .filters.Clear
        If LenB(filterExtensions) > 0 Then
            Dim desc As String: desc = filterDesc
            If LenB(desc) = 0 Then desc = filterExtensions
            On Error Resume Next
            .filters.Add desc, filterExtensions
            On Error GoTo 0
        End If
        If .filters.Count = 0 Then .filters.Add "All Files", "*.*"
        '
        Set BrowseForFiles = New Collection
        If .Show = actionButton Then
            Dim v As Variant
            '
            For Each v In .SelectedItems
                BrowseForFiles.Add v
            Next v
        End If
    End With
End Function

'*******************************************************************************
'Returns a Collection of file paths by creating an Open dialog box that lets the
'   user specify the drive, directory, and the name of the file(s)
'*******************************************************************************
#If Windows Then
Private Function BrowseFilesAPI(ByRef initialPath As String _
                              , ByRef dialogTitle As String _
                              , ByRef filterDesc As String _
                              , ByRef filterExtensions As String _
                              , ByVal allowMultiFiles As Boolean) As Collection
    Dim ofName As OPENFILENAME
    Dim resultPaths As New Collection
    Dim buffFiles As String
    Dim buffFilter As String
    Dim temp As String
    '
    With ofName
        On Error Resume Next
        Dim app As Object: Set app = Application
        .hwndOwner = app.Hwnd
        On Error GoTo 0
        '
        .lStructSize = LenB(ofName)
        If LenB(filterExtensions) = 0 Then
            buffFilter = "All Files (*.*)" & vbNullChar & "*.*"
        Else
            temp = Replace(filterExtensions, ",", ";")
            If LenB(filterDesc) > 0 Then
                buffFilter = filterDesc & " (" & temp & ")" & vbNullChar & temp
            Else
                buffFilter = temp & vbNullChar & temp
            End If
        End If
        buffFilter = buffFilter & vbNullChar & vbNullChar
        .lpstrFilter = StrPtr(buffFilter)
        '
        .nMaxFile = &H100000
        buffFiles = Space$(.nMaxFile)
        Mid$(buffFiles, 1, 1) = vbNullChar 'Must be NULL if init not necessary
        .lpstrFile = StrPtr(buffFiles)
        .lpstrInitialDir = StrPtr(initialPath)
        .lpstrTitle = StrPtr(dialogTitle)
        '
        Const OFN_HIDEREADONLY As Long = &H4&
        Const OFN_ALLOWMULTISELECT As Long = &H200&
        Const OFN_PATHMUSTEXIST As Long = &H800&
        Const OFN_FILEMUSTEXIST As Long = &H1000&
        Const OFN_EXPLORER As Long = &H80000
        '
        .flags = OFN_HIDEREADONLY Or OFN_PATHMUSTEXIST Or OFN_FILEMUSTEXIST
        If allowMultiFiles Then
            .flags = .flags Or OFN_ALLOWMULTISELECT Or OFN_EXPLORER
        End If
    End With
    '
    Do
        Const FNERR_BUFFERTOOSMALL As Long = &H3003&
        Dim mustRetry As Boolean: mustRetry = False
        Dim i As Long
        Dim j As Long
        '
        If GetOpenFileNameW(ofName) Then
            i = InStr(1, buffFiles, vbNullChar)
            temp = Left$(buffFiles, i - 1)
            '
            If allowMultiFiles Then
                j = InStr(i + 1, buffFiles, vbNullChar)
                If j = i + 1 Then 'Single file selected
                    resultPaths.Add temp
                Else
                    temp = BuildPath(temp, vbNullString) 'Parent folder
                    Do
                        resultPaths.Add temp & Mid$(buffFiles, i + 1, j - i - 1)
                        i = j
                        j = InStr(i + 1, buffFiles, vbNullChar)
                    Loop Until j = i + 1
                End If
            Else
                resultPaths.Add temp
            End If
        ElseIf CommDlgExtendedError() = FNERR_BUFFERTOOSMALL Then
            Dim b() As Byte: b = LeftB$(buffFiles, 2)
            Dim reqSize As Long: reqSize = b(1) * &H100& + b(0)
            '
            With ofName
                If reqSize <= Len(buffFiles) Then
                    Mid$(buffFiles, 1, 1) = vbNullChar
                    mustRetry = (MsgBox("Try selecting fewer files" _
                                      , vbExclamation + vbRetryCancel _
                                      , "Insufficient memory") = vbRetry)
                Else
                    .nMaxFile = reqSize
                    buffFiles = Space$(.nMaxFile)
                    Mid$(buffFiles, 1, 1) = vbNullChar
                    .lpstrFile = StrPtr(buffFiles)
                    MsgBox "Did not expect so many files. Please select again!" _
                         , vbInformation, "Repeat selection"
                    mustRetry = True
                End If
            End With
        End If
    Loop Until Not mustRetry
    Set BrowseFilesAPI = resultPaths
End Function
#End If

'*******************************************************************************
'Returns a folder path by using a FolderPicker FileDialog
'*******************************************************************************
Public Function BrowseForFolder(Optional ByRef initialPath As String _
                              , Optional ByRef dialogTitle As String) As String
#If Mac Then
    Dim initDir As String:   initDir = initialPath
    Dim titleText As String: titleText = dialogTitle
    '
    If LenB(titleText) = 0 Then
        titleText = "Choose Folder"
    Else
        titleText = Replace(titleText, """", "'")
    End If
    '
    Dim cmd As String
    cmd = "choose folder with prompt """ & titleText & """"
    If LenB(initDir) > 0 Then
        initDir = BuildPath(initDir, vbNullString)
        On Error Resume Next
        Dir initDir, Attributes:=vbDirectory 'Prompt Mac OS to grant access if needed
        On Error GoTo 0
        If IsFolder(initDir) Then
            cmd = cmd & " default location POSIX file """ & Replace(initDir, """", "\""") & """"
        End If
    End If
    cmd = "return POSIX path of (" & cmd & ") as string"
    '
    On Error Resume Next
    BrowseForFolder = MacScript(cmd)
    On Error GoTo 0
#ElseIf Windows Then
    'In case reference to Microsoft Office X.XX Object Library is missing
    Const dialogTypeFolderPicker As Long = 4 'msoFileDialogFolderPicker
    Const actionButton As Long = -1
    Dim app As Object
    Dim folderPicker As Object
    Dim initDir As String
    '
    If LenB(initialPath) > 0 Then initDir = BuildPath(initialPath, vbNullString)
    Set folderPicker = GetAppFileDialog(dialogTypeFolderPicker, app)
    '
    If folderPicker Is Nothing Then
        Dim shFolder As Object
        Dim shInit As Variant
        If LenB(initDir) > 0 Then shInit = initDir Else shInit = 0&
        On Error Resume Next
        Set shFolder = CreateObject("Shell.Application").BrowseForFolder( _
                       0&, dialogTitle, 0&, shInit)
        If Not shFolder Is Nothing Then BrowseForFolder = shFolder.Self.Path
        On Error GoTo 0
        Exit Function
    End If
    '
    With folderPicker
        If LenB(dialogTitle) > 0 Then .Title = dialogTitle Else .Title = vbNullString
        If LenB(initDir) > 0 Then
            .InitialFileName = initDir
        ElseIf LenB(.InitialFileName) = 0 Then
            On Error Resume Next
            Select Case app.Name
            Case "Microsoft Excel"
                initDir = GetLocalPath(app.ThisWorkbook.Path, , True)
            Case "Microsoft Word"
                initDir = GetLocalPath(DecodeURL(app.ThisDocument.Path), , True)
            End Select
            On Error GoTo 0
            If LenB(initDir) > 0 Then .InitialFileName = BuildPath(initDir, vbNullString)
        Else
            .InitialFileName = BuildPath(.InitialFileName, vbNullString)
        End If
        If .Show = actionButton Then
            .InitialFileName = .SelectedItems.Item(1)
            BrowseForFolder = .InitialFileName
        End If
    End With
#End If
End Function

Private Function GetAppFileDialog(ByVal dialogType As Long _
                                , Optional ByRef outApp As Object) As Object
    On Error Resume Next
    Set outApp = Application 'Late-bound for compatibility
    If Not outApp Is Nothing Then Set GetAppFileDialog = outApp.FileDialog(dialogType)
    On Error GoTo 0
End Function

'*******************************************************************************
'Combines a folder path with a file/folder name or an incomplete path (ex. \a\b)
'*******************************************************************************
Public Function BuildPath(ParamArray PathComponents() As Variant) As String
    BuildPath = FixPathSeparators(Join(PathComponents, PATH_SEPARATOR))
End Function

'*******************************************************************************
'Converts a text between 2 page codes
'*******************************************************************************
#If Mac Then
Public Function ConvertText(ByRef textToConvert As String _
                          , ByVal toCode As PageCode _
                          , ByVal fromCode As PageCode _
                          , Optional ByVal persistDescriptor As Boolean = False) As String
#Else
Public Function ConvertText(ByRef textToConvert As String _
                          , ByVal toCode As PageCode _
                          , ByVal fromCode As PageCode) As String
#End If
    If LenB(textToConvert) = 0 Or (toCode = fromCode) Then
        ConvertText = textToConvert
        Exit Function
    End If
    #If Mac Then
        Dim inBytesLeft As LongPtr:  inBytesLeft = LenB(textToConvert)
        Dim outBytesLeft As LongPtr: outBytesLeft = inBytesLeft * 4
        Dim buffer As String:        buffer = Space$(CLng(inBytesLeft) * 2)
        Dim inBuf As LongPtr:        inBuf = StrPtr(textToConvert)
        Dim outBuf As LongPtr:       outBuf = StrPtr(buffer)
        Dim cd As LongPtr
        Dim cdKey As String:         cdKey = fromCode & "_" & toCode
        Dim cdFound As Boolean
        '
        On Error Resume Next
        cd = m_conversionDescriptors(cdKey)
        cdFound = (cd <> 0)
        On Error GoTo 0
        If Not cdFound Then
            Dim toStr As String:   toStr = PageCodeToText(toCode)
            Dim fromStr As String: fromStr = PageCodeToText(fromCode)
            If LenB(toStr) = 0 Or LenB(fromStr) = 0 Then Exit Function
            cd = iconv_open(StrPtr(toStr), StrPtr(fromStr))
            If cd = -1 Then Exit Function
            If persistDescriptor Then m_conversionDescriptors.Add cd, cdKey
        Else
            Dim nullPtr As LongPtr
            iconv cd, nullPtr, nullPtr, nullPtr, nullPtr 'Reset shift state
        End If
        If iconv(cd, inBuf, inBytesLeft, outBuf, outBytesLeft) <> -1 Then
            ConvertText = LeftB$(buffer, LenB(buffer) - CLng(outBytesLeft))
        End If
        If Not (cdFound Or persistDescriptor) Then iconv_close cd
    #Else
        If toCode = codeUTF16LE Then
            ConvertText = EncodeToUTF16LE(textToConvert, fromCode)
        ElseIf fromCode = codeUTF16LE Then
            ConvertText = EncodeFromUTF16LE(textToConvert, toCode)
        Else
            ConvertText = EncodeFromUTF16LE( _
                          EncodeToUTF16LE(textToConvert, fromCode), toCode)
        End If
    #End If
End Function
#If Mac Then
Public Sub ClearConversionDescriptors()
    If m_conversionDescriptors.Count = 0 Then Exit Sub
    Dim v As Variant
    '
    For Each v In m_conversionDescriptors
        iconv_close v
    Next v
    Set m_conversionDescriptors = Nothing
End Sub
Private Function PageCodeToText(ByVal pc As PageCode) As String
    Dim result As String
    Select Case pc
        Case codeUTF8:    result = "UTF-8"
        Case codeUTF16LE: result = "UTF-16LE"
        Case codeUTF16BE: result = "UTF-16BE"
        Case codeUTF32LE: result = "UTF-32LE"
        Case codeUTF32BE: result = "UTF-32BE"
    End Select
    PageCodeToText = StrConv(result, vbFromUnicode)
End Function
#Else
Private Function EncodeToUTF16LE(ByRef textToConvert As String _
                               , ByVal fromCode As PageCode) As String
    If fromCode = codeUTF16BE Then
        EncodeToUTF16LE = SwapUTF16Bytes(textToConvert)
        Exit Function
    End If
    Dim charCount As Long
    charCount = MultiByteToWideChar(fromCode, 0, StrPtr(textToConvert) _
                                  , LenB(textToConvert), 0, 0)
    If charCount = 0 Then Exit Function
    '
    EncodeToUTF16LE = Space$(charCount)
    MultiByteToWideChar fromCode, 0, StrPtr(textToConvert) _
                      , LenB(textToConvert), StrPtr(EncodeToUTF16LE), charCount
End Function
Private Function EncodeFromUTF16LE(ByRef textToConvert As String _
                                 , ByVal toCode As PageCode) As String
    If toCode = codeUTF16BE Then
        EncodeFromUTF16LE = SwapUTF16Bytes(textToConvert)
        Exit Function
    End If
    Dim byteCount As Long
    byteCount = WideCharToMultiByte(toCode, 0, StrPtr(textToConvert) _
                                  , Len(textToConvert), 0, 0, 0, 0)
    If byteCount = 0 Then Exit Function
    '
    EncodeFromUTF16LE = Space$((byteCount + 1) \ 2)
    If byteCount Mod 2 = 1 Then
        EncodeFromUTF16LE = LeftB$(EncodeFromUTF16LE, byteCount)
    End If
    WideCharToMultiByte toCode, 0, StrPtr(textToConvert), Len(textToConvert) _
                      , StrPtr(EncodeFromUTF16LE), byteCount, 0, 0
End Function

Private Function SwapUTF16Bytes(ByRef s As String) As String
    Dim bLen As Long: bLen = LenB(s)
    If (bLen = 0) Or (bLen Mod 2 = 1) Then Exit Function
    '
    Dim b() As Byte: b = s
    Dim t As Byte
    Dim i As Long
    For i = 0 To bLen - 2 Step 2
        t = b(i)
        b(i) = b(i + 1)
        b(i + 1) = t
    Next i
    SwapUTF16Bytes = b
End Function
#End If

'*******************************************************************************
'Copies a file. Overwrites existing files unless 'failIfExists' is set to True
'Note that VBA.FileCopy does not copy opened files on Windows but it does on Mac
'If the destination file already exists and 'failIfExists' is set to False
'   then this method must be able to overwrite the destination file. Rather than
'   failing and then trying again with attribute set to vbNormal this method
'   sets the attribute for the destination path to vbNormal before copying.
'   This is slightly slower than just copying directly but far outperforms two
'   copy operations in the case where the first one fails and the second one is
'   done after setting the destination file attribute to vbNormal.
'*******************************************************************************
Public Function CopyFile(ByRef sourcePath As String _
                       , ByRef destinationPath As String _
                       , Optional ByVal failIfExists As Boolean = False) As Boolean
    If LenB(sourcePath) = 0 Then Exit Function
    If LenB(destinationPath) = 0 Then Exit Function
    '
    #If Mac Then
        If failIfExists Then If IsFile(destinationPath) Then Exit Function
        If StrComp(FixPathSeparators(sourcePath) _
                 , FixPathSeparators(destinationPath), vbTextCompare) = 0 Then
            Exit Function
        End If
        '
        On Error Resume Next
        FileCopy sourcePath, destinationPath 'Copies opened files as well
        If Err.Number <> 0 Then
            SetAttr destinationPath, vbNormal
            Err.Clear
            FileCopy sourcePath, destinationPath
        End If
        CopyFile = (Err.Number = 0)
        On Error GoTo 0
    #Else
        Dim srcPath As String: srcPath = ToWinPathIfLong(sourcePath, MAX_FILE_PATH_LEN)
        Dim dstPath As String: dstPath = ToWinPathIfLong(destinationPath, MAX_FILE_PATH_LEN)
        CopyFile = CBool(CopyFileW(StrPtr(srcPath), StrPtr(dstPath), failIfExists))
        If Not CopyFile And Not failIfExists Then
            If StrComp(FixPathSeparators(sourcePath) _
                     , FixPathSeparators(destinationPath), vbTextCompare) = 0 Then
                Exit Function
            End If
            On Error Resume Next
            If Len(destinationPath) > MAX_FILE_PATH_LEN _
            Or Left$(destinationPath, 4) = "\\?\" _
            Or (destinationPath Like NON_ASCII_PATTERN) Then
                GetFSO().GetFile(dstPath).Attributes = vbNormal
            Else
                SetAttr destinationPath, vbNormal
            End If
            On Error GoTo 0
            CopyFile = CBool(CopyFileW(StrPtr(srcPath), StrPtr(dstPath), False))
        End If
    #End If
End Function

#If Windows Then
Private Function ToExtendedWinPath(ByRef pathStr As String) As String
    If Left$(pathStr, 4) = "\\?\" Then
        ToExtendedWinPath = pathStr
        Exit Function
    End If
    Dim cleanPath As String: cleanPath = FixPathSeparators(pathStr)
    If Left$(cleanPath, 2) <> "\\" And Mid$(cleanPath, 2, 2) <> ":\" Then
        If Len(cleanPath) = 2 And Right$(cleanPath, 1) = ":" Then
            cleanPath = cleanPath & "\"
        ElseIf LenB(cleanPath) > 0 Then
            On Error Resume Next
            cleanPath = GetFSO().GetAbsolutePathName(cleanPath)
            On Error GoTo 0
        End If
    End If
    If Left$(cleanPath, 2) = "\\" Then
        ToExtendedWinPath = "\\?\UNC" & Mid$(cleanPath, 2)
    Else
        ToExtendedWinPath = "\\?\" & cleanPath
    End If
End Function

Private Function ToWinPathIfLong(ByRef pathStr As String _
                               , ByVal maxLen As Long) As String
    If Len(pathStr) > maxLen Then
        ToWinPathIfLong = ToExtendedWinPath(pathStr)
    Else
        ToWinPathIfLong = pathStr
    End If
End Function
#End If

'*******************************************************************************
'Copies a folder. Ability to copy all subfolders
'If 'failIfExists' is set to True then this method will fail if any file or
'   subFolder already exists (including the main 'destinationPath')
'If 'ignoreFailedChildren' is set to True then the method continues to copy the
'   remaining files and subfolders. This is useful when reverting a 'MoveFolder'
'   call across different disk drives. Use this parameter with care
'*******************************************************************************
Public Function CopyFolder(ByRef sourcePath As String _
                         , ByRef destinationPath As String _
                         , Optional ByVal includeSubFolders As Boolean = True _
                         , Optional ByVal failIfExists As Boolean = False _
                         , Optional ByVal ignoreFailedChildren As Boolean = False) As Boolean
    If LenB(sourcePath) = 0 Or LenB(destinationPath) = 0 Then Exit Function
    If Not IsFolder(sourcePath) Then Exit Function
    '
    Dim fixedSrc As String: fixedSrc = BuildPath(sourcePath, vbNullString)
    Dim fixedDst As String: fixedDst = BuildPath(destinationPath, vbNullString)
    If Len(fixedDst) <= 1 Then Exit Function
    If includeSubFolders Then
        If IsPathInRoot(fixedDst, fixedSrc) Then Exit Function
    ElseIf StrComp(fixedSrc, fixedDst, vbTextCompare) = 0 Then
        Exit Function
    End If
    If Not CreateFolder(destinationPath, failIfExists) Then Exit Function
    '
    Dim srcLen As Long: srcLen = Len(fixedSrc)
    Dim collFolders As Collection
    Dim subFolderPath As Variant
    Dim newFolderPath As String
    '
    If includeSubFolders Then
        Set collFolders = GetFolders(fixedSrc, True, True, True)
        For Each subFolderPath In collFolders
            newFolderPath = fixedDst & Mid$(subFolderPath, srcLen + 1)
            If Not CreateFolder(newFolderPath, failIfExists) Then
                If Not ignoreFailedChildren Then Exit Function
            End If
        Next subFolderPath
    End If
    '
    Dim filePath As Variant
    Dim newFilePath As String
    '
    For Each filePath In GetFiles(fixedSrc, False, True, True)
        newFilePath = fixedDst & Mid$(filePath, srcLen + 1)
        If Not CopyFile(CStr(filePath), newFilePath, failIfExists) Then
            If Not ignoreFailedChildren Then Exit Function
        End If
    Next filePath
    If includeSubFolders Then
        For Each subFolderPath In collFolders
            For Each filePath In GetFiles(CStr(subFolderPath), False, True, True)
                newFilePath = fixedDst & Mid$(filePath, srcLen + 1)
                If Not CopyFile(CStr(filePath), newFilePath, failIfExists) Then
                    If Not ignoreFailedChildren Then Exit Function
                End If
            Next filePath
        Next subFolderPath
    End If
    '
    CopyFolder = True
End Function

'*******************************************************************************
'Creates a folder including parent folders if needed
'*******************************************************************************
Public Function CreateFolder(ByRef folderPath As String _
                           , Optional ByVal failIfExists As Boolean = False) As Boolean
    If LenB(folderPath) = 0 Then Exit Function
    If IsFolder(folderPath) Then
        CreateFolder = Not failIfExists
        Exit Function
    End If
    '
    Dim fullPath As String: fullPath = BuildPath(folderPath, vbNullString)
    If IsRootOnlyPath(fullPath) Then Exit Function
    fullPath = Left$(fullPath, Len(fullPath) - 1) 'Removing trailing separator
    '
    Dim minSep As Long
    #If Mac Then
        minSep = 2
    #Else
        If Left$(fullPath, 2) = "\\" Then
            minSep = InStr(3, fullPath, PATH_SEPARATOR)
            If minSep > 0 Then minSep = InStr(minSep + 1, fullPath, PATH_SEPARATOR)
            If minSep = 0 Then Exit Function
            minSep = minSep + 1
        ElseIf Mid$(fullPath, 2, 2) = ":\" Then
            If Not IsFolder(Left$(fullPath, 3)) Then Exit Function
            minSep = 4
        ElseIf Left$(fullPath, 1) = "\" Then
            minSep = 2
        Else
            minSep = 1
        End If
    #End If
    '
    Dim sepIndex As Long
    Dim collFoldersToCreate As New Collection
    Dim v As Variant
    '
    'Note that the same outcome could be achieved via recursivity but this
    '   approach avoids adding extra stack frames to the call stack
    collFoldersToCreate.Add fullPath
    Do
        sepIndex = InStrRev(fullPath, PATH_SEPARATOR)
        If sepIndex < minSep Then Exit Do
        '
        fullPath = Left$(fullPath, sepIndex - 1)
        If IsFolder(fullPath) Then Exit Do
        collFoldersToCreate.Add fullPath, Before:=1
    Loop
    On Error Resume Next
    For Each v In collFoldersToCreate
        'MkDir does not support all Unicode characters, unlike FSO
        #If Mac Then
            MkDir v
        #Else
            GetFSO.CreateFolder ToWinPathIfLong(CStr(v), MAX_DIR_PATH_LEN)
        #End If
        If Err.Number <> 0 Then Exit For
    Next v
    CreateFolder = (Err.Number = 0)
    On Error GoTo 0
End Function

Private Function IsRootOnlyPath(ByRef fixedPath As String) As Boolean
    Const ps As String = PATH_SEPARATOR
    Dim n As Long: n = Len(fixedPath)
    If n <= 1 Then
        IsRootOnlyPath = True
    #If Windows Then
    ElseIf n = 3 And Mid$(fixedPath, 2, 2) = ":\" Then
        IsRootOnlyPath = True
    ElseIf Left$(fixedPath, 2) = "\\" Then
        Dim p1 As Long: p1 = InStr(3, fixedPath, ps)
        If p1 = 0 Or p1 = n Then
            IsRootOnlyPath = True
        Else
            Dim p2 As Long: p2 = InStr(p1 + 1, fixedPath, ps)
            IsRootOnlyPath = (p2 = 0 Or p2 = n)
        End If
    #End If
    End If
End Function

'*******************************************************************************
'Deletes a file only. Does not support wildcards * ?
'*******************************************************************************
Public Function DeleteFile(ByRef filePath As String) As Boolean
    If LenB(filePath) = 0 Then Exit Function
    If Not IsFile(filePath) Then Exit Function 'Avoid 'Kill' on folder
    '
    On Error Resume Next
    #If Windows Then
        Dim targetPath As String: targetPath = ToWinPathIfLong(filePath, MAX_FILE_PATH_LEN)
        GetFSO.DeleteFile targetPath, True
        DeleteFile = (Err.Number = 0)
        If DeleteFile Then Exit Function
        Err.Clear
    #End If
    SetAttr filePath, vbNormal 'Too costly to do after failing Kill
    Err.Clear
    Kill filePath
    DeleteFile = (Err.Number = 0)
    On Error GoTo 0
    '
    #If Windows Then
        If Not DeleteFile Then DeleteFile = CBool(DeleteFileW(StrPtr(targetPath)))
    #End If
End Function

'*******************************************************************************
'Deletes a folder
'If the 'deleteContents' parameter is set to True then all files/folders inside
'   all subfolders will be deleted before attempting to delete the main folder.
'   In this case no attempt is made to roll back any deleted files/folders in
'   case the method fails (ex. after deleting some files/folders the method
'   cannot delete a particular file that is locked/open and so the method stops
'   and returns False without rolling back the already deleted files/folders)
'*******************************************************************************
Public Function DeleteFolder(ByRef folderPath As String _
                           , Optional ByVal deleteContents As Boolean = False _
                           , Optional ByVal failIfMissing As Boolean = False) As Boolean
    If LenB(folderPath) = 0 Then Exit Function
    '
    If Not IsFolder(folderPath) Then
        DeleteFolder = Not failIfMissing
        Exit Function
    End If
    '
    Dim fixedPath As String: fixedPath = BuildPath(folderPath, vbNullString)
    If IsRootOnlyPath(fixedPath) Then Exit Function
    fixedPath = Left$(fixedPath, Len(fixedPath) - 1)
    '
    On Error Resume Next
    RmDir fixedPath 'Assume the folder is empty
    DeleteFolder = (Err.Number = 0)
    On Error GoTo 0
    If DeleteFolder Then Exit Function
    '
    #If Windows Then
        Dim remPath As String: remPath = ToWinPathIfLong(fixedPath, MAX_DIR_PATH_LEN)
        DeleteFolder = CBool(RemoveDirectoryW(StrPtr(remPath)))
        If DeleteFolder Then Exit Function
        If Not deleteContents Then
            Dim fsoFld As Object
            Dim origAttr As Long
            On Error Resume Next
            Set fsoFld = GetFSO().GetFolder(ToExtendedWinPath(fixedPath))
            If Not fsoFld Is Nothing Then
                origAttr = fsoFld.Attributes
                If (origAttr And vbReadOnly) <> 0 Then
                    fsoFld.Attributes = origAttr And Not vbReadOnly
                    DeleteFolder = CBool(RemoveDirectoryW(StrPtr(remPath)))
                    If Not DeleteFolder Then fsoFld.Attributes = origAttr
                End If
            End If
            On Error GoTo 0
            Exit Function
        End If
    #Else
        If Not deleteContents Then
            Dim macAttr As VbFileAttribute
            On Error Resume Next
            macAttr = GetAttr(fixedPath)
            If Err.Number = 0 And (macAttr And vbReadOnly) <> 0 Then
                SetAttr fixedPath, macAttr And Not vbReadOnly
                Err.Clear
                RmDir fixedPath
                DeleteFolder = (Err.Number = 0)
                If Not DeleteFolder Then SetAttr fixedPath, macAttr
            End If
            On Error GoTo 0
            Exit Function
        End If
    #End If
    '
    #If Windows Then
        On Error Resume Next
        GetFSO.DeleteFolder fixedPath, True
        DeleteFolder = (Err.Number = 0)
        On Error GoTo 0
        If DeleteFolder Then Exit Function
    #End If
    '
    Dim collFolders As Collection
    Dim i As Long
    '
    Set collFolders = GetFolders(fixedPath, True, True, True)
    For i = collFolders.Count To 1 Step -1 'From bottom to top level
        If Not DeleteBottomMostFolder(collFolders.Item(i)) Then Exit Function
    Next i
    '
    DeleteFolder = DeleteBottomMostFolder(fixedPath)
End Function

'*******************************************************************************
'Utility for 'DeleteFolder'
'Deletes a folder that can contain files but does NOT contain any other folders
'*******************************************************************************
Private Function DeleteBottomMostFolder(ByRef folderPath As String) As Boolean
    Dim fixedPath As String: fixedPath = BuildPath(folderPath, vbNullString)
    Dim filePath As Variant
    '
    On Error Resume Next
    #If Windows Then
        If Not (fixedPath Like NON_ASCII_PATTERN) Then Kill fixedPath & "*"
    #Else
        Kill fixedPath & "*"
    #End If
    Err.Clear       'Kill fails if there are no files so ignore any error
    RmDir fixedPath 'Try to delete folder
    If Err.Number = 0 Then
        DeleteBottomMostFolder = True
        Exit Function
    End If
    On Error GoTo 0
    '
    For Each filePath In GetFiles(fixedPath, False, True, True)
        If Not DeleteFile(CStr(filePath)) Then Exit Function
    Next filePath
    '
    On Error Resume Next
    RmDir fixedPath
    DeleteBottomMostFolder = (Err.Number = 0)
    #If Mac Then
        If Not DeleteBottomMostFolder Then
            SetAttr fixedPath, vbNormal
            Err.Clear
            RmDir fixedPath
            DeleteBottomMostFolder = (Err.Number = 0)
        End If
    #End If
    On Error GoTo 0
    '
    #If Windows Then
        If Not DeleteBottomMostFolder Then
            Dim remPath As String: remPath = ToWinPathIfLong(fixedPath, MAX_DIR_PATH_LEN)
            DeleteBottomMostFolder = CBool(RemoveDirectoryW(StrPtr(remPath)))
            If Not DeleteBottomMostFolder Then
                On Error Resume Next
                GetFSO().GetFolder(ToExtendedWinPath(fixedPath)).Attributes = vbNormal
                On Error GoTo 0
                DeleteBottomMostFolder = CBool(RemoveDirectoryW(StrPtr(remPath)))
            End If
        End If
    #End If
End Function

'*******************************************************************************
'Fixes a file or folder name, NOT a path
'Before creating a file/folder it's useful to fix the name so that the creation
'   does not fail because of forbidden characters, reserved names or other rules
'*******************************************************************************
#If Mac Then
Public Function FixFileName(ByRef nameToFix As String) As String
    Dim resultName As String
    Dim i As Long: i = 1
    '
    resultName = Replace(nameToFix, ":", vbNullString)
    resultName = Replace(resultName, "/", vbNullString)
    resultName = Replace(resultName, vbNullChar, vbNullString)
    '
    'Names cannot start with a period character
    Do While Mid$(resultName, i, 1) = "."
        i = i + 1
    Loop
    If i > 1 Then resultName = Mid$(resultName, i)
    '
    FixFileName = resultName
End Function
#Else
Public Function FixFileName(ByRef nameToFix As String _
                          , Optional ByVal isFATFileSystem As Boolean = False) As String
    Dim bLen As Long: bLen = LenB(nameToFix)
    If bLen = 0 Then Exit Function
    '
    Static isForbidden(0 To 127) As Boolean
    If Not isForbidden(0) Then
        Dim c As Long
        For c = 0 To 31 'ASCII control characters and the null character
            isForbidden(c) = True
        Next c
        Dim v As Variant
        For Each v In Array(34, 42, 47, 58, 60, 62, 63, 92, 124) ' " * / : < > ? \ |
            isForbidden(v) = True
        Next v
    End If
    isForbidden(94) = isFATFileSystem '^
    '
    Dim b() As Byte: b = nameToFix
    Dim outPos As Long
    Dim i As Long
    Dim lo As Byte
    Dim hi As Byte
    '
    For i = 0 To bLen - 2 Step 2
        lo = b(i)
        hi = b(i + 1)
        If hi <> 0 Or lo > 127 Then
            If outPos < i Then
                b(outPos) = lo
                b(outPos + 1) = hi
            End If
            outPos = outPos + 2
        ElseIf Not isForbidden(lo) Then
            If outPos < i Then
                b(outPos) = lo
                b(outPos + 1) = 0
            End If
            outPos = outPos + 2
        End If
    Next i
    If outPos = 0 Then Exit Function
    '
    'Names cannot end in a space (32) or a period (46) character
    Do While outPos > 0
        If b(outPos - 1) <> 0 Then Exit Do
        lo = b(outPos - 2)
        If lo <> 46 And lo <> 32 Then Exit Do
        outPos = outPos - 2
    Loop
    If outPos = 0 Then Exit Function
    '
    Dim resultName As String
    If outPos = bLen Then
        resultName = nameToFix
    Else
        resultName = LeftB$(b, outPos)
    End If
    If IsReservedName(resultName) Then Exit Function
    '
    FixFileName = resultName
End Function
#End If

'*******************************************************************************
'Windows file/folder reserved names: com0 to com9, lpt0 to lpt9, con, nul, prn,
'   aux (including superscript 1-3 variants and names followed by extensions)
'*******************************************************************************
#If Windows Then
Private Function IsReservedName(ByRef nameToCheck As String) As Boolean
    Dim stem As String
    Dim dotPos As Long: dotPos = InStr(1, nameToCheck, ".")
    If dotPos > 0 Then
        stem = RTrim$(Left$(nameToCheck, dotPos - 1))
    Else
        stem = nameToCheck
    End If
    Select Case Len(stem)
    Case 3
        Select Case LCase$(stem)
        Case "con", "nul", "prn", "aux"
            IsReservedName = True
        End Select
    Case 4
        Select Case LCase$(Left$(stem, 3))
        Case "com", "lpt"
            Select Case AscW(Right$(stem, 1))
            Case 48 To 57, &HB2, &HB3, &HB9 '0-9, superscript 2, 3, 1
                IsReservedName = True
            End Select
        End Select
    End Select
End Function
#End If

'*******************************************************************************
'Fixes path separators for a path
'Windows example: replace \\, \\\, \\\\, \\//, \/\/\, /, // etc. with a single \
'Note that on a Mac, the network paths (smb:// or afp://) need to be mounted and
'   are only valid via the mounted volumes: /volumes/VolumeName/... unlike on a
'   PC where \\share\data\... is a valid file/folder path (UNC)
'Trims any current paths \. as well as any parent folder pairs \{parentName}\..
'*******************************************************************************
Public Function FixPathSeparators(ByRef pathToFix As String) As String
    Const ps As String = PATH_SEPARATOR
    If LenB(pathToFix) = 0 Then Exit Function
    '
    Dim resultPath As String
    Dim isUNC As Boolean
    Dim minLen As Long
    Dim sepIndex As Long
    Dim i As Long
    Dim j As Long
    Dim c1 As Integer: c1 = AscW(pathToFix)
    '
    #If Mac Then
        If InStr(1, pathToFix, "\") > 0 Then
            resultPath = Replace(pathToFix, "\", ps)
        Else
            resultPath = pathToFix
        End If
        If c1 = 102 Or c1 = 70 Then 'f or F
            If InStr(1, resultPath, "file://", vbTextCompare) = 1 Then
                If InStr(8, resultPath, "localhost/", vbTextCompare) = 8 Then
                    resultPath = Mid$(resultPath, 17)
                Else
                    resultPath = Mid$(resultPath, 8)
                End If
            End If
        End If
    #Else
        If InStr(1, pathToFix, "/") > 0 Then
            resultPath = Replace(pathToFix, "/", ps)
            c1 = AscW(resultPath)
        Else
            resultPath = pathToFix
        End If
        '
        'Normalize file:// URIs before checking device prefixes or UNC
        If c1 = 102 Or c1 = 70 Then 'f or F
            If InStr(1, resultPath, "file:", vbTextCompare) = 1 Then
                resultPath = Mid$(resultPath, 6)
                If InStr(1, resultPath, "\\localhost\", vbTextCompare) = 1 _
                And Mid$(resultPath, 14, 1) = ":" Then
                    resultPath = Mid$(resultPath, 13)
                ElseIf Left$(resultPath, 3) = "\\\" And Mid$(resultPath, 4, 1) <> "\" Then
                    resultPath = Mid$(resultPath, 4) 'file:///C:/path -> C:\path
                ElseIf Left$(resultPath, 2) = "\\" And Mid$(resultPath, 4, 1) = ":" Then
                    resultPath = Mid$(resultPath, 3) 'file://C:/path -> C:\path
                ElseIf Left$(resultPath, 1) = "\" And Mid$(resultPath, 3, 1) = ":" Then
                    resultPath = Mid$(resultPath, 2) 'file:/C:/path -> C:\path
                End If
                If LenB(resultPath) > 0 Then c1 = AscW(resultPath) Else c1 = 0
            End If
        End If
        '
        'Strip Win32 device namespace prefixes (\\?\ and \\.\) and detect UNC
        If c1 = 92 Then '\
            If Left$(resultPath, 2) = "\\" Then
                Dim pfx4 As String: pfx4 = Left$(resultPath, 4)
                If pfx4 = "\\?\" Or pfx4 = "\\.\" Then
                    If StrComp(Mid$(resultPath, 5, 4), "UNC\", vbTextCompare) = 0 Then
                        Mid$(resultPath, 7, 1) = "\"
                        resultPath = Mid$(resultPath, 7)
                    Else
                        resultPath = Mid$(resultPath, 5)
                    End If
                End If
                isUNC = (Left$(resultPath, 2) = "\\")
            End If
        End If
    #End If
    '
    Const fCurrent As String = ps & "." & ps
    Const fParent As String = ps & ".." & ps
    Dim hasDotSeg As Boolean: hasDotSeg = (InStr(1, resultPath, ps & ".") > 0)
    '
    'Remove any current folder references (\.\ or trailing \.)
    If hasDotSeg Then
        i = 0
        Do
            i = InStr(i + 1, resultPath, fCurrent)
            If i = 0 Then
                j = Len(resultPath)
                If j > 1 Then i = InStr(j - 1, resultPath, ps & ".")
            End If
            If i > 0 Then Mid$(resultPath, i + 1, 1) = ps
        Loop Until i = 0
    End If
    '
    Dim dupStart As Long
    If isUNC Then dupStart = 2 Else dupStart = 1
    If InStr(dupStart, resultPath, ps & ps) > 0 Then
        FixPathSeparators = RemoveDuplicatePS(resultPath, isUNC)
    Else
        FixPathSeparators = resultPath
    End If
    '
    If Not hasDotSeg Then Exit Function
    If InStr(1, FixPathSeparators, ps & "..") = 0 Then Exit Function
    '
    'Calculate the root boundary that ".." cannot traverse past (0 = relative path)
    #If Mac Then
        If Left$(FixPathSeparators, 1) = ps Then minLen = 1
    #Else
        If isUNC Then
            sepIndex = InStr(3, FixPathSeparators, ps)
            If sepIndex > 0 Then
                minLen = InStr(sepIndex + 1, FixPathSeparators, ps)
            End If
            If minLen = 0 Then minLen = Len(FixPathSeparators) + 1
        ElseIf Mid$(FixPathSeparators, 2, 2) = ":\" Then
            minLen = 3
        ElseIf Left$(FixPathSeparators, 1) = ps Then
            minLen = 1
        End If
    #End If
    '
    'Remove any parent folder references (\..\ or trailing \..)
    Dim prevSeg As String
    i = 1
    Do
        i = InStr(i, FixPathSeparators, fParent)
        If i = 0 And Len(FixPathSeparators) > 2 Then
            i = InStr(Len(FixPathSeparators) - 2, FixPathSeparators, ps & "..")
        End If
        If i > 0 Then
            If i > 1 Then
                sepIndex = InStrRev(FixPathSeparators, ps, i - 1)
            Else
                sepIndex = 0
            End If
            If minLen > 0 Then
                If sepIndex < minLen Then
                    FixPathSeparators = Left$(FixPathSeparators, i) _
                                      & Mid$(FixPathSeparators, i + 4)
                Else
                    FixPathSeparators = Left$(FixPathSeparators, sepIndex) _
                                      & Mid$(FixPathSeparators, i + 4)
                    i = sepIndex
                End If
            Else
                prevSeg = Mid$(FixPathSeparators, sepIndex + 1, i - sepIndex - 1)
                If prevSeg = ".." Then
                    i = i + 3
                ElseIf prevSeg = "." And sepIndex = 0 Then
                    FixPathSeparators = Mid$(FixPathSeparators, i + 1)
                    i = 1
                ElseIf sepIndex > 0 Then
                    FixPathSeparators = Left$(FixPathSeparators, sepIndex) _
                                      & Mid$(FixPathSeparators, i + 4)
                    i = sepIndex
                Else
                    FixPathSeparators = Mid$(FixPathSeparators, i + 4)
                    If LenB(FixPathSeparators) = 0 Then FixPathSeparators = "."
                    i = 1
                End If
            End If
        End If
    Loop Until i = 0
End Function

'*******************************************************************************
'Utility for 'FixPathSeparators'. Removes any duplicate path separators
'*******************************************************************************
Private Function RemoveDuplicatePS(ByRef pathToFix As String _
                                 , ByVal isUNC As Boolean) As String
    Const ps As String = PATH_SEPARATOR
    Dim startPos As Long
    Dim currPos As Long
    Dim prevPos As Long
    Dim diff As Long
    Dim i As Long
    '
    If isUNC Then currPos = 2 'Skip the leading UNC prefix: \\
    RemoveDuplicatePS = pathToFix
    Do
        prevPos = currPos
        currPos = InStr(currPos + 1, pathToFix, ps)
        If startPos = 0 Then startPos = prevPos + 1
        If currPos - prevPos <= 1 Then
            diff = currPos - startPos
            If currPos = 0 Then diff = diff + Len(pathToFix) + 1
            If startPos * Sgn(i * diff) > 1 Then
                Mid$(RemoveDuplicatePS, i) = Mid$(pathToFix, startPos, diff)
                i = i + diff
            End If
            If i = 0 Then i = (startPos + diff) * Sgn(prevPos)
            startPos = 0
        End If
    Loop Until currPos = 0
    If i > 1 Then RemoveDuplicatePS = Left$(RemoveDuplicatePS, i - 1)
End Function

'*******************************************************************************
'Retrieves the owner name for a file path
'*******************************************************************************
#If Windows Then
Public Function GetFileOwner(ByRef filePath As String) As String
    If LenB(filePath) = 0 Then Exit Function
    '
    Const osi As Long = 1 'OWNER_SECURITY_INFORMATION
    Dim targetPath As String: targetPath = filePath
    Dim sdSize As Long
    '
    'Get SECURITY_DESCRIPTOR required Buffer Size
    GetFileSecurityW StrPtr(targetPath), osi, 0, 0&, sdSize
    If sdSize = 0 And Len(targetPath) > MAX_FILE_PATH_LEN Then
        targetPath = ToExtendedWinPath(targetPath)
        GetFileSecurityW StrPtr(targetPath), osi, 0, 0&, sdSize
    End If
    If sdSize = 0 Then Exit Function
    '
    'Size and populate the SECURITY_DESCRIPTOR buffer
    Dim sd() As Byte: ReDim sd(0 To sdSize - 1)
    If GetFileSecurityW(StrPtr(targetPath), osi, VarPtr(sd(0)), sdSize, sdSize) = 0 Then
        Exit Function
    End If
    '
    'Get owner SID
    Dim pOwner As LongPtr
    Dim ownerDefaulted As Long
    If GetSecurityDescriptorOwner(VarPtr(sd(0)), pOwner, ownerDefaulted) = 0 Then
        Exit Function
    End If
    If pOwner = 0 Then Exit Function
    '
    'Get name and domain length (includes null terminators on probe)
    Dim nameLen As Long
    Dim domainLen As Long
    Dim sidUse As Long
    LookupAccountSidW 0, pOwner, 0, nameLen, 0, domainLen, sidUse
    If nameLen = 0 Then Exit Function
    '
    'Get name and domain (upon success, lengths exclude null terminators)
    Dim owName As String:   owName = Space$(nameLen)
    Dim owDomain As String: If domainLen > 0 Then owDomain = Space$(domainLen)
    Dim ptrDomain As LongPtr: If domainLen > 0 Then ptrDomain = StrPtr(owDomain)
    If LookupAccountSidW(0, pOwner, StrPtr(owName), nameLen _
                       , ptrDomain, domainLen, sidUse) = 0 Then Exit Function
    '
    If domainLen > 0 Then
        GetFileOwner = Left$(owDomain, domainLen) & PATH_SEPARATOR & Left$(owName, nameLen)
    Else
        GetFileOwner = Left$(owName, nameLen)
    End If
End Function
#End If

'*******************************************************************************
'Returns a Collection of all the files (paths) in a specified folder
'Warning! On Mac the 'Dir' method only accepts the vbHidden and the vbDirectory
'   attributes. However the vbHidden attribute does not work - no hidden files
'   or folders are retrieved regardless if vbHidden is used or not
'On Windows, the vbHidden, and vbSystem attributes work fine with 'Dir' but
'   the vbReadOnly attribute seems to be completely ignored
'*******************************************************************************
Public Function GetFiles(ByRef folderPath As String _
                       , Optional ByVal includeSubFolders As Boolean = False _
                       , Optional ByVal includeHidden As Boolean = False _
                       , Optional ByVal includeSystem As Boolean = False) As Collection
    Dim collFiles As New Collection
    If Not IsFolder(folderPath) Then
        Set GetFiles = collFiles
        Exit Function
    End If
    '
    Dim fAttribute As VbFileAttribute
    #If Mac Then
        fAttribute = vbNormal
        'Both vbReadOnly and vbSystem are raising errors when used in 'Dir'
        'vbHidden does not raise an error but seems to be ignored entirely
    #Else
        fAttribute = vbReadOnly 'Seems to be ignored entirely anyway
        If includeSystem Then fAttribute = fAttribute + vbSystem
    #End If
    If includeHidden Then fAttribute = fAttribute + vbHidden
    '
    AddFilesTo collFiles, folderPath, fAttribute
    If includeSubFolders Then
        Dim subFolderPath As Variant
        For Each subFolderPath In GetFolders(folderPath, True, True, True)
            AddFilesTo collFiles, CStr(subFolderPath), fAttribute
        Next subFolderPath
    End If
    '
    Set GetFiles = collFiles
End Function

'*******************************************************************************
'Utility for 'GetFiles' method
'Warning! On Mac the 'Dir' method only accepts the vbHidden and the vbDirectory
'   attributes. However the vbHidden attribute does not work - no hidden files
'   or folders are retrieved regardless if vbHidden is used or not
'*******************************************************************************
Private Sub AddFilesTo(ByVal collTarget As Collection _
                     , ByRef folderPath As String _
                     , ByVal fAttribute As VbFileAttribute)
    Const errBadFileNameOrNumber As Long = 52
    Dim fileName As String
    Dim useFSO As Boolean
    Dim fixedPath As String: fixedPath = BuildPath(folderPath, vbNullString)
    '
    #If Windows Then
        useFSO = (Len(fixedPath) > MAX_DIR_PATH_LEN)
        If Not useFSO Then useFSO = (fixedPath Like NON_ASCII_PATTERN)
    #End If
    If Not useFSO Then
        Dim startCount As Long: startCount = collTarget.Count
        On Error Resume Next
        fileName = Dir(fixedPath, fAttribute)
        useFSO = (Err.Number = errBadFileNameOrNumber) 'Unsupported Unicode
        On Error GoTo 0
        '
        Do While LenB(fileName) > 0
            If InStr(1, fileName, "?") > 0 Then 'Unsupported Unicode
                Do While collTarget.Count > startCount
                    collTarget.Remove collTarget.Count
                Loop
                useFSO = True
                Exit Do
            End If
            collTarget.Add fixedPath & fileName
            fileName = Dir
        Loop
    End If
    #If Windows Then
        If useFSO Then
            Dim fsoFolder As Object: Set fsoFolder = GetFSOFolder(fixedPath)
            If Not fsoFolder Is Nothing Then
                CollectFSOItems fsoFolder.Files, fAttribute, fixedPath, collTarget
            End If
        End If
    #End If
End Sub

#If Windows Then
Private Sub CollectFSOItems(ByVal fsoItems As Object _
                          , ByVal fAttribute As VbFileAttribute _
                          , ByRef pathPrefix As String _
                          , ByVal collOut As Collection)
    Dim exclAttr As Long
    If (fAttribute And vbHidden) = 0 Then exclAttr = vbHidden
    If (fAttribute And vbSystem) = 0 Then exclAttr = exclAttr Or vbSystem
    '
    Dim fsoItem As Object
    On Error Resume Next
    If exclAttr = 0 Then
        For Each fsoItem In fsoItems
            collOut.Add pathPrefix & fsoItem.Name
        Next fsoItem
    Else
        For Each fsoItem In fsoItems
            If (fsoItem.Attributes And exclAttr) = 0 Then
                collOut.Add pathPrefix & fsoItem.Name
            End If
        Next fsoItem
    End If
    On Error GoTo 0
End Sub
#End If

'*******************************************************************************
'For long paths FSO fails in either retrieving the folder or it retrieves the
'   folder but the SubFolders or Files collections are not correctly populated
'*******************************************************************************
#If Windows Then
Private Function GetFSOFolder(ByRef folderPath As String) As Object
    If Not IsFolder(folderPath) Then Exit Function
    '
    Dim fso As Object: Set fso = GetFSO()
    If fso Is Nothing Then Exit Function
    '
    On Error Resume Next
    Set GetFSOFolder = fso.GetFolder(ToExtendedWinPath(folderPath))
    If Err.Number = 0 And Not GetFSOFolder Is Nothing Then
        On Error GoTo 0
        Exit Function
    End If
    Err.Clear
    '
    Dim fsoFolder As Object
    Set fsoFolder = fso.GetFolder(folderPath)
    If Err.Number <> 0 Then
        Const ps As String = PATH_SEPARATOR
        Dim collNames As New Collection
        Dim i As Long
        Dim parentPath As String: parentPath = folderPath
        Dim folderName As String
        '
        If Right$(parentPath, 1) = ps Then
            parentPath = Left$(parentPath, Len(parentPath) - 1)
        End If
        Do
            i = InStrRev(parentPath, ps)
            If i < 3 Then
                On Error GoTo 0
                Exit Function
            End If
            folderName = Mid$(parentPath, i + 1)
            parentPath = Left$(parentPath, i - 1)
            '
            If collNames.Count = 0 Then
                collNames.Add folderName
            Else
                collNames.Add folderName, Before:=1
            End If
            Err.Clear
            Set fsoFolder = fso.GetFolder(parentPath)
        Loop Until Err.Number = 0
        Do
            Err.Clear
            Set fsoFolder = fso.GetFolder(fsoFolder.ShortPath) 'Fix .SubFolders
            Set fsoFolder = fsoFolder.SubFolders(collNames(1))
            If Err.Number <> 0 Then
                On Error GoTo 0
                Exit Function
            End If
            collNames.Remove 1
        Loop Until collNames.Count = 0
    End If
    Err.Clear
    Set GetFSOFolder = fso.GetFolder(fsoFolder.ShortPath) 'Fix .Files Bug
    If Err.Number <> 0 Then Set GetFSOFolder = Nothing
    On Error GoTo 0
End Function
#End If

'*******************************************************************************
'Returns the FOLDERID of a 'known folder' on Windows
'Returns a null string if 'kfID' is not a valid enum value
'Source: KnownFolders.h (Windows 11 SDK 10.0.22621.0) (sorted alphabetically)
'Note: Most of the FOLDERIDs that are available on a specific device seem to
'      be registered in the windows registry under
'      HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Explorer\FolderDescriptions
'      However, it seems that sometimes the SHGetKnownFolderPath function can
'      process a FOLDERID even if not present in said registry location.
'*******************************************************************************
#If Windows Then
Public Function GetKnownFolderCLSID(ByVal kfID As KnownFolderID) As String
    Static cids([_minKfID] To [_maxKfID]) As String
    '
    If kfID < [_minKfID] Or kfID > [_maxKfID] Then Exit Function
    If LenB(cids([_minKfID])) = 0 Then
        cids(kfID_AccountPictures) = "{008ca0b1-55b4-4c56-b8a8-4de4b299d3be}"
        cids(kfID_AddNewPrograms) = "{de61d971-5ebc-4f02-a3a9-6c82895e5c04}"
        cids(kfID_AdminTools) = "{724EF170-A42D-4FEF-9F26-B60E846FBA4F}"
        cids(kfID_AllAppMods) = "{7ad67899-66af-43ba-9156-6aad42e6c596}"
        cids(kfID_AppCaptures) = "{EDC0FE71-98D8-4F4A-B920-C8DC133CB165}"
        cids(kfID_AppDataDesktop) = "{B2C5E279-7ADD-439F-B28C-C41FE1BBF672}"
        cids(kfID_AppDataDocuments) = "{7BE16610-1F7F-44AC-BFF0-83E15F2FFCA1}"
        cids(kfID_AppDataFavorites) = "{7CFBEFBC-DE1F-45AA-B843-A542AC536CC9}"
        cids(kfID_AppDataProgramData) = "{559D40A3-A036-40FA-AF61-84CB430A4D34}"
        cids(kfID_ApplicationShortcuts) = "{A3918781-E5F2-4890-B3D9-A7E54332328C}"
        cids(kfID_AppsFolder) = "{1e87508d-89c2-42f0-8a7e-645a0f50ca58}"
        cids(kfID_AppUpdates) = "{a305ce99-f527-492b-8b1a-7e76fa98d6e4}"
        cids(kfID_CameraRoll) = "{AB5FB87B-7CE2-4F83-915D-550846C9537B}"
        cids(kfID_CameraRollLibrary) = "{2B20DF75-1EDA-4039-8097-38798227D5B7}"
        cids(kfID_CDBurning) = "{9E52AB10-F80D-49DF-ACB8-4330F5687855}"
        cids(kfID_ChangeRemovePrograms) = "{df7266ac-9274-4867-8d55-3bd661de872d}"
        cids(kfID_CommonAdminTools) = "{D0384E7D-BAC3-4797-8F14-CBA229B392B5}"
        cids(kfID_CommonOEMLinks) = "{C1BAE2D0-10DF-4334-BEDD-7AA20B227A9D}"
        cids(kfID_CommonPrograms) = "{0139D44E-6AFE-49F2-8690-3DAFCAE6FFB8}"
        cids(kfID_CommonStartMenu) = "{A4115719-D62E-491D-AA7C-E74B8BE3B067}"
        cids(kfID_CommonStartMenuPlaces) = "{A440879F-87A0-4F7D-B700-0207B966194A}"
        cids(kfID_CommonStartup) = "{82A5EA35-D9CD-47C5-9629-E15D2F714E6E}"
        cids(kfID_CommonTemplates) = "{B94237E7-57AC-4347-9151-B08C6C32D1F7}"
        cids(kfID_ComputerFolder) = "{0AC0837C-BBF8-452A-850D-79D08E667CA7}"
        cids(kfID_ConflictFolder) = "{4bfefb45-347d-4006-a5be-ac0cb0567192}"
        cids(kfID_ConnectionsFolder) = "{6F0CD92B-2E97-45D1-88FF-B0D186B8DEDD}"
        cids(kfID_Contacts) = "{56784854-C6CB-462b-8169-88E350ACB882}"
        cids(kfID_ControlPanelFolder) = "{82A74AEB-AEB4-465C-A014-D097EE346D63}"
        cids(kfID_Cookies) = "{2B0F765D-C0E9-4171-908E-08A611B84FF6}"
        cids(kfID_CurrentAppMods) = "{3db40b20-2a30-4dbe-917e-771dd21dd099}"
        cids(kfID_Desktop) = "{B4BFCC3A-DB2C-424C-B029-7FE99A87C641}"
        cids(kfID_DevelopmentFiles) = "{DBE8E08E-3053-4BBC-B183-2A7B2B191E59}"
        cids(kfID_Device) = "{1C2AC1DC-4358-4B6C-9733-AF21156576F0}"
        cids(kfID_DeviceMetadataStore) = "{5CE4A5E9-E4EB-479D-B89F-130C02886155}"
        cids(kfID_Documents) = "{FDD39AD0-238F-46AF-ADB4-6C85480369C7}"
        cids(kfID_DocumentsLibrary) = "{7b0db17d-9cd2-4a93-9733-46cc89022e7c}"
        cids(kfID_Downloads) = "{374DE290-123F-4565-9164-39C4925E467B}"
        cids(kfID_Favorites) = "{1777F761-68AD-4D8A-87BD-30B759FA33DD}"
        cids(kfID_Fonts) = "{FD228CB7-AE11-4AE3-864C-16F3910AB8FE}"
        cids(kfID_Games) = "{CAC52C1A-B53D-4edc-92D7-6B2E8AC19434}"
        cids(kfID_GameTasks) = "{054FAE61-4DD8-4787-80B6-090220C4B700}"
        cids(kfID_History) = "{D9DC8A3B-B784-432E-A781-5A1130A75963}"
        cids(kfID_HomeGroup) = "{52528A6B-B9E3-4add-B60D-588C2DBA842D}"
        cids(kfID_HomeGroupCurrentUser) = "{9B74B6A3-0DFD-4f11-9E78-5F7800F2E772}"
        cids(kfID_ImplicitAppShortcuts) = "{bcb5256f-79f6-4cee-b725-dc34e402fd46}"
        cids(kfID_InternetCache) = "{352481E8-33BE-4251-BA85-6007CAEDCF9D}"
        cids(kfID_InternetFolder) = "{4D9F7874-4E0C-4904-967B-40B0D20C3E4B}"
        cids(kfID_Libraries) = "{1B3EA5DC-B587-4786-B4EF-BD1DC332AEAE}"
        cids(kfID_Links) = "{bfb9d5e0-c6a9-404c-b2b2-ae6db6af4968}"
        cids(kfID_LocalAppData) = "{F1B32785-6FBA-4FCF-9D55-7B8E7F157091}"
        cids(kfID_LocalAppDataLow) = "{A520A1A4-1780-4FF6-BD18-167343C5AF16}"
        cids(kfID_LocalDocuments) = "{f42ee2d3-909f-4907-8871-4c22fc0bf756}"
        cids(kfID_LocalDownloads) = "{7d83ee9b-2244-4e70-b1f5-5393042af1e4}"
        cids(kfID_LocalizedResourcesDir) = "{2A00375E-224C-49DE-B8D1-440DF7EF3DDC}"
        cids(kfID_LocalMusic) = "{a0c69a99-21c8-4671-8703-7934162fcf1d}"
        cids(kfID_LocalPictures) = "{0ddd015d-b06c-45d5-8c4c-f59713854639}"
        cids(kfID_LocalStorage) = "{B3EB08D3-A1F3-496B-865A-42B536CDA0EC}"
        cids(kfID_LocalVideos) = "{35286a68-3c57-41a1-bbb1-0eae73d76c95}"
        cids(kfID_Music) = "{4BD8D571-6D19-48D3-BE97-422220080E43}"
        cids(kfID_MusicLibrary) = "{2112AB0A-C86A-4ffe-A368-0DE96E47012E}"
        cids(kfID_NetHood) = "{C5ABBF53-E17F-4121-8900-86626FC2C973}"
        cids(kfID_NetworkFolder) = "{D20BEEC4-5CA8-4905-AE3B-BF251EA09B53}"
        cids(kfID_Objects3D) = "{31C0DD25-9439-4F12-BF41-7FF4EDA38722}"
        cids(kfID_OneDrive) = "{A52BBA46-E9E1-435f-B3D9-28DAA648C0F6}"
        cids(kfID_OriginalImages) = "{2C36C0AA-5812-4b87-BFD0-4CD0DFB19B39}"
        cids(kfID_PhotoAlbums) = "{69D2CF90-FC33-4FB7-9A0C-EBB0F0FCB43C}"
        cids(kfID_Pictures) = "{33E28130-4E1E-4676-835A-98395C3BC3BB}"
        cids(kfID_PicturesLibrary) = "{A990AE9F-A03B-4e80-94BC-9912D7504104}"
        cids(kfID_Playlists) = "{DE92C1C7-837F-4F69-A3BB-86E631204A23}"
        cids(kfID_PrintersFolder) = "{76FC4E2D-D6AD-4519-A663-37BD56068185}"
        cids(kfID_PrintHood) = "{9274BD8D-CFD1-41C3-B35E-B13F55A758F4}"
        cids(kfID_Profile) = "{5E6C858F-0E22-4760-9AFE-EA3317B67173}"
        cids(kfID_ProgramData) = "{62AB5D82-FDC1-4DC3-A9DD-070D1D495D97}"
        cids(kfID_ProgramFiles) = "{905e63b6-c1bf-494e-b29c-65b732d3d21a}"
        cids(kfID_ProgramFilesCommon) = "{F7F1ED05-9F6D-47A2-AAAE-29D317C6F066}"
        cids(kfID_ProgramFilesCommonX64) = "{6365D5A7-0F0D-45e5-87F6-0DA56B6A4F7D}"
        cids(kfID_ProgramFilesCommonX86) = "{DE974D24-D9C6-4D3E-BF91-F4455120B917}"
        cids(kfID_ProgramFilesX64) = "{6D809377-6AF0-444b-8957-A3773F02200E}"
        cids(kfID_ProgramFilesX86) = "{7C5A40EF-A0FB-4BFC-874A-C0F2E0B9FA8E}"
        cids(kfID_Programs) = "{A77F5D77-2E2B-44C3-A6A2-ABA601054A51}"
        cids(kfID_Public) = "{DFDF76A2-C82A-4D63-906A-5644AC457385}"
        cids(kfID_PublicDesktop) = "{C4AA340D-F20F-4863-AFEF-F87EF2E6BA25}"
        cids(kfID_PublicDocuments) = "{ED4824AF-DCE4-45A8-81E2-FC7965083634}"
        cids(kfID_PublicDownloads) = "{3D644C9B-1FB8-4f30-9B45-F670235F79C0}"
        cids(kfID_PublicGameTasks) = "{DEBF2536-E1A8-4c59-B6A2-414586476AEA}"
        cids(kfID_PublicLibraries) = "{48daf80b-e6cf-4f4e-b800-0e69d84ee384}"
        cids(kfID_PublicMusic) = "{3214FAB5-9757-4298-BB61-92A9DEAA44FF}"
        cids(kfID_PublicPictures) = "{B6EBFB86-6907-413C-9AF7-4FC2ABF07CC5}"
        cids(kfID_PublicRingtones) = "{E555AB60-153B-4D17-9F04-A5FE99FC15EC}"
        cids(kfID_PublicUserTiles) = "{0482af6c-08f1-4c34-8c90-e17ec98b1e17}"
        cids(kfID_PublicVideos) = "{2400183A-6185-49FB-A2D8-4A392A602BA3}"
        cids(kfID_QuickLaunch) = "{52a4f021-7b75-48a9-9f6b-4b87a210bc8f}"
        cids(kfID_Recent) = "{AE50C081-EBD2-438A-8655-8A092E34987A}"
        cids(kfID_RecordedCalls) = "{2f8b40c2-83ed-48ee-b383-a1f157ec6f9a}"
        cids(kfID_RecordedTVLibrary) = "{1A6FDBA2-F42D-4358-A798-B74D745926C5}"
        cids(kfID_RecycleBinFolder) = "{B7534046-3ECB-4C18-BE4E-64CD4CB7D6AC}"
        cids(kfID_ResourceDir) = "{8AD10C31-2ADB-4296-A8F7-E4701232C972}"
        cids(kfID_RetailDemo) = "{12D4C69E-24AD-4923-BE19-31321C43A767}"
        cids(kfID_Ringtones) = "{C870044B-F49E-4126-A9C3-B52A1FF411E8}"
        cids(kfID_RoamedTileImages) = "{AAA8D5A5-F1D6-4259-BAA8-78E7EF60835E}"
        cids(kfID_RoamingAppData) = "{3EB685DB-65F9-4CF6-A03A-E3EF65729F3D}"
        cids(kfID_RoamingTiles) = "{00BCFC5A-ED94-4e48-96A1-3F6217F21990}"
        cids(kfID_SampleMusic) = "{B250C668-F57D-4EE1-A63C-290EE7D1AA1F}"
        cids(kfID_SamplePictures) = "{C4900540-2379-4C75-844B-64E6FAF8716B}"
        cids(kfID_SamplePlaylists) = "{15CA69B3-30EE-49C1-ACE1-6B5EC372AFB5}"
        cids(kfID_SampleVideos) = "{859EAD94-2E85-48AD-A71A-0969CB56A6CD}"
        cids(kfID_SavedGames) = "{4C5C32FF-BB9D-43b0-B5B4-2D72E54EAAA4}"
        cids(kfID_SavedPictures) = "{3B193882-D3AD-4eab-965A-69829D1FB59F}"
        cids(kfID_SavedPicturesLibrary) = "{E25B5812-BE88-4bd9-94B0-29233477B6C3}"
        cids(kfID_SavedSearches) = "{7d1d3a04-debb-4115-95cf-2f29da2920da}"
        cids(kfID_Screenshots) = "{b7bede81-df94-4682-a7d8-57a52620b86f}"
        cids(kfID_SEARCH_CSC) = "{ee32e446-31ca-4aba-814f-a5ebd2fd6d5e}"
        cids(kfID_SEARCH_MAPI) = "{98ec0e18-2098-4d44-8644-66979315a281}"
        cids(kfID_SearchHistory) = "{0D4C3DB6-03A3-462F-A0E6-08924C41B5D4}"
        cids(kfID_SearchHome) = "{190337d1-b8ca-4121-a639-6d472d16972a}"
        cids(kfID_SearchTemplates) = "{7E636BFE-DFA9-4D5E-B456-D7B39851D8A9}"
        cids(kfID_SendTo) = "{8983036C-27C0-404B-8F08-102D10DCFD74}"
        cids(kfID_SidebarDefaultParts) = "{7B396E54-9EC5-4300-BE0A-2482EBAE1A26}"
        cids(kfID_SidebarParts) = "{A75D362E-50FC-4fb7-AC2C-A8BEAA314493}"
        cids(kfID_SkyDrive) = "{A52BBA46-E9E1-435f-B3D9-28DAA648C0F6}"
        cids(kfID_SkyDriveCameraRoll) = "{767E6811-49CB-4273-87C2-20F355E1085B}"
        cids(kfID_SkyDriveDocuments) = "{24D89E24-2F19-4534-9DDE-6A6671FBB8FE}"
        cids(kfID_SkyDriveMusic) = "{C3F2459E-80D6-45DC-BFEF-1F769F2BE730}"
        cids(kfID_SkyDrivePictures) = "{339719B5-8C47-4894-94C2-D8F77ADD44A6}"
        cids(kfID_StartMenu) = "{625B53C3-AB48-4EC1-BA1F-A1EF4146FC19}"
        cids(kfID_StartMenuAllPrograms) = "{F26305EF-6948-40B9-B255-81453D09C785}"
        cids(kfID_Startup) = "{B97D20BB-F46A-4C97-BA10-5E3608430854}"
        cids(kfID_SyncManagerFolder) = "{43668BF8-C14E-49B2-97C9-747784D784B7}"
        cids(kfID_SyncResultsFolder) = "{289a9a43-be44-4057-a41b-587a76d7e7f9}"
        cids(kfID_SyncSetupFolder) = "{0F214138-B1D3-4a90-BBA9-27CBC0C5389A}"
        cids(kfID_System) = "{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}"
        cids(kfID_SystemX86) = "{D65231B0-B2F1-4857-A4CE-A8E7C6EA7D27}"
        cids(kfID_Templates) = "{A63293E8-664E-48DB-A079-DF759E0509F7}"
        cids(kfID_UserPinned) = "{9e3995ab-1f9c-4f13-b827-48b24b6c7174}"
        cids(kfID_UserProfiles) = "{0762D272-C50A-4BB0-A382-697DCD729B80}"
        cids(kfID_UserProgramFiles) = "{5cd7aee2-2219-4a67-b85d-6c9ce15660cb}"
        cids(kfID_UserProgramFilesCommon) = "{bcbd3057-ca5c-4622-b42d-bc56db0ae516}"
        cids(kfID_UsersFiles) = "{f3ce0f7c-4901-4acc-8648-d5d44b04ef8f}"
        cids(kfID_UsersLibraries) = "{A302545D-DEFF-464b-ABE8-61C8648D939B}"
        cids(kfID_Videos) = "{18989B1D-99B5-455B-841C-AB7C74E4DDFC}"
        cids(kfID_VideosLibrary) = "{491E922F-5643-4af4-A7EB-4E7A138D8174}"
        cids(kfID_Windows) = "{F38BF404-1D43-42F2-9305-67DE0B28FC23}"
    End If
    GetKnownFolderCLSID = cids(kfID)
End Function
#End If

'*******************************************************************************
'Returns the path of a 'known folder' on Windows
'If 'createIfMissing' is set to True, the windows API function will be called
'   with flags 'KF_FLAG_CREATE' and 'KF_FLAG_INIT' and will create the folder
'   if it does not currently exist on the system.
'The function can raise the following errors:
'   -   5: (Invalid procedure call) if 'kfID' is not valid
'   -  76: (Path not found) if 'createIfMissing' = False AND path not found
'   -  75: (Path/File access error) if path not found because either:
'          * the specified folder ID is for a known virtual folder
'          * there are insufficient permissions to create the folder
'   - 336: (Component not correctly registered) if the path, or the known
'          folder ID itself are not registered in the windows registry
'   -  51: (Internal error) if an unexpected error occurs
'*******************************************************************************
#If Windows Then
Public Function GetKnownFolderPath(ByVal kfID As KnownFolderID _
                                 , Optional ByVal createIfMissing As Boolean = False) As String
    Const methodName As String = "GetKnownFolderPath"
    Const NOERROR As Long = 0
    Static guids([_minKfID] To [_maxKfID]) As GUID
    '
    If kfID < [_minKfID] Or kfID > [_maxKfID] Then
        Err.Raise vbErrInvalidProcedureCall, methodName, "Invalid Folder ID"
    ElseIf guids(kfID).data1 = 0 Then
        If CLSIDFromString(StrPtr(GetKnownFolderCLSID(kfID)), guids(kfID)) <> NOERROR Then
            Err.Raise vbErrInvalidProcedureCall, methodName, "Invalid CLSID"
        End If
    End If
    '
    Const KF_FLAG_CREATE As Long = &H8000&  'Other flags not relevant
    Const KF_FLAG_INIT   As Long = &H800&
    Const flagCreateInit As Long = KF_FLAG_CREATE Or KF_FLAG_INIT
    Dim dwFlags As Long: If createIfMissing Then dwFlags = flagCreateInit
    '
    Const S_OK As Long = 0
    Dim ppszPath As LongPtr
    Dim hRes As Long: hRes = SHGetKnownFolderPath(guids(kfID), dwFlags, 0, ppszPath)
    '
    If hRes = S_OK Then
        GetKnownFolderPath = Space$(lstrlenW(ppszPath))
        CopyMemory StrPtr(GetKnownFolderPath), ppszPath, LenB(GetKnownFolderPath)
    End If
    CoTaskMemFree ppszPath 'Memory must be freed, even on fail
    If hRes = S_OK Then Exit Function
    '
    Const E_FAIL                        As Long = &H80004005
    Const E_INVALIDARG                  As Long = &H80070057
    Const HRESULT_ERROR_FILE_NOT_FOUND  As Long = &H80070002
    Const HRESULT_ERROR_PATH_NOT_FOUND  As Long = &H80070003
    Const HRESULT_ERROR_ACCESS_DENIED   As Long = &H80070005
    Const HRESULT_ERROR_NOT_FOUND       As Long = &H80070490
    '
    Select Case hRes
    Case E_FAIL
        Err.Raise vbErrPathFileAccessError, methodName, "Known folder might " _
                & "be marked 'KF_CATEGORY_VIRTUAL' which does not have a path"
    Case E_INVALIDARG
        Err.Raise vbErrInvalidProcedureCall, methodName _
                , "Known folder not present on system"
    Case HRESULT_ERROR_FILE_NOT_FOUND
        Err.Raise vbErrPathNotFound, methodName, "KnownFolderID might not exist"
    Case HRESULT_ERROR_PATH_NOT_FOUND, HRESULT_ERROR_NOT_FOUND
        Err.Raise vbErrComponentNotRegistered, methodName, "KnownFolderID " _
                & "might be registered, but no path registered for it"
    Case HRESULT_ERROR_ACCESS_DENIED
        Err.Raise vbErrPathFileAccessError, methodName, "Access denied"
    Case Else
        Err.Raise vbErrInternalError, methodName, "Unexpected error code"
    End Select
End Function
#End If

'*******************************************************************************
'Returns a Collection of all the subfolders (paths) in a specified folder
'Warning! On Mac the 'Dir' method only accepts the vbHidden and the vbDirectory
'   attributes. However the vbHidden attribute does not work - no hidden files
'   or folders are retrieved regardless if vbHidden is used or not
'On Windows, the vbHidden, and vbSystem attributes work fine with 'Dir'
'*******************************************************************************
Public Function GetFolders(ByRef folderPath As String _
                         , Optional ByVal includeSubFolders As Boolean = False _
                         , Optional ByVal includeHidden As Boolean = False _
                         , Optional ByVal includeSystem As Boolean = False) As Collection
    Dim collFolders As New Collection
    If Not IsFolder(folderPath) Then
        Set GetFolders = collFolders
        Exit Function
    End If
    '
    Dim fAttribute As VbFileAttribute
    fAttribute = vbDirectory
    #If Mac Then
        'vbSystem is raising an error when used in 'Dir'
        'vbHidden does not raise an error but seems to be ignored entirely
    #Else
        If includeSystem Then fAttribute = fAttribute + vbSystem
    #End If
    If includeHidden Then fAttribute = fAttribute + vbHidden
    '
    AddFoldersTo collFolders, folderPath, includeSubFolders, fAttribute
    Set GetFolders = collFolders
End Function

'*******************************************************************************
'Utility for 'GetFolders' method
'Returning a Collection and then adding the elements of that collection to
'   another collection higher up in the stack frame is simply inefficient and
'   unnecessary when doing recursion. Instead this method adds the elements
'   directly in the final collection instance ('collTarget'). Top-down approach
'Because 'Dir' does not allow recursive calls to 'Dir', a temporary collection
'   is used to get all the subfolders (only if 'includeSubFolders' is True).
'   The temporary collection is then iterated in order to get the subfolders for
'   each of the initial subfolders
'Warning! On Mac the 'Dir' method only accepts the vbHidden and the vbDirectory
'   attributes. However the vbHidden attribute does not work - no hidden files
'   or folders are retrieved regardless if vbHidden is used or not
'*******************************************************************************
Private Sub AddFoldersTo(ByVal collTarget As Collection _
                       , ByRef folderPath As String _
                       , ByVal includeSubFolders As Boolean _
                       , ByVal fAttribute As VbFileAttribute)
    Const errBadFileNameOrNumber As Long = 52
    Const currentDir As String = "."
    Const parentDir As String = ".."
    Dim folderName As String
    Dim fullPath As String
    Dim collFolders As Collection
    Dim collTemp As New Collection
    Dim useFSO As Boolean
    Dim v As Variant
    Dim fixedPath As String: fixedPath = BuildPath(folderPath, vbNullString)
    '
    If includeSubFolders Then
        Set collFolders = New Collection 'Temp collection to be iterated later
    Else
        Set collFolders = collTarget 'No recusion so we add directly to target
    End If
    '
    #If Windows Then
        useFSO = (Len(fixedPath) > MAX_DIR_PATH_LEN)
        If Not useFSO Then useFSO = (fixedPath Like NON_ASCII_PATTERN)
    #End If
    If Not useFSO Then
        On Error Resume Next
        folderName = Dir(fixedPath, fAttribute)
        useFSO = (Err.Number = errBadFileNameOrNumber) 'Unsupported Unicode
        On Error GoTo 0
        '
        Do While LenB(folderName) > 0
            If folderName <> currentDir And folderName <> parentDir Then
                If InStr(1, folderName, "?") > 0 Then 'Unsupported Unicode
                    Set collTemp = New Collection
                    useFSO = True
                    Exit Do
                End If
                collTemp.Add folderName
            End If
            folderName = Dir
        Loop
        For Each v In collTemp
            fullPath = fixedPath & v
            If IsFolder(fullPath) Then collFolders.Add fullPath
        Next v
    End If
    #If Windows Then
        If useFSO Then
            Dim fsoFolder As Object: Set fsoFolder = GetFSOFolder(fixedPath)
            If Not fsoFolder Is Nothing Then
                CollectFSOItems fsoFolder.SubFolders, fAttribute, fixedPath, collFolders
            End If
        End If
    #End If
    If includeSubFolders Then
        Dim subFolderPath As Variant
        '
        For Each subFolderPath In collFolders
            collTarget.Add subFolderPath
            AddFoldersTo collTarget, CStr(subFolderPath), True, fAttribute
        Next subFolderPath
    End If
End Sub

'*******************************************************************************
'Returns the local drive path for a given path or null string if path not local
'Note that the input path does not need to be an existing file/folder
'Works with both UNC paths (Win) and OneDrive/SharePoint synchronized paths
'
'Important!
'The expectation is that 'fullPath' is NOT URL encoded. If you have an encoded
'   path (e.g. in Word, ActiveDocument.Path returns an encoded URL) then use
'   GetLocalPath(DecodeURL(fullPath)...
'*******************************************************************************
Public Function GetLocalPath(ByRef fullPath As String _
                           , Optional ByVal rebuildCache As Boolean = False _
                           , Optional ByVal returnInputOnFail As Boolean = False) As String
    If LenB(fullPath) = 0 Then Exit Function
    #If Windows Then
        If InStr(1, fullPath, "https://", vbTextCompare) <> 1 Then
            Dim tempPath As String: tempPath = FixPathSeparators(fullPath)
            With GetDriveInfo(tempPath, rebuildCache)
                If LenB(.driveLetter) > 0 Then
                    If Left$(tempPath, 2) = .driveLetter & ":" Then
                        GetLocalPath = tempPath
                    Else
                        GetLocalPath = Replace(tempPath, .driveName _
                                    , .driveLetter & ":", 1, 1, vbTextCompare)
                    End If
                    Exit Function
                End If
            End With
        End If
    #End If
    GetLocalPath = GetOneDriveLocalPath(fullPath, rebuildCache)
    If LenB(GetLocalPath) = 0 And returnInputOnFail Then
        GetLocalPath = fullPath
    End If
End Function

'*******************************************************************************
'Returns the UNC path for a given path or null string if path is not remote
'Note that the input path does not need to be an existing file/folder
'*******************************************************************************
#If Windows Then
Private Function GetUNCPath(ByRef fullPath As String _
                          , Optional ByVal rebuildCache As Boolean = False) As String
    With GetDriveInfo(fullPath, rebuildCache)
        If LenB(.shareName) = 0 Then Exit Function  'Not UNC
        GetUNCPath = FixPathSeparators(Replace(fullPath, .driveName, .shareName _
                                             , 1, 1, vbTextCompare))
    End With
End Function
#End If

'*******************************************************************************
'Returns the relative path for a given 'fullPath' based on another full path
'   or a Null String if the two paths do not have a common root
'*******************************************************************************
Public Function GetRelativePath(ByRef fullPath As String _
                              , ByRef relativeToFullPath As String) As String
    If LenB(fullPath) = 0 Or LenB(relativeToFullPath) = 0 Then Exit Function
    '
    Dim fPath As String: fPath = GetLocalPath(fullPath, , True)
    Dim rPath As String: rPath = GetLocalPath(relativeToFullPath, , True)
    '
    If InStr(1, fPath, "https://", vbTextCompare) = 1 _
    Or InStr(1, rPath, "https://", vbTextCompare) = 1 Then Exit Function
    '
    Const ps As String = PATH_SEPARATOR
    fPath = FixPathSeparators(fPath)
    rPath = FixPathSeparators(rPath)
    '
    Dim i As Long
    If Right$(rPath, 1) <> ps Then
        If IsFile(rPath) Then
            i = InStrRev(rPath, ps)
            If i = 0 Then Exit Function
            rPath = Left$(rPath, i)
        Else
            rPath = rPath & ps
        End If
    End If
    If Len(rPath) > Len(fPath) Then
        If StrComp(fPath & ps, Left$(rPath, Len(fPath) + 1), vbTextCompare) = 0 Then
            fPath = fPath & ps
        End If
    End If
    '
    Dim minRootPos As Long
    #If Mac Then
        If Left$(fPath, 1) <> ps Or Left$(rPath, 1) <> ps Then Exit Function
        minRootPos = 1
    #Else
        If Left$(fPath, 2) = "\\" Or Left$(rPath, 2) = "\\" Then
            If Left$(fPath, 2) <> "\\" Or Left$(rPath, 2) <> "\\" Then Exit Function
            i = InStr(3, rPath, ps)
            If i > 0 Then minRootPos = InStr(i + 1, rPath, ps)
            If minRootPos = 0 Then Exit Function
        ElseIf Mid$(fPath, 2, 2) = ":\" And Mid$(rPath, 2, 2) = ":\" Then
            minRootPos = 3
        Else
            Exit Function
        End If
    #End If
    '
    Dim prevPos As Long
    Dim currPos As Long
    Dim diff As Long
    '
    Do
        prevPos = currPos
        currPos = InStr(currPos + 1, fPath, ps)
        If currPos <> InStr(prevPos + 1, rPath, ps) Then Exit Do
        diff = currPos - prevPos - 1
        If diff > 0 Then
            If StrComp(Mid$(fPath, prevPos + 1, diff) _
                     , Mid$(rPath, prevPos + 1, diff), vbTextCompare) <> 0 Then Exit Do
        End If
    Loop Until currPos = 0
    If prevPos < minRootPos Then Exit Function
    '
    fPath = Mid$(fPath, prevPos + 1)
    rPath = Mid$(rPath, prevPos + 1)
    '
    Dim psCount As Long
    If LenB(rPath) > 0 Then
        currPos = 0
        Do
            currPos = InStr(currPos + 1, rPath, ps)
            If currPos > 0 Then psCount = psCount + 1
        Loop Until currPos = 0
    End If
    If psCount > 0 Then
        GetRelativePath = Replace(Space$(psCount), " ", ".." & ps) & fPath
    Else
        GetRelativePath = "." & ps & fPath
    End If
End Function

'*******************************************************************************
'Returns the web path for a OneDrive local path or null string if not OneDrive
'Note that the input path does not need to be an existing file/folder
'*******************************************************************************
Public Function GetRemotePath(ByRef fullPath As String _
                            , Optional ByVal rebuildCache As Boolean = False _
                            , Optional ByVal returnInputOnFail As Boolean = False) As String
    If LenB(fullPath) = 0 Then Exit Function
    Dim tempPath As String: tempPath = FixPathSeparators(fullPath)
    #If Windows Then
        GetRemotePath = GetUNCPath(tempPath, rebuildCache)
        If LenB(GetRemotePath) > 0 Then Exit Function
    #End If
    GetRemotePath = GetOneDriveWebPath(tempPath, rebuildCache)
    If LenB(GetRemotePath) = 0 And returnInputOnFail Then
        GetRemotePath = fullPath
    End If
End Function

'*******************************************************************************
'Source: https://developer.apple.com/library/archive/documentation/AppleScript/Conceptual/AppleScriptLangGuide/reference/ASLR_cmds.html
'Returns a special folder constant on Mac based on the corresponding enum value
'*******************************************************************************
#If Mac Then
Public Function GetSpecialFolderConstant(ByVal sfc As SpecialFolderConstant) As String
    Static sfcs([_minSFC] To [_maxSFC]) As String
    '
    If sfc < [_minSFC] Or sfc > [_maxSFC] Then Exit Function
    If LenB(sfcs([_minSFC])) = 0 Then
        sfcs(sfc_ApplicationSupport) = "application support"
        sfcs(sfc_ApplicationsFolder) = "applications folder"
        sfcs(sfc_Desktop) = "desktop"
        sfcs(sfc_DesktopPicturesFolder) = "desktop pictures folder"
        sfcs(sfc_DocumentsFolder) = "documents folder"
        sfcs(sfc_DownloadsFolder) = "downloads folder"
        sfcs(sfc_FavoritesFolder) = "favorites folder"
        sfcs(sfc_FolderActionScripts) = "Folder Action scripts"
        sfcs(sfc_Fonts) = "fonts"
        sfcs(sfc_Help) = "help"
        sfcs(sfc_HomeFolder) = "home folder"
        sfcs(sfc_InternetPlugins) = "internet plugins"
        sfcs(sfc_KeychainFolder) = "keychain folder"
        sfcs(sfc_LibraryFolder) = "library folder"
        sfcs(sfc_ModemScripts) = "modem scripts"
        sfcs(sfc_MoviesFolder) = "movies folder"
        sfcs(sfc_MusicFolder) = "music folder"
        sfcs(sfc_PicturesFolder) = "pictures folder"
        sfcs(sfc_Preferences) = "preferences"
        sfcs(sfc_PrinterDescriptions) = "printer descriptions"
        sfcs(sfc_PublicFolder) = "public folder"
        sfcs(sfc_ScriptingAdditions) = "scripting additions"
        sfcs(sfc_ScriptsFolder) = "scripts folder"
        sfcs(sfc_ServicesFolder) = "services folder"
        sfcs(sfc_SharedDocuments) = "shared documents"
        sfcs(sfc_SharedLibraries) = "shared libraries"
        sfcs(sfc_SitesFolder) = "sites folder"
        sfcs(sfc_StartupDisk) = "startup disk"
        sfcs(sfc_StartupItems) = "startup items"
        sfcs(sfc_SystemFolder) = "system folder"
        sfcs(sfc_SystemPreferences) = "system preferences"
        sfcs(sfc_TemporaryItems) = "temporary items"
        sfcs(sfc_Trash) = "trash"
        sfcs(sfc_UsersFolder) = "users folder"
        sfcs(sfc_UtilitiesFolder) = "utilities folder"
        sfcs(sfc_WorkflowsFolder) = "workflows folder"
        '
        'Classic domain only
        sfcs(sfc_AppleMenu) = "apple menu"
        sfcs(sfc_ControlPanels) = "control panels"
        sfcs(sfc_ControlStripModules) = "control strip modules"
        sfcs(sfc_Extensions) = "extensions"
        sfcs(sfc_LauncherItemsFolder) = "launcher items folder"
        sfcs(sfc_PrinterDrivers) = "printer drivers"
        sfcs(sfc_Printmonitor) = "printmonitor"
        sfcs(sfc_ShutdownFolder) = "shutdown folder"
        sfcs(sfc_SpeakableItems) = "speakable items"
        sfcs(sfc_Stationery) = "stationery"
        sfcs(sfc_Voices) = "voices"
    End If
    GetSpecialFolderConstant = sfcs(sfc)
End Function
#End If

'*******************************************************************************
'Returns a special folder domain on Mac based on the corresponding enum value
'*******************************************************************************
#If Mac Then
Public Function GetSpecialFolderDomain(ByVal sfd As SpecialFolderDomain) As String
    Static sfds([_minSFD] To [_maxSFD]) As String
    '
    If sfd < [_minSFD] Or sfd > [_maxSFD] Then Exit Function
    If LenB(sfds([_maxSFD])) = 0 Then
        sfds(sfd_System) = "system"
        sfds(sfd_Local) = "local"
        sfds(sfd_Network) = "network"
        sfds(sfd_User) = "user"
        sfds(sfd_Classic) = "classic"
    End If
    GetSpecialFolderDomain = sfds(sfd)
End Function
#End If

'*******************************************************************************
'Returns the path of a 'special folder' on Mac
'If 'createIfMissing' is set to True, the function will try to create the folder
'   if it does not currently exist on the system. Note that this argument
'   ignores the 'forceNonSandboxedPath' option, and it can happen that the
'   folder gets created in the sandboxed location and the function returns a non
'   sandboxed path. This behavior can not be avoided without creating access
'   requests, therefore it should be taken into account by the user
'The function can raise the following errors:
'   -  5: (Invalid procedure call) if 'sfc' or 'sfd' is invalid
'   - 76: (Path not found) if 'createIfMissing' = False AND path not found
'   - 75: (Path/File access error) if 'createIfMissing'= True AND path not found
'*******************************************************************************
#If Mac Then
Public Function GetSpecialFolderPath(ByVal sfc As SpecialFolderConstant _
                                   , Optional ByVal sfd As SpecialFolderDomain = [_sfdNone] _
                                   , Optional ByVal forceNonSandboxedPath As Boolean = True _
                                   , Optional ByVal createIfMissing As Boolean = False) As String
    Const methodName As String = "GetSpecialFolderPath"
    '
    If sfc < [_minSFC] Or sfc > [_maxSFC] _
    Or sfd < [_minSFD] Or sfd > [_maxSFD] Then
        Err.Raise vbErrInvalidProcedureCall, methodName, "Invalid constant/domain"
    End If
    '
    Dim cmd As String: cmd = GetSpecialFolderConstant(sfc)
    '
    If sfd <> [_sfdNone] Then cmd = cmd & " from " & GetSpecialFolderDomain(sfd) & " domain"
    cmd = cmd & IIf(createIfMissing, " with", " without") & " folder creation"
    cmd = "return POSIX path of (path to " & cmd & ") as string"
    '
    On Error Resume Next
    Dim app As Object:        Set app = Application
    Dim inExcel As Boolean:   inExcel = (app.Name = "Microsoft Excel")
    Dim appVersion As Double: appVersion = Val(app.Version)
    On Error GoTo 0
    '
    If inExcel And appVersion < 15 Then 'Old excel version
        cmd = Replace(cmd, "POSIX path of ", vbNullString, , 1)
    End If
    '
    On Error GoTo PathDoesNotExist
    GetSpecialFolderPath = MacScript(cmd)
    On Error GoTo 0
    '
    If forceNonSandboxedPath Then
        Dim sboxPath As String:    sboxPath = Environ$("HOME")
        Dim i As Long:             i = InStrRev(sboxPath, "/Library/Containers/")
        Dim sboxRelPath As String: If i > 0 Then sboxRelPath = Mid$(sboxPath, i)
        GetSpecialFolderPath = Replace(GetSpecialFolderPath, sboxRelPath _
                                     , vbNullString, , 1, vbTextCompare)
    End If
    If LenB(GetSpecialFolderPath) > 0 Then Exit Function
PathDoesNotExist:
    Const errMsg As String = "Not available or needs specific domain"
    If createIfMissing Then
        Err.Raise vbErrPathFileAccessError, methodName, errMsg
    Else
        Err.Raise vbErrPathNotFound, methodName, errMsg
    End If
End Function
#End If

'*******************************************************************************
'Returns basic drive information about a full path
'*******************************************************************************
#If Windows Then
Private Function GetDriveInfo(ByRef fullPath As String _
                            , Optional ByVal rebuildCache As Boolean = False) As DRIVE_INFO
    If LenB(fullPath) = 0 Then Exit Function
    '
    Const oneSecond As Date = 1 / 86400
    Static cachedDrives(1 To 26) As DRIVE_INFO
    Static cachedValid(1 To 26) As Boolean
    Static cacheStamp(1 To 26) As Date
    '
    Dim drvIdx As Long
    If Mid$(fullPath, 2, 1) = ":" Then
        Dim ch As Integer: ch = AscW(fullPath)
        If ch >= 97 And ch <= 122 Then
            drvIdx = ch - 96
        ElseIf ch >= 65 And ch <= 90 Then
            drvIdx = ch - 64
        End If
        If drvIdx > 0 And Not rebuildCache And cacheStamp(drvIdx) > 0 Then
            If cacheStamp(drvIdx) + oneSecond > Now() Then
                If cachedValid(drvIdx) Then GetDriveInfo = cachedDrives(drvIdx)
                Exit Function
            End If
        End If
    End If
    '
    Dim fso As Object: Set fso = GetFSO()
    If fso Is Nothing Then Exit Function
    '
    Dim fsDrive As Object
    If drvIdx > 0 Then
        Dim letterSpec As String: letterSpec = Left$(fullPath, 2)
        On Error Resume Next
        Set fsDrive = fso.GetDrive(letterSpec)
        If Not fsDrive Is Nothing Then
            cachedDrives(drvIdx).driveName = letterSpec
            cachedDrives(drvIdx).driveLetter = fsDrive.driveLetter
            cachedDrives(drvIdx).shareName = fsDrive.shareName
            cachedValid(drvIdx) = (Err.Number = 0)
        Else
            cachedValid(drvIdx) = False
        End If
        On Error GoTo 0
        cacheStamp(drvIdx) = Now()
        If cachedValid(drvIdx) Then GetDriveInfo = cachedDrives(drvIdx)
        Exit Function
    End If
    '
    Dim driveName As String: driveName = fso.GetDriveName(fullPath)
    If LenB(driveName) = 0 Then Exit Function
    '
    On Error Resume Next
    Set fsDrive = fso.GetDrive(driveName)
    On Error GoTo 0
    If fsDrive Is Nothing Then Exit Function
    '
    If LenB(fsDrive.driveLetter) = 0 Then
        Dim sn As Long
        Dim snRead As Boolean
        Dim tempDrive As Object
        Dim tempShare As String
        Dim tempAligned As String
        Dim bestAligned As String
        Dim bestDrive As Object
        Dim tempSN As Long
        Dim isMatch As Boolean
        '
        On Error Resume Next 'In case Drive is not connected
        For Each tempDrive In fso.Drives
            Err.Clear
            tempShare = tempDrive.shareName
            If Err.Number = 0 And LenB(tempShare) > 0 Then
                tempAligned = AlignDriveNameIfNeeded(driveName, tempShare)
                If IsPathInRoot(fullPath, BuildPath(tempAligned, vbNullString)) Then
                    isMatch = AreSameUNCHosts(driveName, tempShare)
                    If Not isMatch Then
                        If Not snRead Then
                            Err.Clear
                            sn = fsDrive.SerialNumber
                            If Err.Number <> 0 Then sn = 0
                            snRead = True
                        End If
                        If sn <> 0 Then
                            Err.Clear
                            tempSN = tempDrive.SerialNumber
                            isMatch = (Err.Number = 0 And tempSN = sn)
                        End If
                    End If
                    If isMatch Then
                        If Len(tempAligned) > Len(bestAligned) Then
                            bestAligned = tempAligned
                            Set bestDrive = tempDrive
                        End If
                    End If
                End If
            End If
        Next tempDrive
        On Error GoTo 0
        If bestDrive Is Nothing Then Exit Function
        Set fsDrive = bestDrive
        driveName = bestAligned
    End If
    '
    With GetDriveInfo
        .driveName = driveName
        .driveLetter = fsDrive.driveLetter
        .shareName = fsDrive.shareName
    End With
End Function
#End If

'*******************************************************************************
'Late-bound file system for Windows
'*******************************************************************************
#If Windows Then
Private Function GetFSO() As Object
    Static fso As Object
    '
    If fso Is Nothing Then
        On Error Resume Next
        Set fso = CreateObject("Scripting.FileSystemObject")
        On Error GoTo 0
    End If
    Set GetFSO = fso
End Function
#End If

#If Windows Then
Private Function AreSameUNCHosts(ByRef uncA As String, ByRef uncB As String) As Boolean
    Dim sepA As Long: sepA = InStr(3, uncA, PATH_SEPARATOR)
    Dim sepB As Long: sepB = InStr(3, uncB, PATH_SEPARATOR)
    If sepA < 4 Or sepB < 4 Then Exit Function
    '
    Dim hostA As String: hostA = Mid$(uncA, 3, sepA - 3)
    Dim hostB As String: hostB = Mid$(uncB, 3, sepB - 3)
    If StrComp(hostA, hostB, vbTextCompare) = 0 Then
        AreSameUNCHosts = True
    ElseIf InStr(1, hostA, ".") = 0 Then
        AreSameUNCHosts = (StrComp(hostA & ".", Left$(hostB, Len(hostA) + 1), vbTextCompare) = 0)
    ElseIf InStr(1, hostB, ".") = 0 Then
        AreSameUNCHosts = (StrComp(hostB & ".", Left$(hostA, Len(hostB) + 1), vbTextCompare) = 0)
    End If
End Function
#End If

'*******************************************************************************
'Aligns a wrong drive name with the share name
'Example: \\emea\ to \\emea.companyName.net\
'*******************************************************************************
#If Windows Then
Private Function AlignDriveNameIfNeeded(ByRef driveName As String _
                                      , ByRef shareName As String) As String
    Dim sepDrive As Long: sepDrive = InStr(3, driveName, PATH_SEPARATOR)
    Dim sepShare As Long: sepShare = InStr(3, shareName, PATH_SEPARATOR)
    '
    If sepDrive > 0 And sepShare > 0 Then
        AlignDriveNameIfNeeded = Left$(driveName, sepDrive - 1) & Mid$(shareName, sepShare)
    Else
        AlignDriveNameIfNeeded = driveName
    End If
End Function
#End If

'*******************************************************************************
'Decodes a percent-encoded URL string (supports UTF-8 multi-byte sequences)
'*******************************************************************************
Public Function DecodeURL(ByRef odWebPath As String) As String
    Static nibbleMap(0 To 255) As Long 'Nibble: 0 to F. Byte: 00 to FF
    Static charMap(0 To 127) As String
    '
    DecodeURL = odWebPath 'Buffer
    '
    Dim pathLen As Long: pathLen = Len(odWebPath)
    Dim maxFind As Long: maxFind = pathLen * 2 - 4
    Dim i As Long:       i = InStr(1, odWebPath, "%") * 2 - 1
    '
    If i < 0 Or i >= maxFind Then Exit Function
    If nibbleMap(0) = 0 Then
        Dim k As Long
        For k = 0 To 255
            nibbleMap(k) = -256 'To force invalid character code
            If k < &H80 Then charMap(k) = ChrW$(k)
        Next k
        For k = 0 To 9
            nibbleMap(Asc(CStr(k))) = k
        Next k
        For k = 10 To 15
            nibbleMap(k + 55) = k 'Asc("A") to Asc("F")
            nibbleMap(k + 87) = k 'Asc("a") to Asc("f")
        Next k
    End If
    '
    Const percentAsc As Byte = 37 '%
    Dim b() As Byte: b = odWebPath
    Dim codeW As Integer
    Dim j As Long
    Dim diff As Long
    Dim chunkLen As Long
    Dim u8() As Byte
    Dim ub As Long
    Dim u As Long
    Dim s As String
    #If Mac Then
        Dim clearDesc As Boolean
    #End If
    '
    Do While i > 0 And i < maxFind
        codeW = nibbleMap(b(i + 1)) * &H10& + nibbleMap(b(i + 3))
        If codeW > 0 And b(i + 2) = 0 And b(i + 4) = 0 Then
            If j > 0 Then
                chunkLen = i - j
                If chunkLen > 0 Then
                    MidB$(DecodeURL, j - diff) = MidB$(odWebPath, j, chunkLen)
                End If
            End If
            If codeW < &H80 Then
                MidB$(DecodeURL, i - diff) = charMap(codeW)
                diff = diff + 4
            Else
                u = 0
                Do
                    If ub = 0 Then
                        ub = 3
                        ReDim u8(0 To ub)
                    ElseIf u > ub Then
                        ub = u * 2 + 1
                        ReDim Preserve u8(0 To ub)
                    End If
                    u8(u) = codeW
                    u = u + 1
                    i = i + 6
                    If i >= maxFind Then Exit Do
                    If b(i - 1) <> percentAsc Or b(i) <> 0 Then Exit Do
                    codeW = nibbleMap(b(i + 1)) * &H10& + nibbleMap(b(i + 3))
                Loop While codeW >= &H80 And b(i + 2) = 0 And b(i + 4) = 0
                #If Mac Then
                    If Not clearDesc Then
                        clearDesc = (m_conversionDescriptors.Count = 0)
                    End If
                    s = ConvertText(LeftB$(u8, u), codeUTF16LE, codeUTF8, True)
                #Else
                    s = ConvertText(LeftB$(u8, u), codeUTF16LE, codeUTF8)
                #End If
                If LenB(s) > 0 Then
                    MidB$(DecodeURL, i - u * 6 - diff) = s
                    diff = diff + u * 6 - LenB(s)
                ElseIf diff > 0 Then
                    MidB$(DecodeURL, i - u * 6 - diff) = MidB$(odWebPath, i - u * 6, u * 6)
                End If
                i = i - 6
            End If
            i = i + 4
            j = i + 2
        End If
        i = InStr(i \ 2 + 2, odWebPath, "%") * 2 - 1
    Loop
    #If Mac Then
        If clearDesc Then ClearConversionDescriptors
    #End If
    If diff > 0 Then
        chunkLen = pathLen * 2 + 1 - j
        If chunkLen > 0 Then
            MidB$(DecodeURL, j - diff) = MidB$(odWebPath, j, chunkLen)
        End If
        DecodeURL = Left$(DecodeURL, pathLen - diff \ 2)
    End If
End Function

'*******************************************************************************
'Returns the local path for a OneDrive web path
'Returns null string if the path provided is not a valid OneDrive web path
'
'With the help of: @guwidoe (https://github.com/guwidoe)
'See: https://github.com/cristianbuse/VBA-FileTools/issues/1
'*******************************************************************************
Private Function GetOneDriveLocalPath(ByVal odWebPath As String _
                                    , ByVal rebuildCache As Boolean) As String
    If InStr(1, odWebPath, "https://", vbTextCompare) <> 1 Then Exit Function
    '
    Dim collMatches As New Collection
    Dim bestMatch As Long
    Dim deepestBiz As Long
    Dim minWebLen As Long
    Dim webLen As Long
    Dim mainIndex As Long
    Dim i As Long
    '
    ReadODProviders rebuildCache
    For i = 1 To m_providers.pCount
        If IsPathInRoot(odWebPath, m_providers.arr(i).webPath) Then
            If m_providers.arr(i).isBusiness Then
                collMatches.Add i
                webLen = Len(m_providers.arr(i).webPath)
                If minWebLen = 0 Or webLen < minWebLen Then minWebLen = webLen
                If deepestBiz = 0 Then
                    deepestBiz = i
                ElseIf webLen > Len(m_providers.arr(deepestBiz).webPath) Then
                    deepestBiz = i
                End If
                If m_providers.arr(i).isMain Then
                    mainIndex = m_providers.arr(i).accountIndex
                End If
            ElseIf bestMatch = 0 Then
                bestMatch = i
            ElseIf Len(m_providers.arr(i).webPath) _
                 > Len(m_providers.arr(bestMatch).webPath) Then
                bestMatch = i 'Personal scopes can be nested; deepest wins
            End If
        End If
    Next i
    '
    Dim rPart As String
    If bestMatch = 0 Then
        Select Case collMatches.Count
        Case 0: Exit Function
        Case 1: bestMatch = collMatches(1)
        Case Else
            Dim pos As Long: pos = Len(odWebPath) + 1
            Dim tempPath As String
            Dim localPath As String
            Dim v As Variant
            Do
                pos = InStrRev(odWebPath, "/", pos - 1)
                tempPath = Left$(odWebPath, pos)
                For Each v In collMatches
                    With m_providers.arr(v)
                        rPart = Mid$(tempPath, Len(.webPath) + 1)
                        localPath = BuildPath(.mountPoint, rPart)
                        If IsFolder(localPath) Then
                            If bestMatch = 0 Or .isMain Then
                                bestMatch = v
                            ElseIf IsBetterMatch(m_providers.arr(bestMatch) _
                                               , m_providers.arr(v) _
                                               , mainIndex _
                                               , localPath) Then
                                bestMatch = v
                            End If
                        End If
                    End With
                Next v
            Loop Until bestMatch > 0 Or pos < minWebLen
            If bestMatch = 0 Then bestMatch = deepestBiz
        End Select
    End If
    With m_providers.arr(bestMatch)
        If Len(odWebPath) < Len(.webPath) Then 'Exact root without trailing /
            GetOneDriveLocalPath = Left$(.mountPoint, Len(.mountPoint) - 1)
        Else
            rPart = Mid$(odWebPath, Len(.webPath) + 1)
            GetOneDriveLocalPath = BuildPath(.mountPoint, rPart)
        End If
    End With
End Function
Private Function IsPathInRoot(ByRef fullPath As String _
                            , ByRef rootPath As String) As Boolean
    Dim rootLen As Long: rootLen = Len(rootPath)
    If rootLen < 2 Then Exit Function
    '
    Dim pathLen As Long: pathLen = Len(fullPath)
    If pathLen >= rootLen Then
        IsPathInRoot = (StrComp(Left$(fullPath, rootLen), rootPath, vbTextCompare) = 0)
    ElseIf pathLen = rootLen - 1 Then
        IsPathInRoot = (StrComp(fullPath, Left$(rootPath, pathLen), vbTextCompare) = 0)
    End If
End Function
Private Function IsBetterMatch(ByRef lastProvider As ONEDRIVE_PROVIDER _
                             , ByRef currProvider As ONEDRIVE_PROVIDER _
                             , ByRef mainIndex As Long _
                             , ByRef localPath As String) As Boolean
    If lastProvider.isMain Then Exit Function
    '
    Dim isLastOnMain As Boolean: isLastOnMain = (lastProvider.accountIndex = mainIndex)
    Dim isCurrOnMain As Boolean: isCurrOnMain = (currProvider.accountIndex = mainIndex)
    '
    If isLastOnMain Xor isCurrOnMain Then
        IsBetterMatch = isCurrOnMain
    Else
        IsBetterMatch = IsFolderEditable(localPath)
    End If
End Function

'*******************************************************************************
'Returns the web path for a OneDrive local path
'Returns null string if the path provided is not a valid OneDrive local path
'*******************************************************************************
Private Function GetOneDriveWebPath(ByRef odLocalPath As String _
                                  , ByVal rebuildCache As Boolean) As String
    If LenB(odLocalPath) = 0 Then Exit Function
    Dim localPath As String
    Dim rPart As String
    Dim bestMatch As Long
    Dim i As Long
    Dim fixedPath As String: fixedPath = FixPathSeparators(odLocalPath)
    If LenB(fixedPath) = 0 Then Exit Function
    '
    ReadODProviders rebuildCache
    For i = 1 To m_providers.pCount
        localPath = m_providers.arr(i).mountPoint
        If IsPathInRoot(fixedPath, localPath) Then
            If bestMatch = 0 Then
                bestMatch = i
            ElseIf Len(localPath) > Len(m_providers.arr(bestMatch).mountPoint) _
            Then
                bestMatch = i
            End If
        End If
    Next i
    If bestMatch = 0 Then Exit Function
    '
    With m_providers.arr(bestMatch)
        rPart = Replace(Mid$(fixedPath, Len(.mountPoint) + 1), "\", "/")
        GetOneDriveWebPath = .webPath & rPart
    End With
End Function

'*******************************************************************************
'Populates the OneDrive providers in the 'm_providers' structure
'Utility for 'GetOneDriveLocalPath' and 'GetOneDriveWebPath'
'*******************************************************************************
Private Sub ReadODProviders(ByVal rebuildCache As Boolean)
    Dim i As Long
    Dim accountsInfo As ONEDRIVE_ACCOUNTS_INFO
    Static collTrackedFiles As Collection
    Static collOptionalFiles As Collection
    Const oneSecond As Date = 1 / 86400
    '
    If Not rebuildCache And m_providers.isSet Then
        If m_providers.lastCacheUpdate + oneSecond > Now() Then Exit Sub
        Dim v As Variant
        Dim modDate As Date
        On Error Resume Next
        For Each v In collTrackedFiles
            Err.Clear
            modDate = GetFileModDate(CStr(v))
            If Err.Number <> 0 Or modDate > m_providers.lastCacheUpdate Then
                rebuildCache = True
                Exit For
            End If
        Next v
        If Not rebuildCache And Not collOptionalFiles Is Nothing Then
            For Each v In collOptionalFiles
                If IsFile(CStr(v)) Then
                    rebuildCache = True
                    Exit For
                End If
            Next v
        End If
        On Error GoTo 0
        If Not rebuildCache Then
            m_providers.lastCacheUpdate = Now()
            Exit Sub
        End If
    End If
    '
    On Error GoTo ErrorHandler
    m_providers.pCount = 0
    m_providers.isSet = False
    '
    ReadODAccountsInfo accountsInfo
    If Not accountsInfo.isSet Then Exit Sub
    '
    #If Mac Then 'Grant access to all needed files/folders, in batch
        Dim collFiles As New Collection
        '
        For i = 1 To accountsInfo.pCount
            With accountsInfo.arr(i)
                collFiles.Add .iniPath
                collFiles.Add .datPath
                collFiles.Add .dbPath
                collFiles.Add .walPath
                collFiles.Add .clientPath
                collFiles.Add .globalPath
                If .isPersonal Then
                    collFiles.Add .groupPath
                Else
                    AddClientPolicyFiles accountsInfo.arr(i), collFiles
                End If
            End With
        Next i
        '
        Const syncIDFileName As String = ".849C9593-D756-4E56-8D6E-42412F2A707B"
        Dim collCloudDirs As Collection: Set collCloudDirs = GetODCloudDirs()
        Dim odCloudDir As Variant
        Dim arrPaths() As String
        Dim syncID As String
        Dim fileName As String
        Dim folderPath As String
        Dim collSyncIDToDir As New Collection
        '
        For Each odCloudDir In collCloudDirs
            collFiles.Add odCloudDir
            collFiles.Add odCloudDir & "/" & syncIDFileName
        Next odCloudDir
        arrPaths = CollectionToStrings(collFiles)
        If Not GrantAccessToMultipleFiles(arrPaths) Then Exit Sub
        '
        Set collFiles = New Collection
        For Each odCloudDir In collCloudDirs
            syncID = ReadSyncID(odCloudDir & "/" & syncIDFileName)
            If LenB(syncID) > 0 Then
                On Error Resume Next
                collSyncIDToDir.Add odCloudDir, syncID
                On Error GoTo ErrorHandler
            Else
                fileName = Dir(odCloudDir & "/", vbDirectory)
                Do While LenB(fileName) > 0
                    If fileName <> "." And fileName <> ".." Then
                        folderPath = odCloudDir & "/" & fileName
                        If IsFolder(folderPath) Then
                            collFiles.Add folderPath
                            collFiles.Add folderPath & "/" & syncIDFileName
                        End If
                    End If
                    fileName = Dir
                Loop
            End If
        Next odCloudDir
        If collFiles.Count > 0 Then
            arrPaths = CollectionToStrings(collFiles)
            If Not GrantAccessToMultipleFiles(arrPaths) Then Exit Sub
            '
            For i = LBound(arrPaths) To UBound(arrPaths) Step 2
                syncID = ReadSyncID(arrPaths(i + 1))
                If LenB(syncID) > 0 Then
                    On Error Resume Next
                    collSyncIDToDir.Add arrPaths(i), syncID
                    On Error GoTo ErrorHandler
                End If
            Next i
        End If
    #End If
    ValidateAllODAccounts accountsInfo
    Set collTrackedFiles = New Collection
    Set collOptionalFiles = New Collection
    For i = 1 To accountsInfo.pCount
        With accountsInfo.arr(i)
            If .isValid Then
                If .isPersonal Then
                    AddPersonalProviders accountsInfo.arr(i)
                    If IsFile(.groupPath) Then
                        collTrackedFiles.Add .groupPath
                    Else
                        collOptionalFiles.Add .groupPath
                    End If
                Else
                    AddBusinessProviders accountsInfo.arr(i)
                    AddClientPolicyFiles accountsInfo.arr(i), collTrackedFiles
                End If
                If .hasDatFile Then
                    collTrackedFiles.Add .datPath
                Else
                    collTrackedFiles.Add .dbPath
                    If IsFile(.walPath) Then
                        collTrackedFiles.Add .walPath
                    Else
                        collOptionalFiles.Add .walPath
                    End If
                End If
                collTrackedFiles.Add .clientPath
                collTrackedFiles.Add .globalPath
                collTrackedFiles.Add .iniPath
            End If
        End With
    Next i
    #If Mac Then
        If collSyncIDToDir.Count > 0 Then 'Replace sandbox paths
            For i = 1 To m_providers.pCount
                With m_providers.arr(i)
                    .syncDir = vbNullString
                    On Error Resume Next
                    .syncDir = collSyncIDToDir(.syncID)
                    On Error GoTo ErrorHandler
                    If LenB(.syncDir) > 0 And LenB(.baseMount) > 0 Then
                        .mountPoint = Replace(.mountPoint, .baseMount, .syncDir, 1, 1)
                    End If
                End With
            Next i
        End If
    #End If
    m_providers.isSet = True
    m_providers.lastCacheUpdate = Now()
#If Mac Then
    ClearConversionDescriptors
#End If
    Exit Sub
ErrorHandler:
    Dim errNum As Long:    errNum = Err.Number
    Dim errSrc As String:  errSrc = Err.Source
    Dim errDesc As String: errDesc = Err.Description
    '
    m_providers.pCount = 0
    m_providers.isSet = False
    #If Mac Then
        On Error Resume Next
        ClearConversionDescriptors
        On Error GoTo 0
    #End If
    '
    Dim odVer As String: odVer = GetOneDriveVersion()
    If IsNewerVersion(odVer, MAX_TESTED_OD_VERSION) Then
        errDesc = "OneDrive version " & odVer & " is newer than the latest " _
                & "tested version (" & MAX_TESTED_OD_VERSION & ") and may not " _
                & "yet be supported. Please check for an update or open an " _
                & "issue with the output of CreateODDiagnosticsFile at: " _
                & REPO_ISSUES_URL _
                & " (Original error " & errNum & ": " & errDesc & ")"
    ElseIf LenB(odVer) > 0 Then
        errDesc = errDesc & " (OneDrive version: " & odVer _
                & "; run CreateODDiagnosticsFile and report at " _
                & REPO_ISSUES_URL & ")"
    End If
    Err.Raise errNum, errSrc, errDesc
End Sub

'*******************************************************************************
'Mac utilities for reading OneDrive providers
'*******************************************************************************
#If Mac Then
Private Function GetODCloudDirs() As Collection
    Dim coll As New Collection
    Dim cloudPath As String:  cloudPath = GetCloudPath()
    Dim folderName As String: folderName = Dir(cloudPath, vbDirectory)
    '
    Do While LenB(folderName) > 0
        If folderName Like "OneDrive*" Then
            coll.Add BuildPath(cloudPath, folderName)
        End If
        folderName = Dir
    Loop
    Set GetODCloudDirs = coll
End Function
Private Function GetCloudPath() As String
    GetCloudPath = GetUserPath() & "Library/CloudStorage/"
End Function
Private Function GetUserPath() As String
    GetUserPath = "/Users/" & Environ$("USER") & "/"
End Function
Private Function CollectionToStrings(ByVal coll As Collection) As String()
    If coll.Count = 0 Then
        CollectionToStrings = Split(vbNullString)
        Exit Function
    End If
    '
    Dim res() As String: ReDim res(0 To coll.Count - 1)
    Dim i As Long
    Dim v As Variant
    '
    For Each v In coll
        res(i) = v
        i = i + 1
    Next v
    CollectionToStrings = res
End Function
Private Function ReadSyncID(ByRef syncFilePath As String) As String
    Dim b() As Byte:       ReadBytes syncFilePath, b
    Dim parts() As String: parts = Split(StrConv(b, vbUnicode), """guid"" : """)
    '
    If UBound(parts) < 1 Then Exit Function
    ReadSyncID = Left$(parts(1), InStr(1, parts(1), """") - 1)
End Function
#End If
Private Sub ValidateAllODAccounts(ByRef accountsInfo As ONEDRIVE_ACCOUNTS_INFO)
    Dim i As Long, j As Long
    For i = 1 To accountsInfo.pCount 'Check for unsynchronized accounts
        For j = i + 1 To accountsInfo.pCount
            ValidateAccounts accountsInfo.arr(i), accountsInfo.arr(j)
        Next j
    Next i
End Sub
Private Sub ValidateAccounts(ByRef a1 As ONEDRIVE_ACCOUNT_INFO _
                           , ByRef a2 As ONEDRIVE_ACCOUNT_INFO)
    If a1.accountName <> a2.accountName Then Exit Sub
    If Not (a1.isValid And a2.isValid) Then Exit Sub
    '
    If a1.iniDateTime = 0 Then a1.iniDateTime = GetFileModDate(a1.iniPath)
    If a2.iniDateTime = 0 Then a2.iniDateTime = GetFileModDate(a2.iniPath)
    '
    a1.isValid = (a1.iniDateTime > a2.iniDateTime)
    a2.isValid = Not a1.isValid
End Sub

Private Function GetFileModDate(ByRef filePath As String) As Date
    #If Windows Then
        If Left$(filePath, 4) = "\\?\" Or Len(filePath) > MAX_FILE_PATH_LEN _
        Or (filePath Like NON_ASCII_PATTERN) Then
            GetFileModDate = GetFSO().GetFile(ToExtendedWinPath(filePath)).DateLastModified
            Exit Function
        End If
    #End If
    GetFileModDate = FileDateTime(filePath)
End Function

'*******************************************************************************
'Utility for reading folder information for all the OneDrive accounts
'*******************************************************************************
Private Sub ReadODAccountsInfo(ByRef accountsInfo As ONEDRIVE_ACCOUNTS_INFO)
    Const ps As String = PATH_SEPARATOR
    Dim folderPath As Variant
    Dim i As Long
    Dim hasIniFile As Boolean
    Dim collFolders As Collection: Set collFolders = GetODAccountDirs()
    '
    accountsInfo.pCount = 0
    accountsInfo.isSet = False
    '
    If collFolders Is Nothing Then Exit Sub
    If collFolders.Count > 0 Then ReDim accountsInfo.arr(1 To collFolders.Count)
    '
    For Each folderPath In collFolders
        i = i + 1
        With accountsInfo.arr(i)
            .folderPath = folderPath
            .accountName = Mid$(folderPath, InStrRev(folderPath, ps) + 1)
            .isPersonal = (.accountName = "Personal")
            If .isPersonal Then
                .accountIndex = 0
            Else
                .accountIndex = CLng(Mid$(.accountName, 9))
            End If
            .isValid = False
            .hasDatFile = False
            .iniDateTime = 0
            .globalPath = .folderPath & ps & "global.ini"
            .cID = GetTagValue(GetIniText(.globalPath), "cid = ")
            If LenB(.cID) > 0 Then
                .iniPath = .folderPath & ps & .cID & ".ini"
                #If Mac Then 'Avoid Mac File Access Request
                    hasIniFile = (Dir(.iniPath & "*") = .cID & ".ini")
                #Else
                    hasIniFile = IsFile(.iniPath)
                #End If
                If hasIniFile Then
                    .datPath = .folderPath & ps & .cID & ".dat"
                    .dbPath = .folderPath & ps & "SyncEngineDatabase.db"
                    .walPath = .dbPath & "-wal"
                    .groupPath = .folderPath & ps & "GroupFolders.ini"
                    .clientPath = .folderPath & ps & "ClientPolicy.ini"
                    #If Mac Then 'Avoid Mac File Access Request
                        .hasDatFile = (Dir(.datPath & "*") = .cID & ".dat")
                    #Else
                        .hasDatFile = IsFile(.datPath)
                    #End If
                    .isValid = True
                End If
            End If
            If Not .isValid Then i = i - 1
        End With
    Next folderPath
    With accountsInfo
        If i > 0 And i < collFolders.Count Then ReDim Preserve .arr(1 To i)
        .pCount = i
        .isSet = True
    End With
End Sub

'*******************************************************************************
'Utility for reading all OneDrive account folder paths within OneDrive Settings
'*******************************************************************************
Private Function GetODAccountDirs() As Collection
    Dim collSettings As Collection: Set collSettings = GetODSettingsDirs()
    Dim settingsPath As Variant
    '
    #If Mac Then 'Grant access, if needed, to all possbile folders, in batch
        Dim arrDirs() As Variant: ReDim arrDirs(0 To collSettings.Count * 11)
        Dim i As Long
        '
        arrDirs(i) = GetCloudPath()
        For Each settingsPath In collSettings
            For i = i + 1 To i + 9
                arrDirs(i) = settingsPath & "Business" & i Mod 11
            Next i
            arrDirs(i) = settingsPath
            i = i + 1
            arrDirs(i) = settingsPath & "Personal"
        Next settingsPath
        If Not GrantAccessToMultipleFiles(arrDirs) Then Exit Function
    #End If
    '
    Dim folderPath As Variant
    Dim folderName As String
    Dim collFolders As New Collection
    '
    For Each settingsPath In collSettings
        #If Windows Then
            If CStr(settingsPath) Like NON_ASCII_PATTERN Then
                For Each folderPath In GetFolders(CStr(settingsPath), False, True, True)
                    folderName = Mid$(CStr(folderPath), InStrRev(CStr(folderPath), PATH_SEPARATOR) + 1)
                    If IsODAccountDirName(folderName) Then collFolders.Add CStr(folderPath)
                Next folderPath
            Else
        #End If
                folderName = Dir(settingsPath, vbDirectory)
                Do While LenB(folderName) > 0
                    If IsODAccountDirName(folderName) Then
                        folderPath = settingsPath & folderName
                        If IsFolder(CStr(folderPath)) Then collFolders.Add folderPath
                    End If
                    folderName = Dir
                Loop
        #If Windows Then
            End If
        #End If
    Next settingsPath
    Set GetODAccountDirs = collFolders
End Function

Private Function IsODAccountDirName(ByRef folderName As String) As Boolean
    If folderName = "Personal" Then
        IsODAccountDirName = True
    ElseIf folderName Like "Business#*" And Len(folderName) <= 16 Then
        IsODAccountDirName = Not (Mid$(folderName, 9) Like "*[!0-9]*")
    End If
End Function

'*******************************************************************************
'Utility returning all possible OneDrive Settings folders
'*******************************************************************************
Private Function GetODSettingsDirs() As Collection
    Set GetODSettingsDirs = New Collection
    With GetODSettingsDirs
    #If Mac Then
        Const settingsPath = "Library/Application Support/OneDrive/settings/"
        Const dataPath = "Library/Containers/com.microsoft.OneDrive-mac/Data/"
        .Add GetUserPath() & settingsPath
        .Add GetUserPath() & dataPath & settingsPath
    #Else
        Dim localAppData As String
        On Error Resume Next
        localAppData = GetKnownFolderPath(kfID_LocalAppData)
        On Error GoTo 0
        If LenB(localAppData) = 0 Then localAppData = Environ$("LOCALAPPDATA")
        If LenB(localAppData) > 0 Then
            .Add BuildPath(localAppData, "Microsoft\OneDrive\settings\")
        End If
    #End If
    End With
End Function

'*******************************************************************************
'Returns the index of the newly added OneDrive provider struct
'*******************************************************************************
Private Function AddProvider() As Long
    With m_providers
        If .pCount = 0 Then Erase .arr
        .pCount = .pCount + 1
        ReDim Preserve .arr(1 To .pCount)
        AddProvider = .pCount
    End With
End Function

'*******************************************************************************
'Adds all providers for a Business OneDrive account
'*******************************************************************************
Private Sub AddBusinessProviders(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO)
    Dim iniText As String
    Dim lineText As Variant
    Dim tempMount As String
    Dim mainMount As String
    Dim syncID As String
    Dim mainSyncID As String
    Dim tempURL As String
    Dim oDirs As DirsInfo
    Dim dirsRead As Boolean
    Dim cPending As New Collection
    Dim canAdd As Boolean
    Dim lines() As INI_SCOPE_LINE
    Dim lineCount As Long
    Dim lineCap As Long
    Dim tagName As String
    Dim grp As Long
    Dim insPos As Long
    Dim isDup As Boolean
    Dim p As Long
    Dim i As Long, j As Long
    Dim sKey As String
    Dim valKey As Long
    Dim tempID As String
    Dim tempFolder As String
    Dim tempNamespace As String
    Dim collUrlNamespace As Collection
    '
    iniText = GetIniText(aInfo.iniPath)
    For Each lineText In Split(iniText, vbNewLine)
        i = InStr(1, lineText, " = ", vbBinaryCompare)
        If i > 0 Then
            tagName = Left$(lineText, i - 1)
            grp = -1
            Select Case tagName
            Case "libraryScope":  grp = 0
            Case "libraryFolder": grp = 1
            Case "AddedScope":    grp = 2
            End Select
            If grp >= 0 Then
                i = i + 3
                j = InStr(i, lineText, " ", vbBinaryCompare)
                If j > i Then
                    sKey = Mid$(lineText, i, j - i)
                    If Not sKey Like "*[!0-9]*" And Len(sKey) <= 9 Then
                        valKey = CLng(sKey)
                        insPos = lineCount + 1
                        isDup = False
                        For p = lineCount To 1 Step -1
                            If lines(p).tagGroup < grp _
                            Or (lines(p).tagGroup = grp And lines(p).scopeKey < valKey) Then
                                Exit For
                            ElseIf lines(p).tagGroup = grp And lines(p).scopeKey = valKey Then
                                isDup = True
                                Exit For
                            End If
                            insPos = p
                        Next p
                        If Not isDup Then
                            lineCount = lineCount + 1
                            If lineCount > lineCap Then
                                If lineCap = 0 Then lineCap = 16 Else lineCap = lineCap * 2
                                ReDim Preserve lines(1 To lineCap)
                            End If
                            For p = lineCount To insPos + 1 Step -1
                                lines(p) = lines(p - 1)
                            Next p
                            lines(insPos).tagGroup = grp
                            lines(insPos).scopeKey = valKey
                            lines(insPos).lineText = CStr(lineText)
                        End If
                    End If
                End If
            End If
        End If
    Next lineText
    '
    Dim idx As Long
    Dim parts() As String
    For idx = 1 To lineCount
        parts = SplitIniLine(lines(idx).lineText)
        canAdd = False
        Select Case parts(0)
        Case "libraryScope"
            If UBound(parts) >= 16 Then
                tempMount = parts(14)
                syncID = parts(16)
                If parts(2) = "0" Then
                    mainMount = tempMount
                    mainSyncID = syncID
                    tempURL = GetUrlNamespace(aInfo.clientPath)
                Else
                    tempURL = ResolveBusinessNamespace(aInfo, collUrlNamespace _
                                                     , parts(10), parts(11), parts(12))
                End If
                canAdd = (LenB(tempMount) > 0 And LenB(tempURL) > 0)
                On Error Resume Next
                cPending.Add tempURL, parts(2)
                On Error GoTo 0
            End If
        Case "libraryFolder"
            If UBound(parts) >= 9 Then
                If Not dirsRead Then
                    ReadODDirs aInfo, oDirs
                    dirsRead = True
                End If
                tempMount = parts(6)
                tempURL = vbNullString
                On Error Resume Next
                tempURL = cPending(parts(3))
                On Error GoTo 0
                syncID = parts(9)
                tempID = parts(4)
                If aInfo.hasDatFile Then tempID = Split(tempID, "+")(0)
                tempFolder = Replace(GetODDirPath(oDirs, tempID), PATH_SEPARATOR, "/")
                canAdd = (LenB(tempMount) > 0 And LenB(tempURL) > 0 And LenB(tempFolder) > 0)
                tempURL = tempURL & tempFolder
            End If
        Case "AddedScope"
            If UBound(parts) >= 11 Then
                If LenB(mainMount) = 0 Then Err.Raise vbErrInvalidFormatInResourceFile
                If Not dirsRead Then
                    ReadODDirs aInfo, oDirs
                    dirsRead = True
                End If
                tempID = parts(3)
                If aInfo.hasDatFile Then tempID = Split(tempID, "+")(0)
                tempFolder = GetODDirPath(oDirs, tempID)
                tempMount = mainMount & PATH_SEPARATOR & tempFolder
                syncID = mainSyncID
                tempURL = parts(11)
                If tempURL = " " Or LenB(tempURL) = 0 Then
                    tempURL = vbNullString
                Else
                    tempURL = tempURL & "/"
                End If
                tempNamespace = ResolveBusinessNamespace(aInfo, collUrlNamespace _
                                                       , parts(7), parts(8), parts(9), parts(10))
                tempURL = tempNamespace & tempURL
                canAdd = (LenB(tempFolder) > 0 And LenB(tempNamespace) > 0)
            End If
        Case Else
            Exit For
        End Select
        If canAdd Then
            With m_providers.arr(AddProvider())
                .webPath = tempURL
                .mountPoint = BuildPath(tempMount, vbNullString)
                .isBusiness = True
                .isMain = (tempMount = mainMount)
                .accountIndex = aInfo.accountIndex
                If syncID = mainSyncID Then
                    .baseMount = mainMount
                Else
                    .baseMount = tempMount
                End If
                .syncID = syncID
            End With
        End If
    Next idx
End Sub

'*******************************************************************************
'Splits a cid.ini file into space delimited parts
'*******************************************************************************
Private Function SplitIniLine(ByVal lineText As String) As String()
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim res() As String
    Dim s As String
    Dim c As Long: c = Len(lineText)
    '
    If c = 0 Then
        ReDim res(0 To 0)
        SplitIniLine = res
        Exit Function
    End If
    i = InStr(1, lineText, " ")
    If i = 0 Then
        ReDim res(0 To 0)
        res(0) = lineText
        SplitIniLine = res
        Exit Function
    End If
    ReDim res(0 To 20)
    res(0) = Left$(lineText, i - 1)
    Do
        Do
            i = i + 1
            s = Mid$(lineText, i, 1)
        Loop Until s <> " "
        If i > c Then Exit Do
        If s = """" Then
            i = i + 1
            j = InStr(i, lineText, """")
        Else
            j = InStr(i + 1, lineText, " ")
        End If
        If j = 0 Then j = c + 1
        k = k + 1
        If k > UBound(res) Then ReDim Preserve res(0 To k)
        res(k) = Mid$(lineText, i, j - i)
        i = j
    Loop Until j > c
    ReDim Preserve res(0 To k)
    SplitIniLine = res
End Function

'*******************************************************************************
'Returns the URLNamespace from a provider's ClientPolicy*.ini file
'*******************************************************************************
Private Function GetUrlNamespace(ByRef clientPath As String _
                               , Optional ByVal cSignature As String) As String
    Dim cPath As String
    '
    cPath = Left$(clientPath, Len(clientPath) - 4) & cSignature & ".ini"
    GetUrlNamespace = GetTagValue(GetIniText(cPath), "DavUrlNamespace = ")
End Function

'*******************************************************************************
'Returns the required value from an ini file text line based on given tag
'*******************************************************************************
Private Function GetTagValue(ByRef iniText As String _
                           , ByRef vTag As String) As String
    Dim i As Long
    Dim j As Long
    '
    If Len(iniText) = 0 Then Exit Function
    i = InStr(1, iniText, vTag)
    If i = 0 Then Exit Function
    i = i + Len(vTag)
    '
    j = InStr(i + 1, iniText, vbNewLine)
    If j = 0 Then
        GetTagValue = Mid$(iniText, i)
    Else
        GetTagValue = Mid$(iniText, i, j - i)
    End If
End Function

'*******************************************************************************
'Returns the contents of an OD ini file as UTF16LE
'*******************************************************************************
Private Function GetIniText(ByRef filePath As String) As String
    Dim bytes() As Byte: ReadBytes filePath, bytes
    '
    On Error Resume Next
    GetIniText = bytes
    #If Mac Then
        If Err.Number = 0 Then
            GetIniText = ConvertText(GetIniText, codeUTF16LE, codeUTF8, True)
        Else 'Open failed, try AppleScript with no text conversion needed
            Dim tempPath As String
            tempPath = MacScript("return path to startup disk as string") _
                     & Replace(Mid$(filePath, 2), PATH_SEPARATOR, ":")
            GetIniText = MacScript("return read file """ & tempPath & """ as string")
        End If
    #End If
    On Error GoTo 0
End Function

'*******************************************************************************
'Reads DavUrlNamespace(s) from all ClientPolicy files within an account
'*******************************************************************************
Private Function ReadNamespaces(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO) As Collection
    Dim collFiles As New Collection
    Dim collRes As New Collection
    Dim v As Variant
    Dim iniText As String
    Dim k As String
    '
    AddClientPolicyFiles aInfo, collFiles
    '
    For Each v In collFiles
        iniText = GetIniText(CStr(v))
        k = GetTagValue(iniText, "IrmLibraryId = ") _
          & GetTagValue(iniText, "SiteID = ") _
          & GetTagValue(iniText, "WebID = ")
        If LenB(k) > 0 Then
            On Error Resume Next
            collRes.Add GetTagValue(iniText, "DavUrlNamespace = "), Replace(k, "-", "")
            On Error GoTo 0
        End If
    Next v
    Set ReadNamespaces = collRes
End Function

Private Sub AddClientPolicyFiles(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO _
                               , ByVal collTarget As Collection)
    Dim fileName As String
    #If Windows Then
        If aInfo.folderPath Like NON_ASCII_PATTERN Then
            Dim vFile As Variant
            For Each vFile In GetFiles(aInfo.folderPath, False, True, True)
                fileName = Mid$(CStr(vFile), InStrRev(CStr(vFile), PATH_SEPARATOR) + 1)
                If LCase$(fileName) Like "clientpolicy_*.ini" Then
                    collTarget.Add CStr(vFile)
                End If
            Next vFile
            Exit Sub
        End If
    #End If
    fileName = Dir(Replace(aInfo.clientPath, ".ini", "_*.ini"))
    Do While LenB(fileName) > 0
        collTarget.Add aInfo.folderPath & PATH_SEPARATOR & fileName
        fileName = Dir
    Loop
End Sub

Private Function ResolveBusinessNamespace(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO _
                                        , ByRef collUrlNamespace As Collection _
                                        , ByRef siteID As String _
                                        , ByRef webID As String _
                                        , ByRef libID As String _
                                        , Optional ByRef extraID As String) As String
    Dim ns As String
    If LenB(extraID) > 0 Then
        ns = GetUrlNamespace(aInfo.clientPath, "_" & libID & siteID & extraID)
        If LenB(ns) = 0 Then
            ns = GetUrlNamespace(aInfo.clientPath, "_" & libID & "_" & siteID & "_" & extraID)
        End If
    Else
        ns = GetUrlNamespace(aInfo.clientPath, "_" & libID & siteID)
    End If
    If LenB(ns) = 0 Then
        ns = GetUrlNamespace(aInfo.clientPath, "_" & libID & "_" & siteID)
    End If
    If LenB(ns) = 0 Then
        If collUrlNamespace Is Nothing Then
            Set collUrlNamespace = ReadNamespaces(aInfo)
        End If
        On Error Resume Next
        ns = collUrlNamespace("{" & libID & "}{" & siteID & "}{" & webID & "}")
        On Error GoTo 0
    End If
    ResolveBusinessNamespace = ns
End Function

'*******************************************************************************
'Adds all providers for a Personal OneDrive account
'*******************************************************************************
Private Sub AddPersonalProviders(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO)
    Dim mainURL As String
    Dim libText As String
    Dim libParts() As String
    Dim mainMount As String
    Dim groupText As String
    Dim syncID As String
    Dim lineText As Variant
    Dim cID As String
    Dim i As Long
    Dim relPath As String
    Dim folderID As String
    Dim oDirs As DirsInfo
    Dim dirsRead As Boolean
    Dim dirPath As String
    Dim iniText As String
    '
    groupText = GetIniText(aInfo.groupPath)
    iniText = GetIniText(aInfo.iniPath)
    '
    mainURL = GetUrlNamespace(aInfo.clientPath) & "/"
    libText = GetTagValue(iniText, "library = ")
    If LenB(libText) > 0 Then
        libParts = SplitIniLine(libText)
        If UBound(libParts) < 9 Then Exit Sub
        mainMount = libParts(7)
        syncID = libParts(9)
    Else
        libText = GetTagValue(iniText, "libraryScope = ")
        If LenB(libText) = 0 Then Exit Sub
        libParts = SplitIniLine(libText)
        If UBound(libParts) < 12 Then Exit Sub
        mainMount = libParts(12)
        syncID = libParts(7)
    End If
    If LenB(mainMount) = 0 Then Exit Sub
    '
    With m_providers.arr(AddProvider())
        .webPath = mainURL & aInfo.cID & "/"
        .mountPoint = BuildPath(mainMount, vbNullString)
        .baseMount = mainMount
        .syncID = syncID
    End With
    'Migrated Personal accounts store shared folders as AddedScope lines in
    '<cid>.ini and no longer maintain GroupFolders.ini.
    If AddPersonalScopes(aInfo, iniText, mainURL, mainMount, syncID) Then Exit Sub
    '
    For Each lineText In Split(groupText, vbNewLine)
        If InStr(1, lineText, "_BaseUri", vbTextCompare) > 0 Then
            cID = ExtractPersonalCID(CStr(lineText))
        Else
            i = InStr(1, lineText, "_Path", vbTextCompare)
            If i > 0 Then
                relPath = Mid$(lineText, i + 8)
                folderID = Left$(lineText, i - 1)
                If Not dirsRead Then
                    ReadODDirs aInfo, oDirs
                    dirsRead = True
                End If
                dirPath = GetODDirPath(oDirs, folderID)
                If LenB(dirPath) > 0 Then 'Else folder is no longer synced
                    With m_providers.arr(AddProvider())
                        If LenB(relPath) > 0 Then
                            .webPath = mainURL & cID & "/" & relPath & "/"
                        Else
                            .webPath = mainURL & cID & "/"
                        End If
                        .mountPoint = BuildPath(mainMount, dirPath)
                        .baseMount = mainMount
                        .syncID = syncID
                    End With
                End If
            End If
        End If
    Next lineText
End Sub

'*******************************************************************************
'Adds shared folders for a migrated Personal account using AddedScope lines
'Returns False if no AddedScope lines are present (legacy Personal account)
'*******************************************************************************
Private Function AddPersonalScopes(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO _
                                 , ByRef iniText As String _
                                 , ByRef mainURL As String _
                                 , ByRef mainMount As String _
                                 , ByRef syncID As String) As Boolean
    Const scopeTag As String = "AddedScope = "
    Dim lineText As Variant
    Dim parts() As String
    Dim oDirs As DirsInfo
    Dim dirPath As String
    Dim ownerCID As String
    Dim remotePath As String
    Dim tempID As String
    '
    For Each lineText In Split(iniText, vbNewLine)
        If Left$(lineText, Len(scopeTag)) = scopeTag Then
            If Not AddPersonalScopes Then
                ReadODDirs aInfo, oDirs
                AddPersonalScopes = True
            End If
            parts = SplitIniLine(lineText)
            If UBound(parts) >= 11 Then
                tempID = parts(3)
                If aInfo.hasDatFile Then tempID = Split(tempID, "+")(0)
                dirPath = GetODDirPath(oDirs, tempID)
                If LenB(dirPath) > 0 Then
                    ownerCID = ExtractPersonalCID(parts(5))
                    remotePath = Trim$(parts(11))
                    If LenB(remotePath) > 0 Then remotePath = remotePath & "/"
                    With m_providers.arr(AddProvider())
                        .webPath = mainURL & ownerCID & "/" & remotePath
                        .mountPoint = BuildPath(mainMount, dirPath)
                        .baseMount = mainMount
                        .syncID = syncID
                    End With
                End If
            End If
        End If
    Next lineText
End Function

Private Function ExtractPersonalCID(ByRef uriText As String) As String
    Dim s As String: s = uriText
    If Right$(s, 1) = "/" Then s = Left$(s, Len(s) - 1)
    s = LCase$(Mid$(s, InStrRev(s, "/") + 1))
    Dim bangPos As Long: bangPos = InStr(1, s, "!")
    If bangPos > 0 Then s = Left$(s, bangPos - 1)
    ExtractPersonalCID = s
End Function

'*******************************************************************************
'Returns the relative local path of a folder from the OneDrive root (with a
'trailing separator), or vbNullString if missing or cyclic
'*******************************************************************************
Private Function GetODDirPath(ByRef oDirs As DirsInfo _
                            , ByVal dirID As String) As String
    If oDirs.dirCount = 0 Then Exit Function
    Dim i As Long
    Dim depth As Long
    '
    For depth = 1 To oDirs.dirCount + 1
        i = 0
        On Error Resume Next
        i = oDirs.idToIndex(dirID)
        On Error GoTo 0
        If i = 0 Then Exit Function
        With oDirs.arrDirs(i)
            GetODDirPath = .dirName & PATH_SEPARATOR & GetODDirPath
            dirID = .parentID
        End With
    Next depth
    GetODDirPath = vbNullString 'Cyclic parent chain
End Function

'*******************************************************************************
'Utility - Retrieves all folders from an OneDrive account
'*******************************************************************************
Private Sub ReadODDirs(ByRef aInfo As ONEDRIVE_ACCOUNT_INFO _
                     , ByRef outdirs As DirsInfo)
    If aInfo.hasDatFile Then
        ReadDirsFromDat aInfo.datPath, outdirs
    End If
    If outdirs.dirCount = 0 Then
        ReadDirsFromDB aInfo.dbPath, outdirs
    End If
End Sub

'*******************************************************************************
'Utility - Retrieves all folders from an OneDrive user dat file
'*******************************************************************************
Private Sub ReadDirsFromDat(ByRef filePath As String, ByRef outdirs As DirsInfo)
    Dim fileNumber As Long
    Dim tempCopyPath As String
    '
    On Error GoTo CleanUp
    fileNumber = OpenBinaryReadFile(filePath, tempCopyPath)
    Dim size As Long: size = LOF(fileNumber)
    If size = 0 Then GoTo CloseFile
    '
    Const hCheckSize As Long = 8
    Const idSize As Long = 39
    Const fNameOffset As Long = 121
    Const toName As Long = hCheckSize + idSize + fNameOffset
    Const chunkSize As Long = &H100000 '1MB
    Const maxDirName As Long = 255
    #If Mac Then
        Const nameEnd As String = vbNullChar & vbNullChar
    #Else
        Const nameEnd As String = vbNullChar
    #End If
    '
    Dim b() As Byte
    Dim curSize As Long
    Dim s As String
    Dim lastRecord As Long
    Dim i As Long
    Dim lastFileChange As Date
    Dim currFileChange As Date
    Dim stepSize As Long
    Dim bytes As Long
    Dim dirID As String
    Dim parentID As String
    Dim dirName As String
    Dim idPattern As String
    Dim vbNullByte As String: vbNullByte = ChrB$(0)
    Dim hFolder As String:    hFolder = ChrB$(2) 'x02
    Dim hCheck As String * 4: MidB$(hCheck, 1) = ChrB$(1) 'x01000000
    '
    idPattern = Replace(Space$(12), " ", "[a-fA-F0-9]") & "*"
    For stepSize = 16 To 8 Step -8
        lastFileChange = 0
        Do
            i = 0
            currFileChange = GetFileModDate(filePath)
            If currFileChange > lastFileChange Then
                ResetDirsInfo outdirs
                lastFileChange = currFileChange
                lastRecord = 1
            End If
            curSize = Clamp(size - lastRecord + 1, 0, chunkSize)
            If curSize <= toName Then Exit Do
            If lastRecord = 1 Or curSize <> chunkSize Then ReDim b(1 To curSize)
            Get fileNumber, lastRecord, b
            s = b
            i = InStrB(stepSize + 1, s, hCheck)
            Do While i > 0 And i <= curSize - toName
                If MidB$(s, i - stepSize, 1) = hFolder Then
                    i = i + hCheckSize
                    bytes = Clamp(InStrB(i, s, vbNullByte) - i, 0, idSize)
                    dirID = StrConv(MidB$(s, i, bytes), vbUnicode)
                    '
                    i = i + idSize
                    bytes = Clamp(InStrB(i, s, vbNullByte) - i, 0, idSize)
                    parentID = StrConv(MidB$(s, i, bytes), vbUnicode)
                    '
                    i = i + fNameOffset
                    If dirID Like idPattern And parentID Like idPattern Then
                        bytes = InStr((i + 1) \ 2, s, nameEnd) * 2 - i - 1
                        #If Mac Then
                            Do While bytes Mod 4 > 0 And bytes > 0
                                If bytes > maxDirName * 4 Then
                                    bytes = maxDirName * 4
                                    Exit Do
                                End If
                                bytes = InStr((i + bytes + 1) \ 2 + 1, s, nameEnd) _
                                      * 2 - i - 1
                            Loop
                        #Else
                            If bytes > maxDirName * 2 Then bytes = maxDirName * 2
                        #End If
                        If bytes < 0 Or i + bytes - 1 > curSize Then 'Next chunk
                            i = i - toName
                            Exit Do
                        End If
                        dirName = MidB$(s, i, bytes)
                        #If Mac Then
                            dirName = ConvertText(dirName, codeUTF16LE _
                                                   , codeUTF32LE, True)
                        #End If
                        AddDirEntry outdirs, dirID, parentID, dirName
                    End If
                End If
                i = InStrB(i + 1, s, hCheck)
            Loop
            If lastRecord + curSize > size Then Exit Do
            If i > stepSize Then
                lastRecord = lastRecord - stepSize + ((i - 1) \ 2) * 2
            Else
                lastRecord = lastRecord + curSize - stepSize
            End If
        Loop
        If outdirs.dirCount > 0 Then Exit For
    Next stepSize
    If outdirs.dirCount > 0 Then
        ReDim Preserve outdirs.arrDirs(1 To outdirs.dirCount)
    End If
CloseFile:
    Close #fileNumber
    #If Windows Then
        If LenB(tempCopyPath) > 0 Then Call DeleteFileW(StrPtr(tempCopyPath))
    #End If
Exit Sub
CleanUp:
    Dim errNum As Long:    errNum = Err.Number
    Dim errSrc As String:  errSrc = Err.Source
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    If fileNumber > 0 Then Close #fileNumber
    #If Windows Then
        If LenB(tempCopyPath) > 0 Then Call DeleteFileW(StrPtr(tempCopyPath))
    #End If
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub

Private Function OpenBinaryReadFile(ByRef filePath As String _
                                  , ByRef outTempCopy As String) As Long
    Dim openPath As String: openPath = filePath
    outTempCopy = vbNullString
    #If Windows Then
        If Left$(openPath, 4) = "\\?\" Or Len(openPath) > MAX_FILE_PATH_LEN _
        Or (openPath Like NON_ASCII_PATTERN) Then
            Dim extPath As String: extPath = ToExtendedWinPath(openPath)
            openPath = vbNullString
            On Error Resume Next
            openPath = FixPathSeparators(GetFSO().GetFile(extPath).ShortPath)
            On Error GoTo 0
            If LenB(openPath) = 0 Or Len(openPath) > MAX_FILE_PATH_LEN _
            Or (openPath Like NON_ASCII_PATTERN) Then
                Dim tempBase As String: tempBase = GetAsciiTempDir()
                Do
                    outTempCopy = BuildPath(tempBase _
                                , "ft_" & CLng(Rnd() * 899999 + 100000) & ".tmp")
                Loop Until Not IsFile(outTempCopy)
                If CopyFileW(StrPtr(extPath), StrPtr(outTempCopy), 1) = 0 Then
                    outTempCopy = vbNullString
                    Err.Raise vbErrPathFileAccessError, "OpenBinaryReadFile" _
                            , "Cannot access file"
                End If
                openPath = outTempCopy
            End If
        End If
    #End If
    Dim fn As Long: fn = FreeFile()
    Open openPath For Binary Access Read As #fn
    OpenBinaryReadFile = fn
End Function

#If Windows Then
Private Function GetAsciiTempDir() As String
    Const temporaryFolder As Long = 2
    On Error Resume Next
    GetAsciiTempDir = GetFSO().GetSpecialFolder(temporaryFolder).ShortPath
    On Error GoTo 0
    If LenB(GetAsciiTempDir) = 0 Then GetAsciiTempDir = Environ$("TEMP")
End Function
#End If
Private Function Clamp(ByVal v As Long, ByVal lowB As Long, uppB As Long) As Long
    If v < lowB Then
        Clamp = lowB
    ElseIf v > uppB Then
        Clamp = uppB
    Else
        Clamp = v
    End If
End Function

Private Sub ResetDirsInfo(ByRef outdirs As DirsInfo)
    With outdirs
        Set .idToIndex = New Collection
        .dirCount = 0
        .dirUBound = 256
        ReDim .arrDirs(1 To .dirUBound)
    End With
End Sub

Private Sub AddDirEntry(ByRef outdirs As DirsInfo _
                      , ByRef dirID As String _
                      , ByRef parentID As String _
                      , ByRef dirName As String)
    Dim isNew As Boolean
    With outdirs
        On Error Resume Next
        .idToIndex.Add .dirCount + 1, dirID
        isNew = (Err.Number = 0)
        On Error GoTo 0
        If isNew Then
            .dirCount = .dirCount + 1
            If .dirCount > .dirUBound Then
                .dirUBound = .dirUBound * 2
                ReDim Preserve .arrDirs(1 To .dirUBound)
            End If
            With .arrDirs(.dirCount)
                .dirID = dirID
                .parentID = parentID
                .dirName = dirName
            End With
        End If
    End With
End Sub

'*******************************************************************************
'Utility - Retrieves all folders from an OneDrive SyncEngineDatabase.db (+ -wal)
'by directly traversing the SQLite B-tree of 'od_ClientFolder_Records'
'*******************************************************************************
Private Sub ReadDirsFromDB(ByRef filePath As String, ByRef outdirs As DirsInfo)
    If Not IsFile(filePath) Then Exit Sub
    '
    Dim walPath As String: walPath = filePath & "-wal"
    Dim retry As Long
    Dim rdr As SQLITE_DB_READER
    Dim hasWal As Boolean
    Dim dbModBefore As Date
    Dim walModBefore As Date
    Dim walModAfter As Date
    Dim folderRoot As Long
    Dim folderSql As String
    Dim idxResID As Long
    Dim idxParID As Long
    Dim idxName As Long
    Dim maxCol As Long
    Dim lastErrNum As Long
    Dim lastErrSrc As String
    Dim lastErrDesc As String
    '
    For retry = 1 To 3
        On Error GoTo RetryAttempt
        lastErrNum = 0
        ResetDirsInfo outdirs
        folderRoot = 0
        folderSql = vbNullString
        dbModBefore = GetFileModDate(filePath)
        hasWal = IsFile(walPath)
        If hasWal Then
            On Error Resume Next
            walModBefore = 0
            walModBefore = GetFileModDate(walPath)
            If Err.Number <> 0 Then hasWal = False
            On Error GoTo RetryAttempt
        End If
        '
        If Not OpenSQLiteReader(filePath, walPath, hasWal, rdr) Then
            CloseSQLiteReader rdr
            On Error GoTo 0
            Exit Sub
        End If
        '
        WalkSQLiteBTree rdr, 1, True, 4, 0, 0, 0, folderRoot, folderSql, outdirs
        If folderRoot <= 0 Or LenB(folderSql) = 0 Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadDirsFromDB"
        End If
        '
        ParseSQLiteTableCols folderSql, idxResID, idxParID, idxName
        If idxResID < 0 Or idxParID < 0 Or idxName < 0 Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadDirsFromDB"
        End If
        maxCol = idxResID
        If idxParID > maxCol Then maxCol = idxParID
        If idxName > maxCol Then maxCol = idxName
        '
        WalkSQLiteBTree rdr, folderRoot, False, maxCol, idxResID, idxParID _
                      , idxName, folderRoot, folderSql, outdirs
        CloseSQLiteReader rdr
        '
        If GetFileModDate(filePath) = dbModBefore Then
            If hasWal Then
                On Error Resume Next
                walModAfter = 0
                walModAfter = GetFileModDate(walPath)
                If Err.Number = 0 And walModAfter = walModBefore Then
                    On Error GoTo 0
                    Exit For
                End If
                On Error GoTo RetryAttempt
            ElseIf Not IsFile(walPath) Then
                On Error GoTo 0
                Exit For
            End If
        End If
        GoTo NextRetry
RetryAttempt:
        lastErrNum = Err.Number
        lastErrSrc = Err.Source
        lastErrDesc = Err.Description
        CloseSQLiteReader rdr
        Resume NextRetry
NextRetry:
    Next retry
    On Error GoTo 0
    If lastErrNum <> 0 Then
        Err.Raise lastErrNum, lastErrSrc, lastErrDesc
    End If
    If outdirs.dirCount > 0 Then
        ReDim Preserve outdirs.arrDirs(1 To outdirs.dirCount)
    End If
End Sub

'*******************************************************************************
'Returns the CREATE TABLE SQL for a table inside a SQLite DB (for diagnostics)
'*******************************************************************************
Private Function GetSQLiteTableSchema(ByRef dbPath As String _
                                    , ByRef tableName As String) As String
    If Not IsFile(dbPath) Then Exit Function
    Dim rdr As SQLITE_DB_READER
    Dim walPath As String: walPath = dbPath & "-wal"
    Dim rootPage As Long
    Dim schemaSql As String
    Dim dummyDirs As DirsInfo
    '
    On Error GoTo CleanUp
    If OpenSQLiteReader(dbPath, walPath, IsFile(walPath), rdr) Then
        WalkSQLiteBTree rdr, 1, True, 4, 0, 0, 0, rootPage, schemaSql, dummyDirs _
                      , tableName
        GetSQLiteTableSchema = schemaSql
    End If
CleanUp:
    CloseSQLiteReader rdr
End Function

'*******************************************************************************
'Opens a SQLite database (and optional -wal file) and validates its header
'Returns False if the database file is empty (0 bytes)
'*******************************************************************************
Private Function OpenSQLiteReader(ByRef dbPath As String _
                                , ByRef walPath As String _
                                , ByVal hasWal As Boolean _
                                , ByRef rdr As SQLITE_DB_READER) As Boolean
    Dim bHdr(0 To 99) As Byte
    Dim dbSize As Long
    '
    Erase rdr.walOffsets
    rdr.walMaxPage = 0
    rdr.walCount = 0
    rdr.dbMaxPage = 0
    rdr.dbFileNum = OpenBinaryReadFile(dbPath, rdr.dbTempPath)
    dbSize = LOF(rdr.dbFileNum)
    If dbSize = 0 Then Exit Function
    If dbSize < 100 Then Err.Raise vbErrInvalidFormatInResourceFile, "OpenSQLiteReader"
    '
    Get #rdr.dbFileNum, 1, bHdr
    If StrConv(MidB$(bHdr, 1, 16), vbUnicode) <> "SQLite format 3" & vbNullChar Then
        Err.Raise vbErrInvalidFormatInResourceFile, "OpenSQLiteReader"
    End If
    '
    rdr.pageSize = bHdr(16) * 256& + bHdr(17)
    If rdr.pageSize = 1 Then rdr.pageSize = 65536
    If rdr.pageSize < 512 Or (rdr.pageSize And (rdr.pageSize - 1)) <> 0 Then
        Err.Raise vbErrInvalidFormatInResourceFile, "OpenSQLiteReader"
    End If
    rdr.usableSize = rdr.pageSize - bHdr(20)
    If rdr.usableSize < 480 Then
        Err.Raise vbErrInvalidFormatInResourceFile, "OpenSQLiteReader"
    End If
    rdr.dbMaxPage = ((dbSize - 1) \ rdr.pageSize) + 1
    ReDim rdr.bPage(0 To rdr.pageSize - 1)
    ReDim rdr.bOvf(0 To rdr.pageSize - 1)
    '
    If hasWal Then ReadSQLiteWalOffsets rdr, walPath
    rdr.maxVisitPages = rdr.dbMaxPage + rdr.walCount + 16
    OpenSQLiteReader = True
End Function
Private Sub CloseSQLiteReader(ByRef rdr As SQLITE_DB_READER)
    On Error Resume Next
    If rdr.dbFileNum > 0 Then
        Close #rdr.dbFileNum
        rdr.dbFileNum = 0
    End If
    If rdr.walFileNum > 0 Then
        Close #rdr.walFileNum
        rdr.walFileNum = 0
    End If
    #If Windows Then
        If LenB(rdr.dbTempPath) > 0 Then
            Call DeleteFileW(StrPtr(rdr.dbTempPath))
            rdr.dbTempPath = vbNullString
        End If
        If LenB(rdr.walTempPath) > 0 Then
            Call DeleteFileW(StrPtr(rdr.walTempPath))
            rdr.walTempPath = vbNullString
        End If
    #End If
    On Error GoTo 0
End Sub

'*******************************************************************************
'Parses committed frame offsets from a SQLite WAL (-wal) file
'*******************************************************************************
Private Sub ReadSQLiteWalOffsets(ByRef rdr As SQLITE_DB_READER _
                               , ByRef walPath As String)
    Const batchFrames As Long = 64
    Dim bWalHdr(0 To 31) As Byte
    Dim bChunk() As Byte
    Dim walSize As Long
    Dim walMagic As Long
    Dim walBigEnd As Boolean
    Dim ckS0 As Double
    Dim ckS1 As Double
    Dim frameSize As Long
    Dim totalFrames As Long
    Dim fIdx As Long
    Dim batchCount As Long
    Dim bIdx As Long
    Dim bufOff As Long
    Dim walPos As Long
    Dim frmPno As Long
    Dim frmDbSz As Double
    Dim pendPnos() As Long: ReDim pendPnos(1 To 64)
    Dim pendOffs() As Long: ReDim pendOffs(1 To 64)
    Dim pendCnt As Long
    Dim pendCap As Long:    pendCap = 64
    Dim walCap As Long
    Dim pno As Long
    Dim i As Long
    '
    rdr.walFileNum = OpenBinaryReadFile(walPath, rdr.walTempPath)
    walSize = LOF(rdr.walFileNum)
    If walSize < 32 Then Exit Sub
    '
    Get #rdr.walFileNum, 1, bWalHdr
    walMagic = ReadUInt32BE(bWalHdr, 0)
    If walMagic <> &H377F0682 And walMagic <> &H377F0683 Then Exit Sub
    If ReadUInt32BE(bWalHdr, 8) <> rdr.pageSize Then Exit Sub
    '
    walBigEnd = (walMagic = &H377F0683)
    UpdateSQLiteWalChecksum bWalHdr, 0, 24, walBigEnd, ckS0, ckS1
    If ckS0 <> ReadUInt32BEDbl(bWalHdr, 24) _
    Or ckS1 <> ReadUInt32BEDbl(bWalHdr, 28) Then Exit Sub
    '
    frameSize = 24 + rdr.pageSize
    totalFrames = (walSize - 32) \ frameSize
    If totalFrames <= 0 Then Exit Sub
    '
    walPos = 33
    Do While fIdx < totalFrames
        batchCount = totalFrames - fIdx
        If batchCount > batchFrames Then batchCount = batchFrames
        If fIdx = 0 Or batchCount < batchFrames Then
            ReDim bChunk(0 To batchCount * frameSize - 1)
        End If
        Get #rdr.walFileNum, walPos, bChunk
        For bIdx = 0 To batchCount - 1
            bufOff = bIdx * frameSize
            For i = 0 To 7
                If bChunk(bufOff + 8 + i) <> bWalHdr(16 + i) Then Exit Sub
            Next i
            UpdateSQLiteWalChecksum bChunk, bufOff, 8, walBigEnd, ckS0, ckS1
            UpdateSQLiteWalChecksum bChunk, bufOff + 24, rdr.pageSize, walBigEnd, ckS0, ckS1
            If ckS0 <> ReadUInt32BEDbl(bChunk, bufOff + 16) _
            Or ckS1 <> ReadUInt32BEDbl(bChunk, bufOff + 20) Then Exit Sub
            '
            frmPno = ReadUInt32BE(bChunk, bufOff)
            If frmPno <= 0 Or frmPno > &H1000000 Then Exit Sub
            frmDbSz = ReadUInt32BEDbl(bChunk, bufOff + 4)
            pendCnt = pendCnt + 1
            If pendCnt > pendCap Then
                pendCap = pendCap * 2
                ReDim Preserve pendPnos(1 To pendCap)
                ReDim Preserve pendOffs(1 To pendCap)
            End If
            pendPnos(pendCnt) = frmPno
            pendOffs(pendCnt) = walPos + bufOff + 24
            If frmDbSz > 0# Then 'Commit frame
                For i = 1 To pendCnt
                    pno = pendPnos(i)
                    If pno > walCap Then
                        walCap = walCap * 2
                        If walCap < 256 Then walCap = 256
                        If walCap < pno Then walCap = pno * 2
                        ReDim Preserve rdr.walOffsets(1 To walCap)
                    End If
                    If pno > rdr.walMaxPage Then rdr.walMaxPage = pno
                    If rdr.walOffsets(pno) = 0 Then rdr.walCount = rdr.walCount + 1
                    rdr.walOffsets(pno) = pendOffs(i)
                Next i
                If frmDbSz < CDbl(rdr.walMaxPage) Then
                    For i = CLng(frmDbSz) + 1 To rdr.walMaxPage
                        If rdr.walOffsets(i) <> 0 Then
                            rdr.walOffsets(i) = 0
                            rdr.walCount = rdr.walCount - 1
                        End If
                    Next i
                    rdr.walMaxPage = CLng(frmDbSz)
                End If
                pendCnt = 0
            End If
        Next bIdx
        walPos = walPos + batchCount * frameSize
        fIdx = fIdx + batchCount
    Loop
End Sub
Private Sub UpdateSQLiteWalChecksum(ByRef buf() As Byte _
                                  , ByVal startOff As Long _
                                  , ByVal byteLen As Long _
                                  , ByVal bigEndian As Boolean _
                                  , ByRef s0 As Double _
                                  , ByRef s1 As Double)
    Const two32 As Double = 4294967296#
    Dim off As Long
    Dim endOff As Long: endOff = startOff + byteLen - 8
    Dim x0 As Double
    Dim x1 As Double
    '
    If bigEndian Then
        For off = startOff To endOff Step 8
            x0 = ReadUInt32BEDbl(buf, off)
            x1 = ReadUInt32BEDbl(buf, off + 4)
            s0 = s0 + x0 + s1
            If s0 >= two32 Then
                s0 = s0 - two32
                If s0 >= two32 Then s0 = s0 - two32
            End If
            s1 = s1 + x1 + s0
            If s1 >= two32 Then
                s1 = s1 - two32
                If s1 >= two32 Then s1 = s1 - two32
            End If
        Next off
    Else
        For off = startOff To endOff Step 8
            x0 = buf(off + 3) * 16777216# + buf(off + 2) * 65536# _
               + buf(off + 1) * 256# + buf(off)
            x1 = buf(off + 7) * 16777216# + buf(off + 6) * 65536# _
               + buf(off + 5) * 256# + buf(off + 4)
            s0 = s0 + x0 + s1
            If s0 >= two32 Then
                s0 = s0 - two32
                If s0 >= two32 Then s0 = s0 - two32
            End If
            s1 = s1 + x1 + s0
            If s1 >= two32 Then
                s1 = s1 - two32
                If s1 >= two32 Then s1 = s1 - two32
            End If
        Next off
    End If
End Sub

'*******************************************************************************
'Iteratively traverses a SQLite table or index B-tree (0x02/0x05/0x0A/0x0D)
'*******************************************************************************
Private Sub WalkSQLiteBTree(ByRef rdr As SQLITE_DB_READER _
                          , ByVal rootPage As Long _
                          , ByVal isSchemaMode As Boolean _
                          , ByVal maxCol As Long _
                          , ByVal idxResID As Long _
                          , ByVal idxParID As Long _
                          , ByVal idxName As Long _
                          , ByRef outRootPage As Long _
                          , ByRef outSchemaSql As String _
                          , ByRef outdirs As DirsInfo _
                          , Optional ByVal targetTable As String = "od_clientfolder_records")
    If rootPage <= 0 Then Exit Sub
    Dim stack() As Long: ReDim stack(1 To 64)
    Dim sp As Long: sp = 1
    Dim visited As Long
    Dim pno As Long
    Dim hdrBase As Long
    Dim pageType As Long
    Dim numCells As Long
    Dim ptrOff As Long
    Dim cellOff As Long
    Dim cellIdx As Long
    Dim pos As Long
    Dim payLen As Long
    Dim maxLocalLeaf As Long: maxLocalLeaf = rdr.usableSize - 35
    Dim maxLocalIdx As Long:  maxLocalIdx = ((rdr.usableSize - 12) * 64) \ 255 - 23
    Dim maxLocal As Long
    Dim sPage As String
    Dim done As Boolean
    '
    ReDim rdr.colST(0 To maxCol)
    ReDim rdr.colOff(0 To maxCol)
    ReDim rdr.colLen(0 To maxCol)
    stack(1) = rootPage
    Do While sp > 0 And Not done
        pno = stack(sp)
        sp = sp - 1
        visited = visited + 1
        If visited > rdr.maxVisitPages Then
            Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
        End If
        '
        ReadSQLitePage rdr, pno, rdr.bPage
        If pno = 1 Then hdrBase = 100 Else hdrBase = 0
        pageType = rdr.bPage(hdrBase)
        numCells = rdr.bPage(hdrBase + 3) * 256& + rdr.bPage(hdrBase + 4)
        '
        If pageType = &H5 Or pageType = &H2 Then 'Interior table or index
            ptrOff = hdrBase + 12
            If ptrOff + 2 * numCells > rdr.usableSize Then
                Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
            End If
            If sp + numCells + 1 > UBound(stack) Then
                ReDim Preserve stack(1 To (sp + numCells + 1) * 2)
            End If
            sp = sp + 1
            stack(sp) = ReadUInt32BE(rdr.bPage, hdrBase + 8)
            If pageType = &H2 And numCells > 0 Then sPage = rdr.bPage
            For cellIdx = numCells - 1 To 0 Step -1
                cellOff = rdr.bPage(ptrOff + 2 * cellIdx) * 256& _
                        + rdr.bPage(ptrOff + 2 * cellIdx + 1)
                If cellOff < hdrBase + 12 Or cellOff + 4 >= rdr.usableSize Then
                    Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
                End If
                sp = sp + 1
                stack(sp) = ReadUInt32BE(rdr.bPage, cellOff)
                If pageType = &H2 Then 'Interior index cells hold live rows
                    pos = cellOff + 4
                    payLen = ReadSQLiteInt31(rdr.bPage, pos)
                    done = ParseSQLiteCell(rdr, pageType, sPage, pos, payLen _
                                         , maxLocalIdx, isSchemaMode, maxCol _
                                         , idxResID, idxParID, idxName, targetTable _
                                         , outRootPage, outSchemaSql, outdirs)
                    If done Then Exit For
                End If
            Next cellIdx
        ElseIf pageType = &HD Or pageType = &HA Then 'Leaf table or index
            ptrOff = hdrBase + 8
            If ptrOff + 2 * numCells > rdr.usableSize Then
                Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
            End If
            If pageType = &HD Then maxLocal = maxLocalLeaf Else maxLocal = maxLocalIdx
            If numCells > 0 Then sPage = rdr.bPage
            For cellIdx = 0 To numCells - 1
                cellOff = rdr.bPage(ptrOff + 2 * cellIdx) * 256& _
                        + rdr.bPage(ptrOff + 2 * cellIdx + 1)
                If cellOff < hdrBase + 8 Or cellOff >= rdr.usableSize Then
                    Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
                End If
                pos = cellOff
                payLen = ReadSQLiteInt31(rdr.bPage, pos)
                If pageType = &HD Then ReadSQLiteVarint rdr.bPage, pos 'Skip rowid
                done = ParseSQLiteCell(rdr, pageType, sPage, pos, payLen _
                                     , maxLocal, isSchemaMode, maxCol _
                                     , idxResID, idxParID, idxName, targetTable _
                                     , outRootPage, outSchemaSql, outdirs)
                If done Then Exit For
            Next cellIdx
        Else
            Err.Raise vbErrInvalidFormatInResourceFile, "WalkSQLiteBTree"
        End If
    Loop
End Sub
Private Function ParseSQLiteCell(ByRef rdr As SQLITE_DB_READER _
                               , ByVal pageType As Long _
                               , ByRef sPage As String _
                               , ByVal payPos As Long _
                               , ByVal payLen As Long _
                               , ByVal maxLocal As Long _
                               , ByVal isSchemaMode As Boolean _
                               , ByVal maxCol As Long _
                               , ByVal idxResID As Long _
                               , ByVal idxParID As Long _
                               , ByVal idxName As Long _
                               , ByRef targetTable As String _
                               , ByRef outRootPage As Long _
                               , ByRef outSchemaSql As String _
                               , ByRef outdirs As DirsInfo) As Boolean
    If payLen <= 0 Then Exit Function
    If payLen <= maxLocal And payPos + payLen <= rdr.usableSize Then
        ParseSQLiteCell = ParseSQLiteRecord(rdr, rdr.bPage, sPage, payPos, payLen _
                                          , isSchemaMode, maxCol, idxResID _
                                          , idxParID, idxName, targetTable _
                                          , outRootPage, outSchemaSql, outdirs)
    Else
        Dim bPay() As Byte
        Dim sPay As String
        ReadSQLitePayload rdr, pageType, payPos, payLen, bPay
        sPay = bPay
        ParseSQLiteCell = ParseSQLiteRecord(rdr, bPay, sPay, 0, payLen _
                                          , isSchemaMode, maxCol, idxResID _
                                          , idxParID, idxName, targetTable _
                                          , outRootPage, outSchemaSql, outdirs)
    End If
End Function
Private Sub ReadSQLitePage(ByRef rdr As SQLITE_DB_READER _
                         , ByVal pno As Long _
                         , ByRef dst() As Byte)
    If pno <= 0 Then Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePage"
    Dim walOff As Long
    '
    If pno <= rdr.walMaxPage Then walOff = rdr.walOffsets(pno)
    If walOff > 0 Then
        Get #rdr.walFileNum, walOff, dst
    Else
        If pno > rdr.dbMaxPage Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePage"
        End If
        Get #rdr.dbFileNum, (pno - 1) * rdr.pageSize + 1, dst
    End If
End Sub
Private Sub ReadSQLitePayload(ByRef rdr As SQLITE_DB_READER _
                            , ByVal pageType As Long _
                            , ByVal payPos As Long _
                            , ByVal payLen As Long _
                            , ByRef bPay() As Byte)
    If payLen <= 0 Then
        ReDim bPay(0 To 0)
        Exit Sub
    End If
    '
    Dim maxLocal As Long
    Dim minLocal As Long
    Dim kLocal As Long
    Dim localSize As Long
    Dim ovfPno As Long
    Dim ovfSteps As Long
    Dim payOff As Long
    Dim remBytes As Long
    Dim takeBytes As Long
    Dim i As Long
    '
    If pageType = &HD Then
        maxLocal = rdr.usableSize - 35
    Else
        maxLocal = ((rdr.usableSize - 12) * 64) \ 255 - 23
    End If
    ReDim bPay(0 To payLen - 1)
    If payLen <= maxLocal Then
        If payPos + payLen > rdr.usableSize Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePayload"
        End If
        For i = 0 To payLen - 1
            bPay(i) = rdr.bPage(payPos + i)
        Next i
    Else
        minLocal = ((rdr.usableSize - 12) * 32) \ 255 - 23
        kLocal = minLocal + ((payLen - minLocal) Mod (rdr.usableSize - 4))
        If kLocal <= maxLocal Then localSize = kLocal Else localSize = minLocal
        If localSize < 0 Or payPos + localSize + 4 > rdr.usableSize Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePayload"
        End If
        For i = 0 To localSize - 1
            bPay(i) = rdr.bPage(payPos + i)
        Next i
        ovfPno = ReadUInt32BE(rdr.bPage, payPos + localSize)
        payOff = localSize
        remBytes = payLen - localSize
        Do While remBytes > 0 And ovfPno > 0
            ovfSteps = ovfSteps + 1
            If ovfSteps > rdr.maxVisitPages Then
                Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePayload"
            End If
            ReadSQLitePage rdr, ovfPno, rdr.bOvf
            ovfPno = ReadUInt32BE(rdr.bOvf, 0)
            takeBytes = rdr.usableSize - 4
            If takeBytes > remBytes Then takeBytes = remBytes
            For i = 0 To takeBytes - 1
                bPay(payOff + i) = rdr.bOvf(4 + i)
            Next i
            payOff = payOff + takeBytes
            remBytes = remBytes - takeBytes
        Loop
        If remBytes > 0 Then
            Err.Raise vbErrInvalidFormatInResourceFile, "ReadSQLitePayload"
        End If
    End If
End Sub
Private Function ParseSQLiteRecord(ByRef rdr As SQLITE_DB_READER _
                                 , ByRef buf() As Byte _
                                 , ByRef sBuf As String _
                                 , ByVal baseOff As Long _
                                 , ByVal payLen As Long _
                                 , ByVal isSchemaMode As Boolean _
                                 , ByVal maxCol As Long _
                                 , ByVal idxResID As Long _
                                 , ByVal idxParID As Long _
                                 , ByVal idxName As Long _
                                 , ByRef targetTable As String _
                                 , ByRef outRootPage As Long _
                                 , ByRef outSchemaSql As String _
                                 , ByRef outdirs As DirsInfo) As Boolean
    Dim payEnd As Long: payEnd = baseOff + payLen
    If payLen <= 0 Or baseOff < 0 Or payEnd > UBound(buf) + 1 Then Exit Function
    Dim pos As Long:    pos = baseOff
    Dim hdrLen As Long: hdrLen = ReadSQLiteInt31(buf, pos)
    If hdrLen <= 0 Then Exit Function
    Dim hdrEnd As Long: hdrEnd = baseOff + hdrLen
    If hdrEnd < pos Or hdrEnd > payEnd Then Exit Function
    Dim dataPos As Long: dataPos = hdrEnd
    Dim c As Long
    Dim st As Long
    Dim cLen As Long
    '
    Do While pos < hdrEnd And c <= maxCol
        st = ReadSQLiteInt31(buf, pos)
        If st < 0 Then Exit Function
        Select Case st
        Case 0, 8, 9: cLen = 0
        Case 1 To 4:  cLen = st
        Case 5:       cLen = 6
        Case 6, 7:    cLen = 8
        Case Else:    cLen = (st - 12) \ 2
        End Select
        rdr.colST(c) = st
        rdr.colOff(c) = dataPos
        rdr.colLen(c) = cLen
        dataPos = dataPos + cLen
        c = c + 1
    Loop
    If c <= maxCol Or dataPos > payEnd Then Exit Function
    '
    If isSchemaMode Then 'sqlite_schema: 0=type, 1=name, 3=rootpage, 4=sql
        If rdr.colST(0) < 15 Or (rdr.colST(0) And 1) = 0 Then Exit Function
        If LCase$(DecodeSQLiteText(buf, sBuf, rdr.colOff(0), rdr.colLen(0))) _
           <> "table" Then Exit Function
        If rdr.colST(1) < 15 Or (rdr.colST(1) And 1) = 0 Then Exit Function
        If StrComp(DecodeSQLiteText(buf, sBuf, rdr.colOff(1), rdr.colLen(1)) _
                 , targetTable, vbTextCompare) <> 0 Then Exit Function
        If rdr.colST(3) = 8 Then
            outRootPage = 0
        ElseIf rdr.colST(3) = 9 Then
            outRootPage = 1
        ElseIf rdr.colST(3) >= 1 And rdr.colST(3) <= 4 Then
            outRootPage = 0
            For c = 0 To rdr.colLen(3) - 1
                outRootPage = outRootPage * 256& + buf(rdr.colOff(3) + c)
            Next c
        Else
            Exit Function
        End If
        If rdr.colST(4) < 15 Or (rdr.colST(4) And 1) = 0 Then Exit Function
        outSchemaSql = DecodeSQLiteText(buf, sBuf, rdr.colOff(4), rdr.colLen(4))
        ParseSQLiteRecord = True
    Else 'od_ClientFolder_Records (skip root rows where parentResourceID is NULL/'')
        If rdr.colST(idxResID) < 15 Or (rdr.colST(idxResID) And 1) = 0 _
        Or rdr.colST(idxParID) < 15 Or (rdr.colST(idxParID) And 1) = 0 _
        Or rdr.colST(idxName) < 15 Or (rdr.colST(idxName) And 1) = 0 Then Exit Function
        AddDirEntry outdirs _
                  , DecodeSQLiteText(buf, sBuf, rdr.colOff(idxResID), rdr.colLen(idxResID)) _
                  , DecodeSQLiteText(buf, sBuf, rdr.colOff(idxParID), rdr.colLen(idxParID)) _
                  , DecodeSQLiteText(buf, sBuf, rdr.colOff(idxName), rdr.colLen(idxName))
    End If
End Function
Private Sub ParseSQLiteTableCols(ByRef schemaSql As String _
                               , ByRef idxResID As Long _
                               , ByRef idxParID As Long _
                               , ByRef idxName As Long)
    idxResID = -1
    idxParID = -1
    idxName = -1
    Dim cleanSql As String: cleanSql = StripSQLComments(schemaSql)
    Dim sqlLen As Long:     sqlLen = Len(cleanSql)
    Dim tPos As Long:       tPos = 1
    Dim tok As String
    Dim isQuoted As Boolean
    Dim pOpen As Long
    '
    Do While tPos <= sqlLen
        tok = ReadSQLToken(cleanSql, tPos, isQuoted)
        If LenB(tok) = 0 And Not isQuoted Then Exit Sub
        If Not isQuoted And tok = "(" Then
            pOpen = tPos - 1
            Exit Do
        End If
    Loop
    If pOpen = 0 Then Exit Sub
    '
    Dim pDepth As Long:   pDepth = 1
    Dim segStart As Long: segStart = pOpen + 1
    Dim pClose As Long
    Dim inQuote As String
    Dim ch As String
    Dim i As Long: i = pOpen + 1
    Dim colNames() As String: ReDim colNames(0 To 63)
    Dim colCount As Long
    Dim pkCols() As String:   ReDim pkCols(0 To 15)
    Dim pkCount As Long
    Dim seg As String
    Dim sPos As Long
    Dim isConstraint As Boolean
    Dim subDepth As Long
    Dim needCol As Boolean
    Dim colName As String
    '
    Do While i <= sqlLen
        ch = Mid$(cleanSql, i, 1)
        If LenB(inQuote) > 0 Then
            If ch = inQuote Then
                If inQuote <> "]" And Mid$(cleanSql, i + 1, 1) = inQuote Then
                    i = i + 1
                Else
                    inQuote = vbNullString
                End If
            End If
        ElseIf ch = "'" Or ch = """" Or ch = "`" Then
            inQuote = ch
        ElseIf ch = "[" Then
            inQuote = "]"
        ElseIf ch = "(" Then
            pDepth = pDepth + 1
        ElseIf ch = ")" Or (ch = "," And pDepth = 1) Then
            If ch = ")" Then pDepth = pDepth - 1
            If pDepth = 0 Or (ch = "," And pDepth = 1) Then
                seg = Mid$(cleanSql, segStart, i - segStart)
                sPos = 1
                tok = ReadSQLToken(seg, sPos, isQuoted)
                If LenB(tok) > 0 Then
                    isConstraint = False
                    If Not isQuoted Then
                        Select Case LCase$(tok)
                        Case "constraint", "primary", "unique", "check", "foreign"
                            isConstraint = True
                        End Select
                    End If
                    If isConstraint Then
                        If LCase$(tok) = "constraint" Then
                            tok = ReadSQLToken(seg, sPos, isQuoted) 'Constraint name
                            tok = ReadSQLToken(seg, sPos, isQuoted) 'Constraint type
                        End If
                        If Not isQuoted And LCase$(tok) = "primary" Then
                            tok = ReadSQLToken(seg, sPos, isQuoted)
                            If Not isQuoted And LCase$(tok) = "key" Then
                                tok = ReadSQLToken(seg, sPos, isQuoted)
                                If Not isQuoted And tok = "(" And pkCount = 0 Then
                                    subDepth = 1
                                    needCol = True
                                    Do While sPos <= Len(seg)
                                        tok = ReadSQLToken(seg, sPos, isQuoted)
                                        If LenB(tok) = 0 And Not isQuoted Then Exit Do
                                        If Not isQuoted And tok = "(" Then
                                            subDepth = subDepth + 1
                                        ElseIf Not isQuoted And tok = ")" Then
                                            subDepth = subDepth - 1
                                            If subDepth = 0 Then Exit Do
                                        ElseIf Not isQuoted And tok = "," And subDepth = 1 Then
                                            needCol = True
                                        ElseIf needCol And subDepth = 1 Then
                                            If pkCount > UBound(pkCols) Then
                                                ReDim Preserve pkCols(0 To pkCount * 2)
                                            End If
                                            pkCols(pkCount) = LCase$(tok)
                                            pkCount = pkCount + 1
                                            needCol = False
                                        End If
                                    Loop
                                End If
                            End If
                        End If
                    Else
                        colName = LCase$(tok)
                        If colCount > UBound(colNames) Then
                            ReDim Preserve colNames(0 To colCount * 2)
                        End If
                        colNames(colCount) = colName
                        colCount = colCount + 1
                        subDepth = 0
                        Do While sPos <= Len(seg)
                            tok = ReadSQLToken(seg, sPos, isQuoted)
                            If LenB(tok) = 0 And Not isQuoted Then Exit Do
                            If Not isQuoted And tok = "(" Then
                                subDepth = subDepth + 1
                            ElseIf Not isQuoted And tok = ")" Then
                                If subDepth > 0 Then subDepth = subDepth - 1
                            ElseIf subDepth = 0 And Not isQuoted And LCase$(tok) = "primary" Then
                                tok = ReadSQLToken(seg, sPos, isQuoted)
                                If Not isQuoted And LCase$(tok) = "key" And pkCount = 0 Then
                                    pkCols(0) = colName
                                    pkCount = 1
                                End If
                            End If
                        Loop
                    End If
                End If
                segStart = i + 1
                If pDepth = 0 Then
                    pClose = i
                    Exit Do
                End If
            End If
        End If
        i = i + 1
    Loop
    If colCount = 0 Or pClose = 0 Then Exit Sub
    '
    Dim isWithoutRowID As Boolean
    tPos = pClose + 1
    Do While tPos <= sqlLen
        tok = ReadSQLToken(cleanSql, tPos, isQuoted)
        If LenB(tok) = 0 And Not isQuoted Then Exit Do
        If Not isQuoted And LCase$(tok) = "without" Then
            tok = ReadSQLToken(cleanSql, tPos, isQuoted)
            If Not isQuoted And LCase$(tok) = "rowid" Then
                isWithoutRowID = True
                Exit Do
            End If
        End If
    Loop
    'In WITHOUT ROWID tables SQLite stores PRIMARY KEY columns first on disk
    Dim finalCols() As String
    If isWithoutRowID And pkCount > 0 Then
        Dim isPK() As Boolean: ReDim isPK(0 To colCount - 1)
        Dim p As Long
        Dim k As Long
        Dim dIdx As Long
        ReDim finalCols(0 To colCount - 1)
        For p = 0 To pkCount - 1
            For k = 0 To colCount - 1
                If Not isPK(k) And colNames(k) = pkCols(p) Then
                    isPK(k) = True
                    finalCols(dIdx) = colNames(k)
                    dIdx = dIdx + 1
                    Exit For
                End If
            Next k
        Next p
        For k = 0 To colCount - 1
            If Not isPK(k) Then
                finalCols(dIdx) = colNames(k)
                dIdx = dIdx + 1
            End If
        Next k
    Else
        finalCols = colNames
    End If
    For i = 0 To colCount - 1
        Select Case finalCols(i)
        Case "resourceid":       idxResID = i
        Case "parentresourceid": idxParID = i
        Case "foldername":       idxName = i
        End Select
    Next i
End Sub
Private Function StripSQLComments(ByRef sql As String) As String
    Dim n As Long:   n = Len(sql)
    Dim res As String: res = Space$(n)
    Dim outPos As Long
    Dim i As Long:   i = 1
    Dim j As Long
    Dim inQuote As String
    Dim ch As String
    '
    Do While i <= n
        ch = Mid$(sql, i, 1)
        If LenB(inQuote) > 0 Then
            outPos = outPos + 1
            Mid$(res, outPos, 1) = ch
            If ch = inQuote Then
                If inQuote <> "]" And Mid$(sql, i + 1, 1) = inQuote Then
                    i = i + 1
                    outPos = outPos + 1
                    Mid$(res, outPos, 1) = ch
                Else
                    inQuote = vbNullString
                End If
            End If
        ElseIf ch = "-" And Mid$(sql, i + 1, 1) = "-" Then
            j = InStr(i + 2, sql, vbLf, vbBinaryCompare)
            If j = 0 Then j = InStr(i + 2, sql, vbCr, vbBinaryCompare)
            outPos = outPos + 1
            Mid$(res, outPos, 1) = " "
            i = IIf(j = 0, n, j)
        ElseIf ch = "/" And Mid$(sql, i + 1, 1) = "*" Then
            j = InStr(i + 2, sql, "*/", vbBinaryCompare)
            outPos = outPos + 1
            Mid$(res, outPos, 1) = " "
            i = IIf(j = 0, n, j + 1)
        Else
            If ch = "'" Or ch = """" Or ch = "`" Then
                inQuote = ch
            ElseIf ch = "[" Then
                inQuote = "]"
            ElseIf ch = vbCr Or ch = vbLf Or ch = vbTab Then
                ch = " "
            End If
            outPos = outPos + 1
            Mid$(res, outPos, 1) = ch
        End If
        i = i + 1
    Loop
    StripSQLComments = Left$(res, outPos)
End Function
Private Function ReadSQLToken(ByRef s As String _
                            , ByRef pos As Long _
                            , ByRef outQuoted As Boolean) As String
    Dim n As Long: n = Len(s)
    Dim ch As String
    Dim endCh As String
    Dim startPos As Long
    '
    outQuoted = False
    Do While pos <= n
        If Mid$(s, pos, 1) <> " " Then Exit Do
        pos = pos + 1
    Loop
    If pos > n Then Exit Function
    '
    ch = Mid$(s, pos, 1)
    If ch = """" Or ch = "'" Or ch = "`" Or ch = "[" Then
        outQuoted = True
        endCh = IIf(ch = "[", "]", ch)
        pos = pos + 1
        Do While pos <= n
            ch = Mid$(s, pos, 1)
            If ch = endCh Then
                pos = pos + 1
                If endCh <> "]" And pos <= n Then
                    If Mid$(s, pos, 1) = endCh Then
                        ReadSQLToken = ReadSQLToken & endCh
                        pos = pos + 1
                    Else
                        Exit Function
                    End If
                Else
                    Exit Function
                End If
            Else
                ReadSQLToken = ReadSQLToken & ch
                pos = pos + 1
            End If
        Loop
    ElseIf ch = "(" Or ch = ")" Or ch = "," Then
        pos = pos + 1
        ReadSQLToken = ch
    Else
        startPos = pos
        Do While pos <= n
            ch = Mid$(s, pos, 1)
            If ch = " " Or ch = "(" Or ch = ")" Or ch = "," Then Exit Do
            pos = pos + 1
        Loop
        ReadSQLToken = Mid$(s, startPos, pos - startPos)
    End If
End Function
Private Function ReadSQLiteInt31(ByRef buf() As Byte, ByRef pos As Long) As Long
    If pos <= UBound(buf) Then
        Dim b0 As Long: b0 = buf(pos)
        If b0 < &H80& Then
            pos = pos + 1
            ReadSQLiteInt31 = b0
            Exit Function
        End If
    End If
    Dim d As Double: d = ReadSQLiteVarint(buf, pos)
    If d < 0# Or d > 2147483647# Then
        ReadSQLiteInt31 = -1
    Else
        ReadSQLiteInt31 = CLng(d)
    End If
End Function
Private Function ReadSQLiteVarint(ByRef buf() As Byte _
                                , ByRef pos As Long) As Double
    Dim maxPos As Long: maxPos = UBound(buf)
    Dim i As Long
    Dim b As Long
    Dim d As Double
    '
    For i = 1 To 8
        If pos > maxPos Then
            ReadSQLiteVarint = -1#
            Exit Function
        End If
        b = buf(pos)
        pos = pos + 1
        d = d * 128# + (b And &H7F&)
        If (b And &H80&) = 0 Then
            ReadSQLiteVarint = d
            Exit Function
        End If
    Next i
    If pos > maxPos Then
        ReadSQLiteVarint = -1#
        Exit Function
    End If
    b = buf(pos)
    pos = pos + 1
    ReadSQLiteVarint = d * 256# + b
End Function
Private Function DecodeSQLiteText(ByRef bPay() As Byte _
                                , ByRef sPay As String _
                                , ByVal off As Long _
                                , ByVal byteLen As Long) As String
    If byteLen <= 0 Then Exit Function
    Dim isASCII As Boolean: isASCII = True
    Dim i As Long
    For i = off To off + byteLen - 1
        If bPay(i) > &H7F Then
            isASCII = False
            Exit For
        End If
    Next i
    Dim rawBytes As String: rawBytes = MidB$(sPay, off + 1, byteLen)
    If isASCII Then
        DecodeSQLiteText = StrConv(rawBytes, vbUnicode)
    Else
        #If Mac Then
            DecodeSQLiteText = ConvertText(rawBytes, codeUTF16LE, codeUTF8, True)
        #Else
            DecodeSQLiteText = ConvertText(rawBytes, codeUTF16LE, codeUTF8)
        #End If
    End If
End Function
Private Function ReadUInt32BE(ByRef buf() As Byte, ByVal off As Long) As Long
    If buf(off) >= &H80 Then Exit Function
    ReadUInt32BE = ((buf(off) * 256& + buf(off + 1)) * 256& + buf(off + 2)) _
                 * 256& + buf(off + 3)
End Function
Private Function ReadUInt32BEDbl(ByRef buf() As Byte, ByVal off As Long) As Double
    ReadUInt32BEDbl = buf(off) * 16777216# + buf(off + 1) * 65536# _
                    + buf(off + 2) * 256# + buf(off + 3)
End Function

'*******************************************************************************
'Checks if a path indicates a file path
'Note that if C:\Test\1.txt is valid then C:\Test\\///1.txt will also be valid
'Most VBA methods consider valid any path separators with multiple characters
'*******************************************************************************
Public Function IsFile(ByRef filePath As String) As Boolean
    If LenB(filePath) = 0 Then Exit Function
    #If Mac Then
        On Error Resume Next
        IsFile = Not CBool(GetAttr(filePath) And vbDirectory)
        On Error GoTo 0
    #Else
        On Error Resume Next
        If Left$(filePath, 4) = "\\?\" Then
            IsFile = GetFSO().FileExists(filePath)
        ElseIf Len(filePath) > MAX_FILE_PATH_LEN Then
            IsFile = GetFSO().FileExists(ToExtendedWinPath(filePath))
        ElseIf filePath Like NON_ASCII_PATTERN Then
            IsFile = GetFSO().FileExists(filePath)
        Else
            IsFile = Not CBool(GetAttr(filePath) And vbDirectory)
        End If
        On Error GoTo 0
    #End If
End Function
'*******************************************************************************
'Checks if a path indicates a folder path
'Note that if C:\Test\Demo is valid then C:\Test\\///Demo will also be valid
'Most VBA methods consider valid any path separators with multiple characters
'*******************************************************************************
Public Function IsFolder(ByRef folderPath As String) As Boolean
    If LenB(folderPath) = 0 Then Exit Function
    #If Mac Then
        On Error Resume Next
        IsFolder = CBool(GetAttr(folderPath) And vbDirectory)
        On Error GoTo 0
    #Else
        On Error Resume Next
        If Left$(folderPath, 4) = "\\?\" Then
            IsFolder = GetFSO().FolderExists(folderPath)
        ElseIf Len(folderPath) > MAX_DIR_PATH_LEN Then
            IsFolder = GetFSO().FolderExists(ToExtendedWinPath(folderPath))
        ElseIf folderPath Like NON_ASCII_PATTERN Then
            IsFolder = GetFSO().FolderExists(folderPath)
        Else
            IsFolder = CBool(GetAttr(folderPath) And vbDirectory)
        End If
        On Error GoTo 0
    #End If
End Function

'*******************************************************************************
'Checks if the contents of a folder can be edited
'*******************************************************************************
Public Function IsFolderEditable(ByRef folderPath As String) As Boolean
    If Not IsFolder(folderPath) Then Exit Function
    '
    Dim tempFolder As String
    Dim fixedPath As String: fixedPath = BuildPath(folderPath, vbNullString)
    '
    Do
        tempFolder = fixedPath & Rnd()
    Loop Until Not IsFolder(tempFolder)
    '
    #If Mac Then
        On Error Resume Next
        MkDir tempFolder
        IsFolderEditable = (Err.Number = 0)
        If IsFolderEditable Then RmDir tempFolder
        On Error GoTo 0
    #Else
        If Len(tempFolder) <= MAX_DIR_PATH_LEN _
        And Not (tempFolder Like NON_ASCII_PATTERN) Then
            On Error Resume Next
            MkDir tempFolder
            IsFolderEditable = (Err.Number = 0)
            If IsFolderEditable Then RmDir tempFolder
            On Error GoTo 0
        Else
            IsFolderEditable = CreateFolder(tempFolder, failIfExists:=True)
            If IsFolderEditable Then DeleteFolder tempFolder, False
        End If
    #End If
End Function

'*******************************************************************************
'Moves (or renames) a file
'*******************************************************************************
Public Function MoveFile(ByRef sourcePath As String _
                       , ByRef destinationPath As String) As Boolean
    If LenB(sourcePath) = 0 Then Exit Function
    If LenB(destinationPath) = 0 Then Exit Function
    If Not IsFile(sourcePath) Then Exit Function
    If IsFolder(destinationPath) Then Exit Function
    '
    Dim fixedSrc As String: fixedSrc = FixPathSeparators(sourcePath)
    Dim fixedDst As String: fixedDst = FixPathSeparators(destinationPath)
    Dim isCaseRename As Boolean
    If StrComp(fixedSrc, fixedDst, vbTextCompare) = 0 Then
        Dim leafPos As Long: leafPos = InStrRev(fixedSrc, PATH_SEPARATOR)
        isCaseRename = (StrComp(Mid$(fixedSrc, leafPos + 1) _
                              , Mid$(fixedDst, leafPos + 1), vbBinaryCompare) <> 0)
        If Not isCaseRename Then Exit Function
    ElseIf IsFile(destinationPath) Then
        Exit Function
    End If
    '
    #If Mac Then
        On Error Resume Next
        Dim fAttr As VbFileAttribute: fAttr = GetAttr(sourcePath)
        If fAttr <> vbNormal Then SetAttr sourcePath, vbNormal
        Err.Clear
        Name sourcePath As destinationPath
        MoveFile = (Err.Number = 0)
        If fAttr <> vbNormal Then 'Restore attribute
            If MoveFile Then
                SetAttr destinationPath, fAttr
            Else
                SetAttr sourcePath, fAttr
            End If
        End If
        On Error GoTo 0
    #Else
        If Not (sourcePath Like NON_ASCII_PATTERN _
             Or destinationPath Like NON_ASCII_PATTERN) Then
            On Error Resume Next
            Name sourcePath As destinationPath
            MoveFile = (Err.Number = 0)
            On Error GoTo 0
            If MoveFile Then Exit Function
        End If
        '
        On Error Resume Next
        GetFSO().MoveFile sourcePath, destinationPath
        MoveFile = (Err.Number = 0)
        On Error GoTo 0
        If MoveFile Then Exit Function
        '
        'Fallback (e.g. long paths > 259 chars where FSO.MoveFile fails)
        If isCaseRename Then
            Dim tempFile As String
            Do
                tempFile = fixedDst & ".ft_" & CLng(Rnd() * 899999 + 100000)
            Loop Until Not IsFile(tempFile) And Not IsFolder(tempFile)
            If CopyFile(sourcePath, tempFile, failIfExists:=True) Then
                If DeleteFile(sourcePath) Then
                    MoveFile = CopyFile(tempFile, destinationPath, failIfExists:=True)
                    If Not MoveFile Then CopyFile tempFile, sourcePath, failIfExists:=True
                End If
                DeleteFile tempFile
            End If
        ElseIf CopyFile(sourcePath, destinationPath, failIfExists:=True) Then
            MoveFile = DeleteFile(sourcePath)
            If Not MoveFile Then DeleteFile destinationPath 'Revert if locked
        End If
    #End If
End Function

'*******************************************************************************
'Moves (or renames) a folder
'*******************************************************************************
Public Function MoveFolder(ByRef sourcePath As String _
                         , ByRef destinationPath As String) As Boolean
    If LenB(sourcePath) = 0 Then Exit Function
    If LenB(destinationPath) = 0 Then Exit Function
    If Not IsFolder(sourcePath) Then Exit Function
    '
    Dim fixedSrc As String: fixedSrc = BuildPath(sourcePath, vbNullString)
    Dim fixedDst As String: fixedDst = BuildPath(destinationPath, vbNullString)
    If IsRootOnlyPath(fixedSrc) Or IsRootOnlyPath(fixedDst) Then Exit Function
    '
    Dim isCaseRename As Boolean
    If StrComp(fixedSrc, fixedDst, vbTextCompare) = 0 Then
        Dim srcTrim As String: srcTrim = Left$(fixedSrc, Len(fixedSrc) - 1)
        Dim dstTrim As String: dstTrim = Left$(fixedDst, Len(fixedDst) - 1)
        Dim leafPos As Long:   leafPos = InStrRev(srcTrim, PATH_SEPARATOR)
        isCaseRename = (StrComp(Mid$(srcTrim, leafPos + 1) _
                              , Mid$(dstTrim, leafPos + 1), vbBinaryCompare) <> 0)
        If Not isCaseRename Then Exit Function
    Else
        If IsFolder(destinationPath) Then Exit Function
        If IsFile(destinationPath) Then Exit Function
        If IsPathInRoot(fixedDst, fixedSrc) Then Exit Function
    End If
    '
    fixedSrc = Left$(fixedSrc, Len(fixedSrc) - 1)
    fixedDst = Left$(fixedDst, Len(fixedDst) - 1)
    '
    #If Mac Then
        On Error Resume Next
        Name fixedSrc As fixedDst
        MoveFolder = (Err.Number = 0)
        On Error GoTo 0
        If MoveFolder Then Exit Function
    #Else
        If Not (fixedSrc Like NON_ASCII_PATTERN _
             Or fixedDst Like NON_ASCII_PATTERN) Then
            On Error Resume Next
            Name fixedSrc As fixedDst
            MoveFolder = (Err.Number = 0)
            On Error GoTo 0
            If MoveFolder Then Exit Function
        End If
        '
        On Error Resume Next
        GetFSO().MoveFolder fixedSrc, fixedDst
        MoveFolder = (Err.Number = 0)
        On Error GoTo 0
        If MoveFolder Then Exit Function
    #End If
    '
    If isCaseRename Then
        Dim tempDir As String
        Do
            tempDir = fixedDst & "_ft_" & CLng(Rnd() * 899999 + 100000)
        Loop Until Not IsFolder(tempDir) And Not IsFile(tempDir)
        If MoveFolder(fixedSrc, tempDir) Then
            MoveFolder = MoveFolder(tempDir, fixedDst)
            If Not MoveFolder Then MoveFolder tempDir, fixedSrc
        End If
        Exit Function
    End If
    '
    'If all else failed, first make a copy and then delete the source
    If Not CopyFolder(fixedSrc, fixedDst, True) Then 'Revert
        DeleteFolder fixedDst, True
        Exit Function
    ElseIf Not DeleteFolder(fixedSrc, True) Then 'Files might be open. Revert
        CopyFolder fixedDst, fixedSrc, ignoreFailedChildren:=True
        DeleteFolder fixedDst, True
        Exit Function
    End If
    '
    MoveFolder = True
End Function

'*******************************************************************************
'Returns the parent folder path for a given file or folder local path
'*******************************************************************************
Public Function ParentFolder(ByRef localPath As String) As String
    Const ps As String = PATH_SEPARATOR
    Dim fixedPath As String: fixedPath = FixPathSeparators(localPath)
    Dim pathLen As Long:     pathLen = Len(fixedPath)
    Dim i As Long
    '
    If pathLen < 2 Then Exit Function
    i = InStrRev(fixedPath, ps, pathLen - 1)
    If i = 0 Then Exit Function
    '
    #If Mac Then
        If i = 1 Then
            ParentFolder = ps
        Else
            ParentFolder = Left$(fixedPath, i - 1)
        End If
    #Else
        If Left$(fixedPath, 2) = "\\" Then
            Dim shareSep As Long: shareSep = InStr(3, fixedPath, ps)
            If shareSep = 0 Or i <= shareSep Then Exit Function
            ParentFolder = Left$(fixedPath, i - 1)
        ElseIf i = 1 Or (i = 3 And Mid$(fixedPath, 2, 1) = ":") Then
            ParentFolder = Left$(fixedPath, i)
        Else
            ParentFolder = Left$(fixedPath, i - 1)
        End If
    #End If
End Function

'*******************************************************************************
'Reads a file into an array of Bytes
'*******************************************************************************
Public Sub ReadBytes(ByRef filePath As String, ByRef result() As Byte)
    If Not IsFile(filePath) Then
        Erase result
        Exit Sub
    End If
    '
    Dim openPath As String: openPath = filePath
    #If Windows Then
        Dim tempCopyPath As String
        '
        If Left$(openPath, 4) = "\\?\" Or Len(openPath) > MAX_FILE_PATH_LEN _
        Or (openPath Like NON_ASCII_PATTERN) Then
            Dim extPath As String: extPath = ToExtendedWinPath(openPath)
            On Error Resume Next
            openPath = FixPathSeparators(GetFSO().GetFile(extPath).ShortPath)
            On Error GoTo 0
            '
            If LenB(openPath) = 0 Or Len(openPath) > MAX_FILE_PATH_LEN _
            Or (openPath Like NON_ASCII_PATTERN) Then
                Dim normPath As String: normPath = FixPathSeparators(filePath)
                If Len(normPath) <= MAX_FILE_PATH_LEN Then
                    If ReadBytesViaStream(normPath, result) Then Exit Sub
                End If
                Dim tempBase As String: tempBase = GetAsciiTempDir()
                Do
                    tempCopyPath = BuildPath(tempBase _
                                 , "ft_" & CLng(Rnd() * 899999 + 100000) & ".tmp")
                Loop Until Not IsFile(tempCopyPath)
                If CopyFileW(StrPtr(extPath), StrPtr(tempCopyPath), 1) = 0 Then
                    Err.Raise vbErrPathFileAccessError, "ReadBytes", "Cannot access file"
                End If
                openPath = tempCopyPath
            End If
        End If
    #End If
    '
    Dim fileNumber As Long: fileNumber = FreeFile()
    '
    On Error GoTo CleanUp
    Open openPath For Binary Access Read As #fileNumber
    Dim size As Long: size = LOF(fileNumber)
    If size > 0 Then
        ReDim result(0 To size - 1)
        Get fileNumber, 1, result
    Else
        Erase result
    End If
    Close #fileNumber
    #If Windows Then
        If LenB(tempCopyPath) > 0 Then Call DeleteFileW(StrPtr(tempCopyPath))
    #End If
Exit Sub
CleanUp:
    Dim errNum As Long:    errNum = Err.Number
    Dim errSrc As String:  errSrc = Err.Source
    Dim errDesc As String: errDesc = Err.Description
    On Error Resume Next
    Close #fileNumber
    #If Windows Then
        If LenB(tempCopyPath) > 0 Then Call DeleteFileW(StrPtr(tempCopyPath))
    #End If
    On Error GoTo 0
    Err.Raise errNum, errSrc, errDesc
End Sub
#If Windows Then
Private Function ReadBytesViaStream(ByRef filePath As String _
                                  , ByRef result() As Byte) As Boolean
    On Error GoTo Fail
    Dim stm As Object: Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1 'adTypeBinary
    stm.Open
    stm.LoadFromFile filePath
    If stm.Size > 0 Then
        result = stm.Read
    Else
        Erase result
    End If
    stm.Close
    ReadBytesViaStream = True
    Exit Function
Fail:
    On Error Resume Next
    If Not stm Is Nothing Then stm.Close
    On Error GoTo 0
End Function
#End If

'*******************************************************************************
'Creates a text file used for diagnosing OneDrive logic issues
'*******************************************************************************
Private Sub CreateODDiagnosticsFile()
    Dim folderPath As String
    Do
        folderPath = BrowseForFolder(, "Choose target folder for diagnostics")
        If LenB(folderPath) = 0 Then Exit Sub
        If IsFolderEditable(folderPath) Then Exit Do
        MsgBox "Please choose a folder with write access"
    Loop
    '
    Const vbTwoNewLines As String = vbNewLine & vbNewLine
    Const fileName As String = "DiagnosticsOD.txt"
    Dim accountsInfo As ONEDRIVE_ACCOUNTS_INFO
    Dim fileNumber As Long: fileNumber = FreeFile()
    Dim filePath As String: filePath = BuildPath(folderPath, fileName)
    Dim res As String
    Dim i As Long
    Dim temp(0 To 2) As String
    '
    #If Mac Then
        temp(0) = "Mac"
    #Else
        temp(0) = "Win"
    #End If
    #If VBA7 Then
        temp(1) = "VBA7"
    #Else
        temp(1) = "VBA6"
    #End If
    #If Win64 Then
        temp(2) = "x64"
    #Else
        temp(2) = "x32"
    #End If
    Dim odVer As String: odVer = GetOneDriveVersion()
    res = Join(temp, " ") & vbNewLine _
        & "OneDrive Version: " & IIf(LenB(odVer) > 0, odVer, "Unknown") _
        & " (max tested: " & MAX_TESTED_OD_VERSION & ")" _
        & vbTwoNewLines & String$(80, "-") & vbTwoNewLines
    '
    ReadODAccountsInfo accountsInfo
    ValidateAllODAccounts accountsInfo
    res = res & "Accounts found: " & accountsInfo.pCount & vbTwoNewLines
    '
    For i = 1 To accountsInfo.pCount
        With accountsInfo.arr(i)
            res = res & "Name: " & .accountName & vbNewLine
            res = res & "ID: " & .cID & vbNewLine
            res = res & "Has DAT: " & .hasDatFile & vbNewLine
            res = res & "Has WAL: " & IsFile(.walPath) & vbNewLine
            res = res & "Is Valid: " & .isValid & vbNewLine
            If .isValid And Not .hasDatFile Then
                Dim dbSchema As String
                dbSchema = GetSQLiteTableSchema(.dbPath, "od_ClientFolder_Records")
                res = res & "DB Folder Schema: " _
                    & IIf(LenB(dbSchema) > 0, dbSchema, "(not found)") & vbNewLine
            End If
        End With
        res = res & vbNewLine
    Next i
    res = res & String$(80, "-")
    res = res & vbTwoNewLines
    '
    On Error Resume Next
    ReadODProviders True
    If Err.Number <> 0 Then
        res = res & "ReadODProviders Error " & Err.Number & ": " _
            & Err.Description & vbTwoNewLines
        Err.Clear
    End If
    On Error GoTo 0
    res = res & "Providers found: " & m_providers.pCount & vbTwoNewLines
    For i = 1 To m_providers.pCount
        With m_providers.arr(i)
            res = res & "Base Mount: " & .baseMount & vbNewLine
            res = res & "Is Business: " & .isBusiness & vbNewLine
            res = res & "Is Main: " & .isMain & vbNewLine
            res = res & "Mount Point: " & .mountPoint & vbNewLine
            res = res & "Sync ID: " & .syncID & vbNewLine
            res = res & "Web Path: " & .webPath & vbNewLine
            #If Mac Then
                res = res & "Sync Dir: " & .syncDir & vbNewLine
            #End If
        End With
        res = res & vbNewLine
    Next i
    '
    Open filePath For Output As #fileNumber
    Print #fileNumber, res
    Close #fileNumber
    '
    MsgBox "Created [" & fileName & "] diagnostics file", vbInformation
End Sub

'*******************************************************************************
'Returns the installed OneDrive client version string (or vbNullString if unknown)
'*******************************************************************************
Private Function GetOneDriveVersion() As String
    Static cachedVer As String
    Static isCached As Boolean
    If isCached Then
        GetOneDriveVersion = cachedVer
        Exit Function
    End If
    '
    On Error Resume Next
    #If Mac Then
        cachedVer = Trim$(Replace(Replace(MacScript( _
            "do shell script ""defaults read /Applications/OneDrive.app/" _
          & "Contents/Info CFBundleShortVersionString"""), vbCr, ""), vbLf, ""))
    #Else
        Dim wsh As Object: Set wsh = CreateObject("WScript.Shell")
        If Not wsh Is Nothing Then
            cachedVer = Trim$(wsh.RegRead("HKCU\Software\Microsoft\OneDrive\Version"))
            If LenB(cachedVer) = 0 Then
                cachedVer = Trim$(wsh.RegRead("HKLM\Software\Microsoft\OneDrive\Version"))
            End If
        End If
        If LenB(cachedVer) = 0 Then
            'Fallback: scan OneDrive install folders for version subdirectories
            Dim vDir As Variant
            Dim subName As String
            Dim bestVer As String
            For Each vDir In Array(Environ$("ProgramFiles") & "\Microsoft OneDrive\" _
                                 , Environ$("ProgramFiles(x86)") & "\Microsoft OneDrive\" _
                                 , Environ$("LOCALAPPDATA") & "\Microsoft\OneDrive\")
                subName = Dir(CStr(vDir), vbDirectory)
                Do While LenB(subName) > 0
                    If IsFourPartVersion(subName) Then
                        If LenB(bestVer) = 0 Or IsNewerVersion(subName, bestVer) Then
                            bestVer = subName
                        End If
                    End If
                    subName = Dir
                Loop
            Next vDir
            cachedVer = bestVer
        End If
    #End If
    On Error GoTo 0
    isCached = True
    GetOneDriveVersion = cachedVer
End Function
Private Function IsFourPartVersion(ByRef ver As String) As Boolean
    If Not (ver Like "*.*.*.*") Then Exit Function
    Dim parts() As String: parts = Split(ver, ".")
    If UBound(parts) <> 3 Then Exit Function
    IsFourPartVersion = IsNumeric(parts(0)) And IsNumeric(parts(1)) _
                    And IsNumeric(parts(2)) And IsNumeric(parts(3))
End Function
Private Function IsNewerVersion(ByRef currVer As String _
                              , ByRef baseVer As String) As Boolean
    If LenB(currVer) = 0 Or LenB(baseVer) = 0 Then Exit Function
    Dim partsA() As String: partsA = Split(currVer, ".")
    Dim partsB() As String: partsB = Split(baseVer, ".")
    Dim i As Long
    Dim numA As Long
    Dim numB As Long
    '
    For i = 0 To 3
        numA = 0
        numB = 0
        If i <= UBound(partsA) Then If IsNumeric(partsA(i)) Then numA = CLng(partsA(i))
        If i <= UBound(partsB) Then If IsNumeric(partsB(i)) Then numB = CLng(partsB(i))
        If numA <> numB Then
            IsNewerVersion = (numA > numB)
            Exit Function
        End If
    Next i
End Function

'*******************************************************************************
'Returns a collection of web paths for the main provider of each business account
'*******************************************************************************
Public Function GetMainBusinessURLs() As Collection
    Dim i As Long
    Dim res As New Collection
    '
    ReadODProviders False
    For i = 1 To m_providers.pCount
        If m_providers.arr(i).isBusiness And m_providers.arr(i).isMain Then
            res.Add m_providers.arr(i).webPath
        End If
    Next i
    Set GetMainBusinessURLs = res
End Function
