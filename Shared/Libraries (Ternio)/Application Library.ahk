#Requires AutoHotkey v2.0
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Image Library.ahk
#Include Logging Library.ahk

; **************************** ;
; Application Registry         ;
; **************************** ;

RegisterApplications() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 8, Map(
            "Excel Tiny Delay", Map("Default", 16, "Floor", 16, "Ceiling", 128),
            "Excel Short Delay", Map("Default", 256, "Floor", 64, "Ceiling", 2048),
            "Excel Medium Delay", Map("Default", 640, "Floor", 160, "Ceiling", 5120),
            "Seconds to Wait for Excel to Close", Map("Default", 8, "Floor", 1, "Ceiling", 60),
            "Log to Execution Log", Map("Default", 1, "Floor", 0, "Ceiling", 1)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Register Applications")
    operationTrace := LogOperationStart(operationTrace)

    global applicationRegistry

    newLine := system["Constants"]["New Line"]

    settings := methodRegistry[methodName]["Settings"]

    excelTinyDelay               := settings["Excel Tiny Delay"]["Value"]
    excelShortDelay              := settings["Excel Short Delay"]["Value"]
    excelMediumDelay             := settings["Excel Medium Delay"]["Value"]
    secondsToWaitForExcelToClose := settings["Seconds to Wait for Excel to Close"]["Value"]
    logToExecutionLog            := settings["Log to Execution Log"]["Value"]

    applications                             := system["Mappings"]["Applications"]
    applicationExecutableDirectoryCandidates := system["Mappings"]["Application Executable Directory Candidates"]

    for application in applications {
        applicationName         := application["Name"]
        applicationCounter      := application["Counter"]
        applicationWhitelisted  := application["Whitelisted"]

        applicationRegistry[applicationName] := Map(
            "Counter",       applicationCounter,
            "Whitelisted",   applicationWhitelisted
        )

        if application.Has("Command Line Executable") {
            applicationRegistry[applicationName]["Command Line Executable"] := application["Command Line Executable"]
        }

        if application.Has("Shared Images") {
            applicationRegistry[applicationName]["Shared Images"] := application["Shared Images"]
        }
    }

    combinedApplicationExecutableDirectoryCandidates := []
    for applicationName, application in applicationRegistry {
        if application["Whitelisted"] {
            applicationRegistry[applicationName]["Application Executable Directory Candidates"] := []
            for applicationExecutableDirectoryCandidate in applicationExecutableDirectoryCandidates {
                if applicationName = applicationExecutableDirectoryCandidate["Name"] {
                    if applicationExecutableDirectoryCandidate["Source"] = "Project" {
                        applicationRegistry[applicationName]["Application Executable Directory Candidates"].Push(applicationExecutableDirectoryCandidate)
                        combinedApplicationExecutableDirectoryCandidates.Push(applicationExecutableDirectoryCandidate)
                    }
                }
            }

            for applicationExecutableDirectoryCandidate in applicationExecutableDirectoryCandidates {
                if applicationName = applicationExecutableDirectoryCandidate["Name"] {
                    if applicationExecutableDirectoryCandidate["Source"] = "Shared" {
                        applicationRegistry[applicationName]["Application Executable Directory Candidates"].Push(applicationExecutableDirectoryCandidate)
                        combinedApplicationExecutableDirectoryCandidates.Push(applicationExecutableDirectoryCandidate)
                    }
                }
            }
        }
    }

    for applicationName, application in applicationRegistry {
        if application.Has("Application Executable Directory Candidates") {
            for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
                applicationExecutableDirectoryCandidate["Root Directory"] := StrSplit(applicationExecutableDirectoryCandidate["Directory"], "\")[1]
            }
        }
    }

    for applicationName in applicationRegistry {
        for applicationExecutableDirectoryCandidate in combinedApplicationExecutableDirectoryCandidates {
            if applicationName != applicationExecutableDirectoryCandidate["Name"] {
                continue
            }

            for collisionCandidate in combinedApplicationExecutableDirectoryCandidates {
                if applicationExecutableDirectoryCandidate["Executable"] = collisionCandidate["Executable"] && applicationName != collisionCandidate["Name"] {

                    applicationRegistry[applicationName]["Executable Collision"] := true
                    break 2
                }
            }
        }
    }

    applicationRootDirectories := []
    for applicationName, application in applicationRegistry {
        if application["Whitelisted"] {
            for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
                applicationRootDirectories.Push(applicationExecutableDirectoryCandidate["Root Directory"])
            }
        }
    }

    applicationRootDirectories := RemoveDuplicatesFromArray(applicationRootDirectories)

    applicationDirectories := []
    for directoryPath in system["Mappings"]["Application Base Directories"] {
        Loop Files, directoryPath "\*", "D" {
            SplitPath(A_LoopFileFullPath, &rootDirectory, &applicationParentDirectory)

            for applicationRootDirectory in applicationRootDirectories {
                if applicationRootDirectory = rootDirectory {
                    if StrLen(applicationParentDirectory) = 2 {
                        applicationParentDirectory := applicationParentDirectory . "\"
                    }
                    applicationDirectories.Push(Map(
                        "Parent", applicationParentDirectory,
                        "Root",   rootDirectory,
                        "Path",   A_LoopFileFullPath
                    ))
                    break
                }
            }
        }
    }

    appPathsBaseRegistryKeys := [
        "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\App Paths",
        "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths",
        "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths"
    ]

    uninstallBaseRegistryKeys := [
        "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Uninstall",
        "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall",
        "HKEY_LOCAL_MACHINE\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall"
    ]

    for applicationName, application in applicationRegistry {
        if !application["Whitelisted"] {
            continue
        }

        projectSourcePresent := false
        for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
            if applicationExecutableDirectoryCandidate["Source"] = "Project" {
                projectSourcePresent := true
                break
            }
        }

        dispatchTypes := ["Uninstall", "App Paths", "Reference"]
        if projectSourcePresent || application.Has("Executable Collision") {
            dispatchTypes := ["Reference", "Uninstall", "App Paths"]
        }

        for dispatchType in dispatchTypes {
            if application.Has("Executable Path") {
                break
            }

            for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
                executableDirectory       := applicationExecutableDirectoryCandidate["Directory"]
                executableName            := applicationExecutableDirectoryCandidate["Executable"]
                executableNameNoExtension := unset
                executablePath            := ""
                executableRootDirectory   := applicationExecutableDirectoryCandidate["Root Directory"]
                resolutionMethod          := unset

                if dispatchType != "Reference" {
                    if StrLen(applicationName) < 4 || StrLen(executableName) < 8 {
                        continue
                    }

                    requiredLength := 4
                    applicationNamePartiallyMatchesExecutableNameCondition := false

                    SplitPath(executableName, , , , &executableNameNoExtension)
                    shorterText   := StrLower(applicationName)
                    longerText    := StrLower(executableNameNoExtension)
                    shorterLength := StrLen(shorterText)
                    longerLength  := StrLen(longerText)
                    if shorterLength > longerLength {
                        temporarySwapHolder := shorterText
                        shorterText := longerText
                        longerText  := temporarySwapHolder
                        shorterLength := StrLen(shorterText)
                        longerLength  := StrLen(longerText)
                    }

                    maximumStartIndex := shorterLength - requiredLength + 1
                    Loop maximumStartIndex {
                        substringToSearch := SubStr(shorterText, A_Index, requiredLength)
                        if InStr(longerText, substringToSearch) {
                            applicationNamePartiallyMatchesExecutableNameCondition := true
                            break
                        }
                    }

                    if !applicationNamePartiallyMatchesExecutableNameCondition {
                        continue
                    }
                }

                switch dispatchType {
                    case "App Paths":
                        for appPathsBaseRegistryKey in appPathsBaseRegistryKeys {
                            subkeyPath     := appPathsBaseRegistryKey . "\" . executableName
                            executablePath := ""

                            try {
                                executablePath := RegRead(subkeyPath, "")
                            }

                            if executablePath {
                                if FileExist(executablePath) && GetPathComponents(executablePath)["Filename"] = executableName {
                                    if application.Has("Executable Collision") {
                                        if !InStr(executablePath, applicationName) {
                                            continue
                                        }
                                    }

                                    resolutionMethod := "App Paths"
                                    break
                                }
                            }
                        }
                    case "Reference":
                        for applicationDirectory in applicationDirectories {
                            if executableRootDirectory = applicationDirectory["Root"] {
                                applicationDirectory := StrReplace(applicationDirectory["Parent"] . "\", "\\", "\") . executableDirectory . "\"
                                executablePath       := applicationDirectory . executableName
                                if FileExist(executablePath) {
                                    application["Executable Path"]   := executablePath
                                    application["Resolution Method"] := "Reference"
                                    break 2
                                } else {
                                    application["Application Directory"] := applicationDirectory
                                }
                            }
                        }
                    case "Uninstall":
                        for uninstallBaseRegistryKey in uninstallBaseRegistryKeys {
                            Loop Reg, uninstallBaseRegistryKey, "K" {
                                uninstallSubRegistryKey := A_LoopRegKey . "\" . A_LoopRegName

                                displayName := ""
                                try {
                                    displayName := RegRead(uninstallSubRegistryKey, "DisplayName")
                                }

                                if !displayName || !InStr(displayName, executableNameNoExtension) {
                                    continue
                                }

                                displayIcon := ""
                                try {
                                    displayIcon := RegRead(uninstallSubRegistryKey, "DisplayIcon")
                                }

                                if displayIcon {
                                    executablePath := RegExReplace(displayIcon, ",-?\d+$")
                                    executablePath := StrReplace(executablePath, "/", "\")

                                    if FileExist(executablePath) && (SubStr(StrLower(executablePath), -StrLen(executableName)) = StrLower(executableName)) {
                                        if application.Has("Executable Collision") {
                                            if !InStr(executablePath, applicationName) {
                                                continue
                                            }
                                        }

                                        resolutionMethod := "Uninstall Display Icon"
                                        break 2
                                    }
                                }

                                installLocation := ""
                                try {
                                    installLocation := RegRead(uninstallSubRegistryKey, "InstallLocation")
                                }

                                if installLocation {
                                    executablePath := RTrim(installLocation, "\/")
                                    executablePath := executablePath . "\" . executableName

                                    if FileExist(executablePath) {
                                        if application.Has("Executable Collision") {
                                            if !InStr(executablePath, applicationName) {
                                                continue
                                            }
                                        }

                                        resolutionMethod := "Uninstall Install Location"
                                        break 2
                                    }
                                }
                            }
                        }
                }

                if IsSet(resolutionMethod) {
                    SplitPath(executablePath, , &executableDirectory)

                    requiredLength := 4
                    directoryPartiallyMatchesApplicationName := false

                    shorterText   := StrLower(applicationName)
                    longerText    := StrLower(executableDirectory)
                    shorterLength := StrLen(shorterText)
                    longerLength  := StrLen(longerText)

                    if shorterLength > longerLength {
                        temporarySwapHolder := shorterText
                        shorterText := longerText
                        longerText  := temporarySwapHolder
                        shorterLength := StrLen(shorterText)
                        longerLength  := StrLen(longerText)
                    }

                    maximumStartIndex := shorterLength - requiredLength + 1
                    if maximumStartIndex > 0 {
                        Loop maximumStartIndex {
                            substringToSearch := SubStr(shorterText, A_Index, requiredLength)
                            if InStr(longerText, substringToSearch) {
                                directoryPartiallyMatchesApplicationName := true
                                break
                            }
                        }
                    }

                    if !directoryPartiallyMatchesApplicationName {
                        continue
                    }

                    application["Executable Path"]   := executablePath
                    application["Resolution Method"] := resolutionMethod
                    break 2
                }
            }
        }

        if !application.Has("Executable Path") && application.Has("Application Directory") {
            if application["Application Executable Directory Candidates"].Length != 1 {
                totalDotOccurrencesInDirectoryName := 0
                for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
                    dotCount := StrLen(applicationExecutableDirectoryCandidate["Directory"]) - StrLen(StrReplace(applicationExecutableDirectoryCandidate["Directory"], "."))
                    totalDotOccurrencesInDirectoryName += dotCount
                }

                if totalDotOccurrencesInDirectoryName / application["Application Executable Directory Candidates"].Length >= 2 {
                    for applicationExecutableDirectoryCandidate in application["Application Executable Directory Candidates"] {
                        if InStr(application["Application Directory"], applicationExecutableDirectoryCandidate["Directory"]) {
                            applicationDirectory := application["Application Directory"]
                            executableName       := applicationExecutableDirectoryCandidate["Executable"]

                            directoryNameSegments := StrSplit(applicationDirectory, "\")
                            versionSegmentIndex   := 0

                            for index, directoryNameSegment in directoryNameSegments {
                                if directoryNameSegment = "" {
                                    continue
                                }

                                StrReplace(directoryNameSegment, ".", "", , &dotOccurrencesInDirectoryNameSegment)
                                if dotOccurrencesInDirectoryNameSegment >= 2 {
                                    firstDigitPositionInSegment := RegExMatch(directoryNameSegment, "\d")
                                    if firstDigitPositionInSegment > 0 {
                                        versionSegmentIndex := index
                                        break
                                    }
                                }
                            }

                            if versionSegmentIndex = 0 {
                                continue
                            }

                            relativePathBeforeVersionSegment := ""
                            relativePathAfterVersionSegment  := ""

                            for index, directoryNameSegment in directoryNameSegments {
                                if directoryNameSegment = "" {
                                    continue
                                }

                                if index < versionSegmentIndex {
                                    if relativePathBeforeVersionSegment != "" {
                                        relativePathBeforeVersionSegment .= "\"
                                    }

                                    relativePathBeforeVersionSegment .= directoryNameSegment
                                } else if index > versionSegmentIndex {
                                    if relativePathAfterVersionSegment != "" {
                                        relativePathAfterVersionSegment .= "\"
                                    }

                                    relativePathAfterVersionSegment .= directoryNameSegment
                                }
                            }

                            parentDirectory := ""
                            if relativePathBeforeVersionSegment != "" {
                                parentDirectory := relativePathBeforeVersionSegment . "\"
                            } else {
                                parentDirectory := RegExReplace(applicationDirectory, "[^\\]+\\$", "")
                            }

                            highestVersionKey            := ""
                            highestVersionExecutablePath := ""

                            Loop Files, parentDirectory . "*", "D" {
                                directoryName := A_LoopFileName

                                StrReplace(directoryName, ".", "", , &dotOccurrencesInDirectoryName)
                                if dotOccurrencesInDirectoryName < 2 {
                                    continue
                                }

                                firstDigitPositionInDirectoryName := RegExMatch(directoryName, "\d")
                                if firstDigitPositionInDirectoryName = 0 {
                                    continue
                                }

                                versionText := SubStr(directoryName, firstDigitPositionInDirectoryName)
                                if !RegExMatch(versionText, "^\d+(?:\.\d+)*$") {
                                    continue
                                }

                                versionKey := ""
                                for versionPart in StrSplit(versionText, ".") {
                                    versionKey .= Format("{:06}", Number(versionPart))
                                }

                                executablePath := parentDirectory . directoryName
                                if relativePathAfterVersionSegment != "" {
                                    executablePath .= "\" . relativePathAfterVersionSegment
                                }
                                executablePath .= "\" . executableName

                                if FileExist(executablePath) && (highestVersionKey = "" || StrCompare(versionKey, highestVersionKey) > 0) {
                                    highestVersionKey            := versionKey
                                    highestVersionExecutablePath := executablePath
                                }
                            }

                            if highestVersionExecutablePath != "" {
                                application["Executable Path"]   := highestVersionExecutablePath
                                application["Resolution Method"] := "Reference Multiple Dots"
                                break
                            }
                        }
                    }
                }
            }
        }
    }

    for applicationName, application in applicationRegistry {
        if application.Has("Executable Path") {
            application["Installed"] := true

            if application.Has("Application Directory") {
                application.Delete("Application Directory")
            }

            SplitPath(application["Executable Path"], &executableFilename, &directoryPath)

            if application.Has("Command Line Executable") {
                if FileExist(directoryPath . "\" . application["Command Line Executable"]) {
                    application["Command Line Executable Path"] := directoryPath . "\" . application["Command Line Executable"]
                }
            }

            executableVersion := "N/A"
            try {
                executableVersion := FileGetVersion(application["Executable Path"])
            }

            static SCS_32BIT_BINARY := 0
            static SCS_DOS_BINARY   := 1
            static SCS_WOW_BINARY   := 2
            static SCS_PIF_BINARY   := 3
            static SCS_POSIX_BINARY := 4
            static SCS_OS216_BINARY := 5
            static SCS_64BIT_BINARY := 6

            binaryTypeValue          := 0
            binaryTypeClassification := "N/A"

            if DllCall("Kernel32\GetBinaryTypeW", "Str", application["Executable Path"], "UInt*", &binaryTypeValue, "Int") {
                switch binaryTypeValue {
                    case SCS_32BIT_BINARY:
                        binaryTypeClassification := "32-bit"
                    case SCS_64BIT_BINARY:
                        binaryTypeClassification := "64-bit"
                    case SCS_DOS_BINARY:
                        binaryTypeClassification := "DOS"
                    case SCS_WOW_BINARY:
                        binaryTypeClassification := "Windows 16-bit"
                    case SCS_PIF_BINARY:
                        binaryTypeClassification := "PIF"
                    case SCS_POSIX_BINARY:
                        binaryTypeClassification := "POSIX"
                    case SCS_OS216_BINARY:
                        binaryTypeClassification := "OS/2"
                }
            }

            application["Executable Binary Type"] := binaryTypeClassification
            application["Executable Filename"]    := executableFilename
            application["Executable Hash"]        := GetFileHash(application["Executable Path"], "SHA-256")
            application["Executable Version"]     := executableVersion
        } else {
            application["Installed"] := false
        }
    }

    if applicationRegistry["DaVinci Resolve Studio"]["Installed"] && applicationRegistry["DaVinci Resolve"]["Installed"] {
        if applicationRegistry["DaVinci Resolve Studio"]["Executable Path"] = applicationRegistry["DaVinci Resolve"]["Executable Path"] {
            executableDirectory := GetPathComponents(applicationRegistry["DaVinci Resolve Studio"]["Executable Path"])["Directory"]
            readMeFilePath      := executableDirectory . "Documents\ReadMe.html"

            if FileExist(readMeFilePath) {
                readMeFileContents := ReadFileOnHashMatch(readMeFilePath, GetFileHash(readMeFilePath, "SHA-256"))

                notInstalledApplication := "DaVinci Resolve Studio"
                if InStr(readMeFileContents, "About DaVinci Resolve Studio") {
                    notInstalledApplication := "DaVinci Resolve"
                }

                applicationRegistry[notInstalledApplication].Delete("Executable Binary Type")
                applicationRegistry[notInstalledApplication].Delete("Executable Filename")
                applicationRegistry[notInstalledApplication].Delete("Executable Hash")
                applicationRegistry[notInstalledApplication].Delete("Executable Path")
                applicationRegistry[notInstalledApplication].Delete("Executable Version")
                applicationRegistry[notInstalledApplication].Delete("Resolution Method")

                applicationRegistry[notInstalledApplication]["Installed"] := false
            }
        }
    }

    installedApplicationsWithImageLibraryDataCount := 0
    for applicationName, application in applicationRegistry {
        if application["Installed"] {
            if application.Has("Shared Images") {
                installedApplicationsWithImageLibraryDataCount++
            }
        }
    }

    if installedApplicationsWithImageLibraryDataCount != 0 {
        switch system["Environment"]["Display Resolution"] {
            case "1920x1080":
                switch system["Environment"]["DPI Scale"] {
                    case "100%", "125%", "150%":
                        CreateImagesFromCatalog("Full High Definition")
                }
            case "2560x1440":
                switch system["Environment"]["DPI Scale"] {
                    case "100%", "125%", "150%":
                        CreateImagesFromCatalog("Quad High Definition")
                }
            case "3840x2160":
                switch system["Environment"]["DPI Scale"] {
                    case "100%", "125%", "150%", "175%":
                        CreateImagesFromCatalog("Ultra High Definition")
                }
        }
    }

    applicationExecutableVersionsFileHash := GetFileHash(system["Paths"]["Application Executable Versions"], "SHA-256")
    applicationExecutableVersionsContent  := ReadFileOnHashMatch(system["Paths"]["Application Executable Versions"], applicationExecutableVersionsFileHash)
    applicationExecutableVersionsMapping  := ParseDelimitedRowsToArrayOfMaps(applicationExecutableVersionsContent)

    installedApplications := []
    for applicationName, application in applicationRegistry {
        if application["Installed"] {
            for applicationExecutableVersion in applicationExecutableVersionsMapping {
                if applicationName = applicationExecutableVersion["Name"] {
                    if application["Executable Hash"] = applicationExecutableVersion["Executable Hash"] {
                        application["Executable Version"] := applicationExecutableVersion["Executable Version"]
                    }
                }
            }

            switch applicationName {
                case "Cura":
                    if application["Executable Version"] = "N/A" {
                        SplitPath(application["Executable Path"], , &directoryName)
                        if RegExMatch(directoryName, "i)UltiMaker Cura ([\d\.]+)", &versionMatch) {
                            application["Executable Version"] := versionMatch[1]
                        }
                    }
                case "CyberChef":
                    if application["Executable Version"] = "N/A" {
                        filename := GetPathComponents(application["Executable Path"])["Filename"]
                        if RegExMatch(filename, "_v(\d+\.\d+(?:\.\d+)*)", &versionMatch) {
                            application["Executable Version"] := versionMatch[1]
                        }
                    }
                case "Excel":
                    application["Environment"] := Map(
                        "Computer Name",        system["Environment"]["Computer Name"],
                        "Display Language",     system["Environment"]["Display Language"],
                        "Display Resolution",   system["Environment"]["Display Resolution"],
                        "DPI Scale",            system["Environment"]["DPI Scale"],
                        "Excel Version",        application["Executable Version"],
                        "Input Language",       system["Environment"]["Input Language"],
                        "Keyboard Layout",      system["Environment"]["Keyboard Layout"],
                        "Operating System",     system["Environment"]["Operating System"]["Full Name"],
                        "Regional Format",      system["Environment"]["Regional Format"],
                        "Time Zone Key Name",   system["Environment"]["Time Zone"]["Key Name"],
                        "Time Zone UTC Offset", system["Environment"]["Time Zone"]["UTC Offset"],
                        "Username",             system["Environment"]["Username"]
                    )

                    excelInternationalFileHash := "f22a6b4c3a81f479bb7844429d5effff494023ae29fdd414bed848d54143f0f0"
                    excelInternationalContent  := ReadFileOnHashMatch(system["Paths"]["Excel International"], excelInternationalFileHash)
                    application["International Constants"] := ParseDelimitedRowsToArrayOfMaps(excelInternationalContent)
                    application["International Constants"] := ConvertValueForKeyInArrayOfMapsToInteger("Value", application["International Constants"])

                    excelDefaultCellStylesFileHash := GetFileHash(system["Paths"]["Excel Default Cell Styles"], "SHA-256")
                    excelDefaultCellStylesContent  := ReadFileOnHashMatch(system["Paths"]["Excel Default Cell Styles"], excelDefaultCellStylesFileHash)
                    excelDefaultCellStylesMappings := ParseDelimitedRowsToArrayOfMaps(excelDefaultCellStylesContent)
                    excelDefaultCellStylesMappings := ConvertValueForKeyInArrayOfMapsToInteger("User Interface Language Code Identifier", excelDefaultCellStylesMappings)

                    excelApplication := StartOfficeApplication("Excel")
                    excelWorkbook    := excelApplication.ActiveWorkbook
                    excelWorksheet   := excelWorkbook.ActiveSheet

                    excelMainWindowSearchResults := SearchForWindow("ahk_exe " . application["Executable Filename"] . " ahk_class XLMAIN", 60)
                    ActivateWindow(excelMainWindowSearchResults, true)

                    application["Personal Macro Workbook"] := excelApplication.StartupPath . "\PERSONAL.XLSB"
                    if !FileExist(application["Personal Macro Workbook"]) {
                        KeyboardShortcut("ALT", "Q") ; Microsoft Search
                        Sleep(excelMediumDelay)
                        PasteText("Record Macro")
                        Sleep(excelMediumDelay)
                        SendInput("{Down}") ; Record Macro: Select
                        Sleep(excelShortDelay)
                        SendInput("{Enter}") ; Record Macro: Apply
                        excelRecordMacroWindowSearchResults := SearchForWindow("Record Macro ahk_exe " . application["Executable Filename"], 60)
                        ActivateWindow(excelRecordMacroWindowSearchResults)
                        SendInput("{Tab}") ; Shortcut key:
                        Sleep(excelShortDelay)
                        SendInput("{Tab}") ; Store macro in:
                        Sleep(excelShortDelay)
                        SendInput("{Up}") ; Activate list
                        Sleep(excelShortDelay)
                        SendInput("{Up}") ; This Workbook -> New Workbook
                        Sleep(excelShortDelay)
                        SendInput("{Up}") ; New Workbook -> Personal Macro Workbook
                        Sleep(excelShortDelay)
                        SendInput("{Enter}") ; Apply
                        Sleep(excelShortDelay)
                        SendInput("{Tab}") ; Description:
                        Sleep(excelShortDelay)
                        SendInput("{Tab}") ; OK
                        Sleep(excelShortDelay)
                        SendInput("{Enter}") ; OK: Apply
                        Sleep(excelMediumDelay)
                        ActivateWindow(excelMainWindowSearchResults)
                        KeyboardShortcut("ALT", "Q") ; Microsoft Search
                        Sleep(excelMediumDelay)
                        PasteText("Record Macro")
                        Sleep(excelMediumDelay)
                        SendInput("{Down}") ; Record Macro: Select
                        Sleep(excelShortDelay)
                        SendInput("{Enter}") ; Record Macro: Stop Recording
                        Sleep(excelShortDelay)
                        KeyboardShortcut("ALT", "F11") ; Open the Visual Basic editor.
                        visualBasicEditorWindowSearchResults := SearchForWindow("ahk_exe " . application["Executable Filename"] . " ahk_class wndclass_desked_gsk", 60, "Failed to open the Visual Basic editor via ALT+F11 in Excel.")
                        ActivateWindow(visualBasicEditorWindowSearchResults)
                        Sleep(excelShortDelay)
                        KeyboardShortcut("CTRL", "R") ; Project Explorer
                        Sleep(excelShortDelay)
                        SendInput("{Down}") ; Sheet1 (Sheet1) -> ThisWorkbook
                        Sleep(excelShortDelay)
                        SendInput("{Down}") ; ThisWorkbook -> VBAProject (PERSONAL.XLSB)
                        Sleep(excelShortDelay)
                        SendInput("{Right}") ; VBAProject (PERSONAL.XLSB): Expand
                        Sleep(excelShortDelay)
                        SendInput("{Down}") ; Microsoft Excel Objects
                        Sleep(excelShortDelay)
                        SendInput("{Down}") ; Modules
                        Sleep(excelShortDelay)
                        SendInput("{Right}") ; Modules: Expand
                        Sleep(excelShortDelay)
                        SendInput("{Down}") ; Module1
                        Sleep(excelShortDelay)
                        SendInput("{Enter}") ; Module1: Open
                        Sleep(excelShortDelay)
                        PasteText("Sub Macro()" . "`r`n`r`n" . "End Sub", "'")

                        Loop excelApplication.Workbooks.Count {
                            currentWorkbook := excelApplication.Workbooks.Item(A_Index)
                            if application["Personal Macro Workbook"] = currentWorkbook.FullName {
                                currentWorkbook.Save()
                                break
                            }
                        }

                        Sleep(excelTinyDelay)
                        KeyboardShortcut("ALT", "Q") ; Close and Return to Microsoft Excel
                        Sleep(excelShortDelay)
                    }

                    excelMacroCode := "Sub Run()" . newLine . '    Range("A1").Value = "Cell"' . newLine . "End Sub"
                    OpenVisualBasicEditorAndRunCode(excelApplication, excelMacroCode)
                    Sleep(excelTinyDelay + excelTinyDelay)

                    if excelWorksheet.Range("A1").Value != "Cell" {
                        LogOperationFailed(operationTrace, A_LineNumber, "Failed to execute Excel Macro Code.")
                    }

                    application["Cell Styles VBA"]   := ""
                    application["Directories VBA"]   := ""
                    application["Environment VBA"]   := ""
                    application["International VBA"] := ""

                    application["Environment"]["User Interface Language Code Identifier"] := excelApplication.LanguageSettings.LanguageID(2)
                    application["Default Cell Styles"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(excelDefaultCellStylesMappings, "User Interface Language Code Identifier", application["Environment"]["User Interface Language Code Identifier"])
                    application["Default Cell Styles"].Delete("User Interface Language Code Identifier")

                    application["International"] := Map()
                    for international in application["International Constants"] {
                        application["International"][international["Label"]] := excelApplication.International[international["Value"]]
                    }

                    for settingName, value in application["International"] {
                        if Type(value) = "Float" {
                            application["International"][settingName] := Round(value)
                        }
                    }

                    for cellStyle, value in applicationRegistry["Excel"]["Default Cell Styles"] {
                        application["Cell Styles VBA"] := application["Cell Styles VBA"] . '    cellStyles("' . cellStyle . '") = ' . ConvertStringToVbaStringExpression(value) . newLine
                    }

                    for environment, value in application["Environment"] {
                        if Type(value) = "Integer" {
                            application["Environment VBA"] := application["Environment VBA"] . '    environment("' . environment . '") = ' . value . "#"
                        } else {
                            application["Environment VBA"] := application["Environment VBA"] . '    environment("' . environment . '") = ' . ConvertStringToVbaStringExpression(value)
                        }

                        application["Environment VBA"] := application["Environment VBA"] . newLine
                    }

                    for settingName, value in applicationRegistry["Excel"]["International"] {
                        if Type(value) = "Integer" {
                            switch settingName {
                                case "Country Code", "Country Setting", "Currency Digits", "Currency Negative", "Noncurrency Digits", "Date Order", "Month Name Chars", "Weekday Name Chars":
                                    application["International VBA"] := application["International VBA"] . '    international("' . settingName . '") = ' . value
                                default:
                                    application["International VBA"] := application["International VBA"] . '    international("' . settingName . '") = ' . "CBool(" . value . ")"
                            }
                        } else {
                            application["International VBA"] := application["International VBA"] . '    international("' . settingName . '") = ' . ConvertStringToVbaStringExpression(value)
                        }

                        application["International VBA"] := application["International VBA"] . newLine
                    }

                    for name, directoryPath in system["Directories"] {
                        application["Directories VBA"] := application["Directories VBA"] . '    directories("' . name . '") = ' . ConvertStringToVbaStringExpression(directoryPath) . newLine
                    }

                    excelApplication.DisplayAlerts := false
                    excelWorkbook.Close(false)
                    excelApplication.Quit()

                    excelWorksheet   := 0
                    excelWorkbook    := 0
                    excelApplication := 0
                    ProcessWaitClose(applicationRegistry["Excel"]["Process Identifier"], secondsToWaitForExcelToClose)
                case "SoapUI":
                    if application["Executable Version"] = "N/A" {
                        if RegExMatch(application["Executable Filename"], "i)SoapUI-(\d+\.\d+(?:\.\d+)*)\.exe$", &versionMatch) {
                            application["Executable Version"] := versionMatch[1]
                        }
                    }
                case "Word":
                    application["Environment"] := Map(
                        "Color Mode",           system["Environment"]["Color Mode"],
                        "Computer Name",        system["Environment"]["Computer Name"],
                        "Display Language",     system["Environment"]["Display Language"],
                        "Display Resolution",   system["Environment"]["Display Resolution"],
                        "DPI Scale",            system["Environment"]["DPI Scale"],
                        "Input Language",       system["Environment"]["Input Language"],
                        "Keyboard Layout",      system["Environment"]["Keyboard Layout"],
                        "Operating System",     system["Environment"]["Operating System"]["Full Name"],
                        "QPC Frequency",        system["Environment"]["QPC Frequency"],
                        "Regional Format",      system["Environment"]["Regional Format"],
                        "Time Zone Key Name",   system["Environment"]["Time Zone"]["Key Name"],
                        "Time Zone UTC Offset", system["Environment"]["Time Zone"]["UTC Offset"],
                        "Username",             system["Environment"]["Username"],
                        "Word Version",         application["Executable Version"]
                    )

                    wordInternationalFileHash := "d586eccccd709b85ebabbcd09a339a828fc46945df05e680c6ca52403dae8755"
                    wordInternationalContent  := ReadFileOnHashMatch(system["Paths"]["Word International"], wordInternationalFileHash)
                    application["International Constants"] := ParseDelimitedRowsToArrayOfMaps(wordInternationalContent)
                    application["International Constants"] := ConvertValueForKeyInArrayOfMapsToInteger("Value", application["International Constants"])

                    wordBuiltInStyleEnumerationsFileHash  := "4ac373c7f0bc8cf725e55453e0c20ccea9076d1fc9321e9841243bac06e6a1e3"
                    wordBuiltInStyleEnumerationsContent   := ReadFileOnHashMatch(system["Paths"]["Word Built-In Style Enumerations"], wordBuiltInStyleEnumerationsFileHash)
                    wordBuiltInStyleEnumerationsConstants := ParseDelimitedRowsToArrayOfMaps(wordBuiltInStyleEnumerationsContent)
                    wordBuiltInStyleEnumerationsConstants := ConvertValueForKeyInArrayOfMapsToInteger("Value", wordBuiltInStyleEnumerationsConstants)

                    wordApplication := StartOfficeApplication("Word")
                    wordDocument    := wordApplication.ActiveDocument

                    application["Environment"]["User Interface Language Code Identifier"] := wordApplication.LanguageSettings.LanguageID(2)

                    application["Environment VBA"] := ""
                    for environment, value in application["Environment"] {
                        if Type(value) = "Integer" {
                            application["Environment VBA"] := application["Environment VBA"] . '    environment("' . environment . '") = ' . value . "#"
                        } else {
                            application["Environment VBA"] := application["Environment VBA"] . '    environment("' . environment . '") = ' . ConvertStringToVbaStringExpression(value)
                        }

                        application["Environment VBA"] := application["Environment VBA"] . newLine
                    }

                    application["International"] := Map()
                    for international in application["International Constants"] {
                        application["International"][international["Label"]] := wordApplication.International[international["Value"]]
                    }

                    for international, value in application["International"] {
                        if Type(value) = "Float" {
                            application["International"][international] := Round(value)
                        }
                    }

                    application["Styles VBA"] := ""
                    for wordBuiltInStyleEnumeration in wordBuiltInStyleEnumerationsConstants {
                        styleName := wordDocument.Styles.Item(wordBuiltInStyleEnumeration["Value"]).NameLocal

                        application["Styles VBA"] := application["Styles VBA"] . '    styles("' . wordBuiltInStyleEnumeration["Name"] . '") = ' . ConvertStringToVbaStringExpression(styleName) . newLine
                    }

                    wordApplication.DisplayAlerts := false
                    wordApplication.Quit(false)
                    wordDocument    := 0
                    wordApplication := 0
            }

            configuration := application["Counter"] . "|" . RegisterSymbol(application["Executable Path"], "Value") . "|" . RegisterSymbol(EncodeSha256HexToBase(application["Executable Hash"], 86), "Value") . "|" .
                RegisterSymbol(application["Executable Version"], "Value") . "|" . RegisterSymbol(application["Executable Binary Type"], "Value") . "|" . RegisterSymbol(application["Resolution Method"], "Value")
            installedApplications.Push(configuration)
        }
    }

    if logToExecutionLog {
        BatchAppendLog("Execution Log", installedApplications)
    }

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Shared                       ;
; **************************** ;

CloseApplication(applicationName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("applicationName As String [Constraint: Application Name]", methodName, A_LineFile, A_LineNumber + 5, Map(
            "Tiny Delay", Map("Default", 64, "Floor", 16, "Ceiling", 256, "Delta", 32),
            "Timeout", Map("Default", 10, "Floor", 1, "Ceiling", 120)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [applicationName], "Close Application")
    overlayValue   := "Close Application (" . applicationName . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    settings := methodRegistry[methodName]["Settings"]

    tinyDelay := settings["Tiny Delay"]["Value"]
    timeout := settings["Timeout"]["Value"]

    executableName := applicationRegistry[applicationName]["Executable Filename"]

    if applicationRegistry[applicationName].Has("Process Identifier") {
        applicationRegistry[applicationName].Delete("Process Identifier")
    }

    if !ProcessExist(executableName) {
        LogOperationSkipped(operationTrace)
        return
    }

    Sleep(tinyDelay)

    if !ProcessExist(executableName) {
        LogOperationSkipped(operationTrace)
        return
    }

    ProcessClose(executableName)

    if ProcessWaitClose(executableName, timeout) {
        LogOperationFailed(operationTrace, A_LineNumber, "Process did not close within the timeout of " . timeout . " seconds.")
    }

    LogOperationCompleted(operationTrace)
}

StartOfficeApplication(applicationName, filePath := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        applicationNameWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}", "{7}", "{8}"', "Access", "Excel", "Outlook", "PowerPoint", "Project", "Publisher", "Visio", "Word")
        RegisterMethod("applicationName As String [Whitelist: " . applicationNameWhitelist . "], filePath As String [Optional] [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 7, Map(
            "Max Attempts", Map("Default", 4, "Floor", 1, "Ceiling", 16),
            "Tiny Delay", Map("Default", 32, "Floor", 16, "Ceiling", 128),
            "Long Delay", Map("Default", 1280, "Floor", 640, "Ceiling", 5120),
            "Window Timeout in Seconds", Map("Default", 2, "Floor", 1, "Ceiling", 8)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [applicationName, filePath])

    global applicationRegistry

    settings := methodRegistry[methodName]["Settings"]

    maxAttempts            := settings["Max Attempts"]["Value"]
    tinyDelay              := settings["Tiny Delay"]["Value"]
    longDelay              := settings["Long Delay"]["Value"]
    windowTimeoutInSeconds := settings["Window Timeout in Seconds"]["Value"]

    switch applicationName {
        case "Access", "Excel", "Outlook", "PowerPoint", "Project", "Publisher", "Visio", "Word":
            if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
                LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
            }
        default:
            LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not supported.")
    }

    if ProcessExist(applicationRegistry[applicationName]["Executable Filename"]) {
        CloseApplication(applicationName)
    }

    static programmaticIdentifiers := Map(
        "Access",     "Access.Application",
        "Excel",      "Excel.Application",
        "Outlook",    "Outlook.Application",
        "PowerPoint", "PowerPoint.Application",
        "Project",    "MSProject.Application",
        "Publisher",  "Publisher.Application",
        "Visio",      "Visio.Application",
        "Word",       "Word.Application"
    )

    attempts          := 0
    officeApplication := unset

    while attempts < maxAttempts {
        attempts++

        try {
            officeApplication := ComObject(programmaticIdentifiers[applicationName])
            break
        } catch as failedToStartOfficeApplicationError {
            if attempts = maxAttempts {
                LogOperationFailed(operationTrace, failedToStartOfficeApplicationError.Line, failedToStartOfficeApplicationError.Message)
            }

            Sleep(longDelay)
        }
    }

    switch applicationName {
        case "Access":
            if filePath = "" {
                LogOperationFailed(operationTrace, A_LineNumber, "Can't create new database for Access, an existing one must be provided via filePath.")
            }

            try {
                officeApplication.OpenCurrentDatabase(filePath)
            } catch as failedToOpenAccessDatabaseError {
                LogOperationFailed(operationTrace, failedToOpenAccessDatabaseError.Line, failedToOpenAccessDatabaseError.Message)
            }
        case "Excel":
            try {
                if filePath = "" {
                    officeApplication.Workbooks.Add()
                } else {
                    officeApplication.Workbooks.Open(filePath, 0)
                }
            } catch as failedToAddOrOpenExcelWorkbookError {
                LogOperationFailed(operationTrace, failedToAddOrOpenExcelWorkbookError.Line, failedToAddOrOpenExcelWorkbookError.Message)
            }
        case "Outlook":
            if filePath != "" {
                LogOperationFailed(operationTrace, A_LineNumber, "Can't start Outlook by opening an e-mail, must start without a filePath.")
            }

            try {
                outlookNameSpace   := officeApplication.GetNamespace("MAPI")
                outlookInboxFolder := outlookNameSpace.GetDefaultFolder(6)

                if !officeApplication.ActiveExplorer {
                    outlookInboxFolder.Display()
                }
            } catch as failedToDisplayOutlookExplorerError {
                LogOperationFailed(operationTrace, failedToDisplayOutlookExplorerError.Line, failedToDisplayOutlookExplorerError.Message)
            }
        case "PowerPoint":
            try {
                if filePath = "" {
                    officeApplication.Presentations.Add()
                } else {
                    officeApplication.Presentations.Open(filePath)
                }
            } catch as failedToAddOrOpenPowerPointPresentationError {
                LogOperationFailed(operationTrace, failedToAddOrOpenPowerPointPresentationError.Line, failedToAddOrOpenPowerPointPresentationError.Message)
            }
        case "Project":
            try {
                if filePath = "" {
                    officeApplication.FileNew()
                } else {
                    officeApplication.FileOpen(filePath)
                }
            } catch as failedToAddOrOpenProjectFileError {
                LogOperationFailed(operationTrace, failedToAddOrOpenProjectFileError.Line, failedToAddOrOpenProjectFileError.Message)
            }
        case "Publisher":
            try {
                if filePath = "" {
                    officeApplication.NewDocument()
                } else {
                    officeApplication.Open(filePath, false)
                }
            } catch as failedToAddOrOpenPublisherPublicationError {
                LogOperationFailed(operationTrace, failedToAddOrOpenPublisherPublicationError.Line, failedToAddOrOpenPublisherPublicationError.Message)
            }
        case "Visio":
            try {
                if filePath = "" {
                    officeApplication.Documents.Add("")
                } else {
                    officeApplication.Documents.Open(filePath)
                }
            } catch as failedToAddOrOpenVisioDocumentError {
                LogOperationFailed(operationTrace, failedToAddOrOpenVisioDocumentError.Line, failedToAddOrOpenVisioDocumentError.Message)
            }
        case "Word":
            try {
                if filePath = "" {
                    officeApplication.Documents.Add()
                } else {
                    officeApplication.Documents.Open(filePath, 0)
                }
            } catch as failedToAddOrOpenWordDocumentError {
                LogOperationFailed(operationTrace, failedToAddOrOpenWordDocumentError.Line, failedToAddOrOpenWordDocumentError.Message)
            }
    }

    if applicationName = "Publisher" {
        officeApplication.ActiveWindow.Visible := true
    } else if applicationName != "Outlook" {
        officeApplication.Visible := true
    }

    officeWindowHandle       := 0
    windowWaitStartTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")

    while !officeWindowHandle {
        if DllCall("Kernel32\GetTickCount64", "UInt64") - windowWaitStartTickCount > windowTimeoutInSeconds * 1000 {
            LogOperationFailed(operationTrace, A_LineNumber, applicationName . " window handle stayed at 0.")
        }

        try {
            switch applicationName {
                case "Access":
                    officeWindowHandle := officeApplication.hWndAccessApp()
                case "Excel":
                    officeWindowHandle := officeApplication.Hwnd
                case "Outlook":
                    officeWindowHandleSearch := SearchForWindow("ahk_class rctrl_renwnd32 ahk_exe " . applicationRegistry[applicationName]["Executable Filename"], 1)
                    if officeWindowHandleSearch.Has("Window Handle") {
                        officeWindowHandle := officeWindowHandleSearch["Window Handle"]
                    }
                case "Visio":
                    officeWindowHandle := officeApplication.WindowHandle32
                case "PowerPoint":
                    officeWindowHandleSearch := SearchForWindow("ahk_class PPTFrameClass ahk_exe " . applicationRegistry[applicationName]["Executable Filename"], 1)
                    if officeWindowHandleSearch.Has("Window Handle") {
                        officeWindowHandle := officeWindowHandleSearch["Window Handle"]
                    }
                case "Project":
                    officeWindowHandleSearch := SearchForWindow("ahk_class JWinproj-WhimperMainClass ahk_exe " . applicationRegistry[applicationName]["Executable Filename"], 1)
                    if officeWindowHandleSearch.Has("Window Handle") {
                        officeWindowHandle := officeWindowHandleSearch["Window Handle"]
                    }
                case "Publisher":
                    officeWindowHandle := officeApplication.ActiveWindow.Hwnd
                case "Word":
                    officeWindowHandle := officeApplication.ActiveWindow.Hwnd
            }
        }

        Sleep(tinyDelay)
    }

    if !WinWait("ahk_id " . officeWindowHandle, , windowTimeoutInSeconds) {
        LogOperationFailed(operationTrace, A_LineNumber, applicationName . " window was not available to AutoHotkey within the timeout.")
    }

    applicationRegistry[applicationName]["Process Identifier"] := WinGetPID("ahk_id " . officeWindowHandle)

    return officeApplication
}

; **************************** ;
; Excel                        ;
; **************************** ;

ExcelStartingRun(documentName, saveDirectory, code, spreadsheetOperationsTemplate, displayName := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("documentName As String [Constraint: Filename], saveDirectory As String [Constraint: Directory], code As String, spreadsheetOperationsTemplate As Map, displayName As String [Optional]", methodName, A_LineFile, A_LineNumber + 4, Map(
            "Seconds to Wait for Excel to Close", Map("Default", 8, "Floor", 1, "Ceiling", 60)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [documentName, saveDirectory, code, spreadsheetOperationsTemplate, displayName], "Excel Starting Run")
    overlayValue   := (displayName = "" ? documentName : displayName) . " Excel Starting Run"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    settings := methodRegistry[methodName]["Settings"]

    secondsToWaitForExcelToClose := settings["Seconds to Wait for Excel to Close"]["Value"]

    applicationName := "Excel"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    excelFilePath    := SearchForUniqueFileInDirectory(documentName, saveDirectory, "xlsx")
    sentinelFilePath := SearchForUniqueFileInDirectory(documentName . " (Sentinel)", saveDirectory, "txt")

    if excelFilePath != "" && sentinelFilePath != "" {
        try {
            FileDelete(excelFilePath)
        } catch as excelFileDeleteFailedError {
            LogOperationFailed(operationTrace, excelFileDeleteFailedError.Line, excelFileDeleteFailedError.Message)
        }

        try {
            FileDelete(sentinelFilePath)
        } catch as sentinelFileDeleteFailedError {
            LogOperationFailed(operationTrace, sentinelFileDeleteFailedError.Line, sentinelFileDeleteFailedError.Message)
        }

        excelFilePath := ""
    } else if excelFilePath = "" && sentinelFilePath != "" {
        try {
            FileDelete(sentinelFilePath)
        } catch as sentinelFileDeleteFailedError {
            LogOperationFailed(operationTrace, sentinelFileDeleteFailedError.Line, sentinelFileDeleteFailedError.Message)
        }
    }

    if excelFilePath != "" {
        LogOperationSkipped(operationTrace)
        return
    }

    sentinelFilePath := saveDirectory . documentName . " (Sentinel)" . ".txt"

    try {
        sentinelFileHandle := FileOpen(sentinelFilePath, "w", "UTF-8-RAW")
        sentinelFileHandle.Write(system["Runtime"]["Run Identifier"])
        sentinelFileHandle.Close()
    } catch as sentinelFileWriteError {
        LogOperationFailed(operationTrace, sentinelFileWriteError.Line, sentinelFileWriteError.Message)
    }

    excelApplication  := StartOfficeApplication("Excel")
    combinedExcelCode := CombineExcelCode(code, spreadsheetOperationsTemplate, excelApplication)

    OpenVisualBasicEditorAndRunCode(excelApplication, combinedExcelCode)
    waitForExcelToCloseResults := WaitForExcelToClose()
    if !waitForExcelToCloseResults["Success"] {
        LogOperationFailed(operationTrace, A_LineNumber - 2, waitForExcelToCloseResults["Error Message"])
    }
    try {
        excelApplication := 0
    }
    ProcessWaitClose(applicationRegistry["Excel"]["Process Identifier"], secondsToWaitForExcelToClose)

    try {
        FileDelete(sentinelFilePath)
    } catch as sentinelFileDeleteFailedError {
        LogOperationFailed(operationTrace, sentinelFileDeleteFailedError.Line, sentinelFileDeleteFailedError.Message)
    }

    LogOperationCompleted(operationTrace)
}

ExcelExtensionRun(documentName, saveDirectory, code, spreadsheetOperationsTemplate, displayName := "", foundationCheckpointsCondition := "", augmentationCheckpointsCondition := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("documentName As String [Constraint: Filename], saveDirectory As String [Constraint: Directory], code As String, spreadsheetOperationsTemplate As Map, displayName As String [Optional], " .
            "foundationCheckpointsCondition As String [Optional], augmentationCheckpointsCondition As String [Optional]", methodName, A_LineFile, A_LineNumber + 6, Map(
                "Max Attempts", Map("Default", 4, "Floor", 1, "Ceiling", 16, "Delta", 1),
                "Medium Delay", Map("Default", 1024, "Floor", 256, "Ceiling", 4096),
                "Seconds to Wait for Excel to Close", Map("Default", 8, "Floor", 1, "Ceiling", 60)
            ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"),
        [documentName, saveDirectory, code, spreadsheetOperationsTemplate, displayName, foundationCheckpointsCondition, augmentationCheckpointsCondition], "Excel Extension Run")
    overlayValue   := (displayName = "" ? documentName : displayName) . " Excel Extension Run"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    applicationName := "Excel"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    maxAttempts := settings["Max Attempts"]["Value"]
    mediumDelay := settings["Medium Delay"]["Value"]
    secondsToWaitForExcelToClose := settings["Seconds to Wait for Excel to Close"]["Value"]

    excelFilePath := SearchForUniqueFileInDirectory(documentName, saveDirectory, "xlsx")
    if excelFilePath = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Unable to find Excel document in save directory.")
    }

    attempts           := 0
    excelApplication   := unset
    combinedExcelCode  := unset
    aboutWorksheet     := unset
    aboutValues        := unset
    documentHashBefore := unset
    documentHashAfter  := unset

    foundationConditionParts := unset
    foundationMatchedIndex   := unset
    foundationBuiltPrefix    := unset
    augmentationConditionParts := unset
    augmentationMatchedIndex   := unset
    augmentationBuiltPrefix    := unset

    while attempts < maxAttempts {
        attempts++

        excelApplication := StartOfficeApplication("Excel", excelFilePath)

        if attempts = 1 {
            combinedExcelCode := CombineExcelCode(code, spreadsheetOperationsTemplate, excelApplication)

            for worksheet in excelApplication.ActiveWorkbook.Worksheets {
                if worksheet.Name = "About" {
                    aboutWorksheet := excelApplication.ActiveWorkbook.Worksheets("About")
                    aboutValues    := Map(
                        "FoundationCheckpoints",   "A3",
                        "AugmentationCheckpoints", "A4"
                    )

                    for fieldName, cellAddress in aboutValues {
                        aboutValues[fieldName] := aboutWorksheet.Range(cellAddress).Value
                    }

                    aboutValues["FoundationCheckpoints"]   := SubStr(aboutValues["FoundationCheckpoints"], InStr(aboutValues["FoundationCheckpoints"], ":") + 2)
                    aboutValues["AugmentationCheckpoints"] := SubStr(aboutValues["AugmentationCheckpoints"], InStr(aboutValues["AugmentationCheckpoints"], ":") + 2)
                    break
                }
            }

            if !IsSet(aboutWorksheet) && (foundationCheckpointsCondition != "" || augmentationCheckpointsCondition != "") {
                LogOperationFailed(operationTrace, A_LineNumber, 'Worksheet "About" not found which is required when checkpoint conditions are specified.')
            }

            if foundationCheckpointsCondition = "" && augmentationCheckpointsCondition != "" {
                LogOperationFailed(operationTrace, A_LineNumber, "Augmentation Checkpoints conditions require Foundation Checkpoints conditions.")
            }

            aboutWorksheet := unset

            if foundationCheckpointsCondition != "" {
                foundationConditionParts := StrSplit(foundationCheckpointsCondition, ", ")
                foundationMatchedIndex   := 0
                foundationBuiltPrefix    := ""

                for index, currentPart in foundationConditionParts {
                    if foundationBuiltPrefix = "" {
                        foundationBuiltPrefix := currentPart
                    } else {
                        foundationBuiltPrefix .= ", " . currentPart
                    }

                    if aboutValues["FoundationCheckpoints"] = foundationBuiltPrefix . "." {
                        foundationMatchedIndex := index
                        break
                    }
                }
            }

            if augmentationCheckpointsCondition != "" {
                augmentationConditionParts := StrSplit(augmentationCheckpointsCondition, ", ")
                augmentationMatchedIndex   := 0
                augmentationBuiltPrefix    := ""

                for index, currentPart in augmentationConditionParts {
                    if augmentationBuiltPrefix = "" {
                        augmentationBuiltPrefix := currentPart
                    } else {
                        augmentationBuiltPrefix .= ", " . currentPart
                    }

                    if aboutValues["AugmentationCheckpoints"] = augmentationBuiltPrefix . "." {
                        augmentationMatchedIndex := index
                        break
                    }
                }
            }
        }

        if (foundationCheckpointsCondition != "" && foundationMatchedIndex = 0) || (augmentationCheckpointsCondition != "" && augmentationMatchedIndex = 0) {
            activeWorkbook := excelApplication.ActiveWorkbook
            activeWorkbook.Close(false)
            excelApplication.DisplayAlerts := false
            excelApplication.Quit()

            try {
                activeWorkbook   := 0
                excelApplication := 0
            }

            Sleep(mediumDelay)

            LogOperationSkipped(operationTrace)
            break
        }

        if attempts = 1 {
            documentHashBefore := GetFileHash(excelFilePath, "SHA-256")
        }

        OpenVisualBasicEditorAndRunCode(excelApplication, combinedExcelCode)
        waitForExcelToCloseResults := WaitForExcelToClose()
        if !waitForExcelToCloseResults["Success"] {
            LogOperationFailed(operationTrace, A_LineNumber - 2, waitForExcelToCloseResults["Error Message"])
        }
        try {
            excelApplication := 0
        }
        ProcessWaitClose(applicationRegistry["Excel"]["Process Identifier"], secondsToWaitForExcelToClose)
        documentHashAfter := GetFileHash(excelFilePath, "SHA-256")

        if documentHashBefore != documentHashAfter {
            LogOperationCompleted(operationTrace)
            break
        }

        if attempts = maxAttempts {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to open Excel document and run code in " . maxAttempts . " attempts.")
        }
    }
}

OpenVisualBasicEditorAndRunCode(excelApplication, code) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("excelApplication As Object [Constraint: COM Object], code As String", methodName, A_LineFile, A_LineNumber + 6, Map(
            "Max Attempts", Map("Default", 4, "Floor", 1, "Ceiling", 16, "Delta", 1),
            "Tiny Delay", Map("Default", 64, "Floor", 16, "Ceiling", 192, "Delta", 32),
            "Short Delay", Map("Default", 384, "Floor", 128, "Ceiling", 1280, "Delta", 64)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [excelApplication, code], "Open Visual Basic Editor and Run Code")
    overlayValue   := "Open Visual Basic Editor and Run Code (Length: " . StrLen(code) . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    applicationName := "Excel"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    maxAttempts := settings["Max Attempts"]["Value"]
    tinyDelay   := settings["Tiny Delay"]["Value"]
    shortDelay  := settings["Short Delay"]["Value"]

    attempts          := 0
    loopWasSuccessful := false

    excelApplication.Workbooks.Open(applicationRegistry["Excel"]["Personal Macro Workbook"])

    excelMainWindowSearchResults := SearchForWindow("ahk_exe " . applicationRegistry["Excel"]["Executable Filename"] . " ahk_class XLMAIN", 60)
    ActivateWindow(excelMainWindowSearchResults)
    excelApplication.DisplayAlerts := false

    activeWorkbook := unset
    for workbook in excelApplication.Workbooks {
        if workbook.Name = "PERSONAL.XLSB" {
            continue
        }

        activeWorkbook := workbook

        break
    }

    originalSheets := []
    for sheet in activeWorkbook.Sheets {
        originalSheets.Push(sheet.Name)
    }

    while attempts < maxAttempts {
        attempts++

        if attempts >= 2 {
            tinyDelay  := tinyDelay + (attempts * methodRegistry[methodName]["Settings"]["Tiny Delay"]["Delta"])
            shortDelay := shortDelay + (attempts * methodRegistry[methodName]["Settings"]["Short Delay"]["Delta"])

            operationTrace["Context"] := "Failed on attempt " . attempts . " of " . maxAttempts . ". Tiny delay was " . tinyDelay . " milliseconds. Short delay was " . shortDelay . " milliseconds."

            IncreaseMethodSetting("KeyboardShortcut", "Tiny Delay")
        }

        KeyboardShortcut("ALT", "F11") ; Open the Visual Basic editor.

        sheetsBoundForDeletion := []
        for sheet in activeWorkbook.Sheets {
            isOriginalSheet := false

            for originalSheet in originalSheets {
                if originalSheet = sheet.Name {
                    isOriginalSheet := true
                }
            }

            if !isOriginalSheet {
                sheetsBoundForDeletion.Push(sheet.Name)
            }
        }

        if sheetsBoundForDeletion.Length != 0 {
            for sheetBoundForDeletion in sheetsBoundForDeletion {
                activeWorkbook.Sheets(sheetBoundForDeletion).Delete()
                Sleep(tinyDelay)
            }

            continue
        }

        excelApplication.DisplayAlerts := true

        visualBasicEditorWindowSearchResults := SearchForWindow("ahk_exe " . applicationRegistry["Excel"]["Executable Filename"] . " ahk_class wndclass_desked_gsk", 60, "Failed to open the Visual Basic Editor via ALT+F11 in Excel.")
        ActivateWindow(visualBasicEditorWindowSearchResults, true)
        Sleep(tinyDelay + tinyDelay)
        PasteText(code, "'")
        Sleep(shortDelay)
        SendInput("{F5}") ; Run Sub/UserForm
        Sleep(shortDelay)

        visualBasicEditorMacroWindowSearchResults := SearchForWindow("Macros ahk_exe " . applicationRegistry["Excel"]["Executable Filename"] . " ahk_class #32770", 1)
        if visualBasicEditorMacroWindowSearchResults["Success"] {
            IncreaseMethodSetting(methodName, "Tiny Delay")
            IncreaseMethodSetting(methodName, "Short Delay")
            SendInput("{Esc}") ; Close Macros Window.
            Sleep(shortDelay)

            continue
        }

        loopWasSuccessful := true
        if attempts >= 2 {
            operationTrace["Context"] := "Succeeded on attempt " . attempts . " of " . maxAttempts . ". Tiny delay is " . tinyDelay . " milliseconds. Short delay is " . shortDelay . " milliseconds."

            IncreaseMethodSetting(methodName, "Tiny Delay")
            IncreaseMethodSetting(methodName, "Short Delay")
        }

        break
    }

    if !loopWasSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open the Visual Basic Editor and run code in " . maxAttempts . " attempts.")
    }

    LogOperationCompleted(operationTrace)
}

WaitForExcelToClose() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 6, Map(
            "Total Seconds to Wait", Map("Default", 14400, "Floor", 10, "Ceiling", 43200),
            "Milliseconds Between Mouse Moves", Map("Default", 20000, "Floor", 2000, "Ceiling", 898000),
            "Milliseconds Between Function Key Presses", Map("Default", 60000, "Floor", 2000, "Ceiling", 898000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"))

    applicationName := "Excel"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    totalSecondsToWait                    := settings["Total Seconds to Wait"]["Value"]
    millisecondsBetweenMouseMoves         := settings["Milliseconds Between Mouse Moves"]["Value"]
    millisecondsBetweenFunctionKeyPresses := settings["Milliseconds Between Function Key Presses"]["Value"]

    waitForExcelToCloseResults := Map(
        "Success", false
    )

    secondDelay                       := 1000
    startTickCount                    := DllCall("Kernel32\GetTickCount64", "UInt64")
    previousMouseCoordinateMode       := A_CoordModeMouse
    lastMouseMoveTickCount            := startTickCount
    lastFunctionKeyPressTickCount     := startTickCount
    endTickCount                      := startTickCount + (totalSecondsToWait * secondDelay)

    CoordMode("Mouse", "Screen")
    while DllCall("Kernel32\GetTickCount64", "UInt64") < endTickCount {
        windowCount := WinGetList("ahk_pid " . applicationRegistry["Excel"]["Process Identifier"]).Length

        if windowCount = 0 {
            waitForExcelToCloseResults["Success"] := true
            break
        }

        windowHandle := WinWait("ahk_exe " . applicationRegistry["Excel"]["Executable Filename"] . " ahk_class #32770", , 0)

        if windowHandle {
            waitForExcelToCloseResults["Error Message"] := "Excel is displaying an error message."
            break
        }

        if DllCall("Kernel32\GetTickCount64", "UInt64") - lastMouseMoveTickCount >= millisecondsBetweenMouseMoves {
            MouseGetPos(&mouseX, &mouseY)
            screenWidth := A_ScreenWidth
            screenHeight := A_ScreenHeight

            direction := Random(1, 4)

            if direction = 1 && mouseX >= screenWidth - 1 {
                direction := 2
            } else if direction = 2 && mouseX <= 0 {
                direction := 1
            } else if direction = 3 && mouseY >= screenHeight - 1 {
                direction := 4
            } else if direction = 4 && mouseY <= 0 {
                direction := 3
            }

            deltaX := 0
            deltaY := 0

            if direction = 1 {
                deltaX := 1
            } else if direction = 2 {
                deltaX := -1
            } else if direction = 3 {
                deltaY := 1
            } else {
                deltaY := -1
            }

            MouseMove(deltaX, deltaY, 0, "R")
            Sleep(Random(64, 128))
            MouseMove(-deltaX, -deltaY, 0, "R")
            lastMouseMoveTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
        }

        if DllCall("Kernel32\GetTickCount64", "UInt64") - lastFunctionKeyPressTickCount >= millisecondsBetweenFunctionKeyPresses {
            functionKeyNumber := Random(13, 24)
            Send("{F" . functionKeyNumber . "}")
            lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
        }

        remainingMilliseconds := endTickCount - DllCall("Kernel32\GetTickCount64", "UInt64")
        if remainingMilliseconds > 0 {
            Sleep(Min(secondDelay, remainingMilliseconds))
        }
    }

    CoordMode("Mouse", previousMouseCoordinateMode)

    if waitForExcelToCloseResults["Success"] = false && !waitForExcelToCloseResults.Has("Error Message") {
        waitForExcelToCloseResults["Error Message"] := "Excel did not close within " . totalSecondsToWait . " seconds."
    }

    return waitForExcelToCloseResults
}

; **************************** ;
; SQL Server Management Studio ;
; **************************** ;

StartSqlServerManagementStudioAndConnect() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 5, Map(
            "Seconds to Wait for Connect Window to Appear", Map("Default", 120, "Floor", 1, "Ceiling", 240),
            "Seconds to Wait for Connect Window to Close", Map("Default", 60, "Floor", 1, "Ceiling", 120)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Start SQL Server Management Studio and Connect")
    operationTrace := LogOperationStart(operationTrace)

    applicationName := "SQL Server Management Studio"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    secondsToWaitForConnectWindowToAppear := settings["Seconds to Wait for Connect Window to Appear"]["Value"]
    secondsToWaitForConnectWindowToClose  := settings["Seconds to Wait for Connect Window to Close"]["Value"]

    try {
        Run('"' . applicationRegistry["SQL Server Management Studio"]["Executable Path"] . '"')
    } catch as runApplicationError {
        LogOperationFailed(operationTrace, runApplicationError.Line, runApplicationError.Message)
    }
    sqlServerManagementStudioConnectToServerWindowSearchResults := SearchForWindow("Connect ahk_exe " . applicationRegistry["SQL Server Management Studio"]["Executable Filename"], secondsToWaitForConnectWindowToAppear, "Connect to Server Window not found.")
    ActivateWindow(sqlServerManagementStudioConnectToServerWindowSearchResults)

    SendInput("{Enter}") ; Connect

    if !WinWaitClose("Connect ahk_id " . sqlServerManagementStudioConnectToServerWindowSearchResults["Window Handle"], , secondsToWaitForConnectWindowToClose) {
        LogOperationFailed(operationTrace, A_LineNumber, "Connect to Server window did not close within " . secondsToWaitForConnectWindowToClose . " seconds.")
    }

    sqlServerManagementStudioMainWindowSearchResults := SearchForWindow("ahk_exe " . applicationRegistry["SQL Server Management Studio"]["Executable Filename"], 60)
    ActivateWindow(sqlServerManagementStudioMainWindowSearchResults, true)

    LogOperationCompleted(operationTrace)
}

ExecuteSqlQueryAndSaveAsCsv(code, saveDirectory, filename) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("code As String, saveDirectory As String [Constraint: Directory], filename As String [Constraint: Filename]", methodName, A_LineFile, A_LineNumber + 8, Map(
            "Max Attempts", Map("Default", 4, "Floor", 1, "Ceiling", 16, "Delta", 1),
            "Times to Attempt", Map("Default", 120, "Floor", 1, "Ceiling", 7200),
            "Short Delay", Map("Default", 128, "Floor", 32, "Ceiling", 1280, "Delta", 32),
            "Medium Delay", Map("Default", 512, "Floor", 128, "Ceiling", 3072, "Delta", 48),
            "Long Delay", Map("Default", 1024, "Floor", 256, "Ceiling", 6144, "Delta", 96)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [code, saveDirectory, filename], "Execute SQL Query and Save as CSV")
    overlayValue   := "Execute SQL Query and Save as CSV (" . filename . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    applicationName := "SQL Server Management Studio"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    maxAttempts    := settings["Max Attempts"]["Value"]
    timesToAttempt := settings["Times to Attempt"]["Value"]
    shortDelay     := settings["Short Delay"]["Value"]
    mediumDelay    := settings["Medium Delay"]["Value"]
    longDelay      := settings["Long Delay"]["Value"]

    attempts          := 0
    loopWasSuccessful := false
    savePath          := saveDirectory . filename . ".csv"

    while attempts < maxAttempts {
        attempts++

        if attempts >= 2 {
            shortDelay  := shortDelay + (attempts * methodRegistry[methodName]["Settings"]["Short Delay"]["Delta"])
            mediumDelay := mediumDelay + (attempts * methodRegistry[methodName]["Settings"]["Medium Delay"]["Delta"])
            longDelay   := longDelay + (attempts * methodRegistry[methodName]["Settings"]["Long Delay"]["Delta"])

            operationTrace["Context"] := "Failed on attempt " . attempts . " of " . maxAttempts . ". Short delay was " . shortDelay . " milliseconds. Medium delay was " . mediumDelay . " milliseconds. Long delay was " . longDelay . " milliseconds."

            IncreaseMethodSetting("KeyboardShortcut", "Tiny Delay")
        }

        KeyboardShortcut("CTRL", "N") ; Query with Current Connection
        Sleep(longDelay)

        sqlServerManagementStudioConnectedImageSearchResults := SearchForDirectoryImage("SQL Server Management Studio", "Connected", 4)
        if !sqlServerManagementStudioConnectedImageSearchResults["Success"] {
            continue ; Failed to open a New Query window with the current connection, go to next attempt.
        }

        PasteText(code, "--")
        Sleep(mediumDelay)
        SendInput("{F5}") ; Run the selected portion of the query editor or the entire query editor if nothing is selected
        Sleep(longDelay)

        sqlServerManagementStudioConnectedImageSearchResults := SearchForDirectoryImage("SQL Server Management Studio", "Connected", 2)
        if sqlServerManagementStudioConnectedImageSearchResults["Success"] {
            continue ; Failed to run the query, go to next attempt.
        }

        sqlServerManagementStudioQueryExecutedSuccessfullyImageCoordinates := unset
        Loop timesToAttempt {
            sqlServerManagementStudioQueryExecutedSuccessfullyImageSearchResults := SearchForDirectoryImage("SQL Server Management Studio", "Query executed successfully", 2)
            if sqlServerManagementStudioQueryExecutedSuccessfullyImageSearchResults["Success"] {
                sqlServerManagementStudioQueryExecutedSuccessfullyImageCoordinates := ExtractImageCoordinates(sqlServerManagementStudioQueryExecutedSuccessfullyImageSearchResults)

                break
            }

            sqlServerManagementStudioQueryCompletedWithErrorsImageSearchResults := SearchForDirectoryImage("SQL Server Management Studio", "Query completed with errors", 2)
            if sqlServerManagementStudioQueryCompletedWithErrorsImageSearchResults["Success"] {
                break
            }
        }

        if !IsSet(sqlServerManagementStudioQueryExecutedSuccessfullyImageCoordinates) {
            continue ; Query failed, go to next attempt.
        }

        sqlServerManagementStudioResultsWindowCoordinates := ModifyScreenCoordinates(80, -80, sqlServerManagementStudioQueryExecutedSuccessfullyImageCoordinates)

        PerformMouseActionAtCoordinates("Left", sqlServerManagementStudioResultsWindowCoordinates)
        Sleep(mediumDelay)
        PerformMouseActionAtCoordinates("Right", sqlServerManagementStudioResultsWindowCoordinates)
        Sleep(mediumDelay)
        SendInput("v") ; Save Results As...
        sqlServerManagementStudioSaveResultsWindowSearchResults := SearchForWindow("ahk_exe " . applicationRegistry["SQL Server Management Studio"]["Executable Filename"] . " ahk_class #32770", 60)
        ActivateWindow(sqlServerManagementStudioSaveResultsWindowSearchResults)
        KeyboardShortcut("ALT", "N") ; File name
        Sleep(mediumDelay)
        PasteText(savePath)
        Sleep(shortDelay)
        fileExistsAlready    := !!FileExist(savePath)
        previousModifiedTime := ""
        if fileExistsAlready {
            try {
                previousModifiedTime := FileGetTime(savePath, "M")
            } catch as fileTimeError {
                LogOperationFailed(operationTrace, fileTimeError.Line, fileTimeError.Message)
            }
        }
        SendInput("{Enter}") ; Save

        maximumWaitMilliseconds := longDelay * 10
        startTickCount          := DllCall("Kernel32\GetTickCount64", "UInt64")

        if !fileExistsAlready {
            while !FileExist(savePath) && (DllCall("Kernel32\GetTickCount64", "UInt64") - startTickCount) < maximumWaitMilliseconds {
                Sleep(shortDelay)
            }

            if !FileExist(savePath) {
                LogOperationFailed(operationTrace, A_LineNumber, "Timed out waiting for file to be saved: " . savePath)
            }
        } else {
            Sleep(longDelay)
            SendInput("y") ; Yes
            startTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
            Sleep(longDelay)

            currentModifiedTime := previousModifiedTime
            while (DllCall("Kernel32\GetTickCount64", "UInt64") - startTickCount) < maximumWaitMilliseconds {
                try {
                    currentModifiedTime := FileGetTime(savePath, "M")
                    if currentModifiedTime != previousModifiedTime {
                        break
                    }
                }

                Sleep(shortDelay)
            }

            if currentModifiedTime = previousModifiedTime {
                LogOperationFailed(operationTrace, A_LineNumber, "Timed out waiting for overwrite: " . savePath)
            }

            Sleep(mediumDelay)
        }

        loopWasSuccessful := true
        if attempts >= 2 {
            operationTrace["Context"] := "Succeeded on attempt " . attempts . " of " . maxAttempts . ". Short delay is " . shortDelay . " milliseconds. Medium delay is " . mediumDelay . " milliseconds. Long delay is " . longDelay . " milliseconds."

            IncreaseMethodSetting(methodName, "Short Delay")
            IncreaseMethodSetting(methodName, "Medium Delay")
            IncreaseMethodSetting(methodName, "Long Delay")
        }

        break
    }

    if !loopWasSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to execute SQL query and save as CSV in " . maxAttempts . " attempts.")
    }

    KeyboardShortcut("CTRL", "W") ; Close
    Sleep(mediumDelay)
    KeyboardShortcut("ALT", "N") ; Don't Save
    Sleep(mediumDelay)
    SendInput("{Esc}") ; Close window in the event the previous action failed.
    Sleep(shortDelay)

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Toad for Oracle              ;
; **************************** ;

ExecuteAutomationApp(appName, utcTimestamp := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("appName As String, utcTimestamp As String [Optional] [Constraint: ISO Date Time]", methodName, A_LineFile, A_LineNumber + 10, Map(
            "Tiny Delay", Map("Default", 16, "Floor", 16, "Ceiling", 128),
            "Short Delay", Map("Default", 448, "Floor", 128, "Ceiling", 1536),
            "Medium Delay", Map("Default", 896, "Floor", 256, "Ceiling", 3584),
            "Long Delay", Map("Default", 1280, "Floor", 640, "Ceiling", 5120),
            "Massive Delay", Map("Default", 30000, "Floor", 10000, "Ceiling", 60000),
            "Milliseconds Between Mouse Moves", Map("Default", 4000, "Floor", 2000, "Ceiling", 598000),
            "Milliseconds Between Function Key Presses", Map("Default", 60000, "Floor", 2000, "Ceiling", 898000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [appName, utcTimestamp], "Execute Automation App")
    overlayValue   := Format("Execute Automation App ({})", appName)
    if utcTimestamp != "" {
        compactUtcTimestamp := RegExReplace(SubStr(utcTimestamp, 1, 19), "\D")
        utcTimestampLabel   := FormatTime(compactUtcTimestamp . " L1033", "dddd '@' HH:mm:ss 'UTC'")
        overlayValue        := Format("Execute Automation App ({} @ {})", appName, utcTimestampLabel)
    }
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    applicationName := "Toad for Oracle"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    settings := methodRegistry[methodName]["Settings"]

    tinyDelay                             := settings["Tiny Delay"]["Value"]
    shortDelay                            := settings["Short Delay"]["Value"]
    mediumDelay                           := settings["Medium Delay"]["Value"]
    longDelay                             := settings["Long Delay"]["Value"]
    massiveDelay                          := settings["Massive Delay"]["Value"]
    millisecondsBetweenMouseMoves         := settings["Milliseconds Between Mouse Moves"]["Value"]
    millisecondsBetweenFunctionKeyPresses := settings["Milliseconds Between Function Key Presses"]["Value"]

    if utcTimestamp != "" {
        utcTimestampLength := StrLen(utcTimestamp)
        if utcTimestampLength = 26 {
            utcTimestamp := SubStr(utcTimestamp, 1, -7)
        } else if utcTimestampLength = 23 {
            utcTimestamp := SubStr(utcTimestamp, 1, -4)
        }

        utcTimestamp := RegExReplace(utcTimestamp, "\D")
    }

    toadForOracleExecutableFilename := applicationRegistry["Toad for Oracle"]["Executable Filename"]

    if !ProcessExist(toadForOracleExecutableFilename) {
        LogOperationFailed(operationTrace, A_LineNumber, "Toad for Oracle process is not running.")
    }

    toadForOracleDatabaseLoginWindowSearchResults := SearchForWindow("ahk_exe " . toadForOracleExecutableFilename . " ahk_class TfrmLogin", 1)
    if toadForOracleDatabaseLoginWindowSearchResults["Success"] = true {
        LogOperationFailed(operationTrace, A_LineNumber, "No server connection is active in Toad for Oracle (Database Login window is open).")
    }

    toadForOracleMainWindowSearchResults := SearchForWindow("ahk_exe " . toadForOracleExecutableFilename . " ahk_class TfrmMain", 60)
    ActivateWindow(toadForOracleMainWindowSearchResults, true)

    KeyboardShortcut("ALT", "S") ; Session
    Sleep(shortDelay)
    SendInput("t") ; Test All Connections (Reconnect) [OR] Test/Reconnect
    Sleep(shortDelay)
    SendInput("t") ; Test All Connections (Reconnect) [OR] t
    Sleep(shortDelay)
    SendInput("{Backspace}") ; Remove character in case present.
    Sleep(tinyDelay)
    SendInput("{Backspace}") ; Remove character in case present.
    Sleep(shortDelay)

    overallStartTickCount         := DllCall("Kernel32\GetTickCount64", "UInt64")
    firstSeenTickCount            := 0
    dialogHasAppeared             := false
    lastMouseMoveTickCount        := DllCall("Kernel32\GetTickCount64", "UInt64")
    lastFunctionKeyPressTickCount := lastMouseMoveTickCount

    previousMouseCoordinateMode := A_CoordModeMouse
    CoordMode("Mouse", "Screen")

    while true {
        dialogExists := WinExist("ahk_exe " . toadForOracleExecutableFilename . " ahk_class TReconnectForm")

        if !dialogHasAppeared {
            if dialogExists != false {
                dialogHasAppeared := true
                firstSeenTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
            } else if DllCall("Kernel32\GetTickCount64", "UInt64") - overallStartTickCount >= (longDelay + longDelay) {
                break
            }
        } else {
            if !dialogExists {
                break
            }

            if DllCall("Kernel32\GetTickCount64", "UInt64") - firstSeenTickCount >= massiveDelay {
                LogOperationFailed(operationTrace, A_LineNumber, "Reconnect dialog did not close within " . Round(massiveDelay / 1000) . " seconds.")
            }
        }

        Sleep(tinyDelay)
    }

    Sleep(mediumDelay)

    KeyboardShortcut("ALT", "U") ; Utilities
    Sleep(mediumDelay)
    SendInput("{Enter}") ; Automation Designer
    toadForOracleSearchImageSearchResults := SearchForDirectoryImage("Toad for Oracle", "Search")
    toadForOracleSearchImageCoordinates   := ExtractImageCoordinates(toadForOracleSearchImageSearchResults)
    PerformMouseActionAtCoordinates("Left", toadForOracleSearchImageCoordinates)
    Sleep(mediumDelay + longDelay)
    SendInput("{Tab}") ; Text to find:
    Sleep(mediumDelay)
    PasteText(appName)
    Sleep(mediumDelay)
    SendInput("{Enter}") ; Search
    Sleep(longDelay)
    KeyboardShortcut("SHIFT", "TAB") ; Item

    if toadForOracleSearchImageSearchResults["Variant"] = "c" || toadForOracleSearchImageSearchResults["Variant"] = "d" {
        Sleep(mediumDelay)
        KeyboardShortcut("SHIFT", "TAB") ; Item
    }

    Sleep(mediumDelay)
    KeyboardShortcut("SHIFT", "F10") ; Right-click
    Sleep(mediumDelay)
    SendInput("{Down}") ; Goto Item
    Sleep(mediumDelay)
    SendInput("{Enter}") ; Goto Item
    Sleep(longDelay)
    toadForOracleRunSelectedAppsImageSearchResults := SearchForDirectoryImage("Toad for Oracle", "Run selected apps")
    toadForOracleRunSelectedAppsImageCoordinates   := ExtractImageCoordinates(toadForOracleRunSelectedAppsImageSearchResults)

    if utcTimestamp != "" {
        PerformMouseActionAtCoordinates("Move", toadForOracleRunSelectedAppsImageCoordinates)

        while DateDiff(utcTimestamp, A_NowUTC, "Seconds") > 1 {
            if DllCall("Kernel32\GetTickCount64", "UInt64") - lastMouseMoveTickCount >= millisecondsBetweenMouseMoves {
                MouseGetPos(&mouseX, &mouseY)
                screenWidth  := A_ScreenWidth
                screenHeight := A_ScreenHeight

                direction := Random(1, 4)
                if direction = 1 && mouseX >= screenWidth - 1 {
                    direction := 2
                } else if direction = 2 && mouseX <= 0 {
                    direction := 1
                } else if direction = 3 && mouseY >= screenHeight - 1 {
                    direction := 4
                } else if direction = 4 && mouseY <= 0 {
                    direction := 3
                }

                deltaX := 0
                deltaY := 0
                if direction = 1 {
                    deltaX := 1
                } else if direction = 2 {
                    deltaX := -1
                } else if direction = 3 {
                    deltaY := 1
                } else {
                    deltaY := -1
                }

                MouseMove(deltaX, deltaY, 0, "R")
                Sleep(Random(64, 128))
                MouseMove(-deltaX, -deltaY, 0, "R")
                lastMouseMoveTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
            }

            if DllCall("Kernel32\GetTickCount64", "UInt64") - lastFunctionKeyPressTickCount >= millisecondsBetweenFunctionKeyPresses {
                functionKeyNumber := Random(13, 24)
                Send("{F" . functionKeyNumber . "}")
                lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
            }

            Sleep(shortDelay)
        }

        while A_NowUTC < utcTimestamp {
        }
    }

    CoordMode("Mouse", previousMouseCoordinateMode)

    PerformMouseActionAtCoordinates("Left", toadForOracleRunSelectedAppsImageCoordinates)
    Sleep(tinyDelay)
    PerformMouseActionAtCoordinates("Move", (Round(A_ScreenWidth/2)) . "x" . (Round(A_ScreenHeight/1.2)))

    LogOperationCompleted(operationTrace)
}