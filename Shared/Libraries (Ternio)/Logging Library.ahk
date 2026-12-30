#Requires AutoHotkey v2.0
#Include ..\jsongo_AHKv2 (2025-02-26)\jsongo.v2.ahk
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Image Library.ahk

LogEngineStart(telemetrySamplingWindowInMilliseconds := 256) {
    global system

    hasPreciseFileTime := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "Kernel32", "Ptr"), "AStr", "GetSystemTimePreciseAsFileTime", "Ptr")
    if !hasPreciseFileTime || Type(telemetrySamplingWindowInMilliseconds) != "Integer" || telemetrySamplingWindowInMilliseconds < 32 {
        ExitApp()
    }

    system["Telemetry"] := TelemetryTimestamp(telemetrySamplingWindowInMilliseconds)

    if !(A_PtrSize = 8 && A_Is64bitOS = 1) {
        ExitApp()
    }

    global logToFile
    global qpcIntermissionThreshold

    configuration := system["Configuration"]
    constants     := system["Constants"]
    directories   := system["Directories"]
    environment   := system["Environment"]
    hardware      := system["Hardware"]
    logging       := system["Logging"]
    mappings      := system["Mappings"]
    paths         := system["Paths"]
    runtime       := system["Runtime"]
    telemetry     := system["Telemetry"]

    ++logging["Counters"]["Telemetry Sequence Number"]
    logging["Cycle"] := "Initializing"

    SplitPath(A_ScriptFullPath, , , , &projectName)
    SplitPath(A_LineFile, , &librariesDirectoryPath)
    SplitPath(librariesDirectoryPath, , &sharedDirectoryPath, , &librariesVersion)
    SplitPath(sharedDirectoryPath, , &curatiumDirectoryPath)
    libraryRelease := SubStr(librariesVersion, InStr(librariesVersion, "(") + 1, InStr(librariesVersion, ")") - InStr(librariesVersion, "(") - 1)

    constants["New Line"]     := "`r`n"
    constants["System Drive"] := SubStr(A_WinDir, 1, 3)

    directories["Curatium"]  := curatiumDirectoryPath . "\"
    directories["Log"]       := directories["Curatium"] . "Log\"
    directories["Project"]   := directories["Curatium"] . "Projects\" . RTrim(SubStr(projectName, 1, InStr(projectName, "(") - 1)) . "\"
    directories["Projects"]  := directories["Curatium"] . "Projects\"
    directories["Shared"]    := sharedDirectoryPath . "\"
    directories["Constants"] := directories["Shared"] . "Constants\"
    directories["Images"]    := directories["Shared"] . "Images\"
    directories["Libraries"] := directories["Shared"] . "Libraries (" . libraryRelease . ")" . "\"
    directories["Mappings"]  := directories["Shared"] . "Mappings\"
    directories["Spreadsheet Operations Template"] := directories["Shared"] . "Spreadsheet Operations Template\"

    DllCall("QueryPerformanceFrequency", "Int64*", &queryPerformanceCounterFrequency := 0, "Int")
    environment["Display Resolution"] := A_ScreenWidth . "x" . A_ScreenHeight
    environment["DPI Scale"]          := Round(A_ScreenDPI / 96 * 100) . "%"
    environment["QPC Frequency"]      := queryPerformanceCounterFrequency
    environment["Telemetry Sampling Window in Milliseconds"] := telemetrySamplingWindowInMilliseconds

    logging["Execution Log"].Push("Label or Application|Value")
    logging["Operation Log"].Push("Operation Sequence Number|Status|Query Performance Counter|UTC Timestamp File Time|Method or Context|Arguments or Error Message|Overlay Key|Overlay Value")
    logging["Symbol Ledger"].Push("Reference|Type|Symbol")
    logging["Telemetry Log"].Push("Label|Output")

    paths["Project"]               := A_ScriptFullPath
    paths["Project Configuration"] := directories["Project"] . "Configuration (" . projectName . ", Library Release " . libraryRelease . ").json"
    paths["Project Symbol Ledger"] := directories["Project"] . "Symbol Ledger (" . projectName . ", Library Release " . libraryRelease . ").csv"
    paths["Application Library"] := directories["Libraries"] . "Application Library.ahk"
    paths["Base Library"]        := directories["Libraries"] . "Base Library.ahk"
    paths["Chrono Library"]      := directories["Libraries"] . "Chrono Library.ahk"
    paths["File Library"]        := directories["Libraries"] . "File Library.ahk"
    paths["Image Library"]       := directories["Libraries"] . "Image Library.ahk"
    paths["Logging Library"]     := directories["Libraries"] . "Logging Library.ahk"

    Loop Files, RTrim(directories["Constants"], "\/") . "\*", "F" {
        SplitPath(A_LoopFileFullPath, , , , &filenameNoExtension)

        positionOfSuffixStart := InStr(filenameNoExtension, " (", false, -1)
        filenameBeforeRightmostParentheticalSuffix := SubStr(filenameNoExtension, 1, positionOfSuffixStart - 1)
        paths[filenameBeforeRightmostParentheticalSuffix] := A_LoopFileFullPath
    }

    Loop Files, RTrim(directories["Mappings"], "\/") . "\*", "F" {
        SplitPath(A_LoopFileFullPath, , , , &filenameNoExtension)

        paths[filenameNoExtension] := A_LoopFileFullPath
    }

    runtime["Project Name"]       := projectName
    runtime["Library Release"]    := libraryRelease
    runtime["AutoHotkey Version"] := A_AhkVersion
    runtime["Operation Log Line Number"] := logging["Operation Log"].Length + 1

    for baseType in [94, 86, 80, 70, 62, 52, 26, 20] {
        EncodeIntegerToBase(0, baseType)
        DecodeBaseToInteger("B", baseType)
        EncodeSha256HexToBase("0000000000000000000000000000000000000000000000000000000000000000", baseType)
        DecodeBaseToSha256Hex("B", baseType)
    }

    SetLogFilenames(telemetry["UTC Timestamp Precise"])

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("telemetrySamplingWindowInMilliseconds As Integer [Optional: 256]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, telemetry["QPC Pre Timestamp"], telemetry["UTC Timestamp File Time"], telemetry["QPC Post Timestamp"], [telemetrySamplingWindowInMilliseconds], "Log Engine Start")
    operationTrace := LogOperationStart(operationTrace)

    symbolLedgerSeedMap := Map(
        "Argument",
            ["", "|",
            "<Constraint: Base64>",
            "<Data Type: Array>", "<Data Type: Float>", "<Data Type: Integer>", "<Data Type: Map>", "<Data Type: Object>", "<Data Type: String>"],
        "Context",
            [""],
        "Error",
            ["Macro stopped early by pressing escape."],
        "Label",
            ["Project Name", "Library Release", "AutoHotkey Version", "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash",
            "Operating System", "Windows Installation Date", "Computer Name", "Computer Alias", "Username", "Time Zone Key Name", "Time Zone UTC Offset", "QPC Frequency", "Country or Region", "Display Language",
            "Regional Format", "Input Language", "Keyboard Layout", "Motherboard", "BIOS", "CPU", "Memory Size and Type", "System Disk", "System Disk Total Bytes", "System Disk Windows Total Size",
            "Display GPU", "Monitor", "Monitor Count", "Display Resolution", "Refresh Rate", "DPI Scale", "Color Mode", "Timeout Before Lock",

            "Telemetry Sequence Number", "Operation Log Line Number", "Number of Readings", "QPC Earliest Reading", "QPC Latest Reading", "QPC Pre Timestamp", "QPC Post Timestamp", "QPC Pre-Post Delta", "QPC Midpoint Timestamp", "Tick Count",
            "Tick Count Pre", "UTC Timestamp File Time", "UTC Timestamp Precise", "Computer Uptime in Seconds", "Session Uptime in Seconds", "Commit Total Bytes", "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent", "Kernel Total Bytes",
            "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes", "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes", "System Handle Count", "System Process Count", "System Thread Count", "System Disk Free Bytes",
            "System Disk Windows Free Size", "Process Private Memory Bytes"],
        "Overlay",
            ["",
            "Initializing Variables", "Verifying Requirements", "Loading Code to Memory", "Selecting Configuration"],
        "Value",
            ["",
            "Reference Multiple Dots", "Uninstall Install Location", "Uninstall Display Icon", "Reference", "App Paths"],
        "Whitelist",
            ["",
            "Execution Log", "Operation Log", "Telemetry Log",
            "Argument", "Context", "Error", "Label", "Method", "Overlay", "Value", "Whitelist",
            "Running", "Completed", "Failed", "Skipped",
            "Hide", "Show",
            "ALT", "CTRL", "SHIFT", "WIN",
            "Day-Month-Year", "Month-Day-Year", "Year-Month-Day",
            "Accessed", "Created", "Modified",
            "SHA-256", "SHA-384", "SHA-512",
            "'", "--", "#", "%", "//", ";",
            "Double", "Left", "Middle", "Move", "Move Smooth", "Right", "Wheel Down", "Wheel Up",
            "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM",
            "Append", "Append Break", "Create", "Overwrite",
            "Days", "Hours", "Minutes", "Seconds", "Milliseconds", "Microseconds",
            "Access", "Excel", "Outlook", "PowerPoint", "Project", "Publisher", "Visio", "Word"]
    )

    for symbolType, references in symbolLedgerSeedMap {
        for reference in references {
            RegisterSymbol(reference, symbolType)
        }
    }

    for entry in [
        ["Project Name",       runtime["Project Name"]],
        ["Library Release",    runtime["Library Release"]],
        ["AutoHotkey Version", runtime["AutoHotkey Version"]]
    ] {
        logging["Execution Log"].Push(RegisterSymbol(entry[1], "Label") . "|" . RegisterSymbol(entry[2], "Value"))
    }

    for entry in [
        ["Telemetry Sequence Number", logging["Counters"]["Telemetry Sequence Number"]],
        ["Operation Log Line Number", runtime["Operation Log Line Number"]],
        ["QPC Midpoint Timestamp",    telemetry["QPC Midpoint Timestamp"]],
        ["Tick Count",                telemetry["Tick Count"]],
        ["UTC Timestamp File Time",   telemetry["UTC Timestamp File Time"]],
        ["UTC Timestamp Precise",     telemetry["UTC Timestamp Precise"]]
    ] {
        logging["Telemetry Log"].Push(RegisterSymbol(entry[1], "Label") . "|" . entry[2])
    }

    environment["Operating System"] := GetOperatingSystem()
    if environment["Operating System"]["Build Number"] < 19044 {
        LogOperationFailed(operationTrace, A_LineNumber, "Windows build " . environment["Operating System"]["Build Number"] . " (" . environment["Operating System"]["Full Name"] . ") is below the minimum required build 19044.")
    }

    BatchAppendLog("Execution Log", [])
    BatchAppendSymbolLedger("", [])

    for directory in [
        directories["Log"],
        directories["Project"]
    ] {
        if !DirExist(directory) {
            try {
                DirCreate(directory)
            } catch as directoryCreationError {
                LogOperationFailed(operationTrace, directoryCreationError.Line, directoryCreationError.Message)
            }
        }
    }

    environment["Display Language"] := GetDisplayLanguage()
    environment["Input Language"]   := GetInputLanguage()
    environment["International"]    := GetInternationalSnapshot()
    environment["Keyboard Layout"]  := GetActiveKeyboardLayout()
    environment["Regional Format"]  := environment["International"]["LocaleName"]
    environment["Time Zone"]        := GetTimeZone()

    logging["Execution Log"].Length := 1
    for entry in [
        ["Project Name",         runtime["Project Name"]],
        ["Library Release",      runtime["Library Release"]],
        ["AutoHotkey Version",   runtime["AutoHotkey Version"]],
        ["Time Zone Key Name",   environment["Time Zone"]["Key Name"]],
        ["Time Zone UTC Offset", environment["Time Zone"]["UTC Offset"]],
        ["QPC Frequency",        environment["QPC Frequency"]],
        ["Display Language",     environment["Display Language"]],
        ["Regional Format",      environment["Regional Format"]],
        ["Input Language",       environment["Input Language"]],
        ["Keyboard Layout",      environment["Keyboard Layout"]],
        ["Display Resolution",   environment["Display Resolution"]],
        ["DPI Scale",            environment["DPI Scale"]],
    ] {
        logging["Execution Log"].Push(RegisterSymbol(entry[1], "Label") . "|" . RegisterSymbol(entry[2], "Value"))
    }

    CombineCode("Intro", "Main")
    ComputeMouseMoveSpeed("0x0", "2x2")
    ConvertArrayToLineSeparatedString(["1st Line", "2nd Line"])
    ConvertHexStringToBase64("48656c6c6f20576f726c6421")
    ConvertStringToVbaStringExpression("Text")
    ConvertValueForKeyInArrayOfMapsToInteger("Key", [Map("Key", "0")])
    ExtractRowMapFromArrayOfMapsForKeyValueMatch([Map("Key", "Value")], "Key", "Value")
    ExtractUniqueValuesForKeyFromArrayOfMaps([Map("Key", "Value")], "Key")
    ExtractUniqueValuesForKeyFromMapOfMaps(Map("Outer", Map("Key", "Value")), "Key")
    ExtractValuesFromArrayDimension([["Value"]], 1)
    GetBase64FromFile(paths["DPI Scales"])
    KeyboardShortcut("CTRL", "F16")
    ModifyScreenCoordinates(2, 2, "0x0")
    RemoveDuplicatesFromArray(["0", "0"])
    SearchForWindow("NonExistentWindowTitle", 0)

    AdjustTimestampByTimeAmount("2000-01-01 00:00:00", "Seconds", 1)
    ConvertFileTimeToUtcTimestamp(0, "Seconds")
    ConvertIntegerToUtcTimestamp(telemetry["UTC Timestamp Integer"])
    ConvertLocalTimestampToUtcTimestampUsingTimeZoneKey("2020-01-01 12:00:00", system["Environment"]["Time Zone"]["Key Name"])
    ConvertUnixTimeToUtcTimestamp(0)
    ConvertUtcTimestampToInteger(telemetry["UTC Timestamp Precise"])
    ConvertUtcTimestampToLocalTimestampUsingTimeZoneKey("2020-01-01 12:00:00", system["Environment"]["Time Zone"]["Key Name"])
    ExtractTrailingDateAsIso("(01.01.2000)", "Month-Day-Year")
    GetDirectoryTimeAsTimestamp(directories["Constants"], "Created")
    GetFileTimeAsTimestamp(paths["DPI Scales"], "Created")

    GetDirectoriesFromDirectory(directories["Constants"])
    GetFilesFromDirectory(directories["Constants"])
    GetFileHash(paths["DPI Scales"], "SHA-256")
    GetPathComponents(paths["DPI Scales"])
    GetTextFileLineCount(paths["DPI Scales"])
    ParseDelimitedRowsToArrayOfMaps("Header" . constants["New Line"] . "Data")
    ReadFile(paths["DPI Scales"])
    SearchForUniqueFileInDirectory("DPI Scales", directories["Constants"], "csv")

    ExtractImageCoordinates(Map("Success", true, "Coordinate Pair", "0x0"))

    warmedUp := false
    for imagePath in [
        EnvGet("ProgramData") . "\Microsoft\User Account Pictures\user-32.png",
        EnvGet("ProgramData") . "\Microsoft\User Account Pictures\user.bmp",
        A_WinDir . "\Web\Wallpaper\Windows\img0.jpg"
    ] {
        if FileExist(imagePath) {
            GetImageDimensions(imagePath)
            warmedUp := true
            break
        }
    }

    if !warmedUp {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to warm up the method GetImageDimensions as none of the fallback system images were found.")
    }

    OverlayIsVisible()

    if FileExist(paths["Project Symbol Ledger"]) {
        projectSymbolLedgerContent := ReadFile(paths["Project Symbol Ledger"])

        projectSymbolLedgerLines := StrSplit(projectSymbolLedgerContent, "`n", "`r")
        projectSymbolLedgerLinesCount := projectSymbolLedgerLines.Length

        Loop projectSymbolLedgerLinesCount {
            arrayIndex := projectSymbolLedgerLinesCount - A_Index + 1
            arrayValue := projectSymbolLedgerLines[arrayIndex]

            if arrayValue = "Reference|Type|Symbol" || arrayValue = "" {
                projectSymbolLedgerLines.RemoveAt(arrayIndex)
                continue
            }

            StrReplace(arrayValue, "|", "", , &pipeCount)
            if pipeCount < 2 {
                LogOperationFailed(operationTrace, A_LineNumber, 'Project Symbol Ledger line ' . arrayIndex . ' has fewer than 2 pipes: "' . arrayValue . '"')
            }

            secondPipeFromEndPosition := InStr(arrayValue, "|", , -1, -2)
            firstPipeFromEndPosition  := InStr(arrayValue, "|", , -1, -1)

            if firstPipeFromEndPosition = StrLen(arrayValue) {
                LogOperationFailed(operationTrace, A_LineNumber, 'Project Symbol Ledger line ' . arrayIndex . ' has an empty symbol: "' . arrayValue . '"')
            }

            typeValue := SubStr(arrayValue, secondPipeFromEndPosition + 1, firstPipeFromEndPosition - secondPipeFromEndPosition - 1)
            switch typeValue, "On" {
                case "A", "C", "E", "L", "M", "O", "V", "W":
                default:
                    LogOperationFailed(operationTrace, A_LineNumber, 'Invalid Project Symbol Ledger type (' . typeValue . ') at line ' . arrayIndex . ': "' . arrayValue . '"')
            }
        }

        symbolCategoryByCode := Map("A", "Argument", "C", "Context", "E", "Error", "L", "Label", "M", "Method", "O", "Overlay", "V", "Value", "W", "Whitelist")
        methodsToRegister    := []

        for projectSymbolLedgerLine in projectSymbolLedgerLines {
            secondPipeFromEndPosition := InStr(projectSymbolLedgerLine, "|", , -1, -2)
            firstPipeFromEndPosition  := InStr(projectSymbolLedgerLine, "|", , -1, -1)

            reference         := SubStr(projectSymbolLedgerLine, 1, secondPipeFromEndPosition - 1)
            typeValue         := SubStr(projectSymbolLedgerLine, secondPipeFromEndPosition + 1, firstPipeFromEndPosition - secondPipeFromEndPosition - 1)
            encounteredSymbol := SubStr(projectSymbolLedgerLine, firstPipeFromEndPosition + 1)
            symbolType        := symbolCategoryByCode[typeValue]

            if symbolLedger[symbolType].Has(reference) {
                existingSymbol := symbolLedger[symbolType][reference]
                if existingSymbol !== encounteredSymbol {
                    LogOperationFailed(operationTrace, A_LineNumber, 'Existing ' . symbolType . ' symbol (' . existingSymbol . ') does not match encountered (' . encounteredSymbol . '): "' . reference . '"')
                }

                continue
            }

            assignedSymbol := RegisterSymbol(reference, symbolType)
            if assignedSymbol !== encounteredSymbol {
                LogOperationFailed(operationTrace, A_LineNumber, 'Expected ' . symbolType . ' symbol (' . assignedSymbol . ') does not match encountered (' . encounteredSymbol . '): "' . reference . '"')
            }

            if symbolType = "Method" {
                methodsToRegister.Push(reference)
            }
        }

        for reference in methodsToRegister {
            if !RegExMatch(reference, "^([^(]+)\((.*)\) @ (.+) <(\d+)>$", &match) {
                LogOperationFailed(operationTrace, A_LineNumber, 'Invalid Method reference format: "' . reference . '"')
            }

            methodNameInput      := match[1]
            declaration          := match[2]
            sourceLibrary        := match[3]
            validationLineNumber := match[4] + 0

            sourceFilePath := unset
            if sourceLibrary = "Project Library" {
                sourceFilePath := paths["Project"]
            } else if paths.Has(sourceLibrary) {
                sourceFilePath := paths[sourceLibrary]
            } else {
                LogOperationFailed(operationTrace, A_LineNumber, 'Unknown source library (' . sourceLibrary . ') in Method reference: "' . reference . '"')
            }

            RegisterMethod(declaration, methodNameInput, sourceFilePath, validationLineNumber)
        }
    }

    for constant in [
        "Display Resolutions",
        "DPI Scales"
    ] {
        content := ReadFile(paths[constant])
        constants[constant] := ParseDelimitedRowsToArrayOfMaps(content)
        constants[constant] := ConvertValueForKeyInArrayOfMapsToInteger("Identifier", constants[constant])
    }

    constants["Display Resolution Identifiers"] := Map()
    for displayResolution in constants["Display Resolutions"] {
        resolutionParts := StrSplit(displayResolution["Display Resolution"], "x")
        displayResolution["Total Pixel Count"] := resolutionParts[1] * resolutionParts[2]

        constants["Display Resolution Identifiers"][displayResolution["Display Resolution"]] := displayResolution["Identifier"]
    }

    constants["DPI Scale Identifiers"] := Map()
    for dpiScale in constants["DPI Scales"] {
        constants["DPI Scale Identifiers"][dpiScale["DPI Scale"]] := dpiScale["Identifier"]
    }

    if displayResolutionValidation := ValidateDataUsingConstraint(environment["Display Resolution"], "String", "Display Resolution") {
        LogOperationFailed(operationTrace, A_LineNumber, displayResolutionValidation)
    }

    if dpiScaleValidation := ValidateDataUsingConstraint(environment["DPI Scale"], "String", "DPI Scale") {
        LogOperationFailed(operationTrace, A_LineNumber, dpiScaleValidation)
    }

    environment["Display Resolution Identifier"] := constants["Display Resolution Identifiers"][environment["Display Resolution"]]
    environment["DPI Scale Identifier"] := constants["DPI Scale Identifiers"][environment["DPI Scale"]]

    for mapping in [
        "Application Executable Directory Candidates",
        "Applications",
        "Command Line Executables",
        "File Signatures"
    ] {
        content  := ReadFile(paths[mapping])
        mappings[mapping] := ParseDelimitedRowsToArrayOfMaps(content)
    }

    for applicationExecutableDirectoryCandidate in mappings["Application Executable Directory Candidates"] {
        applicationExecutableDirectoryCandidate["Source"] := "Shared"
    }

    mappings["Applications"] := ConvertValueForKeyInArrayOfMapsToInteger("Counter", mappings["Applications"])
    applicationsWithSharedImageLibraryData := GetFilesFromDirectory(directories["Images"], "Image Library Data (*")
    for imageLibraryDataFile in applicationsWithSharedImageLibraryData {
        applicationName := GetPathComponents(imageLibraryDataFile)["Filename No Extension"]
        applicationName := SubStr(applicationName, StrLen("Image Library Data (") + 1)
        applicationName := SubStr(applicationName, 1, -1)

        for application in mappings["Applications"] {
            if application["Name"] = applicationName {
                application["Shared Images"] := true
                break
            }
        }
    }

    for commandLineExecutable in mappings["Command Line Executables"] {
        for application in mappings["Applications"] {
            if application["Name"] = commandLineExecutable["Name"] {
                application["Command Line Executable"] := commandLineExecutable["Command Line Executable"]
            }
        }
    }

    for fileSignature in mappings["File Signatures"] {
        fileSignature["Maximum Base64 Signature"] := ConvertHexStringToBase64(fileSignature["Maximum Hex Signature"])
        fileSignature["Minimal Base64 Signature"] := ConvertHexStringToBase64(fileSignature["Minimal Hex Signature"])
    }

    mappings["Application Names"] := Map()
    for application in system["Mappings"]["Applications"] {
        mappings["Application Names"][application["Name"]] := application["Counter"]
    }

    spreadsheetOperationsTemplateReleasesContent := ReadFile(paths["Spreadsheet Operations Template Releases"])
    spreadsheetOperationsTemplateReleasesEntries := ParseDelimitedRowsToArrayOfMaps(spreadsheetOperationsTemplateReleasesContent, "|", "Version|Release Date|Intro SHA-256 Hash|Outro SHA-256 Hash")

    mappings["Spreadsheet Operations Template Releases"] := Map()
    for releaseEntry in spreadsheetOperationsTemplateReleasesEntries {
        releaseKey := "v" . releaseEntry["Version"] . ", " . releaseEntry["Release Date"]
        mappings["Spreadsheet Operations Template Releases"][releaseKey] := releaseEntry
    }

    if !FileExist(paths["Project Configuration"]) {
        newLine              := constants["New Line"]
        defaultConfiguration := StrReplace(
        '{' . newLine .
            '    "Application Whitelist": [' . newLine .
                '        ' . newLine .
            '    ],' . newLine .
            '    "Application Executable Directory Candidates": [' . newLine .
                '        '  . newLine .
            '    ],' . newLine .
            '    "Application Base Directories": [' . newLine .
                '        "' . constants["System Drive"] . 'Portable Files\' . '",' . newLine .
                '        "' . constants["System Drive"] . 'Program Files (Portable)\' . '"' . newLine .
                '    ],' . newLine .
            '    "Settings": {' . newLine .
                '        "Logging Mode": "' .         'Off' . '",' . newLine .
                '        "Intermission Interval": ' . '10' . ',' . newLine .
                '        "Termination Action": "' .   'Make Overlay Opaque and Wait for Escape' . '",' . newLine .
                '        "Image Variant Preset": "' . 'NATO Phonetic Alphabet' . '",' . newLine .
                '        "Computer Alias": "' .       '' . '",' . newLine .
                '        "Advanced Mode": ' .         'false,' . newLine .
                '        "Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry": "' . directories["Mappings"] . "Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry.csv" . '"' . newLine .
            '    },' . newLine .
            '    "Execution Log": {' . newLine .
            '        "Project Hash": false,' . newLine .
            '        "Application Library Hash": false,' . newLine .
            '        "Base Library Hash": false,' . newLine .
            '        "Chrono Library Hash": false,' . newLine .
            '        "File Library Hash": false,' . newLine .
            '        "Image Library Hash": false,' . newLine .
            '        "Logging Library Hash": false,' . newLine .
            '        "Operating System": false,' . newLine .
            '        "Windows Installation Date": false,' . newLine .
            '        "Computer Name": false,' . newLine .
            '        "Computer Alias": false,' . newLine .
            '        "Username": false,' . newLine .
            '        "Country or Region": false,' . newLine .
            '        "Motherboard": false,' . newLine .
            '        "BIOS": false,' . newLine .
            '        "CPU": false,' . newLine .
            '        "Memory Size and Type": false,' . newLine .
            '        "System Disk": false,' . newLine .
            '        "System Disk Total Bytes": false,' . newLine .
            '        "System Disk Windows Total Size": false,' . newLine .
            '        "Display GPU": false,' . newLine .
            '        "Monitor": false,' . newLine .
            '        "Monitor Count": false,' . newLine .
            '        "Refresh Rate": false,' . newLine .
            '        "Color Mode": false,' . newLine .
            '        "Timeout Before Lock": false' . newLine .
            '    },' . newLine .
            '    "Telemetry Log": {' . newLine .
            '        "Number of Readings": false,' . newLine .
            '        "QPC Earliest Reading": false,' . newLine .
            '        "QPC Latest Reading": false,' . newLine .
            '        "QPC Pre Timestamp": false,' . newLine .
            '        "QPC Post Timestamp": false,' . newLine .
            '        "QPC Pre-Post Delta": false,' . newLine .
            '        "Tick Count Pre": false,' . newLine .
            '        "Computer Uptime in Seconds": false,' . newLine .
            '        "Session Uptime in Seconds": false,' . newLine .
            '        "Commit Total Bytes": false,' . newLine .
            '        "Commit Limit Bytes": false,' . newLine .
            '        "Commit Peak Bytes": false,' . newLine .
            '        "Commit Used Percent": false,' . newLine .
            '        "Kernel Total Bytes": false,' . newLine .
            '        "Kernel Paged Bytes": false,' . newLine .
            '        "Kernel Nonpaged Bytes": false,' . newLine .
            '        "Physical Used Bytes": false,' . newLine .
            '        "Physical Total Bytes": false,' . newLine .
            '        "Physical Used Percent": false,' . newLine .
            '        "System Cache Bytes": false,' . newLine .
            '        "System Handle Count": false,' . newLine .
            '        "System Process Count": false,' . newLine .
            '        "System Thread Count": false,' . newLine .
            '        "System Disk Free Bytes": false,' . newLine .
            '        "System Disk Windows Free Size": false,' . newLine .
            '        "Process Private Memory Bytes": false' . newLine .
            '    }' . newLine .
        '}', "\", "\\")

        try {
            FileAppend(defaultConfiguration, paths["Project Configuration"], "UTF-8-RAW")
        } catch as defaultProjectConfigurationFileCreationError {
            LogOperationFailed(operationTrace, defaultProjectConfigurationFileCreationError.Line, "Failed to create default project configuration file. " . defaultProjectConfigurationFileCreationError.Message)
        }
    }

    projectConfigurationContent := ReadFile(paths["Project Configuration"])

    jsongo.silent_error := false
    try {
        system["Configuration"] := jsongo.Parse(projectConfigurationContent)
    } catch as invalidJsonError {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to load file for Project Configuration. " . StrReplace(invalidJsonError.Message, "`n", " "))
    }

    configuration := system["Configuration"]
    ValidateConfiguration(configuration)

    for key in [
        "Project Name", "Library Release", "AutoHotkey Version", "Time Zone Key Name", "Time Zone UTC Offset", "QPC Frequency", "Display Language", "Regional Format", "Input Language", "Keyboard Layout", "Display Resolution", "DPI Scale"
    ] {
        configuration["Execution Log"][key] := true
    }

    for key in [
        "Telemetry Sequence Number", "Operation Log Line Number", "QPC Midpoint Timestamp", "Tick Count", "UTC Timestamp File Time", "UTC Timestamp Precise"
    ] {
        configuration["Telemetry Log"][key] := true
    }

    logging["Telemetry Log"].Length := 1
    LogTelemetry()

    if !configuration["Execution Log"]["Computer Alias"] {
        configuration["Settings"]["Computer Alias"] := ""
    } else {
        if configuration["Settings"]["Computer Alias"] != "" {
            SetLogFilenames(telemetry["UTC Timestamp Precise"])
        }
    }

    environment["Computer Name"] := (configuration["Execution Log"]["Computer Name"])
        ? A_ComputerName
        : "N/A"

    environment["Username"] := (configuration["Execution Log"]["Username"])
        ? A_UserName
        : "N/A"

    if configuration["Application Whitelist"].Length != 0 {
        for application in mappings["Applications"] {
            for applicationWhitelist in configuration["Application Whitelist"] {
                if application["Name"] = applicationWhitelist {
                    application["Whitelisted"] := true
                    break
                }

                application["Whitelisted"] := false
            }
        }
    } else {
        for application in mappings["Applications"] {
            application["Whitelisted"] := true
        }
    }

    for applicationExecutableDirectoryCandidate in configuration["Application Executable Directory Candidates"] {
        for application in mappings["Applications"] {
            if application["Name"] = applicationExecutableDirectoryCandidate[1] {
                if application["Whitelisted"] {
                    mappings["Application Executable Directory Candidates"].Push(Map(
                        "Directory",  applicationExecutableDirectoryCandidate[3],
                        "Executable", applicationExecutableDirectoryCandidate[2],
                        "Name",       applicationExecutableDirectoryCandidate[1],
                        "Source",    "Project"
                    ))
                }
            }
        }
    }

    mappings["Application Base Directories"] := []
    for applicationBaseDirectory in [
        EnvGet("LOCALAPPDATA"), EnvGet("LOCALAPPDATA") . "\Programs", EnvGet("ProgramData"), EnvGet("ProgramFiles"), EnvGet("ProgramFiles(x86)"), EnvGet("ProgramW6432"), EnvGet("SystemDrive"), EnvGet("USERPROFILE")
    ] {
        if DirExist(applicationBaseDirectory) {
            if SubStr(applicationBaseDirectory, -1) = "\" {
                mappings["Application Base Directories"].Push(applicationBaseDirectory)
            } else {
                mappings["Application Base Directories"].Push(applicationBaseDirectory . "\")
            }
        }
    }

    for configurationApplicationBaseDirectory in system["Configuration"]["Application Base Directories"] {
        if DirExist(configurationApplicationBaseDirectory) {
            mappings["Application Base Directories"].Push(configurationApplicationBaseDirectory)
        }
    }

    mappings["Application Base Directories"] := RemoveDuplicatesFromArray(mappings["Application Base Directories"])

    imageVariantPresetContent := ReadFile(paths[configuration["Settings"]["Image Variant Preset"]])
    imageVariantPresetParsed  := ParseDelimitedRowsToArrayOfMaps(imageVariantPresetContent)

    constants["Image Variant Preset"] := Map()
    for index, row in imageVariantPresetParsed {
        if configuration["Settings"]["Image Variant Preset"] = "NATO Phonetic Alphabet" {
            variantName := row["Code Word"]
        } else {
            variantName := row["Name"]
        }

        firstCharacter := StrLower(SubStr(variantName, 1, 1))
        constants["Image Variant Preset"][firstCharacter] := variantName

        if index = 16 {
            break
        }
    }

    if configuration["Settings"]["Advanced Mode"] {
        advancedMappingValues := [
            "System Management BIOS Type 17 Memory Device - Type",
            "Unified Extensible Firmware Interface Plug and Play ID Official Registry"
        ]

        for advancedMapping in advancedMappingValues {
            content  := ReadFile(paths[advancedMapping])
            mappings[advancedMapping] := ParseDelimitedRowsToArrayOfMaps(content)
        }

        mappings["System Management BIOS Type 17 Memory Device - Type"] := ConvertValueForKeyInArrayOfMapsToInteger("Value", mappings["System Management BIOS Type 17 Memory Device - Type"])

        mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"] := Map()
        for manufacturer in mappings["Unified Extensible Firmware Interface Plug and Play ID Official Registry"] {
            mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"][manufacturer["Vendor ID"]] := manufacturer["Vendor Name"]
        }

        unifiedExtensibleFirmwareInterfacePlugAndPlayIdUnofficialRegistryContent := ReadFile(configuration["Settings"]["Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry"])
        mappings["Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry"] := ParseDelimitedRowsToArrayOfMaps(unifiedExtensibleFirmwareInterfacePlugAndPlayIdUnofficialRegistryContent)

        for manufacturer in mappings["Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry"] {
            mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"][manufacturer["Vendor ID"]] := manufacturer["Vendor Name"]
        }
    }

    environment["Color Mode"] := GetColorMode()
    hardware["Monitor Count"] := MonitorGetCount()

    for label in [
        "Refresh Rate", "Timeout Before Lock", "Windows Installation Date", "CPU", "Display GPU", "Memory Size and Type", "Monitor", "Motherboard", "BIOS", "System Disk",
        "System Disk Total Bytes", "System Disk Windows Total Size", "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash"
    ] {
        if !configuration["Execution Log"][label] {
            continue
        }

        switch label {
            case "Refresh Rate":        environment["Refresh Rate"]        := GetActiveMonitorRefreshRateHz()
            case "Timeout Before Lock": environment["Timeout Before Lock"] := GetTimeoutBeforeLockInSeconds()
            case "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash":
                runtime[label] := GetFileHash(paths[SubStr(label, 1, -5)], "SHA-256")
        }

        if !configuration["Settings"]["Advanced Mode"] {
            continue
        }

        switch label {
            case "Windows Installation Date": environment["Operating System"]["Installation Metadata"] := GetWindowsInstallationMetadata()
            case "CPU":                       hardware["CPU"]                  := GetCpu()
            case "Display GPU":               hardware["Display GPU"]          := GetActiveDisplayGpu()
            case "Memory Size and Type":      hardware["Memory Size and Type"] := GetMemorySizeAndType()
            case "Monitor":                   hardware["Monitor"]              := GetActiveMonitor()
            case "Motherboard":               hardware["Motherboard"]          := GetMotherboard()
            case "BIOS":
                if !hardware.Has("Motherboard") {
                    hardware["Motherboard"] := Map()
                }

                hardware["Motherboard"]["BIOS"] := GetBios()
            case "System Disk":
                if !hardware.Has("System Disk") {
                    hardware["System Disk"] := GetDiskModel(constants["System Drive"])
                }
            case "System Disk Total Bytes", "System Disk Windows Total Size":
                if !telemetry.Has("System Disk Space Snapshot") {
                    telemetry["System Disk Space Snapshot"] := GetDriveSpaceSnapshot(constants["System Drive"])
                }
        }
    }

    logging["Execution Log"].Length := 1
    for label in [
        "Project Name", "Library Release", "AutoHotkey Version", "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash",
        "Operating System", "Windows Installation Date", "Computer Name", "Computer Alias", "Username", "Time Zone Key Name", "Time Zone UTC Offset", "QPC Frequency", "Country or Region", "Display Language",
        "Regional Format", "Input Language", "Keyboard Layout", "Motherboard", "BIOS", "CPU", "Memory Size and Type", "System Disk", "System Disk Total Bytes", "System Disk Windows Total Size",
        "Display GPU", "Monitor", "Monitor Count", "Display Resolution", "Refresh Rate", "DPI Scale", "Color Mode", "Timeout Before Lock"
    ] {
        if !configuration["Execution Log"][label] {
            continue
        }

        value := ""
        switch label {
            case "Project Name":                   value := runtime["Project Name"]
            case "Library Release":                value := runtime["Library Release"]
            case "AutoHotkey Version":             value := runtime["AutoHotkey Version"]
            case "Project Hash":                   value := EncodeSha256HexToBase(runtime["Project Hash"], 86)
            case "Application Library Hash":       value := EncodeSha256HexToBase(runtime["Application Library Hash"], 86)
            case "Base Library Hash":              value := EncodeSha256HexToBase(runtime["Base Library Hash"], 86)
            case "Chrono Library Hash":            value := EncodeSha256HexToBase(runtime["Chrono Library Hash"], 86)
            case "File Library Hash":              value := EncodeSha256HexToBase(runtime["File Library Hash"], 86)
            case "Image Library Hash":             value := EncodeSha256HexToBase(runtime["Image Library Hash"], 86)
            case "Logging Library Hash":           value := EncodeSha256HexToBase(runtime["Logging Library Hash"], 86)
            case "Operating System":               value := environment["Operating System"]["Full Name"]
            case "Windows Installation Date":      value := environment["Operating System"]["Installation Metadata"]["Earliest Recorded Installation UTC Timestamp"]
            case "Computer Name":                  value := environment["Computer Name"]
            case "Computer Alias":                 value := configuration["Settings"]["Computer Alias"]
            case "Username":                       value := environment["Username"]
            case "Time Zone Key Name":             value := environment["Time Zone"]["Key Name"]
            case "Time Zone UTC Offset":           value := environment["Time Zone"]["UTC Offset"]
            case "QPC Frequency":                  value := environment["QPC Frequency"]
            case "Country or Region":              value := environment["International"]["Geo"]["Friendly Name"]
            case "Display Language":               value := environment["Display Language"]
            case "Regional Format":                value := environment["Regional Format"]
            case "Input Language":                 value := environment["Input Language"]
            case "Keyboard Layout":                value := environment["Keyboard Layout"]
            case "Motherboard":                    value := hardware["Motherboard"]["Full Name"]
            case "BIOS":                           value := hardware["Motherboard"]["BIOS"]
            case "CPU":                            value := hardware["CPU"]
            case "Memory Size and Type":           value := hardware["Memory Size and Type"]
            case "System Disk":                    value := hardware["System Disk"]
            case "System Disk Total Bytes":        value := telemetry["System Disk Space Snapshot"]["Total Bytes"]
            case "System Disk Windows Total Size": value := telemetry["System Disk Space Snapshot"]["Windows Total Size"]
            case "Display GPU":                    value := hardware["Display GPU"]
            case "Monitor":                        value := hardware["Monitor"]
            case "Monitor Count":                  value := hardware["Monitor Count"]
            case "Display Resolution":             value := environment["Display Resolution"]
            case "Refresh Rate":                   value := environment["Refresh Rate"]
            case "DPI Scale":                      value := environment["DPI Scale"]
            case "Color Mode":                     value := environment["Color Mode"]
            case "Timeout Before Lock":            value := environment["Timeout Before Lock"]
        }

        logging["Execution Log"].Push(RegisterSymbol(label, "Label") . "|" . RegisterSymbol(value, "Value"))
    }

    if configuration["Settings"]["Logging Mode"] = "All" {
        FlushLogsToFile()
    }

    qpcIntermissionThreshold := telemetry["QPC Midpoint Timestamp"] + (configuration["Settings"]["Intermission Interval"] * 60 * environment["QPC Frequency"])

    logging["Cycle"] := "Running"
    LogOperationCompleted(operationTrace)
}

LogEngineIntermission() {
    global logToFile
    global qpcIntermissionThreshold
    global system

    system["Telemetry"] := TelemetryTimestamp(system["Environment"]["Telemetry Sampling Window in Milliseconds"])

    configuration := system["Configuration"]
    environment   := system["Environment"]
    logging       := system["Logging"]
    paths         := system["Paths"]
    runtime       := system["Runtime"]
    telemetry     := system["Telemetry"]

    ++logging["Counters"]["Telemetry Sequence Number"]
    qpcIntermissionThreshold := telemetry["QPC Midpoint Timestamp"] + (configuration["Settings"]["Intermission Interval"] * 60 * environment["QPC Frequency"])

    (logToFile)
        ? runtime["Operation Log Line Number"] := GetTextFileLineCount(paths["Operation Log"])
        : runtime["Operation Log Line Number"] := logging["Operation Log"].Length + 1

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, telemetry["QPC Pre Timestamp"], telemetry["UTC Timestamp File Time"], telemetry["QPC Post Timestamp"], [], "Log Engine Intermission")
    operationTrace := LogOperationStart(operationTrace)
    logging["Cycle"] := "Intermission"

    LogTelemetry()

    logging["Cycle"] := "Running"
    LogOperationCompleted(operationTrace)
}

LogEngineEnd(exitApplication := true) {
    global logToFile
    global qpcIntermissionThreshold
    global system

    system["Telemetry"] := TelemetryTimestamp(system["Environment"]["Telemetry Sampling Window in Milliseconds"])

    configuration := system["Configuration"]
    logging       := system["Logging"]
    paths         := system["Paths"]
    runtime       := system["Runtime"]
    telemetry     := system["Telemetry"]

    ++logging["Counters"]["Telemetry Sequence Number"]
    qpcIntermissionThreshold := 0x7FFFFFFFFFFFFFFF

    (logToFile)
        ? runtime["Operation Log Line Number"] := GetTextFileLineCount(paths["Operation Log"])
        : runtime["Operation Log Line Number"] := logging["Operation Log"].Length + 1

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("exitApplication As Integer [Optional: true] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, telemetry["QPC Pre Timestamp"], telemetry["UTC Timestamp File Time"], telemetry["QPC Post Timestamp"], [exitApplication], "Log Engine End")
    operationTrace := LogOperationStart(operationTrace)
    logging["Cycle"] := "Ending"

    if !configuration.Has("Telemetry Log") || !(configuration["Telemetry Log"] is Map) {
        configuration["Telemetry Log"] := Map()
    }

    for label in [
        "Telemetry Sequence Number", "Operation Log Line Number", "Number of Readings", "QPC Earliest Reading", "QPC Latest Reading", "QPC Pre Timestamp", "QPC Post Timestamp", "QPC Pre-Post Delta", "QPC Midpoint Timestamp", "Tick Count",
        "Tick Count Pre", "UTC Timestamp File Time", "UTC Timestamp Precise", "Computer Uptime in Seconds", "Session Uptime in Seconds", "Commit Total Bytes", "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent", "Kernel Total Bytes",
        "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes", "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes", "System Handle Count", "System Process Count", "System Thread Count", "System Disk Free Bytes",
        "System Disk Windows Free Size", "Process Private Memory Bytes"
    ] {
        if !configuration["Telemetry Log"].Has(label) {
            switch label {
                case "Telemetry Sequence Number", "Operation Log Line Number", "QPC Midpoint Timestamp", "Tick Count", "UTC Timestamp File Time", "UTC Timestamp Precise":
                    configuration["Telemetry Log"][label] := true
                default:
                    configuration["Telemetry Log"][label] := false
            }
        }
    }

    LogTelemetry()

    LogOperationCompleted(operationTrace)

    isFailure   := !exitApplication
    loggingMode := (configuration.Has("Settings") && configuration["Settings"] is Map)
        ? configuration["Settings"].Get("Logging Mode", "Off")
        : "Off"

    if isFailure && !logToFile && (loggingMode = "All" || loggingMode = "Failures Only") {
        FlushLogsToFile()
    }

    timestampNow := A_Now

    logKeys := ["Execution Log", "Operation Log", "Symbol Ledger", "Telemetry Log"]
    for logKey in logKeys {
        logFilePath := paths[logKey]
        if !FileExist(logFilePath) {
            continue
        }

        logFile := ""
        shouldUpdateTimestamp := false

        try {
            logFile := FileOpen(logFilePath, "rw")

            logFileSize := logFile.Length
            if logFileSize = 0 {
                continue
            }

            bytesToInspect := (logFileSize >= 2) ? 2 : 1
            logFile.Seek(-bytesToInspect, 2)
            trailingBytesBuffer := Buffer(bytesToInspect)
            logFile.RawRead(trailingBytesBuffer, bytesToInspect)

            if bytesToInspect = 2 && NumGet(trailingBytesBuffer, 0, "UChar") = 13 && NumGet(trailingBytesBuffer, 1, "UChar") = 10 {
                logFile.Length := logFileSize - 2
            } else if NumGet(trailingBytesBuffer, bytesToInspect - 1, "UChar") = 10 {
                logFile.Length := logFileSize - 1
            }

            shouldUpdateTimestamp := true
        } catch {
            continue
        } finally {
            if IsObject(logFile) {
                logFile.Close()
            }
        }

        if shouldUpdateTimestamp {
            try FileSetTime(timestampNow, logFilePath, "M")
        }
    }

    windowHandle      := overlay["GUI"].Hwnd
    terminationAction := (configuration.Has("Settings") && configuration["Settings"] is Map)
        ? configuration["Settings"].Get("Termination Action", "")
        : ""

    if terminationAction = "Make Overlay Opaque and Wait for Escape" {
        if DllCall("User32\IsWindowVisible", "Ptr", windowHandle) {
            WinSetTransparent(255, "ahk_id " . windowHandle)
        }
    } else if exitApplication || terminationAction = "Exit Application" {
        ExitApp()
    }

    logging["Cycle"] := "Stopped"
}

StopMacro() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Stop Macro")
    operationTrace := LogOperationStart(operationTrace)

    LogOperationFailed(operationTrace, A_LineNumber, "Macro stopped early by pressing escape.")
}

; **************************** ;
; Overlay Methods              ;
; **************************** ;

OverlayInitialize() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 7, Map(
            "Base Logical Width", Map("Default", 960, "Floor", 640, "Ceiling", 7680),
            "Base Logical Height", Map("Default", 920, "Floor", 480, "Ceiling", 4320),
            "Transparency Value", Map("Default", 172, "Floor", 0, "Ceiling", 255),
            "Font Size", Map("Default", 10, "Floor", 6, "Ceiling", 24)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Overlay Initialize")
    operationTrace := LogOperationStart(operationTrace)

    global overlay

    settings := methodRegistry[methodName]["Settings"]

    baseLogicalWidth  := settings["Base Logical Width"]["Value"]
    baseLogicalHeight := settings["Base Logical Height"]["Value"]
    transparencyValue := settings["Transparency Value"]["Value"]
    fontSize          := settings["Font Size"]["Value"]

    if overlay["Initialized"] {
        LogOperationSkipped(operationTrace)
        return
    }

    overlay["GUI"].BackColor := "0x000000"
    overlay["GUI"].SetFont("s" . fontSize . " cWhite", "Consolas")
    overlay["GUI"].MarginX := 0
    overlay["GUI"].MarginY := 0

    overlayLinesControl := overlay["GUI"].Add("Text", "vOverlayLines w" . baseLogicalWidth . " h" . baseLogicalHeight . " +0x1", "")

    windowRectangleBuffer := Buffer(16, 0)

    overlay["GUI"].Show("Hide w" . baseLogicalWidth . " h" . baseLogicalHeight)
    DllCall("User32\GetWindowRect", "Ptr", overlay["GUI"].Hwnd, "Ptr", windowRectangleBuffer)
    visualWidth  := NumGet(windowRectangleBuffer,  8, "Int") - NumGet(windowRectangleBuffer, 0, "Int")
    visualHeight := NumGet(windowRectangleBuffer, 12, "Int") - NumGet(windowRectangleBuffer, 4, "Int")

    adjustAttemptsForWidth := 0
    while Mod(visualWidth, 2) && adjustAttemptsForWidth < 6 {
        baseLogicalWidth += 1
        overlayLinesControl.Move(, , baseLogicalWidth, baseLogicalHeight)
        overlay["GUI"].Show("Hide w" . baseLogicalWidth . " h" . baseLogicalHeight)
        DllCall("User32\GetWindowRect", "Ptr", overlay["GUI"].Hwnd, "Ptr", windowRectangleBuffer)
        visualWidth := NumGet(windowRectangleBuffer, 8, "Int") - NumGet(windowRectangleBuffer, 0, "Int")
        adjustAttemptsForWidth += 1
    }

    adjustAttemptsForHeight := 0
    while Mod(visualHeight, 2) && adjustAttemptsForHeight < 6 {
        baseLogicalHeight += 1
        overlayLinesControl.Move(, , baseLogicalWidth, baseLogicalHeight)
        overlay["GUI"].Show("Hide w" . baseLogicalWidth . " h" . baseLogicalHeight)
        DllCall("User32\GetWindowRect", "Ptr", overlay["GUI"].Hwnd, "Ptr", windowRectangleBuffer)
        visualHeight := NumGet(windowRectangleBuffer, 12, "Int") - NumGet(windowRectangleBuffer, 4, "Int")
        adjustAttemptsForHeight += 1
    }

    MonitorGetWorkArea(, &workAreaLeft, &workAreaTop, &workAreaRight, &workAreaBottom)
    workAreaWidth  := workAreaRight  - workAreaLeft
    workAreaHeight := workAreaBottom - workAreaTop

    centeredX := Round(workAreaLeft + (workAreaWidth  - visualWidth)  / 2)
    centeredY := Round(workAreaTop  + (workAreaHeight - visualHeight) / 2)

    overlay["GUI"].Show("x" . centeredX . " y" . centeredY . " NoActivate")
    WinSetTransparent(transparencyValue, overlay["GUI"].Hwnd)

    overlay["Initialized"] := true

    LogOperationCompleted(operationTrace)
}

OverlayChangeTransparency(transparencyValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("transparencyValue As Integer [Constraint: Byte]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [transparencyValue], "Overlay Change Transparency")
    overlayValue   := "Overlay Change Transparency (" . transparencyValue . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    WinSetTransparent(transparencyValue, "ahk_id " . overlay["GUI"].Hwnd)

    LogOperationCompleted(operationTrace)
}

OverlaySetMethodVisibility(methodNameInput, visibilityMode) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        visibilityModeWhitelist := Format('"{1}", "{2}"', "Hide", "Show")
        RegisterMethod("methodNameInput As String, visibilityMode As String [Whitelist: " . visibilityModeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [methodNameInput, visibilityMode], "Overlay Set Method Visibility")
    overlayValue   := "Overlay Set Method Visibility (" . visibilityMode . ": " . methodNameInput . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    global methodRegistry

    overlayLogEnabled := (visibilityMode = "Show")
        ? true
        : false

    if methodRegistry.Has(methodNameInput) {
        methodRegistry[methodNameInput]["Overlay Log"] := overlayLogEnabled
    } else {
        methodRegistry[methodNameInput] := Map(
            "Overlay Log", overlayLogEnabled
        )
    }

    LogOperationCompleted(operationTrace)
}

OverlaySetVisibility(visibilityMode) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        visibilityModeWhitelist := Format('"{1}", "{2}"', "Hide", "Show")
        RegisterMethod("visibilityMode As String [Whitelist: " . visibilityModeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [visibilityMode], "Overlay Set Visibility")
    overlayValue   := "Overlay Set Visibility (" . visibilityMode . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    isWindowVisible := DllCall("IsWindowVisible", "Ptr", overlay["GUI"].Hwnd, "Int")

    if visibilityMode = "Show" {
        if isWindowVisible {
            LogOperationSkipped(operationTrace)
            return
        }

        overlay["GUI"].Show("NoActivate")
    } else {
        if !isWindowVisible {
            LogOperationSkipped(operationTrace)
            return
        }

        overlay["GUI"].Hide()
    }

    LogOperationCompleted(operationTrace)
}

OverlayUpdateCustomLine(overlayKey, overlayValue := "", overlayStatus := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        overlayStatusWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Running", "Completed", "Failed", "Skipped")
        RegisterMethod("overlayKey As Integer, overlayValue As String [Optional] [Constraint: Single Line], overlayStatus As String [Optional] [Whitelist: " . overlayStatusWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [overlayKey, overlayValue, overlayStatus])

    operationTrace["Operation Sequence Number Symbol"] := EncodeIntegerToBase(operationTrace["Operation Sequence Number"], 94)

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    status                  := "R"
    queryPerformanceCounter := EncodeIntegerToBase(operationTrace["Query Performance Counter"] - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := operationTrace["UTC Timestamp File Time"] - system["Telemetry"]["UTC Timestamp File Time"]
    methodOrContext         := operationTrace["Method Name Symbol"]
    argumentsOrErrorMessage := ""
    overlayValueSymbol      := RegisterSymbol(overlayValue, "Overlay")

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "-" . EncodeIntegerToBase(-utcTimestampFileTime, 80)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 80)
    }

    if overlayStatus != "" {
        argumentsOrErrorMessage := "\" . symbolLedger["Whitelist"][overlayStatus] . "\"
    }

    logRecord := operationSequenceNumber . "|" . status . "|" . queryPerformanceCounter . "|" . utcTimestampFileTime . "|" . methodOrContext . "|" . argumentsOrErrorMessage . "|" . overlayKey . "|" . overlayValueSymbol

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    renderedOverlayValue := overlayValue
    if overlayStatus != "" {
        renderedOverlayValue .= overlay["Status"][overlayStatus]
    }

    OverlayUpdateLine(overlayKey, renderedOverlayValue)

    LogOperationCompleted(operationTrace)
}

; Overlay Methods: Core

OverlayUpdateLine(overlayKey, overlayValue) {
    global overlay

    if !overlay["Lines"].Has(overlayKey) {
        overlay["Order"].Push(overlayKey)
    }

    overlay["Lines"][overlayKey] := overlayValue

    renderedOverlayText := ""
    for lineIndex, currentOverlayKey in overlay["Order"] {
        if lineIndex > 1 {
            renderedOverlayText .= "`n"
        }

        renderedOverlayText .= overlay["Lines"][currentOverlayKey]
    }

    overlay["GUI"]["OverlayLines"].Text := renderedOverlayText
}

OverlayUpdateStatus(operationTrace, overlayStatus) {
    global overlay

    overlayKey           := operationTrace["Overlay Key"]
    renderedOverlayValue := operationTrace["Overlay Value"] . overlay["Status"][overlayStatus]

    OverlayUpdateLine(overlayKey, renderedOverlayValue)
}

; Overlay Methods: Helper

OverlayIsVisible() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"))

    windowVisible := DllCall("IsWindowVisible", "Ptr", overlay["GUI"].Hwnd, "Int") != 0

    return windowVisible
}

; **************************** ;
; Core Methods                 ;
; **************************** ;

BuildOperationTrace(methodName, qpcPre, timestamp, qpcPost, arguments := [], overlayBaseValue := unset) {
    global system

    operationTrace := Map(
        "Method Name", methodName,
        "Method Name Symbol", methodRegistry[methodName]["Symbol"],
        "Operation Sequence Number", ++system["Logging"]["Counters"]["Operation Sequence Number"],
        "Query Performance Counter", (qpcPre + (qpcPost - qpcPre) // 2),
        "UTC Timestamp File Time", timestamp
    )

    if IsSet(overlayBaseValue) {
        operationTrace["Overlay Base Value"] := overlayBaseValue
    }

    if arguments.Length = 0 {
        return operationTrace
    } else {
        operationTrace["Arguments"] := arguments
    }

    parameterContracts := methodRegistry[methodName]["Parameter Contracts"]
    validationSummary  := ""

    for index, argument in arguments {
        parameterContract := parameterContracts[index]
        dataType          := parameterContract["Data Type"]
        constraint        := parameterContract["Constraint"]
        optional          := parameterContract["Optional"]
        whitelist         := parameterContract["Whitelist"]

        issue := ""
        if dataType != "String" {
            issue := ValidateDataUsingConstraint(argument, dataType, constraint)
        } else if argument = "" {
            if optional != "Optional" {
                issue := "No value passed as argument when required."
            }
        } else if whitelist.Length != 0 {
            issue := ValidateDataUsingWhitelist(argument, whitelist)
        } else {
            issue := ValidateDataUsingConstraint(argument, dataType, constraint)
        }

        if issue != "" {
            if validationSummary != "" {
                validationSummary .= " "
            }

            parameterName := parameterContract["Parameter Name"]

            validationSummary .= 'Parameter "' . parameterName . '" failed validation. ' . issue
        }
    }

    if validationSummary = "" {
        return operationTrace
    } else {
        operationTrace["Validation"] := validationSummary

        LogOperationStart(operationTrace)
    }
}

LogOperationStart(operationTrace, overlayValue := unset) {
    hasValidation := operationTrace.Has("Validation")
    methodName    := operationTrace["Method Name"]

    operationTrace["Operation Sequence Number Symbol"] := EncodeIntegerToBase(operationTrace["Operation Sequence Number"], 94)

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    status                  := "R"
    queryPerformanceCounter := EncodeIntegerToBase(operationTrace["Query Performance Counter"] - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := operationTrace["UTC Timestamp File Time"] - system["Telemetry"]["UTC Timestamp File Time"]
    methodOrContext         := operationTrace["Method Name Symbol"]
    argumentsOrErrorMessage := ""
    overlayKey              := ""
    overlayValueSymbol      := ""

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "-" . EncodeIntegerToBase(-utcTimestampFileTime, 80)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 80)
    }

    if operationTrace.Has("Arguments") {
        arguments       := operationTrace["Arguments"]
        argumentsLength := arguments.Length
        argumentsFull   := ""
        argumentsLog    := ""

        parameterContracts := methodRegistry[methodName]["Parameter Contracts"]
        for index, argument in arguments {
            parameterContract := parameterContracts[index]
            dataType          := parameterContract["Data Type"]
            constraint        := parameterContract["Constraint"]
            whitelist         := parameterContract["Whitelist"]

            argumentValueFull := argument
            argumentValueLog  := argument

            switch dataType {
                case "Array", "Map":
                    if !hasValidation {
                        argumentValueFull := "<Data Type: " . dataType . ">"
                        argumentValueLog  := symbolLedger["Argument"][argumentValueFull]
                    } else {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")
                    }

                    argumentValueFull := '"' . argumentValueFull . '"'
                    argumentValueLog  := '"' . argumentValueLog . '"'
                case "Float", "Integer":
                    if hasValidation && Type(argument) != dataType {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                        argumentValueFull := '"' . argumentValueFull . '"'
                        argumentValueLog  := '"' . argumentValueLog . '"'
                    }
                case "Object":
                    argumentValueFull := "<Data Type: Object>"
                    argumentValueLog  := symbolLedger["Argument"][argumentValueFull]

                    argumentValueFull := '"' . argumentValueFull . '"'
                    argumentValueLog  := '"' . argumentValueLog . '"'
                case "String":
                    if whitelist.Length != 0 && !hasValidation {
                        argumentValueLog  := "\" . symbolLedger["Whitelist"][argumentValueLog] . "\"
                        argumentValueFull := '"' . argumentValueFull . '"'
                    } else {
                        if hasValidation && Type(argument) != dataType {
                            argumentValueFull := "<Data Type: " . Type(argument) . ">"
                            argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")
                        } else if constraint = "Base64" {
                            argumentValueFull := "<Constraint: Base64>"
                            argumentValueLog  := symbolLedger["Argument"][argumentValueFull]
                        } else if InStr(argument, "`n") || InStr(argument, "`r") {
                            StrReplace(argument, "`n", "", , &lineBreakCount)
                            if lineBreakCount = 0 {
                                StrReplace(argument, "`r", "", , &lineBreakCount)
                            }

                            argumentValueFull := "<Text Block Rows: " . (lineBreakCount + 1) . ">"
                            argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")
                        } else {
                            if StrLen(argument) > 256 {
                                argumentValueFull := SubStr(argument, 1, 255) . "…"
                            }

                            argumentValueLog := RegisterSymbol(argumentValueFull, "Argument")
                        }

                        argumentValueFull := '"' . argumentValueFull . '"'
                        argumentValueLog  := '"' . argumentValueLog . '"'
                    }
                case "Variant":
                    if Type(argument) = "String" {
                        if constraint = "Base64" {
                            argumentValueFull := "<Constraint: Base64>"
                            argumentValueLog  := symbolLedger["Argument"][argumentValueFull]
                        } else if InStr(argument, "`n") || InStr(argument, "`r") {
                            StrReplace(argument, "`n", "", , &lineBreakCount)
                            if lineBreakCount = 0 {
                                StrReplace(argument, "`r", "", , &lineBreakCount)
                            }

                            argumentValueFull := "<Text Block Rows: " . (lineBreakCount + 1) . ">"
                            argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")
                        } else {
                            if StrLen(argument) > 256 {
                                argumentValueFull := SubStr(argument, 1, 255) . "…"
                            }

                            argumentValueLog := RegisterSymbol(argumentValueFull, "Argument")
                        }

                        argumentValueFull := '"' . argumentValueFull . '"'
                        argumentValueLog  := '"' . argumentValueLog . '"'
                    } else if hasValidation && Type(argument) != "Integer" {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                        argumentValueFull := '"' . argumentValueFull . '"'
                        argumentValueLog  := '"' . argumentValueLog . '"'
                    }
                default:
                    argumentValueFull := "<Data Type: " . Type(argument) . ">"
                    argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                    argumentValueFull := '"' . argumentValueFull . '"'
                    argumentValueLog  := '"' . argumentValueLog . '"'
            }

            argumentsFull .= argumentValueFull
            argumentsLog  .= argumentValueLog

            if index < argumentsLength {
                argumentsFull .= ", "
                argumentsLog  .= ", "
            }
        }

        operationTrace["Arguments Full"] := argumentsFull
        operationTrace["Arguments Log"]  := argumentsLog
        argumentsOrErrorMessage          := argumentsLog
    }

    if operationTrace.Has("Overlay Base Value") || IsSet(overlayValue) {
        if !IsSet(overlayValue) {
            operationTrace["Overlay Value"] := operationTrace["Overlay Base Value"]
        } else {
            operationTrace["Overlay Value"] := overlayValue
        }

        if methodRegistry[methodName]["Overlay Log"] {
            operationTrace["Overlay Key"]    := AssignNewOverlayKey()
            operationTrace["Overlay Symbol"] := RegisterSymbol(operationTrace["Overlay Value"], "Overlay")
            OverlayUpdateLine(operationTrace["Overlay Key"], operationTrace["Overlay Value"] . overlay["Status"]["Running"])
        }

        if operationTrace.Has("Overlay Key") {
            overlayKey         := operationTrace["Overlay Key"]
            overlayValueSymbol := operationTrace["Overlay Symbol"]
        }
    }

    logRecord := operationSequenceNumber . "|" . status . "|" . queryPerformanceCounter . "|" . utcTimestampFileTime . "|" . methodOrContext

    if overlayKey != "" {
        logRecord .= "|" . argumentsOrErrorMessage . "|" . overlayKey . "|" . overlayValueSymbol
    } else if argumentsOrErrorMessage != "" {
        logRecord .= "|" . argumentsOrErrorMessage
    }

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    if hasValidation {
        LogOperationFailed(operationTrace, methodRegistry[methodName]["Validation Line"], operationTrace["Validation"])
    }

    return operationTrace
}

LogOperationCompleted(operationTrace) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    context := unset
    if operationTrace.Has("Context") {
        context := RegisterSymbol(operationTrace["Context"], "Context")
    }

    if operationTrace.Has("Overlay Key") {
        OverlayUpdateStatus(operationTrace, "Completed")
    }

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    qpcPre  := NumGet(qpcPrePointer, "Int64")
    qpcPost := NumGet(qpcPostPointer, "Int64")

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    queryPerformanceCounter := EncodeIntegerToBase((qpcPre + (qpcPost - qpcPre) // 2) - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := NumGet(timestampPointer, "Int64") - system["Telemetry"]["UTC Timestamp File Time"]

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "-" . EncodeIntegerToBase(-utcTimestampFileTime, 80)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 80)
    }

    logRecord :=
        operationSequenceNumber . "|" . ; Operation Sequence Number
        "C" .                     "|" . ; Status
        queryPerformanceCounter . "|" . ; Query Performance Counter
        utcTimestampFileTime            ; UTC Timestamp File Time

    if IsSet(context) {
        logRecord := logRecord . "|" .
            context                     ; Method or Context
    }

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    if operationTrace.Has("Overlay Base Value") {
        if qpcPost > qpcIntermissionThreshold {
            LogEngineIntermission()
        }
    }
}

LogOperationFailed(operationTrace, errorLineNumber := 0, errorMessage := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    if !operationTrace.Has("Operation Sequence Number Symbol") {
        LogOperationStart(operationTrace)
    }

    if Type(errorMessage) != "String" {
        errorMessage := "Expected a String for errorMessage but received " . Type(errorMessage) . "."
    } else if errorMessage = "" {
        errorMessage := "errorMessage parameter was omitted or empty."
    }

    if Type(errorLineNumber) != "Integer" {
        errorMessage := "Expected an Integer for errorLineNumber but received " . Type(errorLineNumber) . ". " . errorMessage
    } else if errorLineNumber <= 0 {
        errorMessage := "errorLineNumber parameter was omitted, zero, or negative. " . errorMessage
    }

    newLine := system["Constants"]["New Line"]

    declaration              := RegExReplace(methodRegistry[operationTrace["Method Name"]]["Declaration"], " <\d+>$", "")
    parametersAndArguments   := methodRegistry[operationTrace["Method Name"]]["Parameters"] != "" ? "Parameters: " . methodRegistry[operationTrace["Method Name"]]["Parameters"] . newLine . "Arguments: " . operationTrace["Arguments Full"] . newLine : ""
    errorMessageDialogPrompt := "Declaration: " . declaration . " (" . system["Runtime"]["Library Release"] . ")" . newLine . parametersAndArguments . "Line Number: " . errorLineNumber . newLine
    errorMessageOperationLog := RegisterSymbol(errorMessage, "Error")
    windowTitle              := "AutoHotkey v" . system["Runtime"]["AutoHotkey Version"] . ": " . A_ScriptName

    context := RegisterSymbol(operationTrace.Get("Context", ""), "Context")

    if operationTrace.Has("Overlay Key") {
        OverlayUpdateStatus(operationTrace, "Failed")
    }

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    qpcPre  := NumGet(qpcPrePointer, "Int64")
    qpcPost := NumGet(qpcPostPointer, "Int64")

    queryPerformanceCounter := (qpcPre + (qpcPost - qpcPre) // 2)
    utcTimestampFileTime    := NumGet(timestampPointer, "Int64")

    queryPerformanceCounterDifference := queryPerformanceCounter - operationTrace["Query Performance Counter"]
    utcTimestampFileTimeDifference    := utcTimestampFileTime - operationTrace["UTC Timestamp File Time"]
    if utcTimestampFileTimeDifference < 0 {
        utcTimestampFileTimeDifferenceNote := "negative difference due to clock adjustment"
    } else {
        utcTimestampFileTimeDifferenceNote := utcTimestampFileTimeDifference . " × 100 nanoseconds difference"
    }

    errorMessageDialogPrompt := errorMessageDialogPrompt .
        "Query Performance Counter Frequency: " . system["Environment"]["QPC Frequency"] . newLine .
        "Query Performance Counter Span: " . operationTrace["Query Performance Counter"] . " to " . queryPerformanceCounter . " (" . queryPerformanceCounterDifference . " ticks difference)" . newLine .
        "Timestamp Span (UTC File Time): " . operationTrace["UTC Timestamp File Time"] . " to " . utcTimestampFileTime . " (" . utcTimestampFileTimeDifferenceNote . ")" . newLine .
        "Error Output: " . errorMessage

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    queryPerformanceCounter := EncodeIntegerToBase(queryPerformanceCounter - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := utcTimestampFileTime - system["Telemetry"]["UTC Timestamp File Time"]
    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "-" . EncodeIntegerToBase(-utcTimestampFileTime, 80)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 80)
    }

    logRecord :=
        operationSequenceNumber . "|" . ; Operation Sequence Number
        "F" .                     "|" . ; Status
        queryPerformanceCounter . "|" . ; Query Performance Counter
        utcTimestampFileTime .    "|" . ; UTC Timestamp File Time
        context .                 "|" . ; Method or Context
        errorMessageOperationLog        ; Arguments or Error Message

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    LogEngineEnd(false)

    if operationTrace["Method Name"] = "StopMacro" {
        ExitApp()
    }

    errorWindow := Gui("-Resize +AlwaysOnTop +OwnDialogs", windowTitle)
    errorWindow.SetFont("s10", "Segoe UI")
    errorWindow.AddEdit("ReadOnly r10 w1024 -VScroll vErrorTextField", errorMessageDialogPrompt)

    exitButton := errorWindow.AddButton("w60 Default", "Exit")
    exitButton.OnEvent("Click", (*) => ExitApp())
    exitButton.Focus()
    errorWindow.OnEvent("Close", (*) => ExitApp())

    copyButton := errorWindow.AddButton("x+10 yp wp", "Copy")
    copyButton.OnEvent("Click", (*) => A_Clipboard := errorMessageDialogPrompt)

    if system["Configuration"].Has("Settings") && system["Configuration"]["Settings"].Has("Termination Action") && system["Configuration"]["Settings"]["Termination Action"] = "Exit Application" {
        ExitApp()
    }

    errorWindow.Show("AutoSize Center")
    WinWaitClose("ahk_id " . errorWindow.Hwnd)
}

LogOperationSkipped(operationTrace) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    context := unset
    if operationTrace.Has("Context") {
        context := RegisterSymbol(operationTrace["Context"], "Context")
    }

    if operationTrace.Has("Overlay Key") {
        OverlayUpdateStatus(operationTrace, "Skipped")
    }

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    qpcPre  := NumGet(qpcPrePointer, "Int64")
    qpcPost := NumGet(qpcPostPointer, "Int64")

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    queryPerformanceCounter := EncodeIntegerToBase((qpcPre + (qpcPost - qpcPre) // 2) - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := NumGet(timestampPointer, "Int64") - system["Telemetry"]["UTC Timestamp File Time"]

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "-" . EncodeIntegerToBase(-utcTimestampFileTime, 80)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 80)
    }

    logRecord :=
        operationSequenceNumber . "|" . ; Operation Sequence Number
        "S" .                     "|" . ; Status
        queryPerformanceCounter . "|" . ; Query Performance Counter
        utcTimestampFileTime            ; UTC Timestamp File Time

    if IsSet(context) {
        logRecord := logRecord . "|" .
            context                     ; Method or Context
    }

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    if operationTrace.Has("Overlay Base Value") {
        if qpcPost > qpcIntermissionThreshold {
            LogEngineIntermission()
        }
    }
}

FlushLogsToFile() {
    global logToFile
    global system

    logging   := system["Logging"]
    logToFile := true

    for logKey in ["Execution Log", "Operation Log", "Telemetry Log"] {
        if logging[logKey].Length {
            BatchAppendLog(logKey, logging[logKey])
            logging[logKey] := []
        }
    }

    if logging["Symbol Ledger"].Length {
        BatchAppendSymbolLedger("", logging["Symbol Ledger"])
        logging["Symbol Ledger"] := []
    }
}

LogTelemetry() {
    global logToFile
    global system

    configuration := system["Configuration"]
    constants     := system["Constants"]
    logging       := system["Logging"]
    runtime       := system["Runtime"]
    telemetry     := system["Telemetry"]

    if configuration["Telemetry Log"]["Computer Uptime in Seconds"] || configuration["Telemetry Log"]["Session Uptime in Seconds"] {
        telemetry["System and Session Uptime"] := GetSystemAndSessionUptime(telemetry["QPC Midpoint Timestamp"], telemetry["UTC Timestamp Integer"])
    }

    if configuration["Telemetry Log"]["System Disk Free Bytes"] || configuration["Telemetry Log"]["System Disk Windows Free Size"] {
        telemetry["System Disk Space Snapshot"] := GetDriveSpaceSnapshot(constants["System Drive"])
    }

    for key in [
        "Commit Total Bytes", "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent", "Kernel Total Bytes", "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes",
        "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes", "System Handle Count", "System Process Count", "System Thread Count"
    ] {
        if configuration["Telemetry Log"][key] {
            telemetry["System Resource Snapshot"] := GetSystemResourceSnapshot()
            break
        }
    }

    if configuration["Telemetry Log"]["Process Private Memory Bytes"] {
        telemetry["Process Private Memory Bytes"] := GetProcessPrivateMemoryBytes()
    }

    for label in [
        "Telemetry Sequence Number", "Operation Log Line Number", "Number of Readings", "QPC Earliest Reading", "QPC Latest Reading", "QPC Pre Timestamp", "QPC Post Timestamp", "QPC Pre-Post Delta", "QPC Midpoint Timestamp", "Tick Count",
        "Tick Count Pre", "UTC Timestamp File Time", "UTC Timestamp Precise", "Computer Uptime in Seconds", "Session Uptime in Seconds", "Commit Total Bytes", "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent", "Kernel Total Bytes",
        "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes", "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes", "System Handle Count", "System Process Count", "System Thread Count", "System Disk Free Bytes",
        "System Disk Windows Free Size", "Process Private Memory Bytes"
    ] {
        if !configuration["Telemetry Log"][label] {
            continue
        }

        value := ""
        switch label {
            case "Telemetry Sequence Number":     value := logging["Counters"]["Telemetry Sequence Number"]
            case "Operation Log Line Number":     value := runtime["Operation Log Line Number"]
            case "Number of Readings":            value := telemetry["Number of Readings"]
            case "QPC Earliest Reading":          value := telemetry["QPC Earliest Reading"]
            case "QPC Latest Reading":            value := telemetry["QPC Latest Reading"]
            case "QPC Pre Timestamp":             value := telemetry["QPC Pre Timestamp"]
            case "QPC Post Timestamp":            value := telemetry["QPC Post Timestamp"]
            case "QPC Pre-Post Delta":            value := telemetry["QPC Pre-Post Delta"]
            case "QPC Midpoint Timestamp":        value := telemetry["QPC Midpoint Timestamp"]
            case "Tick Count":                    value := telemetry["Tick Count"]
            case "Tick Count Pre":                value := telemetry["Tick Count Pre"]
            case "UTC Timestamp File Time":       value := telemetry["UTC Timestamp File Time"]
            case "UTC Timestamp Precise":         value := telemetry["UTC Timestamp Precise"]
            case "Computer Uptime in Seconds":    value := telemetry["System and Session Uptime"]["Computer Uptime in Seconds"]
            case "Session Uptime in Seconds":     value := telemetry["System and Session Uptime"]["Session Uptime in Seconds"]
            case "Commit Total Bytes":            value := telemetry["System Resource Snapshot"]["Commit Total Bytes"]
            case "Commit Limit Bytes":            value := telemetry["System Resource Snapshot"]["Commit Limit Bytes"]
            case "Commit Peak Bytes":             value := telemetry["System Resource Snapshot"]["Commit Peak Bytes"]
            case "Commit Used Percent":           value := telemetry["System Resource Snapshot"]["Commit Used Percent"]
            case "Kernel Total Bytes":            value := telemetry["System Resource Snapshot"]["Kernel Total Bytes"]
            case "Kernel Paged Bytes":            value := telemetry["System Resource Snapshot"]["Kernel Paged Bytes"]
            case "Kernel Nonpaged Bytes":         value := telemetry["System Resource Snapshot"]["Kernel Nonpaged Bytes"]
            case "Physical Used Bytes":           value := telemetry["System Resource Snapshot"]["Physical Used Bytes"]
            case "Physical Total Bytes":          value := telemetry["System Resource Snapshot"]["Physical Total Bytes"]
            case "Physical Used Percent":         value := telemetry["System Resource Snapshot"]["Physical Used Percent"]
            case "System Cache Bytes":            value := telemetry["System Resource Snapshot"]["System Cache Bytes"]
            case "System Handle Count":           value := telemetry["System Resource Snapshot"]["System Handle Count"]
            case "System Process Count":          value := telemetry["System Resource Snapshot"]["System Process Count"]
            case "System Thread Count":           value := telemetry["System Resource Snapshot"]["System Thread Count"]
            case "System Disk Free Bytes":        value := telemetry["System Disk Space Snapshot"]["Free Bytes"]
            case "System Disk Windows Free Size": value := telemetry["System Disk Space Snapshot"]["Windows Free Size"]
            case "Process Private Memory Bytes":  value := telemetry["Process Private Memory Bytes"]
        }

        logging["Telemetry Log"].Push(RegisterSymbol(label, "Label") . "|" . value)
    }

    if logToFile {
        BatchAppendLog("Telemetry Log", logging["Telemetry Log"])
        logging["Telemetry Log"] := []
    }
}

RegisterSymbol(value, symbolType, writeToSymbolLedger := true) {
    global symbolLedger
    global system

    typeLedger := symbolLedger[symbolType]
    if typeLedger.Has(value) {
        symbol := typeLedger[value]

        return symbol
    }

    counter := ++system["Logging"]["Counters"][symbolType]
    symbol  := EncodeIntegerToBase(counter, 80)
    typeLedger[value] := symbol

    if writeToSymbolLedger {
        symbolTypeCharacter := SubStr(symbolType, 1, 1)
        symbolLine := value . "|" . symbolTypeCharacter . "|" . symbol

        (logToFile)
            ? FileAppend(symbolLine . system["Constants"]["New Line"], system["Paths"]["Symbol Ledger"], "UTF-8-RAW")
            : system["Logging"]["Symbol Ledger"].Push(symbolLine)
    }

    return symbol
}

SetLogFilenames(utcTimestamp) {
    global system

    validationError := ValidateDataUsingConstraint(utcTimestamp, "String", "ISO Date Time")
    if validationError != "" {
        return
    }

    logNames          := ["Execution Log", "Operation Log", "Telemetry Log", "Symbol Ledger"]
    fileSafeTimestamp := StrReplace(SubStr(utcTimestamp, 1, 19), ":", ".")
    logComputerAlias  := ""

    if system["Configuration"].Has("Settings") {
        computerAlias := system["Configuration"]["Settings"].Get("Computer Alias", "")
        if computerAlias != "" {
            logComputerAlias := computerAlias . " - "
        }
    }

    runIdentifier := system["Runtime"]["Project Name"] . " - " . logComputerAlias . fileSafeTimestamp
    logBasePath   := system["Directories"]["Log"] . runIdentifier . " - "

    hasPreviousLogPaths := true
    for logName in logNames {
        if !system["Paths"].Has(logName) {
            hasPreviousLogPaths := false
            break
        }
    }

    newLogPaths := Map()
    for logName in logNames {
        newLogPath := logBasePath . logName . ".csv"
        if hasPreviousLogPaths && FileExist(newLogPath) {
            return
        }

        newLogPaths[logName] := newLogPath
    }

    if hasPreviousLogPaths {
        for logName in logNames {
            if FileExist(system["Paths"][logName]) {
                try FileMove(system["Paths"][logName], newLogPaths[logName])
            }
        }
    }

    for logName, newLogPath in newLogPaths {
        system["Paths"][logName] := newLogPath
    }

    system["Runtime"]["Run Identifier"] := runIdentifier
}

; **************************** ;
; Encoding & Decoding Methods  ;
; **************************** ;

GetBaseCharacterSet(baseType) {
    static cachedBaseCharacterSets := Map()
    if cachedBaseCharacterSet := cachedBaseCharacterSets.Get(baseType, 0) {
        return cachedBaseCharacterSet
    }

    excludedAsciiCodePoints := Map(
        0x7C, 94, ; | VERTICAL LINE
        0x22, 86, ; " QUOTATION MARK
        0x2A, 86, ; * ASTERISK
        0x2F, 86, ; / SOLIDUS
        0x3A, 86, ; : COLON
        0x3C, 86, ; < LESS-THAN SIGN
        0x3E, 86, ; > GREATER-THAN SIGN
        0x3F, 86, ; ? QUESTION MARK
        0x5C, 86, ; \ REVERSE SOLIDUS
        0x20, 80, ;   SPACE
        0x28, 80, ; ( LEFT PARENTHESIS
        0x29, 80, ; ) RIGHT PARENTHESIS
        0x2C, 80, ; , COMMA
        0x2D, 80, ; - HYPHEN-MINUS
        0x60, 80, ; ` GRAVE ACCENT
        0x24, 70, ; $ DOLLAR SIGN
        0x25, 70, ; % PERCENT SIGN
        0x26, 70, ; & AMPERSAND
        0x27, 70, ; ' APOSTROPHE
        0x3B, 70, ; ; SEMICOLON
        0x5B, 70, ; [ LEFT SQUARE BRACKET
        0x5D, 70, ; ] RIGHT SQUARE BRACKET
        0x5E, 70, ; ^ CIRCUMFLEX ACCENT
        0x7B, 70, ; { LEFT CURLY BRACKET
        0x7D, 70, ; } RIGHT CURLY BRACKET
        0x21, 62, ; ! EXCLAMATION MARK
        0x23, 62, ; # NUMBER SIGN
        0x2B, 62, ; + PLUS SIGN
        0x2E, 62, ; . FULL STOP
        0x3D, 62, ; = EQUALS SIGN
        0x40, 62, ; @ COMMERCIAL AT
        0x5F, 62, ; _ LOW LINE
        0x7E, 62, ; ~ TILDE
        0x30, 52, ; 0 DIGIT ZERO
        0x31, 52, ; 1 DIGIT ONE
        0x32, 52, ; 2 DIGIT TWO
        0x33, 52, ; 3 DIGIT THREE
        0x34, 52, ; 4 DIGIT FOUR
        0x35, 52, ; 5 DIGIT FIVE
        0x36, 52, ; 6 DIGIT SIX
        0x37, 52, ; 7 DIGIT SEVEN
        0x38, 52, ; 8 DIGIT EIGHT
        0x39, 52, ; 9 DIGIT NINE
        0x61, 26, ; a LATIN SMALL LETTER A
        0x62, 26, ; b LATIN SMALL LETTER B
        0x63, 26, ; c LATIN SMALL LETTER C
        0x64, 26, ; d LATIN SMALL LETTER D
        0x65, 26, ; e LATIN SMALL LETTER E
        0x66, 26, ; f LATIN SMALL LETTER F
        0x67, 26, ; g LATIN SMALL LETTER G
        0x68, 26, ; h LATIN SMALL LETTER H
        0x69, 26, ; i LATIN SMALL LETTER I
        0x6A, 26, ; j LATIN SMALL LETTER J
        0x6B, 26, ; k LATIN SMALL LETTER K
        0x6C, 26, ; l LATIN SMALL LETTER L
        0x6D, 26, ; m LATIN SMALL LETTER M
        0x6E, 26, ; n LATIN SMALL LETTER N
        0x6F, 26, ; o LATIN SMALL LETTER O
        0x70, 26, ; p LATIN SMALL LETTER P
        0x71, 26, ; q LATIN SMALL LETTER Q
        0x72, 26, ; r LATIN SMALL LETTER R
        0x73, 26, ; s LATIN SMALL LETTER S
        0x74, 26, ; t LATIN SMALL LETTER T
        0x75, 26, ; u LATIN SMALL LETTER U
        0x76, 26, ; v LATIN SMALL LETTER V
        0x77, 26, ; w LATIN SMALL LETTER W
        0x78, 26, ; x LATIN SMALL LETTER X
        0x79, 26, ; y LATIN SMALL LETTER Y
        0x7A, 26, ; z LATIN SMALL LETTER Z
        0x41, 20, ; A LATIN CAPITAL LETTER A
        0x45, 20, ; E LATIN CAPITAL LETTER E
        0x49, 20, ; I LATIN CAPITAL LETTER I
        0x4F, 20, ; O LATIN CAPITAL LETTER O
        0x55, 20, ; U LATIN CAPITAL LETTER U
        0x59, 20  ; Y LATIN CAPITAL LETTER Y
    )

    baseCharacters := ""
    baseCharacterArray := []
    baseCharacterArray.Capacity := baseType
    baseDigitByCharacterMap := Map()
    digitMapBytesBuffer := Buffer(256, 0xFF)

    digitValueIndex := 0
    Loop 0x7E - 0x20 + 1 {
        codePoint := 0x20 + A_Index - 1
        if baseType <= excludedAsciiCodePoints.Get(codePoint, 0) {
            continue
        }

        baseCharacter := Chr(codePoint)
        baseCharacters .= baseCharacter
        baseCharacterArray.Push(baseCharacter)
        baseDigitByCharacterMap[baseCharacter] := digitValueIndex
        NumPut("UChar", digitValueIndex, digitMapBytesBuffer, codePoint)
        digitValueIndex += 1
    }

    baseRadix := baseCharacterArray.Length
    bitsPerChar := Log(baseRadix) / Log(2)
    chunkSize  := 1
    chunkRadix := baseRadix
    while chunkRadix * baseRadix <= 0x80000000 {
        chunkRadix *= baseRadix
        chunkSize  += 1
    }
    sha512Length      := Ceil(512 / bitsPerChar)
    zeroCharacter     := baseCharacterArray[1]
    zeroPaddingString := StrReplace(Format("{:" . sha512Length . "}", ""), " ", zeroCharacter)
    digitBytesBuffer := Buffer(baseRadix, 0)
    StrPut(baseCharacters, digitBytesBuffer, baseRadix, "CP0")

    baseCharacterSetResult := {
        BaseType:          baseType,
        Characters:        baseCharacters,
        BaseRadix:         baseRadix,
        ZeroChar:          zeroCharacter,
        MaxChar:           baseCharacterArray[-1],
        BitsPerChar:       bitsPerChar,
        ChunkRadix4:       baseRadix ** 4,
        DigitMap:          baseDigitByCharacterMap,
        CharArray:         baseCharacterArray,
        DigitBytes:        digitBytesBuffer,
        DigitBytesPtr:     digitBytesBuffer.Ptr,
        DigitMapBytes:     digitMapBytesBuffer,
        DigitMapBytesPtr:  digitMapBytesBuffer.Ptr,
        Int64Length:       Ceil(64 / bitsPerChar),
        UuidLength:        Ceil(128 / bitsPerChar),
        Sha256Length:      Ceil(256 / bitsPerChar),
        Sha512Length:      sha512Length,
        ZeroPaddingString: zeroPaddingString,
        ChunkSize:         chunkSize,
        ChunkByteLength:   chunkSize * 2,
        ChunkRadix:        chunkRadix
    }

    cachedBaseCharacterSets[baseType] := baseCharacterSetResult

    return baseCharacterSetResult
}

EncodeIntegerToBase(integerValue, baseType) {
    static cachedCharacterSetsByBase := Map()
    if !(cachedCharacterSet := cachedCharacterSetsByBase.Get(baseType, 0)) {
        cachedCharacterSet := cachedCharacterSetsByBase[baseType] := GetBaseCharacterSet(baseType)
    }

    charArray := cachedCharacterSet.CharArray
    baseRadix := cachedCharacterSet.BaseRadix

    if integerValue = 0 {
        return cachedCharacterSet.ZeroChar
    }

    baseText := ""
    while integerValue > 0 {
        baseText     := charArray[Mod(integerValue, baseRadix) + 1] . baseText
        integerValue //= baseRadix
    }

    return baseText
}

DecodeBaseToInteger(baseText, baseType) {
    static cachedCharacterSetsByBase := Map()
    if !(cachedCharacterSet := cachedCharacterSetsByBase.Get(baseType, 0)) {
        cachedCharacterSet := cachedCharacterSetsByBase[baseType] := GetBaseCharacterSet(baseType)
    }

    digitMap  := cachedCharacterSet.DigitMap
    baseRadix := cachedCharacterSet.BaseRadix

    integerValue := 0
    Loop Parse, baseText {
        integerValue := integerValue * baseRadix + digitMap[A_LoopField]
    }

    return integerValue
}

EncodeSha256HexToBase(hexSha256, baseType) {
    static cachedCharacterSetsByBase := Map()
    if !(cachedCharacterSet := cachedCharacterSetsByBase.Get(baseType, 0)) {
        cachedCharacterSet := cachedCharacterSetsByBase[baseType] := GetBaseCharacterSet(baseType)
    }

    baseRadix      := cachedCharacterSet.BaseRadix
    chunkSize      := cachedCharacterSet.ChunkSize
    chunkRadix     := cachedCharacterSet.ChunkRadix
    charArray      := cachedCharacterSet.CharArray
    requiredLength := cachedCharacterSet.Sha256Length

    limb1 := ("0x" . SubStr(hexSha256,  1, 8)) + 0
    limb2 := ("0x" . SubStr(hexSha256,  9, 8)) + 0
    limb3 := ("0x" . SubStr(hexSha256, 17, 8)) + 0
    limb4 := ("0x" . SubStr(hexSha256, 25, 8)) + 0
    limb5 := ("0x" . SubStr(hexSha256, 33, 8)) + 0
    limb6 := ("0x" . SubStr(hexSha256, 41, 8)) + 0
    limb7 := ("0x" . SubStr(hexSha256, 49, 8)) + 0
    limb8 := ("0x" . SubStr(hexSha256, 57, 8)) + 0

    baseText := ""
    while limb1 | limb2 | limb3 | limb4 | limb5 | limb6 | limb7 | limb8 {
        chunkRemainder := 0

        if limb1 {
            quotientLimb   := limb1 // chunkRadix
            chunkRemainder := limb1 - quotientLimb * chunkRadix
            limb1          := quotientLimb
        }

        if chunkRemainder || limb2 {
            accumulator    := (chunkRemainder << 32) | limb2
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb2          := quotientLimb
        }

        if chunkRemainder || limb3 {
            accumulator    := (chunkRemainder << 32) | limb3
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb3          := quotientLimb
        }

        if chunkRemainder || limb4 {
            accumulator    := (chunkRemainder << 32) | limb4
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb4          := quotientLimb
        }

        if chunkRemainder || limb5 {
            accumulator    := (chunkRemainder << 32) | limb5
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb5          := quotientLimb
        }

        if chunkRemainder || limb6 {
            accumulator    := (chunkRemainder << 32) | limb6
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb6          := quotientLimb
        }

        if chunkRemainder || limb7 {
            accumulator    := (chunkRemainder << 32) | limb7
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb7          := quotientLimb
        }

        if chunkRemainder || limb8 {
            accumulator    := (chunkRemainder << 32) | limb8
            quotientLimb   := accumulator // chunkRadix
            chunkRemainder := accumulator - quotientLimb * chunkRadix
            limb8          := quotientLimb
        }

        if limb1 | limb2 | limb3 | limb4 | limb5 | limb6 | limb7 | limb8 {
            quotientDigit  := chunkRemainder // baseRadix
            digitIndex1    := chunkRemainder - quotientDigit * baseRadix + 1
            chunkRemainder := quotientDigit

            quotientDigit  := chunkRemainder // baseRadix
            digitIndex2    := chunkRemainder - quotientDigit * baseRadix + 1
            chunkRemainder := quotientDigit

            quotientDigit  := chunkRemainder // baseRadix
            digitIndex3    := chunkRemainder - quotientDigit * baseRadix + 1
            chunkRemainder := quotientDigit

            if chunkSize = 4 {
                baseText := charArray[chunkRemainder + 1] . charArray[digitIndex3] . charArray[digitIndex2] . charArray[digitIndex1] . baseText
            } else if chunkSize = 5 {
                quotientDigit := chunkRemainder // baseRadix
                digitIndex4   := chunkRemainder - quotientDigit * baseRadix + 1
                baseText      := charArray[quotientDigit + 1] . charArray[digitIndex4] . charArray[digitIndex3] . charArray[digitIndex2] . charArray[digitIndex1] . baseText
            } else if chunkSize = 6 {
                quotientDigit  := chunkRemainder // baseRadix
                digitIndex4    := chunkRemainder - quotientDigit * baseRadix + 1
                chunkRemainder := quotientDigit

                quotientDigit := chunkRemainder // baseRadix
                digitIndex5   := chunkRemainder - quotientDigit * baseRadix + 1
                baseText      := charArray[quotientDigit + 1] . charArray[digitIndex5] . charArray[digitIndex4] . charArray[digitIndex3] . charArray[digitIndex2] . charArray[digitIndex1] . baseText
            } else {
                quotientDigit  := chunkRemainder // baseRadix
                digitIndex4    := chunkRemainder - quotientDigit * baseRadix + 1
                chunkRemainder := quotientDigit

                quotientDigit  := chunkRemainder // baseRadix
                digitIndex5    := chunkRemainder - quotientDigit * baseRadix + 1
                chunkRemainder := quotientDigit

                quotientDigit := chunkRemainder // baseRadix
                digitIndex6   := chunkRemainder - quotientDigit * baseRadix + 1
                baseText      := charArray[quotientDigit + 1] . charArray[digitIndex6] . charArray[digitIndex5] . charArray[digitIndex4] . charArray[digitIndex3] . charArray[digitIndex2] . charArray[digitIndex1] . baseText
            }
        } else {
            while chunkRemainder > 0 {
                quotientDigit  := chunkRemainder // baseRadix
                baseText       := charArray[chunkRemainder - quotientDigit * baseRadix + 1] . baseText
                chunkRemainder := quotientDigit
            }
        }
    }

    paddingLength := requiredLength - StrLen(baseText)
    if paddingLength > 0 {
        baseText := SubStr(cachedCharacterSet.ZeroPaddingString, 1, paddingLength) . baseText
    }

    return baseText
}

DecodeBaseToSha256Hex(baseText, baseType) {
    static cachedCharacterSetsByBase := Map()
    if !(cachedCharacterSet := cachedCharacterSetsByBase.Get(baseType, 0)) {
        cachedCharacterSet := cachedCharacterSetsByBase[baseType] := GetBaseCharacterSet(baseType)
    }

    baseRadix        := cachedCharacterSet.BaseRadix
    chunkSize        := cachedCharacterSet.ChunkSize
    chunkByteLength  := cachedCharacterSet.ChunkByteLength
    chunkRadix       := cachedCharacterSet.ChunkRadix
    digitMapBytesPtr := cachedCharacterSet.DigitMapBytesPtr

    limb1 := 0
    limb2 := 0
    limb3 := 0
    limb4 := 0
    limb5 := 0
    limb6 := 0
    limb7 := 0
    limb8 := 0

    textPtr    := StrPtr(baseText)
    byteLength := StrLen(baseText) * 2
    offset     := 0

    while offset < byteLength {
        remainingBytes := byteLength - offset

        if remainingBytes >= chunkByteLength {
            chunkValue := NumGet(digitMapBytesPtr, NumGet(textPtr, offset,     "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 2, "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 4, "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 6, "UShort"), "UChar")

            if chunkSize >= 5 {
                chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 8, "UShort"), "UChar")
            }

            if chunkSize >= 6 {
                chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 10, "UShort"), "UChar")
            }

            if chunkSize >= 7 {
                chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 12, "UShort"), "UChar")
            }

            chunkMultiplier := chunkRadix
            offset          += chunkByteLength
        } else {
            chunkValue      := 0
            chunkMultiplier := 1

            while offset < byteLength {
                chunkValue      := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset, "UShort"), "UChar")
                chunkMultiplier *= baseRadix
                offset          += 2
            }
        }

        productValue := limb8 * chunkMultiplier + chunkValue
        limb8        := productValue & 0xFFFFFFFF
        carryValue   := productValue >> 32

        if carryValue || limb7 {
            productValue := limb7 * chunkMultiplier + carryValue
            limb7        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb6 {
            productValue := limb6 * chunkMultiplier + carryValue
            limb6        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb5 {
            productValue := limb5 * chunkMultiplier + carryValue
            limb5        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb4 {
            productValue := limb4 * chunkMultiplier + carryValue
            limb4        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb3 {
            productValue := limb3 * chunkMultiplier + carryValue
            limb3        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb2 {
            productValue := limb2 * chunkMultiplier + carryValue
            limb2        := productValue & 0xFFFFFFFF
            carryValue   := productValue >> 32
        }

        if carryValue || limb1 {
            limb1 := (limb1 * chunkMultiplier + carryValue) & 0xFFFFFFFF
        }
    }

    hexOutput := Format("{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}", limb1, limb2, limb3, limb4, limb5, limb6, limb7, limb8)

    return hexOutput
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

BatchAppendLog(logName, logLines) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        logNameWhitelist := Format('"{1}", "{2}", "{3}"', "Execution Log", "Operation Log", "Telemetry Log")
        RegisterMethod("logName As String [Whitelist: " . logNameWhitelist . "], logLines As Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [logName, logLines])

    newLine := system["Constants"]["New Line"]

    logLineCount := logLines.Length
    if logLineCount != 0 {
        consolidatedLog := ""
        for index, line in logLines {
            if logLineCount != index {
                consolidatedLog .= line . newLine
            } else {
                consolidatedLog .= line
            }
        }

        (logToFile)
            ? FileAppend(consolidatedLog . newLine, system["Paths"][logName], "UTF-8-RAW")
            : system["Logging"][logName].Push(consolidatedLog)
    }
}

BatchAppendSymbolLedger(symbolType := "", symbolLedgerLines := []) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        symbolTypeWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}", "{7}", "{8}"', "Argument", "Context", "Error", "Label", "Method", "Overlay", "Value", "Whitelist")
        RegisterMethod("symbolType As String [Optional] [Whitelist: " . symbolTypeWhitelist . "], symbolLedgerLines As Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [symbolType, symbolLedgerLines])

    newLine := system["Constants"]["New Line"]

    if symbolLedgerLines.Length != 0 {
        uniqueSymbolLines := []
        seenLines         := Map()

        if symbolType = "" {
            for line in symbolLedgerLines {
                if !seenLines.Has(line) {
                    seenLines[line] := true
                    uniqueSymbolLines.Push(line)
                }
            }
        } else {
            symbolTypeLedger := symbolLedger[symbolType]
            for line in symbolLedgerLines {
                if !symbolTypeLedger.Has(line) && !seenLines.Has(line) {
                    seenLines[line] := true
                    uniqueSymbolLines.Push(line)
                }
            }
        }

        uniqueSymbolLineCount := uniqueSymbolLines.Length

        if uniqueSymbolLineCount != 0 {
            consolidatedSymbolLedger := ""
            if symbolType = "" {
                for index, line in uniqueSymbolLines {
                    if uniqueSymbolLineCount != index {
                        consolidatedSymbolLedger .= line . newLine
                    } else {
                        consolidatedSymbolLedger .= line
                    }
                }
            } else {
                symbolTypeCharacter := SubStr(symbolType, 1, 1)
                for index, line in uniqueSymbolLines {
                    registeredSymbol := RegisterSymbol(line, symbolType, false)

                    if uniqueSymbolLineCount != index {
                        consolidatedSymbolLedger .= line . "|" . symbolTypeCharacter . "|" . registeredSymbol . newLine
                    } else {
                        consolidatedSymbolLedger .= line . "|" . symbolTypeCharacter . "|" . registeredSymbol
                    }
                }
            }

            (logToFile)
                ? FileAppend(consolidatedSymbolLedger . newLine, system["Paths"]["Symbol Ledger"], "UTF-8-RAW")
                : system["Logging"]["Symbol Ledger"].Push(consolidatedSymbolLedger)
        }
    }
}