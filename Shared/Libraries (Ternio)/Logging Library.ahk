#Requires AutoHotkey v2.0
#Include ..\jsongo_AHKv2 (2025-02-26)\jsongo.v2.ahk
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Image Library.ahk

LogEngine(cycleCommandName, telemetrySamplingWindowIncreaseInMilliseconds := 0) {
    global applicationRegistry
    global imageRegistry
    global methodRegistry
    global overlay
    global symbolLedger
    global system

    global logToFile
    global qpcIntermissionThreshold

    telemetrySamplingWindowInMilliseconds := unset
    if !system["Environment"].Has("QPC Frequency") {
        ; https://learn.microsoft.com/en-us/windows/win32/sysinfo/acquiring-high-resolution-time-stamps
        DllCall("QueryPerformanceFrequency", "Int64*", &queryPerformanceCounterFrequency := 0, "Int")
        system["Environment"]["QPC Frequency"] := queryPerformanceCounterFrequency

        hasPreciseFileTime := DllCall("GetProcAddress", "Ptr", DllCall("GetModuleHandle", "Str", "Kernel32", "Ptr"), "AStr", "GetSystemTimePreciseAsFileTime", "Ptr")
        if !hasPreciseFileTime && (Type(telemetrySamplingWindowIncreaseInMilliseconds) != "Integer" || telemetrySamplingWindowIncreaseInMilliseconds < 32 || telemetrySamplingWindowIncreaseInMilliseconds > 4096) {
            ExitApp()
        }

        telemetrySamplingWindowInMilliseconds := telemetrySamplingWindowIncreaseInMilliseconds
    } else {
        if Type(telemetrySamplingWindowIncreaseInMilliseconds) = "Integer" && telemetrySamplingWindowIncreaseInMilliseconds > 0 {
            SetMethodSetting(methodName, "Telemetry Sampling Window in Milliseconds", methodRegistry[methodName]["Settings"]["Telemetry Sampling Window in Milliseconds"]["Value"] + telemetrySamplingWindowIncreaseInMilliseconds)
        }

        telemetrySamplingWindowInMilliseconds := methodRegistry[methodName]["Settings"]["Telemetry Sampling Window in Milliseconds"]["Value"]
    }

    system["Telemetry"] := TelemetryTimestamp(telemetrySamplingWindowInMilliseconds)
    ++system["Logging"]["Counters"]["Run Telemetry Order"]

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

    if logging["Cycle"] = "Stopped" {
        constants["New Line"]     := "`r`n"
        constants["System Drive"] := SubStr(A_WinDir, 1, 3)

        SplitPath(A_ScriptFullPath, , , , &projectName)
        SplitPath(A_LineFile, , &librariesDirectoryPath)
        SplitPath(librariesDirectoryPath, , &sharedDirectoryPath, , &librariesVersion)
        SplitPath(sharedDirectoryPath, , &curatiumDirectoryPath)

        runtime["Project Name"]       := projectName
        runtime["Library Release"]    := SubStr(librariesVersion, InStr(librariesVersion, "(") + 1, InStr(librariesVersion, ")") - InStr(librariesVersion, "(") - 1)
        runtime["AutoHotkey Version"] := A_AhkVersion

        directories["Curatium"]  := curatiumDirectoryPath . "\"
        directories["Log"]       := directories["Curatium"] . "Log\"
        directories["Project"]   := directories["Curatium"] . "Projects\" . RTrim(SubStr(projectName, 1, InStr(projectName, "(") - 1)) . "\"
        directories["Projects"]  := directories["Curatium"] . "Projects\"
        directories["Shared"]    := sharedDirectoryPath . "\"
        directories["Constants"] := directories["Shared"] . "Constants\"
        directories["Images"]    := directories["Shared"] . "Images\"
        directories["Libraries"] := directories["Shared"] . "Libraries (" . runtime["Library Release"] . ")" . "\"
        directories["Mappings"]  := directories["Shared"] . "Mappings\"
        directories["Spreadsheet Operations Template"] := directories["Shared"] . "Spreadsheet Operations Template\"

        environment["Display Resolution"] := A_ScreenWidth . "x" . A_ScreenHeight
        environment["DPI Scale"]          := Round(A_ScreenDPI / 96 * 100) . "%"

        paths["Project"]               := A_ScriptFullPath
        paths["Project Configuration"] := directories["Project"] . "Configuration (" . runtime["Project Name"] . ", Library Release " . runtime["Library Release"] . ").json"
        paths["Project Symbol Ledger"] := directories["Project"] . "Symbol Ledger (" . runtime["Project Name"] . ", Library Release " . runtime["Library Release"] . ").csv"
        paths["Application Library"] := directories["Libraries"] . "Application Library.ahk"
        paths["Base Library"]        := directories["Libraries"] . "Base Library.ahk"
        paths["Chrono Library"]      := directories["Libraries"] . "Chrono Library.ahk"
        paths["File Library"]        := directories["Libraries"] . "File Library.ahk"
        paths["Image Library"]       := directories["Libraries"] . "Image Library.ahk"
        paths["Logging Library"]     := directories["Libraries"] . "Logging Library.ahk"

        logging["Execution Log"].Push("Label or Application|Value")
        logging["Operation Log"].Push("Operation Sequence Number|Status|Query Performance Counter|UTC Timestamp File Time|Method or Context|Arguments or Error Message|Overlay Key|Overlay Value")
        logging["Run Telemetry"].Push("Label|Output")
        logging["Symbol Ledger"].Push("Reference|Type|Symbol")

        SetLogFilenames(telemetry["UTC Timestamp Precise"])

        for baseType in [94, 92, 90, 86, 80, 66, 62, 52] {
            EncodeIntegerToBase(0, baseType)
            DecodeBaseToInteger("A", baseType)
            EncodeSha256HexToBase("0000000000000000000000000000000000000000000000000000000000000000", baseType)
            DecodeBaseToSha256Hex("A", baseType)
        }
    }

    runtime["Operation Log Line Number"] := (logToFile)
        ? GetTextFileLineCount(paths["Operation Log"])
        : logging["Operation Log"].Length + 1

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        cycleCommandNameWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Begin", "Complete", "Fail", "Intermission")
        RegisterMethod("cycleCommandName As String [Whitelist: " . cycleCommandNameWhitelist . "], telemetrySamplingWindowIncreaseInMilliseconds As Integer [Optional]", methodName, A_LineFile, A_LineNumber + 9, Map(
            "Intermission Interval in Minutes", Map("Default", 5, "Floor", 1, "Ceiling", 60),
            "Telemetry Sampling Window in Milliseconds", Map("Default", telemetrySamplingWindowInMilliseconds, "Floor", 32, "Ceiling", 4096)
        ))

        if logging["Counters"]["Operation Sequence Number"] = 1 {
            logging["Counters"]["Operation Sequence Number"] := 0 ; One-time startup reset so LogEngine gets Operation Sequence Number 1 instead of ConfigureMethodSettings.
        }
    }
    operationTrace := BuildOperationTrace(methodName, telemetry["QPC Pre Timestamp"], telemetry["UTC Timestamp File Time"], telemetry["QPC Post Timestamp"], [cycleCommandName, telemetrySamplingWindowIncreaseInMilliseconds], "Log Engine")
    operationTrace := LogOperationBegan(operationTrace)

    switch cycleCommandName {
        case "Begin":        logging["Cycle"] := "Began"
        case "Complete":     logging["Cycle"] := "Completed"
        case "Fail":         logging["Cycle"] := "Failed"
        case "Intermission": logging["Cycle"] := "Intermission"
    }

    if logging["Cycle"] = "Began" {
        environment["Operating System"] := GetOperatingSystem()
        if environment["Operating System"]["Build Number"] < 19044 {
            LogOperationFailed(operationTrace, A_LineNumber, "Windows build " . environment["Operating System"]["Build Number"] . " (" . environment["Operating System"]["Full Name"] . ") is below the minimum required build 19044.")
        }

        if environment["Operating System"]["Bitness"] != "64-bit" {
            LogOperationFailed(operationTrace, A_LineNumber, "Operating system is not 64-bit (" . environment["Operating System"]["Bitness"] . ", " . environment["Operating System"]["Architecture"] . "). 64-bit is required.")
        }

        began     := overlay["Status"]["Began"]
        completed := overlay["Status"]["Completed"]
        failed    := overlay["Status"]["Failed"]

        heroesHash               := "221c6504b42787aff09b43cb85a93511e3e4c06f52c084694119637c6794817d"
        middleEarthHash          := "ffc72a6b738fdd75ea16964e6d43695c843ef2dea986d173196795e7d11d5dbd"
        natoPhoneticAlphabetHash := "4222037720c26e12cffba2514436bc4b5029cdc3b3ccaa34f827415e8d46bbcf"
        resolutionsHash          := "cc45d04bc98d76c9aa8ceb1e455c21082dfd8e6695c84b5382464bee2cd20364"
        scalesHash               := "91eb6122786767eb83c7d87c43610fb87018d20ef2c25e43d3d38f31f49ec18d"

        symbolLedgerSeedMap := Map(
            "Argument",
                ["", "|",
                "<Constraint: Base64>",
                "<Data Type: Array>", "<Data Type: Map>", "<Data Type: Object>",
                "Heroes", "Middle-earth", "NATO Phonetic Alphabet", "Resolutions", "Scales", heroesHash, middleEarthHash, natoPhoneticAlphabetHash, resolutionsHash, scalesHash,
                "Application Executable Directory Candidates", "Applications", "Command Line Executables", "File Signatures"],
            "Label",
                ["Project Name", "Library Release", "AutoHotkey Version", "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash",
                "Operating System", "Windows Installation Date", "Computer Name", "Computer Alias", "Username", "Time Zone Key Name", "Time Zone UTC Offset", "QPC Frequency", "Country or Region", "Display Language",
                "Regional Format", "Input Language", "Keyboard Layout", "Motherboard", "BIOS", "CPU", "Memory Size and Type", "System Disk", "System Disk Total Bytes", "System Disk Windows Total Size",
                "Display GPU", "Monitor", "Monitor Count", "Display Resolution", "Refresh Rate", "DPI Scale", "Color Mode", "Timeout Before Lock",

                "Run Telemetry Order", "Operation Log Line Number", "Duration in Milliseconds", "Number of Readings", "QPC Earliest Reading", "QPC Latest Reading", "QPC Pre Timestamp", "QPC Post Timestamp", "QPC Pre-Post Delta", "QPC Midpoint Timestamp",
                "Tick Count", "Tick Count Pre", "UTC Timestamp File Time", "UTC Timestamp Precise", "Computer Uptime in Seconds", "Session Uptime in Seconds", "Commit Total Bytes", "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent",
                "Kernel Total Bytes", "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes", "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes", "System Handle Count", "System Process Count", "System Thread Count",
                "System Disk Free Bytes", "System Disk Windows Free Size"],
            "Overlay",
                ["",
                "Initializing Variables" . began,     "Verifying Requirements" . began,     "Loading Code to Memory" . began,     "Selecting Configuration" . began,
                "Initializing Variables" . completed, "Verifying Requirements" . completed, "Loading Code to Memory" . completed, "Selecting Configuration" . completed,
                "Initializing Variables" . failed,    "Verifying Requirements" . failed,    "Loading Code to Memory" . failed,    "Selecting Configuration" . failed],
            "Value",
                ["",
                "Reference Multiple Dots", "Uninstall Install Location", "Uninstall Display Icon", "Reference", "App Paths",
                "32-bit", "64-bit", "DOS", "N/A", "OS/2", "PIF", "POSIX", "Windows 16-bit"],
            "Whitelist",
                ["",
                "Argument", "Context", "Error", "Label", "Method", "Overlay", "Value", "Whitelist",
                "Began", "Completed", "Failed",
                "ALT", "CTRL", "CONTROL", "SHIFT", "WIN", "WINDOWS",
                "Day-Month-Year", "Month-Day-Year", "Year-Month-Day",
                "Accessed", "Created", "Modified",
                "MD2", "MD4", "MD5", "SHA-1", "SHA-256", "SHA-384", "SHA-512",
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

        if FileExist(paths["Project Symbol Ledger"]) {
            projectSymbolLedgerContent := unset
            try {
                projectSymbolLedgerContent := FileRead(paths["Project Symbol Ledger"], "UTF-8")
            } catch as failedToReadProjectSymbolLedgerError {
                LogOperationFailed(operationTrace, A_LineNumber, "Failed to read Project Symbol Ledger: " . failedToReadProjectSymbolLedgerError.Message)
            }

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

        RemoveDuplicatesFromArray([])

        BatchAppendExecutionLog([])
        BatchAppendOperationLog([])
        BatchAppendSymbolLedger("", [])
        BatchAppendRunTelemetry([])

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
    }

    telemetry["System and Session Uptime"]  := GetSystemAndSessionUptime(telemetry["QPC Midpoint Timestamp"], telemetry["UTC Timestamp Integer"])
    telemetry["System Disk Space Snapshot"] := GetDriveSpaceSnapshot(constants["System Drive"])
    telemetry["System Resource Snapshot"]   := GetSystemResourceSnapshot()

    if logging["Cycle"] = "Began" {
        CombineCode("Intro", "Main")
        ComputeMouseMoveSpeed("0x0", "2x2")
        ConvertArrayToLineSeparatedString(["1st Line", "2nd Line"])
        ConvertHexStringToBase64("48656c6c6f20576f726c6421")
        ConvertStringToVbaStringExpression("Text")
        GetBase64FromFile(paths["Scales"])
        environment["Time Zone"] := GetTimeZone()
        KeyboardShortcut("CTRL", "F16")
        ModifyScreenCoordinates(2, 2, "0x0")

        AdjustTimestampByTimeAmount("2000-01-01 00:00:00", "Seconds", 1)
        ConvertIntegerToUtcTimestamp(telemetry["UTC Timestamp Integer"])
        ConvertUtcTimestampToInteger(telemetry["UTC Timestamp Precise"])
        ConvertLocalTimestampToUtcTimestampUsingTimeZoneKey("2020-01-01 12:00:00", system["Environment"]["Time Zone"]["Key Name"])
        ConvertUtcTimestampToLocalTimestampUsingTimeZoneKey("2020-01-01 12:00:00", system["Environment"]["Time Zone"]["Key Name"])
        ExtractTrailingDateAsIso("(01.01.2000)", "Month-Day-Year")
        GetDirectoryTimeAsTimestamp(directories["Constants"], "Created")
        GetFileTimeAsTimestamp(paths["Scales"], "Created")

        GetDirectoriesFromDirectory(directories["Constants"])
        GetFilesFromDirectory(directories["Constants"])
        GetFileHash(paths["Scales"], "SHA-256")
        GetPathComponents(paths["Scales"])
        GetTextFileLineCount(paths["Scales"])
        GetWindowsBinaryType("C:\Windows\System32\find.exe")
        ReadFile(paths["Scales"])
        SearchForUniqueFileInDirectory("Scales (2025-09-20)", directories["Constants"], "csv")

        OverlayIsVisible()

        constantValues := Map(
            "Heroes",                 "221c6504b42787aff09b43cb85a93511e3e4c06f52c084694119637c6794817d",
            "Middle-earth",           "ffc72a6b738fdd75ea16964e6d43695c843ef2dea986d173196795e7d11d5dbd",
            "NATO Phonetic Alphabet", "4222037720c26e12cffba2514436bc4b5029cdc3b3ccaa34f827415e8d46bbcf",
            "Resolutions",            "cc45d04bc98d76c9aa8ceb1e455c21082dfd8e6695c84b5382464bee2cd20364",
            "Scales",                 "91eb6122786767eb83c7d87c43610fb87018d20ef2c25e43d3d38f31f49ec18d"
        )

        for constant, hashValue in constantValues {
            content := ReadFileOnHashMatch(paths[constant], hashValue)
            constants[constant] := ParseDelimitedRowsToArrayOfMaps(content)
        }

        constants["Resolution Counters"] := Map()
        for index, resolutionRow in constants["Resolutions"] {
            resolutionRow["Counter"] := index

            resolutionParts := StrSplit(resolutionRow["Resolution"], "x")
            resolutionRow["Total Pixel Count"] := resolutionParts[1] * resolutionParts[2]

            constants["Resolution Counters"][resolutionRow["Resolution"]] := index
        }

        constants["Scale Counters"] := Map()
        for index, scaleRow in constants["Scales"] {
            scaleRow["Counter"] := index
            constants["Scale Counters"][scaleRow["Scale"]] := index
        }

        if dpiScaleValidation := ValidateDataUsingConstraint(environment["DPI Scale"], "String", "DPI Scale") {
            LogOperationFailed(operationTrace, A_LineNumber, dpiScaleValidation)
        }

        if displayResolutionValidation := ValidateDataUsingConstraint(environment["Display Resolution"], "String", "Display Resolution") {
            LogOperationFailed(operationTrace, A_LineNumber, displayResolutionValidation)
        }

        environment["Display Resolution Counter"] := constants["Resolution Counters"][environment["Display Resolution"]]
        environment["DPI Scale Counter"]          := constants["Scale Counters"][environment["DPI Scale"]]

        mappingValues := [
            "Application Executable Directory Candidates",
            "Applications",
            "Command Line Executables",
            "File Signatures"
        ]

        for mapping in mappingValues {
            fileHash := GetFileHash(paths[mapping], "SHA-256")
            content  := ReadFileOnHashMatch(paths[mapping], fileHash)
            mappings[mapping] := ParseDelimitedRowsToArrayOfMaps(content)
        }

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

        mappings["Applications"] := ConvertValueForKeyInArrayOfMapsToInteger("Counter", mappings["Applications"])

        mappings["Application Names"] := Map()
        for application in system["Mappings"]["Applications"] {
            mappings["Application Names"][application["Name"]] := application["Counter"]
        }

        ValidateDataUsingConstraint("Excel", "String", "Application Name")

        for applicationExecutableDirectoryCandidate in mappings["Application Executable Directory Candidates"] {
            applicationExecutableDirectoryCandidate["Source"] := "Shared"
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

        mappings["Spreadsheet Operations Template Releases"] := Map()

        outroReleases := GetFilesFromDirectory(system["Directories"]["Spreadsheet Operations Template"], "*Outro*")
        for release in outroReleases {
            filenameNoExtension := GetPathComponents(release)["Filename No Extension"]
            insideParenthesis   := StrReplace(filenameNoExtension, "Spreadsheet Operations Template (", "")
            insideParenthesis   := StrReplace(insideParenthesis, ") Outro", "")
            if StrLen(insideParenthesis) != 5 {
                releaseDate := ExtractTrailingDateAsIso(insideParenthesis, "Year-Month-Day")
                mappings["Spreadsheet Operations Template Releases"][insideParenthesis] := releaseDate["Extracted Date"]
            }
        }

        ValidateDataUsingConstraint("v0.39, 2024-02-16", "String", "Spreadsheet Operations Template")

        if !FileExist(paths["Project Configuration"]) {
            newLine              := constants["New Line"]
            defaultConfiguration := StrReplace(
            '{' . newLine .
                '    "Application Whitelist": [' . newLine .
                    '        ' .  newLine .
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
                    '        "Advanced Mode": ' .         'false' . newLine .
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
                '    "Run Telemetry": {' . newLine .
                '        "Duration in Milliseconds": false,' . newLine .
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
                '        "System Disk Windows Free Size": false' . newLine .
                '    }' . newLine .
            '}', "\", "\\")
            WriteTextToFile(defaultConfiguration, paths["Project Configuration"], "UTF-8", "Create")
        }

        importedConfiguration := unset

        jsongo.silent_error := false
        try {
            importedConfiguration := jsongo.Parse(FileRead(paths["Project Configuration"]))
        } catch as invalidJsonError {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to load Configuration File. " . StrReplace(invalidJsonError.Message, "`n", " "))
        }

        ValidateConfiguration(importedConfiguration)

        system["Configuration"] := importedConfiguration
        configuration := system["Configuration"]

        for key in [
            "Project Name", "Library Release", "AutoHotkey Version", "Time Zone Key Name", "Time Zone UTC Offset", "QPC Frequency", "Display Language", "Regional Format", "Input Language", "Keyboard Layout", "Display Resolution", "DPI Scale"
        ] {
            configuration["Execution Log"][key] := true
        }

        for key in [
            "Run Telemetry Order", "Operation Log Line Number", "QPC Midpoint Timestamp", "Tick Count", "UTC Timestamp File Time", "UTC Timestamp Precise"
        ] {
            configuration["Run Telemetry"][key] := true
        }

        if !configuration["Execution Log"]["Computer Alias"] {
            configuration["Settings"]["Computer Alias"] := ""
        }

        SetLogFilenames(telemetry["UTC Timestamp Precise"])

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

        configuration["Image Variant Preset"] := Map()
        for index, name in system["Constants"][system["Configuration"]["Settings"]["Image Variant Preset"]] {
            variantName := unset
            if system["Configuration"]["Settings"]["Image Variant Preset"] = "NATO Phonetic Alphabet" {
                variantName := name["Code Word"]
            } else {
                variantName := name["Name"]
            }

            firstCharacter := StrLower(SubStr(variantName, 1, 1))

            configuration["Image Variant Preset"][firstCharacter] := variantName

            if index = 16 {
                break
            }
        }

        if configuration["Settings"]["Advanced Mode"] {
            advancedMappingValues := [
                "System Management BIOS Type 17 Memory Device - Type",
                "Unified Extensible Firmware Interface Advanced Configuration and Power Interface ID Official Registry",
                "Unified Extensible Firmware Interface Plug and Play ID Official Registry",
                "Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry"
            ]

            for advancedMapping in advancedMappingValues {
                RegisterSymbol(paths[advancedMapping], "Argument")
            }

            for advancedMapping in advancedMappingValues {
                fileHash := GetFileHash(paths[advancedMapping], "SHA-256")
                content  := ReadFileOnHashMatch(paths[advancedMapping], fileHash)
                mappings[advancedMapping] := ParseDelimitedRowsToArrayOfMaps(content)
            }

            mappings["System Management BIOS Type 17 Memory Device - Type"] := ConvertValueForKeyInArrayOfMapsToInteger("Value", mappings["System Management BIOS Type 17 Memory Device - Type"])

            mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"] := Map()
            for manufacturer in mappings["Unified Extensible Firmware Interface Plug and Play ID Official Registry"] {
                mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"][manufacturer["Vendor ID"]] := manufacturer["Vendor Name"]
            }

            for manufacturer in mappings["Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry"] {
                mappings["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"][manufacturer["Vendor ID"]] := manufacturer["Vendor Name"]
            }
        }

        if configuration["Settings"]["Logging Mode"] = "All" {
            logToFile := true

            BatchAppendExecutionLog(logging["Execution Log"])
            BatchAppendOperationLog(logging["Operation Log"])
            BatchAppendRunTelemetry(logging["Run Telemetry"])
            BatchAppendSymbolLedger("", logging["Symbol Ledger"])

            logging["Execution Log"] := []
            logging["Operation Log"] := []
            logging["Run Telemetry"] := []
            logging["Symbol Ledger"] := []
        }

        environment["Color Mode"]          := GetColorMode()
        environment["Display Language"]    := GetDisplayLanguage()
        environment["Input Language"]      := GetInputLanguage()
        environment["International"]       := GetInternationalSnapshot()
        environment["Keyboard Layout"]     := GetActiveKeyboardLayout()
        environment["Refresh Rate"]        := GetActiveMonitorRefreshRateHz()
        environment["Regional Format"]     := environment["International"]["LocaleName"]
        environment["Timeout Before Lock"] := GetTimeoutBeforeLockInSeconds()

        hardware["Monitor Count"] := MonitorGetCount()

        if configuration["Settings"]["Advanced Mode"] {
            environment["Operating System"]["Installation Metadata"] := GetWindowsInstallationMetadata()

            hardware["CPU"]                  := GetCpu()
            hardware["Display GPU"]          := GetActiveDisplayGpu()
            hardware["Memory Size and Type"] := GetMemorySizeAndType()
            hardware["Monitor"]              := GetActiveMonitor()
            hardware["Motherboard"]          := GetMotherboard()
            hardware["Motherboard"]["BIOS"]  := GetBios()
            hardware["System Disk"]          := GetDiskModel(constants["System Drive"])
        }

        runtime["Project Hash"]             := GetFileHash(paths["Project"],             "SHA-256")
        runtime["Application Library Hash"] := GetFileHash(paths["Application Library"], "SHA-256")
        runtime["Base Library Hash"]        := GetFileHash(paths["Base Library"],        "SHA-256")
        runtime["Chrono Library Hash"]      := GetFileHash(paths["Chrono Library"],      "SHA-256")
        runtime["File Library Hash"]        := GetFileHash(paths["File Library"],        "SHA-256")
        runtime["Image Library Hash"]       := GetFileHash(paths["Image Library"],       "SHA-256")
        runtime["Logging Library Hash"]     := GetFileHash(paths["Logging Library"],     "SHA-256")

        executionLogLines := []
        for executionLogLine in [
            "Project Name" .             "|" . runtime["Project Name"],
            "Library Release" .          "|" . runtime["Library Release"],
            "AutoHotkey Version" .       "|" . runtime["AutoHotkey Version"],
            "Project Hash" .             "|" . EncodeSha256HexToBase(runtime["Project Hash"], 86),
            "Application Library Hash" . "|" . EncodeSha256HexToBase(runtime["Application Library Hash"], 86),
            "Base Library Hash" .        "|" . EncodeSha256HexToBase(runtime["Base Library Hash"], 86),
            "Chrono Library Hash" .      "|" . EncodeSha256HexToBase(runtime["Chrono Library Hash"], 86),
            "File Library Hash" .        "|" . EncodeSha256HexToBase(runtime["File Library Hash"], 86),
            "Image Library Hash" .       "|" . EncodeSha256HexToBase(runtime["Image Library Hash"], 86),
            "Logging Library Hash" .     "|" . EncodeSha256HexToBase(runtime["Logging Library Hash"], 86),
            "Operating System" .         "|" . environment["Operating System"]["Full Name"]
        ] {
            executionLogLines.Push(executionLogLine)
        }

        if configuration["Settings"]["Advanced Mode"] {
            executionLogLines.Push("Windows Installation Date" . "|" . environment["Operating System"]["Installation Metadata"]["Earliest Recorded Installation UTC Timestamp"])
        }

        for executionLogLine in [
            "Computer Name" .        "|" . environment["Computer Name"],
            "Computer Alias" .       "|" . configuration["Settings"]["Computer Alias"],
            "Username" .             "|" . environment["Username"],
            "Time Zone Key Name" .   "|" . environment["Time Zone"]["Key Name"],
            "Time Zone UTC Offset" . "|" . environment["Time Zone"]["UTC Offset"],
            "QPC Frequency" .        "|" . environment["QPC Frequency"],
            "Country or Region" .    "|" . environment["International"]["Geo"]["Friendly Name"],
            "Display Language" .     "|" . environment["Display Language"],
            "Regional Format" .      "|" . environment["Regional Format"],
            "Input Language" .       "|" . environment["Input Language"],
            "Keyboard Layout" .      "|" . environment["Keyboard Layout"]
        ] {
            executionLogLines.Push(executionLogLine)
        }

        if configuration["Settings"]["Advanced Mode"] {
            for executionLogLine in [
                "Motherboard" .                    "|" . hardware["Motherboard"]["Full Name"],
                "BIOS" .                           "|" . hardware["Motherboard"]["BIOS"],
                "CPU" .                            "|" . hardware["CPU"],
                "Memory Size and Type" .           "|" . hardware["Memory Size and Type"],
                "System Disk" .                    "|" . hardware["System Disk"],
                "System Disk Total Bytes" .        "|" . telemetry["System Disk Space Snapshot"]["Total Bytes"],
                "System Disk Windows Total Size" . "|" . telemetry["System Disk Space Snapshot"]["Windows Total Size"],
                "Display GPU" .                    "|" . hardware["Display GPU"],
                "Monitor" .                        "|" . hardware["Monitor"]
            ] {
                executionLogLines.Push(executionLogLine)
            }
        }

        for executionLogLine in [
            "Monitor Count" .       "|" . hardware["Monitor Count"],
            "Display Resolution" .  "|" . environment["Display Resolution"],
            "Refresh Rate" .        "|" . environment["Refresh Rate"],
            "DPI Scale" .           "|" . environment["DPI Scale"],
            "Color Mode" .          "|" . environment["Color Mode"],
            "Timeout Before Lock" . "|" . environment["Timeout Before Lock"]
        ] {
            executionLogLines.Push(executionLogLine)
        }

        for executionLogLine in executionLogLines {
            labelPipePosition := InStr(executionLogLine, "|")
            labelOfExecutionLogLine := SubStr(executionLogLine, 1, labelPipePosition - 1)
            remainderOfExecutionLogLine := SubStr(executionLogLine, labelPipePosition)
            valueOfExecutionLogLine := SubStr(remainderOfExecutionLogLine, 2)

            if configuration["Execution Log"][labelOfExecutionLogLine] {
                logging["Execution Log"].Push(RegisterSymbol(labelOfExecutionLogLine, "Label") . "|" . RegisterSymbol(valueOfExecutionLogLine, "Value"))
            }
        }

        if configuration["Settings"]["Logging Mode"] = "All" {
            BatchAppendExecutionLog(logging["Execution Log"])

            logging["Execution Log"] := []
        }
    }

    if configuration.Count != 0 {
        qpcIntermissionThreshold := telemetry["QPC Midpoint Timestamp"] + (configuration["Settings"]["Intermission Interval"] * 60 * environment["QPC Frequency"])

        for runTelemetryLine in [
            "Run Telemetry Order" .           "|" . logging["Counters"]["Run Telemetry Order"],
            "Operation Log Line Number" .     "|" . runtime["Operation Log Line Number"],
            "Duration in Milliseconds" .      "|" . telemetry["Duration in Milliseconds"],
            "Number of Readings" .            "|" . telemetry["Number of Readings"],
            "QPC Earliest Reading" .          "|" . telemetry["QPC Earliest Reading"],
            "QPC Latest Reading" .            "|" . telemetry["QPC Latest Reading"],
            "QPC Pre Timestamp" .             "|" . telemetry["QPC Pre Timestamp"],
            "QPC Post Timestamp" .            "|" . telemetry["QPC Post Timestamp"],
            "QPC Pre-Post Delta" .            "|" . telemetry["QPC Pre-Post Delta"],
            "QPC Midpoint Timestamp" .        "|" . telemetry["QPC Midpoint Timestamp"],
            "Tick Count" .                    "|" . telemetry["Tick Count"],
            "Tick Count Pre" .                "|" . telemetry["Tick Count Pre"],
            "UTC Timestamp File Time" .       "|" . telemetry["UTC Timestamp File Time"],
            "UTC Timestamp Precise" .         "|" . telemetry["UTC Timestamp Precise"],
            "Computer Uptime in Seconds" .    "|" . telemetry["System and Session Uptime"]["Computer Uptime in Seconds"],
            "Session Uptime in Seconds" .     "|" . telemetry["System and Session Uptime"]["Session Uptime in Seconds"],
            "Commit Total Bytes" .            "|" . telemetry["System Resource Snapshot"]["Commit Total Bytes"],
            "Commit Limit Bytes" .            "|" . telemetry["System Resource Snapshot"]["Commit Limit Bytes"],
            "Commit Peak Bytes" .             "|" . telemetry["System Resource Snapshot"]["Commit Peak Bytes"],
            "Commit Used Percent" .           "|" . telemetry["System Resource Snapshot"]["Commit Used Percent"],
            "Kernel Total Bytes" .            "|" . telemetry["System Resource Snapshot"]["Kernel Total Bytes"],
            "Kernel Paged Bytes" .            "|" . telemetry["System Resource Snapshot"]["Kernel Paged Bytes"],
            "Kernel Nonpaged Bytes" .         "|" . telemetry["System Resource Snapshot"]["Kernel Nonpaged Bytes"],
            "Physical Used Bytes" .           "|" . telemetry["System Resource Snapshot"]["Physical Used Bytes"],
            "Physical Total Bytes" .          "|" . telemetry["System Resource Snapshot"]["Physical Total Bytes"],
            "Physical Used Percent" .         "|" . telemetry["System Resource Snapshot"]["Physical Used Percent"],
            "System Cache Bytes" .            "|" . telemetry["System Resource Snapshot"]["System Cache Bytes"],
            "System Handle Count" .           "|" . telemetry["System Resource Snapshot"]["System Handle Count"],
            "System Process Count" .          "|" . telemetry["System Resource Snapshot"]["System Process Count"],
            "System Thread Count" .           "|" . telemetry["System Resource Snapshot"]["System Thread Count"],
            "System Disk Free Bytes" .        "|" . telemetry["System Disk Space Snapshot"]["Free Bytes"],
            "System Disk Windows Free Size" . "|" . telemetry["System Disk Space Snapshot"]["Windows Free Size"]
        ] {
            labelPipePosition := InStr(runTelemetryLine, "|")
            labelOfRunTelemetryLine := SubStr(runTelemetryLine, 1, labelPipePosition - 1)
            remainderOfRunTelemetryLine := SubStr(runTelemetryLine, labelPipePosition)

            if configuration["Run Telemetry"][labelOfRunTelemetryLine] {
                logging["Run Telemetry"].Push(RegisterSymbol(labelOfRunTelemetryLine, "Label") . remainderOfRunTelemetryLine)
            }
        }
    } else {
        configuration["Settings"] := Map()
        configuration["Settings"]["Logging Mode"] := "Off"
    }

    if configuration["Settings"]["Logging Mode"] != "Off" {
        if logging["Cycle"] = "Failed" && configuration["Settings"]["Logging Mode"] = "Failures Only" {
            logToFile := true

            BatchAppendExecutionLog(logging["Execution Log"])
            BatchAppendOperationLog(logging["Operation Log"])
            BatchAppendRunTelemetry(logging["Run Telemetry"])
            BatchAppendSymbolLedger("", logging["Symbol Ledger"])

            logging["Execution Log"] := []
            logging["Operation Log"] := []
            logging["Run Telemetry"] := []
            logging["Symbol Ledger"] := []
        }

        if configuration["Settings"]["Logging Mode"] = "All" {
            BatchAppendRunTelemetry(logging["Run Telemetry"])

            logging["Run Telemetry"] := []
        }
    }

    LogOperationCompleted(operationTrace)

    if logging["Cycle"] = "Completed" || logging["Cycle"] = "Failed" {
        windowHandle  := overlay["GUI"].Hwnd
        windowVisible := unset

        if system["Configuration"].Has("Settings") && system["Configuration"]["Settings"].Has("Termination Action") && system["Configuration"]["Settings"]["Termination Action"] = "Make Overlay Opaque and Wait for Escape" {
            if DllCall("User32\IsWindowVisible", "Ptr", windowHandle) {
                windowVisible := true
            } else {
                windowVisible := false
            }

            if windowVisible {
                WinSetTransparent(255, "ahk_id " . overlay["GUI"].Hwnd)
            }
        }

        timestampNow := A_Now

        logKeys := ["Execution Log", "Operation Log", "Run Telemetry", "Symbol Ledger"]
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

        if logging["Cycle"] = "Completed" && system["Configuration"].Has("Settings") && system["Configuration"]["Settings"].Has("Termination Action") && system["Configuration"]["Settings"]["Termination Action"] = "Exit Application" {
            ExitApp()
        }

        logging["Cycle"] := "Stopped"
    }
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
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

    WinSetTransparent(transparencyValue, "ahk_id " . overlay["GUI"].Hwnd)

    LogOperationCompleted(operationTrace)
}

OverlayChangeVisibility() {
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
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Overlay Change Visibility")
    operationTrace := LogOperationBegan(operationTrace)

    if DllCall("User32\IsWindowVisible", "Ptr", overlay["GUI"].Hwnd) {
        overlay["GUI"].Hide()
    } else {
        overlay["GUI"].Show("NoActivate")
    }

    LogOperationCompleted(operationTrace)
}

OverlayHideLogForMethod(methodNameInput) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("methodNameInput As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [methodNameInput], "Overlay Hide Log for Method")
    overlayValue   := "Overlay Hide Log for Method (" . methodNameInput . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

    global methodRegistry

    if !methodRegistry.Has(methodNameInput) {
        LogOperationFailed(operationTrace, A_LineNumber, 'Method "' . methodNameInput . '" not registered.')
    }

    methodRegistry[methodNameInput]["Overlay Log"] := false

    LogOperationCompleted(operationTrace)
}

OverlayShowLogForMethod(methodNameInput) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("methodNameInput As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [methodNameInput], "Overlay Show Log for Method")
    overlayValue   := "Overlay Show Log for Method (" . methodNameInput . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

    global methodRegistry

    if methodRegistry.Has(methodNameInput) {
        methodRegistry[methodNameInput]["Overlay Log"] := true
    } else {
        methodRegistry[methodNameInput] := Map(
            "Overlay Log", true
        )
    }

    LogOperationCompleted(operationTrace)
}

OverlayStart() {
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
            "Overlay Transparency", Map("Default", 172, "Floor", 0, "Ceiling", 255),
            "Font Size", Map("Default", 10, "Floor", 6, "Ceiling", 24)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Overlay Start")
    operationTrace := LogOperationBegan(operationTrace)

    global overlay

    settings := methodRegistry[methodName]["Settings"]

    baseLogicalWidth    := settings["Base Logical Width"]["Value"]
    baseLogicalHeight   := settings["Base Logical Height"]["Value"]
    overlayTransparency := settings["Overlay Transparency"]["Value"]
    fontSize            := settings["Font Size"]["Value"]

    overlay["GUI"].BackColor := "0x000000"
    overlay["GUI"].SetFont("s" . fontSize . " cWhite", "Consolas")
    overlay["GUI"].MarginX := 0
    overlay["GUI"].MarginY := 0

    statusTextControl := overlay["GUI"].Add("Text", "vStatusText w" . baseLogicalWidth . " h" . baseLogicalHeight . " +0x1", "")

    measureVisualRectangle := () => (
        overlay["GUI"].Show("Hide AutoSize"),
        rectBuffer := Buffer(16, 0),
        DllCall("Dwmapi\DwmGetWindowAttribute", "Ptr", overlay["GUI"].Hwnd, "Int", 9, "Ptr", rectBuffer, "Int", 16),
        Map(
            "Left",   NumGet(rectBuffer,  0, "Int"),
            "Top",    NumGet(rectBuffer,  4, "Int"),
            "Right",  NumGet(rectBuffer,  8, "Int"),
            "Bottom", NumGet(rectBuffer, 12, "Int")
        )
    )

    visualRectangle := measureVisualRectangle()
    visualWidth     := visualRectangle["Right"]  - visualRectangle["Left"]
    visualHeight    := visualRectangle["Bottom"] - visualRectangle["Top"]

    ; Ensure the *visual* size is even on both axes. If an axis is odd, nudge the client by +1 logical pixel on that axis and re-measure.
    adjustAttemptsForWidth := 0
    while Mod(visualWidth, 2) && adjustAttemptsForWidth < 6 {
        baseLogicalWidth += 1
        statusTextControl.Move(, , baseLogicalWidth, baseLogicalHeight)
        visualRectangle := measureVisualRectangle()
        visualWidth     := visualRectangle["Right"] - visualRectangle["Left"]
        adjustAttemptsForWidth += 1
    }

    adjustAttemptsForHeight := 0
    while Mod(visualHeight, 2) && adjustAttemptsForHeight < 6 {
        baseLogicalHeight += 1
        statusTextControl.Move(, , baseLogicalWidth, baseLogicalHeight)
        visualRectangle := measureVisualRectangle()
        visualHeight    := visualRectangle["Bottom"] - visualRectangle["Top"]
        adjustAttemptsForHeight += 1
    }

    MonitorGetWorkArea(1, &workLeft, &workTop, &workRight, &workBottom)
    workAreaWidth  := workRight  - workLeft
    workAreaHeight := workBottom - workTop

    centeredX := Round(workLeft + (workAreaWidth  - visualWidth)  / 2)
    centeredY := Round(workTop  + (workAreaHeight - visualHeight) / 2)

    overlay["GUI"].Show("x" . centeredX . " y" . centeredY . " NoActivate")
    WinSetTransparent(overlayTransparency, overlay["GUI"].Hwnd)

    LogOperationCompleted(operationTrace)
}

OverlayUpdateCustomLine(overlayKey, overlayValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("overlayKey As Integer, overlayValue As String [Optional] [Constraint: Single Line]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [overlayKey, overlayValue])

    operationTrace["Operation Sequence Number Symbol"] := EncodeIntegerToBase(operationTrace["Operation Sequence Number"], 94)

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    status                  := "B"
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

    logRecord := operationSequenceNumber . "|" . status . "|" . queryPerformanceCounter . "|" . utcTimestampFileTime . "|" . methodOrContext . "|" . argumentsOrErrorMessage . "|" . overlayKey . "|" . overlayValueSymbol

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    OverlayUpdateLine(overlayKey, overlayValue)

    LogOperationCompleted(operationTrace)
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
    operationTrace := LogOperationBegan(operationTrace)

    LogOperationFailed(operationTrace, A_LineNumber, "Macro stopped early by pressing escape.")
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
        parameterName     := parameterContract["Parameter Name"]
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

            validationSummary .= 'Parameter "' . parameterName . '" failed validation. ' . issue
        }
    }

    if validationSummary = "" {
        return operationTrace
    } else {
        operationTrace["Validation"] := validationSummary

        LogOperationBegan(operationTrace)
    }
}

LogOperationBegan(operationTrace, overlayValue := unset) {
    hasValidation := operationTrace.Has("Validation")
    methodName    := operationTrace["Method Name"]

    operationTrace["Operation Sequence Number Symbol"] := EncodeIntegerToBase(operationTrace["Operation Sequence Number"], 94)

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    status                  := "B"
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
        argumentsLength := operationTrace["Arguments"].Length
        argumentsFull   := ""
        argumentsLog    := ""

        parameterContracts := methodRegistry[methodName]["Parameter Contracts"]
        for index, argument in operationTrace["Arguments"] {
            parameterContract := parameterContracts[index]
            dataType          := parameterContract["Data Type"]
            constraint        := parameterContract["Constraint"]
            whitelist         := parameterContract["Whitelist"]

            argumentValueFull := argument
            argumentValueLog  := argument

            switch dataType {
                case "Array", "Map":
                    argumentValueFull := "<Data Type: " . Type(argument) . ">"
                    argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                    argumentValueFull := Format('"{1}"', argumentValueFull)
                    argumentValueLog  := Format('"{1}"', argumentValueLog)
                case "Integer":
                    if Type(argument) != dataType {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                        argumentValueFull := Format('"{1}"', argumentValueFull)
                        argumentValueLog  := Format('"{1}"', argumentValueLog)
                    }
                case "Object":
                    argumentValueFull := "<Data Type: Object>"
                    argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                    argumentValueFull := Format('"{1}"', argumentValueFull)
                    argumentValueLog  := Format('"{1}"', argumentValueLog)
                case "String":
                    if Type(argument) != dataType {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                    } else if constraint = "Base64" {
                        argumentValueFull := "<Constraint: Base64>"
                    } else if InStr(argument, "`n") || InStr(argument, "`r") {
                        StrReplace(argument, "`n", "", , &lineBreakCount)
                        if lineBreakCount = 0 {
                            StrReplace(argument, "`r", "", , &lineBreakCount)
                        }

                        argumentValueFull := "<Text Block Rows: " . (lineBreakCount + 1) . ">"
                    } else {
                        if StrLen(argument) > 256 {
                            argumentValueFull := SubStr(argument, 1, 255) . "…"
                        }
                    }

                    if whitelist.Length != 0 && !hasValidation {
                        argumentValueLog := symbolLedger["Whitelist"][argumentValueLog]
                        argumentValueLog := Format('\{1}\', argumentValueLog)
                    } else {
                        argumentValueLog := RegisterSymbol(argumentValueFull, "Argument")
                        argumentValueLog := Format('"{1}"', argumentValueLog)
                    }

                    argumentValueFull := Format('"{1}"', argumentValueFull)
                case "Variant":
                    if Type(argument) = "String" {
                        if constraint = "Base64" {
                            argumentValueFull := "<Constraint: Base64>"
                        } else if InStr(argument, "`n") || InStr(argument, "`r") {
                            StrReplace(argument, "`n", "", , &lineBreakCount)
                            if lineBreakCount = 0 {
                                StrReplace(argument, "`r", "", , &lineBreakCount)
                            }

                            argumentValueFull := "<Text Block Rows: " . (lineBreakCount + 1) . ">"
                        } else if StrLen(argument) > 256 {
                            argumentValueFull := SubStr(argument, 1, 255) . "…"
                        }

                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                        argumentValueFull := Format('"{1}"', argumentValueFull)
                        argumentValueLog  := Format('"{1}"', argumentValueLog)
                    } else if Type(argument) != "Integer" {
                        argumentValueFull := "<Data Type: " . Type(argument) . ">"
                        argumentValueLog  := RegisterSymbol(argumentValueFull, "Argument")

                        argumentValueFull := Format('"{1}"', argumentValueFull)
                        argumentValueLog  := Format('"{1}"', argumentValueLog)
                    }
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
            OverlayUpdateLine(operationTrace["Overlay Key"], operationTrace["Overlay Value"] . overlay["Status"]["Began"])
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
            LogEngine("Intermission")
        }
    }
}

LogOperationFailed(operationTrace, errorLineNumber := 0, errorMessage := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    if !operationTrace.Has("Operation Sequence Number Symbol") {
        LogOperationBegan(operationTrace)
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
    errorMessageDialogPrompt := "Declaration: " .  declaration . " (" . system["Runtime"]["Library Release"] . ")" . newLine . parametersAndArguments . "Line Number: " . errorLineNumber . newLine
    errorMessageOperationLog := RegisterSymbol(StrReplace(errorMessageDialogPrompt . "Error Output: " . errorMessage, newLine, "|"), "Error")
    windowTitle              := "AutoHotkey v" . system["Runtime"]["AutoHotkey Version"] . ": " . A_ScriptName

    context := ""
    if operationTrace.Has("Context") {
        context := RegisterSymbol(operationTrace["Context"], "Context")
    }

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
        utcTimestampFileTime      "|" . ; UTC Timestamp File Time
        context                   "|" . ; Method or Context
        errorMessageOperationLog        ; Arguments or Error Message

    (logToFile)
        ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW")
        : system["Logging"]["Operation Log"].Push(logRecord)

    LogEngine("Fail")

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
            LogEngine("Intermission")
        }
    }
}

OverlayUpdateLine(overlayKey, overlayValue) {
    global overlay

    if !overlay["Lines"].Has(overlayKey) {
        overlay["Order"].Push(overlayKey)
    }
    overlay["Lines"][overlayKey] := overlayValue

    newText := ""
    for lineKey in overlay["Order"] {
        newText .= (newText != "" ? "`n" : "") . overlay["Lines"][lineKey]
    }
    overlay["GUI"]["StatusText"].Text := newText
}

OverlayUpdateStatus(operationTrace, newStatus) {
    global overlay

    overlaykey := operationTrace["Overlay Key"]

    currentText := overlay["Lines"][overlayKey]
    switch newStatus {
        case "Skipped":
            OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Skipped"]))
        case "Completed":
            OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Completed"]))
        case "Failed":
            OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Failed"]))
    }
}

RegisterSymbol(value, symbolType, writeToSymbolLedger := true) {
    global symbolLedger
    global system

    typeLedger := symbolLedger[symbolType]
    if typeLedger.Has(value) {
        return typeLedger[value]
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

    logNames          := ["Execution Log", "Operation Log", "Run Telemetry", "Symbol Ledger"]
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
    digitBytesBuffer := Buffer(baseRadix, 0)
    StrPut(baseCharacters, digitBytesBuffer, baseRadix, "CP0")

    baseCharacterSetResult := {
        BaseType:         baseType,
        Characters:       baseCharacters,
        BaseRadix:        baseRadix,
        ZeroChar:         baseCharacterArray[1],
        MaxChar:          baseCharacterArray[-1],
        BitsPerChar:      bitsPerChar,
        ChunkRadix4:      baseRadix ** 4,
        DigitMap:         baseDigitByCharacterMap,
        CharArray:        baseCharacterArray,
        DigitBytes:       digitBytesBuffer,
        DigitBytesPtr:    digitBytesBuffer.Ptr,
        DigitMapBytes:    digitMapBytesBuffer,
        DigitMapBytesPtr: digitMapBytesBuffer.Ptr,
        Int64Length:      Ceil(64 / bitsPerChar),
        UuidLength:       Ceil(128 / bitsPerChar),
        Sha256Length:     Ceil(256 / bitsPerChar),
        Sha512Length:     Ceil(512 / bitsPerChar)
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
    chunkRadix     := cachedCharacterSet.ChunkRadix4
    charArray      := cachedCharacterSet.CharArray
    requiredLength := cachedCharacterSet.Sha256Length

    limbs := [0, 0, 0, 0, 0, 0, 0, 0]
    firstNonZeroLimbIndex := 9

    Loop 8 {
        limbValue := Integer("0x" . SubStr(hexSha256, (A_Index - 1) * 8 + 1, 8))
        limbs[A_Index] := limbValue
        if limbValue != 0 && firstNonZeroLimbIndex = 9 {
            firstNonZeroLimbIndex := A_Index
        }
    }

    baseText := ""
    while firstNonZeroLimbIndex <= 8 {
        chunkRemainder := 0
        nextFirstNonZeroLimbIndex := 9
        limbIndex := firstNonZeroLimbIndex

        while limbIndex <= 8 {
            accumulator      := (chunkRemainder << 32) | limbs[limbIndex]
            quotientLimb     := accumulator // chunkRadix
            chunkRemainder   := accumulator - quotientLimb * chunkRadix
            limbs[limbIndex] := quotientLimb

            if quotientLimb != 0 && nextFirstNonZeroLimbIndex = 9 {
                nextFirstNonZeroLimbIndex := limbIndex
            }

            limbIndex += 1
        }

        if nextFirstNonZeroLimbIndex <= 8 {
            digit4 := Mod(chunkRemainder, baseRadix)
            chunkRemainder //= baseRadix
            digit3 := Mod(chunkRemainder, baseRadix)
            chunkRemainder //= baseRadix
            digit2 := Mod(chunkRemainder, baseRadix)
            digit1 := chunkRemainder // baseRadix
            baseText := charArray[digit1 + 1] . charArray[digit2 + 1] . charArray[digit3 + 1] . charArray[digit4 + 1] . baseText
        } else {
            while chunkRemainder > 0 {
                baseText := charArray[Mod(chunkRemainder, baseRadix) + 1] . baseText
                chunkRemainder //= baseRadix
            }
        }

        firstNonZeroLimbIndex := nextFirstNonZeroLimbIndex
    }

    paddingLength := requiredLength - StrLen(baseText)
    if paddingLength > 0 {
        baseText := StrReplace(Format("{:" . paddingLength . "}", ""), " ", cachedCharacterSet.ZeroChar) . baseText
    }

    return baseText
}

DecodeBaseToSha256Hex(baseText, baseType) {
    static cachedCharacterSetsByBase := Map()
    if !(cachedCharacterSet := cachedCharacterSetsByBase.Get(baseType, 0)) {
        cachedCharacterSet := cachedCharacterSetsByBase[baseType] := GetBaseCharacterSet(baseType)
    }

    baseRadix        := cachedCharacterSet.BaseRadix
    chunkRadix       := cachedCharacterSet.ChunkRadix4
    digitMapBytesPtr := cachedCharacterSet.DigitMapBytesPtr

    limbs      := [0, 0, 0, 0, 0, 0, 0, 0]
    textPtr    := StrPtr(baseText)
    byteLength := StrLen(baseText) * 2
    offset     := 0

    while offset < byteLength {
        remainingBytes := byteLength - offset

        if remainingBytes >= 8 {
            chunkValue := NumGet(digitMapBytesPtr, NumGet(textPtr, offset, "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 2, "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 4, "UShort"), "UChar")
            chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset + 6, "UShort"), "UChar")
            chunkMultiplier := chunkRadix
            offset += 8
        } else {
            chunkValue := 0
            chunkMultiplier := 1

            while offset < byteLength {
                chunkValue := chunkValue * baseRadix + NumGet(digitMapBytesPtr, NumGet(textPtr, offset, "UShort"), "UChar")
                chunkMultiplier *= baseRadix
                offset += 2
            }
        }

        carryValue := chunkValue
        limbIndex := 8
        while limbIndex >= 1 {
            productValue := limbs[limbIndex] * chunkMultiplier + carryValue
            limbs[limbIndex] := productValue & 0xFFFFFFFF
            carryValue := productValue >> 32
            limbIndex -= 1
        }
    }

    hexOutput := Format("{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}{:08x}", limbs*)

    return hexOutput
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

BatchAppendExecutionLog(executionLogLines) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("executionLogLines as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [executionLogLines])

    newLine := system["Constants"]["New Line"]

    executionLogLineCount := executionLogLines.Length
    if executionLogLineCount != 0 {
        consolidatedExecutionLog := ""
        for index, line in executionLogLines {
            if executionLogLineCount != index {
                consolidatedExecutionLog .= line . newLine
            } else {
                consolidatedExecutionLog .= line
            }
        }

        (logToFile)
            ? FileAppend(consolidatedExecutionLog . newLine, system["Paths"]["Execution Log"], "UTF-8-RAW")
            : system["Logging"]["Execution Log"].Push(consolidatedExecutionLog)
    }
}

BatchAppendOperationLog(operationLogLines) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("operationLogLines as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [operationLogLines])

    newLine := system["Constants"]["New Line"]

    operationLogLineCount := operationLogLines.Length
    if operationLogLineCount != 0 {
        consolidatedOperationLog := ""
        for index, line in operationLogLines {
            if operationLogLineCount != index {
                consolidatedOperationLog .= line . newLine
            } else {
                consolidatedOperationLog .= line
            }
        }

        (logToFile)
            ? FileAppend(consolidatedOperationLog . newLine, system["Paths"]["Operation Log"], "UTF-8-RAW")
            : system["Logging"]["Operation Log"].Push(consolidatedOperationLog)
    }
}

BatchAppendRunTelemetry(runTelemetryLines) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("runTelemetryLines as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [runTelemetryLines])

    newLine := system["Constants"]["New Line"]

    runTelemetryLineCount := runTelemetryLines.Length
    if runTelemetryLineCount != 0 {
        consolidatedRunTelemetry := ""
        for index, line in runTelemetryLines {
            if runTelemetryLineCount != index {
                consolidatedRunTelemetry .= line . newLine
            } else {
                consolidatedRunTelemetry .= line
            }
        }

        (logToFile)
            ? FileAppend(consolidatedRunTelemetry . newLine, system["Paths"]["Run Telemetry"], "UTF-8-RAW")
            : system["Logging"]["Run Telemetry"].Push(consolidatedRunTelemetry)
    }
}

BatchAppendSymbolLedger(symbolType, symbolLedgerLines) {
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
        if symbolType = "" {
            for line in symbolLedgerLines {
                uniqueSymbolLines.Push(line)
            }
        } else {
            symbolTypeLedger := symbolLedger[symbolType]
            for line in symbolLedgerLines {
                if !symbolTypeLedger.Has(line) {
                    uniqueSymbolLines.Push(line)
                }
            }
        }

        uniqueSymbolLines     := RemoveDuplicatesFromArray(uniqueSymbolLines)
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

    windowHandle  := overlay["GUI"].Hwnd
    windowVisible := unset

    if DllCall("User32\IsWindowVisible", "Ptr", windowHandle) {
        windowVisible := true
    } else {
        windowVisible := false
    }

    return windowVisible
}