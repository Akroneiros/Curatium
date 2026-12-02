#Requires AutoHotkey v2.0
#Include ..\jsongo_AHKv2 (2025-02-26)\jsongo.v2.ahk
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Image Library.ahk

$Esc:: {
    if system["Logging"]["Cycle"] != "Stopped" {
        Critical "On"
        StopMacro()
    } else {
        ExitApp()
    }
}

LogEngine(cycleCommandName) {
    global methodRegistry
    global symbolLedger
    global system
    global logToFile
    global qpcIntermissionThreshold

    settings := methodRegistry["LogEngine"]["Settings"]

    telemetryDurationInMilliseconds := settings["Telemetry Duration in Milliseconds"]["Value"]

    if !system["Environment"].Has("QPC Frequency") {
        ; https://learn.microsoft.com/en-us/windows/win32/sysinfo/acquiring-high-resolution-time-stamps
        DllCall("QueryPerformanceFrequency", "Int64*", &queryPerformanceCounterFrequency := 0, "Int")
        system["Environment"]["QPC Frequency"] := queryPerformanceCounterFrequency
    }

    system["Telemetry"] := TelemetryTimestamp(telemetryDurationInMilliseconds)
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

    operationLogLineNumber   := 2
    qpcIntermissionThreshold := telemetry["QPC Midpoint Timestamp"] + 7339040223

    if logging["Cycle"] = "Pending" {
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

        for baseCharacterSet in [
            94, 92, 86, 66, 62, 52
        ] {
            GetBaseCharacterSet(baseCharacterSet)
        }

        SetLogFilenames(telemetry["UTC Timestamp Precise"])

        logging["Execution Log"].Push("Label or Application|Value")
        logging["Operation Log"].Push("Operation Sequence Number|Status|Query Performance Counter|UTC Timestamp File Time|Method or Context|Arguments or Error Message|Overlay Key|Overlay Value")
        logging["Run Telemetry"].Push("Label|Output")
        logging["Symbol Ledger"].Push("Reference|Type|Symbol")

        began     := overlay["Status"]["Began"]
        completed := overlay["Status"]["Completed"]
        failed    := overlay["Status"]["Failed"]

        heroesHash               := "221c6504b42787aff09b43cb85a93511e3e4c06f52c084694119637c6794817d"
        middleEarthHash          := "ffc72a6b738fdd75ea16964e6d43695c843ef2dea986d173196795e7d11d5dbd"
        natoPhoneticAlphabetHash := "4222037720c26e12cffba2514436bc4b5029cdc3b3ccaa34f827415e8d46bbcf"
        resolutionsHash          := "cc45d04bc98d76c9aa8ceb1e455c21082dfd8e6695c84b5382464bee2cd20364"
        scalesHash               := "91eb6122786767eb83c7d87c43610fb87018d20ef2c25e43d3d38f31f49ec18d"      

        initialSymbols := Map(
            "Argument",
                ["", "|",
                "<Constraint: Base64>",
                "<Data Type: Array>", "<Data Type: Map>", "<Data Type: Object>",
                "Heroes", "Middle-earth", "NATO Phonetic Alphabet", "Resolutions", "Scales", heroesHash, middleEarthHash, natoPhoneticAlphabetHash, resolutionsHash, scalesHash,
                "Application Executable Directory Candidates", "Applications", "Command Line Executables", "File Signatures"],
            "Context",
                [""],
            "Error",
                ["Macro stopped early by pressing escape."],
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
                "Began", "Begin", "Complete", "Completed", "Fail", "Failed", "Intermission",
                "ALT", "CTRL", "CONTROL", "SHIFT", "WIN", "WINDOWS",
                "Day-Month-Year", "Month-Day-Year", "Year-Month-Day",
                "Accessed", "Created", "Modified",
                "MD2", "MD4", "MD5", "SHA-1", "SHA-256", "SHA-384", "SHA-512",
                "'", "--", "#", "%", "//", ";",
                "Left", "Middle", "Move", "Move Smooth", "Right", "Wheel Down", "Wheel Up",
                "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM",
                "Append", "Append Break", "Create", "Overwrite",
                "Days", "Hours", "Minutes", "Seconds", "Milliseconds", "Microseconds"]
        )

        for type, values in initialSymbols {
            typeCharacter := SubStr(type, 1, 1)
            base          := type = "Argument" || type = "Whitelist" ? 92 : 94
            counter       := system["Logging"]["Counters"][type]

            for value in values {
                encoded := EncodeIntegerToBase(++counter, base)
                symbolLedger[type][value] := encoded
                system["Logging"]["Symbol Ledger"].Push(value . "|" . typeCharacter . "|" . encoded)
            }

            system["Logging"]["Counters"][type] := counter
        }

        paths["Project"]               := A_ScriptFullPath
        paths["Project Configuration"] := directories["Project"] . "Configuration (" . runtime["Project Name"] . ", Library Release " . runtime["Library Release"] . ").json"
        paths["Project Symbol Ledger"] := directories["Project"] . "Symbol Ledger (" . runtime["Project Name"] . ", Library Release " . runtime["Library Release"] . ").csv"
        paths["Application Library"] := directories["Libraries"] . "Application Library.ahk"
        paths["Base Library"]        := directories["Libraries"] . "Base Library.ahk"
        paths["Chrono Library"]      := directories["Libraries"] . "Chrono Library.ahk"
        paths["File Library"]        := directories["Libraries"] . "File Library.ahk"
        paths["Image Library"]       := directories["Libraries"] . "Image Library.ahk"
        paths["Logging Library"]     := directories["Libraries"] . "Logging Library.ahk"

        projectSymbolLedgerContent := unset
        if FileExist(paths["Project Symbol Ledger"]) {
            try {
                projectSymbolLedgerContent := FileRead(paths["Project Symbol Ledger"], "UTF-8")
            }

            if IsSet(projectSymbolLedgerContent) {
                projectSymbolLedgerLines  := StrSplit(projectSymbolLedgerContent, constants["New Line"])
                parsedProjectSymbolLedger := []

                for line in projectSymbolLedgerLines {
                    if line = "Reference|Type|Symbol" || line = "" {
                        continue
                    }

                    positionOfReferenceDivider := InStr(line, "|", , , -2)
                    positionOfTypeDivider      := InStr(line, "|", , , -1)
                    referenceSection           := SubStr(line, 1, positionOfReferenceDivider - 1)
                    typeSection                := SubStr(line, positionOfReferenceDivider + 1, positionOfTypeDivider - positionOfReferenceDivider - 1)

                    switch typeSection {
                        case "A": typeSection := "Argument"
                        case "C": typeSection := "Context"
                        case "E": typeSection := "Error"
                        case "L": typeSection := "Label"
                        case "M": typeSection := "Method"
                        case "O": typeSection := "Overlay"
                        case "V": typeSection := "Value"
                        case "W": typeSection := "Whitelist"
                    }

                    if typeSection != "Whitelist" {
                        parsedProjectSymbolLedger.Push([referenceSection, typeSection])
                    }
                }

                for parsedEntry in parsedProjectSymbolLedger {
                    if parsedEntry[2] != "Method" {
                        RegisterSymbol(parsedEntry[1], parsedEntry[2])
                    } else {
                        positionOfLastOpeningAngle := InStr(parsedEntry[1], "<", , -1)
                        positionOfLastClosingAngle := InStr(parsedEntry[1], ">", , -1)
                        validationLineNumber       := SubStr(parsedEntry[1], positionOfLastOpeningAngle + 1, positionOfLastClosingAngle - positionOfLastOpeningAngle - 1) + 0
                        everythingExceptValidation := SubStr(parsedEntry[1], 1, positionOfLastOpeningAngle - 2)
                        positionAfterAt            := InStr(everythingExceptValidation, ") @ ", , -1) + 3
                        sourceLibrary              := SubStr(everythingExceptValidation, positionAfterAt + 1)
                        methodNameAndDeclaration   := SubStr(everythingExceptValidation, 1, positionAfterAt - 3)
                        positionOfFirstParenthesis := InStr(methodNameAndDeclaration, "(")
                        declaration                := RTrim(SubStr(methodNameAndDeclaration, positionOfFirstParenthesis + 1), ")")
                        methodName                 := SubStr(methodNameAndDeclaration, 1, positionOfFirstParenthesis - 1)

                        sourceFilePath := unset
                        switch sourceLibrary {
                            case "Application Library": sourceFilePath := paths["Application Library"]
                            case "Base Library":        sourceFilePath := paths["Base Library"]
                            case "Chrono Library":      sourceFilePath := paths["Chrono Library"]
                            case "File Library":        sourceFilePath := paths["File Library"]
                            case "Image Library":       sourceFilePath := paths["Image Library"]
                            case "Logging Library":     sourceFilePath := paths["Logging Library"]
                        }

                        RegisterMethod(declaration, methodName, sourceFilePath, validationLineNumber)
                    }
                }
            }
        }
    } else {
        if logToFile {
            operationLogLineNumber := GetTextFileLineCount(paths["Operation Log"])
        } else {
            operationLogLineNumber := logging["Operation Log"].Length
        }
    }

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        cycleCommandNameWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Begin", "Complete", "Fail", "Intermission")
        RegisterMethod("cycleCommandName As String [Whitelist: " . cycleCommandNameWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, telemetry["QPC Pre Timestamp"], telemetry["UTC Timestamp File Time"], telemetry["QPC Post Timestamp"], [cycleCommandName], "Log Engine")
    operationTrace := LogOperationBegan(operationTrace)

    switch cycleCommandName {
        case "Begin":        logging["Cycle"] := "Began"
        case "Complete":     logging["Cycle"] := "Completed"
        case "Fail":         logging["Cycle"] := "Failed"
        case "Intermission": logging["Cycle"] := "Intermission"
    }

    if logging["Cycle"] = "Began" {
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

        environment["Computer Name"]      := A_ComputerName
        environment["Display Resolution"] := A_ScreenWidth . "x" . A_ScreenHeight
        environment["DPI Scale"]          := Round(A_ScreenDPI / 96 * 100) . "%"
        environment["Username"]           := A_UserName

        environment["Time Zone"]        := GetTimeZone()
        environment["Operating System"] := GetOperatingSystem()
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

        mappings["Spreadsheet Operations Template Releases"] := Map() ;    spreadsheetOperationsTemplateReleases := []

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
                    '        "Termination Action": "' .   'Make Overlay Opaque and Wait for Escape' . '",' . newLine .
                    '        "Image Variant Preset": "' . 'NATO Phonetic Alphabet' . '",' . newLine .
                    '        "Computer Alias": "' .       '' . '",' . newLine .
                    '        "Advanced Mode": ' .         'false' . newLine .
                '    },' . newLine .
                '    "Execution Log": {' . newLine .
                '        "Project Name": true,' . newLine .
                '        "Library Release": true,' . newLine .
                '        "AutoHotkey Version": true,' . newLine .
                '        "Project Hash": true,' . newLine .
                '        "Application Library Hash": false,' . newLine .
                '        "Base Library Hash": false,' . newLine .
                '        "Chrono Library Hash": false,' . newLine .
                '        "File Library Hash": false,' . newLine .
                '        "Image Library Hash": false,' . newLine .
                '        "Logging Library Hash": false,' . newLine .
                '        "Operating System": false,' . newLine .
                '        "Windows Installation Date": false,' . newLine .
                '        "Computer Name": true,' . newLine .
                '        "Computer Alias": false,' . newLine .
                '        "Username": true,' . newLine .
                '        "Time Zone Key Name": true,' . newLine .
                '        "Time Zone UTC Offset": true,' . newLine .
                '        "QPC Frequency": true,' . newLine .
                '        "Country or Region": true,' . newLine .
                '        "Display Language": true,' . newLine .
                '        "Regional Format": true,' . newLine .
                '        "Input Language": true,' . newLine .
                '        "Keyboard Layout": true,' . newLine .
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
                '        "Display Resolution": true,' . newLine .
                '        "Refresh Rate": false,' . newLine .
                '        "DPI Scale": true,' . newLine .
                '        "Color Mode": false,' . newLine .
                '        "Timeout Before Lock": false' . newLine .
                '    },' . newLine .
                '    "Run Telemetry": {' . newLine .
                '        "Run Telemetry Order": true,' . newLine .
                '        "Operation Log Line Number": true,' . newLine .
                '        "Duration in Milliseconds": true,' . newLine .
                '        "Number of Readings": true,' . newLine .
                '        "QPC Earliest Reading": true,' . newLine .
                '        "QPC Latest Reading": false,' . newLine .
                '        "QPC Pre Timestamp": false,' . newLine .
                '        "QPC Post Timestamp": false,' . newLine .
                '        "QPC Pre-Post Delta": false,' . newLine .
                '        "QPC Midpoint Timestamp": true,' . newLine .
                '        "Tick Count": true,' . newLine .
                '        "Tick Count Pre": false,' . newLine .
                '        "UTC Timestamp File Time": true,' . newLine .
                '        "UTC Timestamp Precise": true,' . newLine .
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
                '        "System Disk Free Bytes": true,' . newLine .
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

        SetLogFilenames(StrSplit(telemetry["UTC Timestamp Precise"], ".")[1])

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
            environment["Operating System"]["Installation Date"] := GetWindowsInstallationDateUtcTimestamp()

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
            executionLogLines.Push("Windows Installation Date" . "|" . environment["Operating System"]["Installation Date"])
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
            "Keyboard Layout" .      "|" .  environment["Keyboard Layout"]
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
        for runTelemetryLine in [
            "Run Telemetry Order" .           "|" . logging["Counters"]["Run Telemetry Order"],
            "Operation Log Line Number" .     "|" . operationLogLineNumber,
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

        if DllCall("User32\IsWindowVisible", "Ptr", windowHandle) {
            windowVisible := true
        } else {
            windowVisible := false
        }

        if windowVisible {
            WinSetTransparent(255, "ahk_id " . overlay["GUI"].Hwnd)
        }

        timestampNow := A_Now

        for logFilePath in [
            paths["Execution Log"],
            paths["Operation Log"],
            paths["Run Telemetry"],
            paths["Symbol Ledger"],
        ] {
            if !FileExist(logFilePath) {
                continue
            }

            logFile := FileOpen(logFilePath, "rw")

            logFileSize := logFile.Length
            if logFileSize = 0 {
                logFile.Close()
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

            logFile.Close()

            FileSetTime(timestampNow, logFilePath, "M")
        }

        logging["Cycle"] := "Stopped"
    }
}

OverlayChangeTransparency(transparencyValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

OverlayInsertSpacer() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [], "Overlay Insert Spacer")
    operationTrace := LogOperationBegan(operationTrace)

    ; Method has Custom Overlay Rules.

    LogOperationCompleted(operationTrace)
}

OverlayUpdateCustomLine(overlayKey, overlayValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("overlayKey As Integer, value As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [overlayKey, overlayValue], "Overlay Update Custom Line")
    operationTrace := LogOperationBegan(operationTrace)

    ; Method has Custom Overlay Rules.

    LogOperationCompleted(operationTrace)
}

StopMacro() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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
    methodName    := operationTrace["Method Name"]
    hasValidation := operationTrace.Has("Validation")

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
        utcTimestampFileTime := "|" . EncodeIntegerToBase(-utcTimestampFileTime, 94)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 94)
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
        switch methodName {
            case "OverlayInsertSpacer":
                operationTrace["Overlay Key"]    := AssignNewOverlayKey()
                operationTrace["Overlay Value"]  := ""
                operationTrace["Overlay Symbol"] := RegisterSymbol(operationTrace["Overlay Value"], "Overlay")
                OverlayUpdateLine(operationTrace["Overlay Key"], operationTrace["Overlay Value"])
            case "OverlayUpdateCustomLine":
                operationTrace["Overlay Key"]    := operationTrace["Arguments"][1]
                operationTrace["Overlay Value"]  := operationTrace["Arguments"][2]
                operationTrace["Overlay Symbol"] := RegisterSymbol(operationTrace["Overlay Value"], "Overlay")
                OverlayUpdateLine(operationTrace["Overlay Key"], operationTrace["Overlay Value"])
            default:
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

    logToFile ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW") : system["Logging"]["Operation Log"].Push(logRecord)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    qpcPre  := NumGet(qpcPrePointer, "Int64")
    qpcPost := NumGet(qpcPostPointer, "Int64")

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    queryPerformanceCounter := EncodeIntegerToBase((qpcPre + (qpcPost - qpcPre) // 2) - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := NumGet(timestampPointer, "Int64") - system["Telemetry"]["UTC Timestamp File Time"]

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "|" . EncodeIntegerToBase(-utcTimestampFileTime, 94)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 94)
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

    logToFile ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW") : system["Logging"]["Operation Log"].Push(logRecord)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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
        utcTimestampFileTime := "|" . EncodeIntegerToBase(-utcTimestampFileTime, 94)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 94)
    }

    logRecord :=
        operationSequenceNumber . "|" . ; Operation Sequence Number
        "F" .                     "|" . ; Status
        queryPerformanceCounter . "|" . ; Query Performance Counter
        utcTimestampFileTime      "|" . ; UTC Timestamp File Time
        context                   "|" . ; Method or Context
        errorMessageOperationLog        ; Arguments or Error Message

    logToFile ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW") : system["Logging"]["Operation Log"].Push(logRecord)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    qpcPre  := NumGet(qpcPrePointer, "Int64")
    qpcPost := NumGet(qpcPostPointer, "Int64")

    operationSequenceNumber := operationTrace["Operation Sequence Number Symbol"]
    queryPerformanceCounter := EncodeIntegerToBase((qpcPre + (qpcPost - qpcPre) // 2) - system["Telemetry"]["QPC Midpoint Timestamp"], 94)
    utcTimestampFileTime    := NumGet(timestampPointer, "Int64") - system["Telemetry"]["UTC Timestamp File Time"]

    if utcTimestampFileTime < 0 {
        utcTimestampFileTime := "|" . EncodeIntegerToBase(-utcTimestampFileTime, 94)
    } else {
        utcTimestampFileTime := EncodeIntegerToBase(utcTimestampFileTime, 94)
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

    logToFile ? FileAppend(logRecord . system["Constants"]["New Line"], system["Paths"]["Operation Log"], "UTF-8-RAW") : system["Logging"]["Operation Log"].Push(logRecord)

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

    if operationTrace["Method Name"] !== "OverlayInsertSpacer" && operationTrace["Method Name"] !== "OverlayUpdateCustomLine" {
        switch newStatus {
            case "Skipped":
                OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Skipped"]))
            case "Completed":
                OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Completed"]))
            case "Failed":
                OverlayUpdateLine(overlayKey, StrReplace(currentText, overlay["Status"]["Began"], overlay["Status"]["Failed"]))
        }
    }
}

RegisterSymbol(value, type, writeToSymbolLedger := true) {
    global symbolLedger
    global system

    newLine := system["Constants"]["New Line"]

    typeCharacter := SubStr(type, 1, 1)
    entryExists   := true

    symbolLine := unset
    if !symbolLedger[type].Has(value) {
        entryExists := false
        counter     := ++system["Logging"]["Counters"][type]

        if type = "Argument" || type = "Whitelist" {
            symbolLedger[type][value] := EncodeIntegerToBase(counter, 92)
        } else {
            symbolLedger[type][value] := EncodeIntegerToBase(counter, 94)
        }
    }

    if !entryExists && writeToSymbolLedger {
        symbolLine :=
            value . "|" .
            typeCharacter . "|" .
            symbolLedger[type][value]

        if logToFile {
            FileAppend(symbolLine . newLine, system["Paths"]["Symbol Ledger"], "UTF-8-RAW")
        } else {
            system["Logging"]["Symbol Ledger"].Push(symbolLine)
        }
    }

    symbol := symbolLedger[type][value]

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
    static cachedCharacterSets := Map()
    if cachedCharacterSets.Has(baseType) {
        return cachedCharacterSets[baseType]
    }

    static excludedAsciiCodePoints := Map(
        0x7C, 94, ; | VERTICAL LINE
        0x22, 92, ; " QUOTATION MARK
        0x5C, 92, ; \ REVERSE SOLIDUS
        0x2A, 86, ; * ASTERISK
        0x2F, 86, ; / SOLIDUS
        0x3A, 86, ; : COLON
        0x3C, 86, ; < LESS-THAN SIGN
        0x3E, 86, ; > GREATER-THAN SIGN
        0x3F, 86, ; ? QUESTION MARK
        0x20, 66, ;   SPACE
        0x21, 66, ; ! EXCLAMATION MARK
        0x23, 66, ; # NUMBER SIGN
        0x24, 66, ; $ DOLLAR SIGN
        0x25, 66, ; % PERCENT SIGN
        0x26, 66, ; & AMPERSAND
        0x27, 66, ; ' APOSTROPHE
        0x28, 66, ; ( LEFT PARENTHESIS
        0x29, 66, ; ) RIGHT PARENTHESIS
        0x2B, 66, ; + PLUS SIGN
        0x2C, 66, ; , COMMA
        0x3B, 66, ; ; SEMICOLON
        0x3D, 66, ; = EQUALS SIGN
        0x40, 66, ; @ COMMERCIAL AT
        0x5B, 66, ; [ LEFT SQUARE BRACKET
        0x5D, 66, ; ] RIGHT SQUARE BRACKET
        0x5E, 66, ; ^ CIRCUMFLEX ACCENT
        0x60, 66, ; ` GRAVE ACCENT
        0x7B, 66, ; { LEFT CURLY BRACKET
        0x7D, 66, ; } RIGHT CURLY BRACKET
        0x2D, 62, ; - HYPHEN-MINUS
        0x2E, 62, ; . FULL STOP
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
        0x39, 52  ; 9 DIGIT NINE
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
    digitBytesBuffer := Buffer(baseRadix, 0)
    StrPut(baseCharacters, digitBytesBuffer, baseRadix, "CP0")

    characterSetResult := Map(
        "Characters",      baseCharacters,
        "Base Radix",      baseRadix,
        "Chunk Radix 4",   baseRadix ** 4,
        "Digit Map",       baseDigitByCharacterMap,
        "Char Array",      baseCharacterArray,
        "Digit Bytes",     digitBytesBuffer,
        "Digit Map Bytes", digitMapBytesBuffer,
        "Sha256 Length",   Ceil(256 * Log(2) / Log(baseRadix))
    )

    cachedCharacterSets[baseType] := characterSetResult

    return characterSetResult
}

EncodeIntegerToBase(integerValue, baseType) {
    static charArraysByBase := Map()
    if !charArraysByBase.Has(baseType) {
        charArraysByBase[baseType] := GetBaseCharacterSet(baseType)["Char Array"]
    }

    charArray := charArraysByBase[baseType]
    baseRadix := charArray.Length

    if integerValue = 0 {
        baseText := charArray[1]
        return baseText
    }

    baseText := ""
    while integerValue > 0 {
        baseText     := charArray[Mod(integerValue, baseRadix) + 1] . baseText
        integerValue //= baseRadix
    }

    return baseText
}

DecodeBaseToInteger(baseText, baseType) {
    static digitMapsByBase := Map()
    if !digitMapsByBase.Has(baseType) {
        digitMapsByBase[baseType] := GetBaseCharacterSet(baseType)["Digit Map"]
    }

    digitMap  := digitMapsByBase[baseType]
    baseRadix := digitMap.Count

    integerValue := 0
    Loop Parse, baseText {
        integerValue := integerValue * baseRadix + digitMap[A_LoopField]
    }

    return integerValue
}

EncodeSha256HexToBase(hexSha256, baseType) {
    static cachedSetsByBase := Map()
    if !cachedSetsByBase.Has(baseType) {
        baseCharacterSet := GetBaseCharacterSet(baseType)
        cachedSetsByBase[baseType] := {
            BaseRadix:      baseCharacterSet["Base Radix"],
            ChunkRadix:     baseCharacterSet["Chunk Radix 4"],
            CharArray:      baseCharacterSet["Char Array"],
            RequiredLength: baseCharacterSet["Sha256 Length"]
        }
    }

    cachedSet      := cachedSetsByBase[baseType]
    baseRadix      := cachedSet.BaseRadix
    chunkRadix     := cachedSet.ChunkRadix
    charArray      := cachedSet.CharArray
    requiredLength := cachedSet.RequiredLength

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
        baseText := StrReplace(Format("{:" . paddingLength . "}", ""), " ", charArray[1]) . baseText
    }

    return baseText
}

DecodeBaseToSha256Hex(baseText, baseType) {
    static cachedSetsByBase := Map()
    if !cachedSetsByBase.Has(baseType) {
        baseCharacterSet := GetBaseCharacterSet(baseType)
        cachedSetsByBase[baseType] := {
            BaseRadix:  baseCharacterSet["Base Radix"],
            ChunkRadix: baseCharacterSet["Chunk Radix 4"],
            DigitMap:   baseCharacterSet["Digit Map"]
        }
    }

    cachedSet  := cachedSetsByBase[baseType]
    baseRadix  := cachedSet.BaseRadix
    chunkRadix := cachedSet.ChunkRadix
    digitMap   := cachedSet.DigitMap

    limbs := [0, 0, 0, 0, 0, 0, 0, 0]
    textLength := StrLen(baseText)
    characterIndex := 1

    while characterIndex <= textLength {
        remainingCharacters := textLength - characterIndex + 1

        if remainingCharacters >= 4 {
            chunkValue := digitMap[SubStr(baseText, characterIndex, 1)]
            chunkValue := chunkValue * baseRadix + digitMap[SubStr(baseText, characterIndex + 1, 1)]
            chunkValue := chunkValue * baseRadix + digitMap[SubStr(baseText, characterIndex + 2, 1)]
            chunkValue := chunkValue * baseRadix + digitMap[SubStr(baseText, characterIndex + 3, 1)]
            chunkMultiplier := chunkRadix
            characterIndex += 4
        } else {
            chunkValue := 0
            chunkMultiplier := 1

            Loop remainingCharacters {
                chunkValue := chunkValue * baseRadix + digitMap[SubStr(baseText, characterIndex, 1)]
                chunkMultiplier *= baseRadix
                characterIndex += 1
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

BatchAppendExecutionLog(array) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("array as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [array])

    newLine := system["Constants"]["New Line"]

    if array.Length != 0 {
        consolidatedExecutionLog := ""
        for index, value in array {
            if array.Length != index {
                consolidatedExecutionLog := consolidatedExecutionLog . value . newLine
            } else {
                consolidatedExecutionLog := consolidatedExecutionLog . value
            }
        }

        if logToFile {
            FileAppend(consolidatedExecutionLog . newLine, system["Paths"]["Execution Log"], "UTF-8-RAW")
        } else {
            system["Logging"]["Execution Log"].Push(consolidatedExecutionLog)
        }
    }
}

BatchAppendOperationLog(array) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("array as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [array])

    newLine := system["Constants"]["New Line"]

    if array.Length != 0 {
        consolidatedOperationLog := ""
        for index, value in array {
            if array.Length != index {
                consolidatedOperationLog := consolidatedOperationLog . value . newLine
            } else {
                consolidatedOperationLog := consolidatedOperationLog . value
            }
        }

        if logToFile {
            FileAppend(consolidatedOperationLog . newLine, system["Paths"]["Operation Log"], "UTF-8-RAW")
        } else {
            system["Logging"]["Operation Log"].Push(consolidatedOperationLog)
        }
    }
}

BatchAppendRunTelemetry(array) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("array as Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [array])

    newLine := system["Constants"]["New Line"]

    if array.Length != 0 {
        consolidatedRunTelemetry := ""
        for index, value in array {
            if array.Length != index {
                consolidatedRunTelemetry := consolidatedRunTelemetry . value . newLine
            } else {
                consolidatedRunTelemetry := consolidatedRunTelemetry . value
            }
        }

        if logToFile {
            FileAppend(consolidatedRunTelemetry . newLine, system["Paths"]["Run Telemetry"], "UTF-8-RAW")
        } else {
            system["Logging"]["Run Telemetry"].Push(consolidatedRunTelemetry)
        }
    }
}

BatchAppendSymbolLedger(symbolType, array) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        symbolTypeWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}", "{7}", "{8}"', "Argument", "Context", "Error", "Label", "Method", "Overlay", "Value", "Whitelist")
        RegisterMethod("symbolType As String [Optional] [Whitelist: " . symbolTypeWhitelist . "], array As Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [symbolType, array])

    newLine := system["Constants"]["New Line"]

    symbolLedgerArray := []
    if symbolType = "" {
        for value in array {
            symbolLedgerArray.Push(value)
        }
    } else {
        for value in array {
            if !symbolLedger[symbolType].Has(value) {
                symbolLedgerArray.Push(value)
            }
        }
    }

    if symbolLedgerArray.Length != 0 {
        symbolLedgerArray := RemoveDuplicatesFromArray(symbolLedgerArray)

        consolidatedSymbolLedger := ""
        if symbolType = "" {
            for index, value in symbolLedgerArray {
                if symbolLedgerArray.Length != index {
                    consolidatedSymbolLedger := consolidatedSymbolLedger . value . newLine
                } else {
                    consolidatedSymbolLedger := consolidatedSymbolLedger . value
                }
            }
        } else {
            typeCharacter := SubStr(symbolType, 1, 1)
            for index, value in symbolLedgerArray {
                symbol := RegisterSymbol(value, symbolType, false)

                if symbolLedgerArray.Length != index {
                    consolidatedSymbolLedger := consolidatedSymbolLedger . value . "|" . typeCharacter . "|" . symbol . newLine
                } else {
                    consolidatedSymbolLedger := consolidatedSymbolLedger . value . "|" . typeCharacter . "|" . symbol
                }
            }
        }

        if logToFile {
            FileAppend(consolidatedSymbolLedger . newLine, system["Paths"]["Symbol Ledger"], "UTF-8-RAW")
        } else {
            system["Logging"]["Symbol Ledger"].Push(consolidatedSymbolLedger)
        }
    }
}

OverlayIsVisible() {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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