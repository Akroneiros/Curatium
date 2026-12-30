#Requires AutoHotkey v2.0
#Include Application Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Image Library.ahk
#Include Logging Library.ahk

*$Esc:: {
    Critical "On"

    if system["Logging"]["Cycle"] != "Stopped" {
        StopMacro()
    } else {
        ExitApp()
    }
}

global applicationRegistry := Map()
global imageRegistry := Map()
global methodRegistry := Map()
global overlay := Map(
    "Counter", 0,
    "GUI", Gui("+AlwaysOnTop -Caption +ToolWindow +E0x80000 +E0x20 +DPIScale -SysMenu -Border"),
    "Initialized", false,
    "Lines", Map(),
    "Order", [],
    "Status", Map(
        "Running",   "... Running " .   "🔄",
        "Completed", "... Completed " . "✅",
        "Failed",    "... Failed " .    "❌",
        "Skipped",   "... Skipped " .   "⏭️"
    )
)
global symbolLedger := Map(
    "Argument", Map(),
    "Context", Map(),
    "Error", Map(),
    "Label", Map(),
    "Method", Map(),
    "Overlay", Map(),
    "Value", Map(),
    "Whitelist", Map()
)
global system := Map(
    "Configuration", Map(),
    "Constants", Map(),
    "Directories", Map(),
    "Environment", Map(),
    "Hardware", Map(),
    "Logging", Map(
        "Counters", Map(
            "Argument", 0,
            "Context", 0,
            "Error", 0,
            "Label", 0,
            "Method", 0,
            "Overlay", 0,
            "Value", 0,
            "Whitelist", 0,
            "Operation Sequence Number", 0,
            "Telemetry Sequence Number", 0
        ),
        "Cycle", "Stopped",
        "Execution Log", [],
        "Operation Log", [],
        "Symbol Ledger", [],
        "Telemetry Log", []
    ),
    "Mappings", Map(),
    "Paths", Map(),
    "Runtime", Map(),
    "Telemetry", Map()
)

global logToFile := false
global qpcIntermissionThreshold := 0x7FFFFFFFFFFFFFFF

ActivateWindow(windowSearchResults, maximizeWindow := false) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("windowSearchResults As Map, maximizeWindow As Integer [Optional: false] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 5, Map(
            "Seconds to Attempt", Map("Default", 60, "Floor", 1, "Ceiling", 3600),
            "Short Delay", Map("Default", 128, "Floor", 64, "Ceiling", 1280)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [windowSearchResults, maximizeWindow], "Activate Window")
    operationTrace := LogOperationStart(operationTrace)

    settings := methodRegistry[methodName]["Settings"]

    secondsToAttempt := settings["Seconds to Attempt"]["Value"]
    shortDelay       := settings["Short Delay"]["Value"]

    windowSearchTerm := "Window search term: " . windowSearchResults["Window Title"] . "."
    totalSleep       := Round((Round(shortDelay / 2)) + shortDelay * (2 + 3 + 4 + 5 + 6 + 7 + 8 + 9 + 10))

    if windowSearchResults["Success"] = false {
        errorMessage := "Failed to find window after trying for " . windowSearchResults["Seconds to Attempt"] . " seconds. " . windowSearchTerm

        if windowSearchResults["Custom Error Message"] != "" {
            errorMessage := windowSearchResults["Custom Error Message"]
        }

        LogOperationFailed(operationTrace, A_LineNumber, errorMessage)
    }

    Loop 10 {
        loopDelay := shortDelay * A_Index
        if A_Index = 1 {
            loopDelay := Round(loopDelay/2)
        }
        Sleep(loopDelay)

        try {
            WinActivate(windowSearchResults["Window Title"])
            break
        } catch {
            if A_Index = 10 {
                LogOperationFailed(operationTrace, A_LineNumber, "Failed to activate window after trying for " . totalSleep . " milliseconds. " . windowSearchTerm)
            }
        }
    }

    matchingWindowFound := WinWaitActive(windowSearchResults["Window Title"], , secondsToAttempt)
    if !matchingWindowFound {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to activate window after waiting for " . secondsToAttempt . " seconds. " . windowSearchTerm)
    }

    if maximizeWindow {
        WinMaximize(windowSearchResults["Window Title"])
        Sleep(shortDelay)
    }

    operationTrace["Context"] := windowSearchTerm

    LogOperationCompleted(operationTrace)
}

BuildSpreadsheetOperationsTemplate(release) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("release As String [Constraint: Spreadsheet Operations Template]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [release], "Build Spreadsheet Operations Template")
    overlayValue   := "Build Spreadsheet Operations Template (" . release . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    applicationName := "Excel"
    if !(applicationRegistry.Has(applicationName) && applicationRegistry[applicationName]["Installed"]) {
        LogOperationFailed(operationTrace, A_LineNumber, "The application " . applicationName . " is not available.")
    }

    releaseEntry := system["Mappings"]["Spreadsheet Operations Template Releases"][release]
    version      := releaseEntry["Version"]
    releaseDate  := releaseEntry["Release Date"]

    spreadsheetOperationsTemplate := Map(
        "Version",       version,
        "Release Date",  releaseDate,
        "Intro SHA-256", releaseEntry["Intro SHA-256 Hash"],
        "Outro SHA-256", releaseEntry["Outro SHA-256 Hash"],
        "Intro Code",    ReadFileOnHashMatch(system["Directories"]["Spreadsheet Operations Template"] . "Spreadsheet Operations Template (v" . version . ", " . releaseDate . ") Intro.vba", releaseEntry["Intro SHA-256 Hash"]),
        "Outro Code",    ReadFileOnHashMatch(system["Directories"]["Spreadsheet Operations Template"] . "Spreadsheet Operations Template (v" . version . ", " . releaseDate . ") Outro.vba", releaseEntry["Outro SHA-256 Hash"])
    )

    LogOperationCompleted(operationTrace)
    return spreadsheetOperationsTemplate
}

PasteText(text, commentPrefix := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        commentPrefixWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}"', "'", "--", "#", "%", "//", ";")
        RegisterMethod("text As String, commentPrefix As String [Optional] [Whitelist: " . commentPrefixWhitelist . "]", methodName, A_LineFile, A_LineNumber + 8, Map(
            "Max Attempts", Map("Default", 4, "Floor", 1, "Ceiling", 16, "Delta", 1),
            "Clipboard Timeout in Seconds", Map("Default", 4, "Floor", 1, "Ceiling", 16, "Delta", 1),
            "Short Delay", Map("Default", 192, "Floor", 64, "Ceiling", 1024, "Delta", 24),
            "Medium Delay", Map("Default", 416, "Floor", 128, "Ceiling", 2080, "Delta", 48),
            "Use Navigation Keys to Select All", Map("Default", 0, "Floor", 0, "Ceiling", 1, "Delta", 1)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [text, commentPrefix], "Paste Text")
    operationTrace := LogOperationStart(operationTrace)

    newLine := system["Constants"]["New Line"]

    settings := methodRegistry[methodName]["Settings"]

    maxAttempts                  := settings["Max Attempts"]["Value"]
    clipboardTimeoutInSeconds    := settings["Clipboard Timeout in Seconds"]["Value"]
    shortDelay                   := settings["Short Delay"]["Value"]
    mediumDelay                  := settings["Medium Delay"]["Value"]
    useNavigationKeysToSelectAll := settings["Use Navigation Keys to Select All"]["Value"]

    rows := StrSplit(text, "`n").Length

    pasteSentinel := commentPrefix . " == AutoHotkey Paste Sentinel == " . commentPrefix
    if rows != 1 {
        text := text . newLine . pasteSentinel
    }

    attempts          := 0
    loopWasSuccessful := false

    while attempts < maxAttempts {
        attempts++

        if attempts >= 2 {
            shortDelay  := shortDelay + (attempts * methodRegistry[methodName]["Settings"]["Short Delay"]["Delta"])
            mediumDelay := mediumDelay + (attempts * methodRegistry[methodName]["Settings"]["Medium Delay"]["Delta"])

            operationTrace["Context"] := "Failed on attempt " . attempts . " of " . maxAttempts . ". Clipboard Timeout in Seconds was " . clipboardTimeoutInSeconds .
                ". Short delay was " . shortDelay . " milliseconds. Medium delay was " . mediumDelay . " milliseconds."

            IncreaseMethodSetting("KeyboardShortcut", "Tiny Delay")
        }

        A_Clipboard := "" ; Clear clipboard.

        if rows = 1 {
            if attempts != 1 {
                SendInput("{End}") ; End of Line.
                Sleep(shortDelay)
                KeyboardShortcut("SHIFT", "HOME") ; Select the full line.
                Sleep(shortDelay)
                SendInput("{Delete}") ; Delete
            }
        } else {
            if useNavigationKeysToSelectAll {
                KeyboardShortcut("CTRL", "HOME") ; Go to starting position.
                Sleep(shortDelay)
                KeyboardShortcut("CTRL", "END", "SHIFT") ; Select to ending position.
            } else {
                KeyboardShortcut("CTRL", "A") ; Select All
            }

            Sleep(shortDelay)
            SendInput("{Delete}") ; Delete
        }

        Sleep(shortDelay)

        if rows = 1 {
            if attempts != maxAttempts {
                SendText(text)
                Sleep(shortDelay)
            } else {
                for character in StrSplit(text) {
                    SendEvent("{Raw}" . character)
                    Sleep(102)
                }
            }

            KeyboardShortcut("SHIFT", "HOME") ; Select the whole last line
            Sleep(shortDelay)
            KeyboardShortcut("CTRL", "C") ; Copy

            clipboardHasData := ClipWait(clipboardTimeoutInSeconds)
            if !clipboardHasData {
                continue ; Clipboard doesn't have data, go to next attempt.
            }

            Sleep(mediumDelay)

            if A_Clipboard !== text {
                continue ; Clipboard does not match, go to next attempt.
            }
        } else {
            A_Clipboard := text ; Load combined text into clipboard.
            Sleep(shortDelay + mediumDelay)
            KeyboardShortcut("CTRL", "V") ; Paste
            Sleep(shortDelay + mediumDelay)
            A_Clipboard := "" ; Clear clipboard.

            if useNavigationKeysToSelectAll {
                KeyboardShortcut("CTRL", "HOME") ; Go to starting position.
                Sleep(shortDelay)
                KeyboardShortcut("CTRL", "END", "SHIFT") ; Select to ending position.
            } else {
                KeyboardShortcut("CTRL", "A") ; Select All
            }

            Sleep(mediumDelay)
            KeyboardShortcut("CTRL", "C") ; Copy

            clipboardHasData := ClipWait(clipboardTimeoutInSeconds)
            if !clipboardHasData {
                continue ; Clipboard doesn't have data, go to next attempt.
            }

            Sleep(mediumDelay)

            Loop 2 {
                if SubStr(A_Clipboard, -1) = SubStr(text, -1) {
                    break
                }

                A_Clipboard := "" ; Clear clipboard.
                KeyboardShortcut("SHIFT", "LEFT") ; Contract selection by one character to the left.
                Sleep(shortDelay)
                KeyboardShortcut("CTRL", "C") ; Copy

                clipboardHasData := ClipWait(clipboardTimeoutInSeconds)
                if !clipboardHasData {
                    break ; Exit Loop 2.
                }

                Sleep(mediumDelay)
            }

            if !clipboardHasData {
                continue ; Clipboard doesn't have data, go to next attempt.
            }

            linesInClipboard := StrSplit(A_Clipboard, [newLine, "`n"])
            linesInText      := StrSplit(text, [newLine, "`n"])

            if linesInClipboard.Length = 0 {
                continue ; Copy somehow failed, go to next attempt.
            }

            if linesInClipboard[1] != linesInText[1] || linesInClipboard[linesInClipboard.Length] != linesInText[linesInText.Length] || linesInClipboard.Length != linesInText.Length {
                continue ; Clipboard doesn't match with the expected length or comparison of first and last line.
            }

            A_Clipboard := "" ; Clear clipboard.
            SendInput("{Right}") ; End of line for the last row in the selection.
            Sleep(shortDelay)
            KeyboardShortcut("SHIFT", "HOME") ; Select the whole last line which should be the sentintel.
            Sleep(shortDelay)
            KeyboardShortcut("SHIFT", "LEFT") ; Select one character more to the left.
            Sleep(shortDelay)
            KeyboardShortcut("CTRL", "X") ; Cut

            clipboardHasData := ClipWait(clipboardTimeoutInSeconds)
            if !clipboardHasData {
                continue ; Clipboard doesn't have data, go to next attempt.
            }

            Sleep(mediumDelay)

            clipboardSentinel := StrReplace(StrReplace(A_Clipboard, "`r", ""), "`n", "")
            if clipboardSentinel !== pasteSentinel {
                continue ; Paste Sentinel not copied, go to next attempt.
            }
        }

        loopWasSuccessful := true
        if attempts >= 2 {
            operationTrace["Context"] := "Succeeded on attempt " . attempts . " of " . maxAttempts . ". Clipboard Timeout in Seconds is " . clipboardTimeoutInSeconds .
                ". Short delay is " . shortDelay . " milliseconds. Medium delay is " . mediumDelay . " milliseconds."

            IncreaseMethodSetting(methodName, "Short Delay")
            IncreaseMethodSetting(methodName, "Medium Delay")
        }

        break
    }

    if !loopWasSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to paste text in " . maxAttempts . " attempts.")
    }

    Sleep(shortDelay)

    LogOperationCompleted(operationTrace)
}

PerformMouseActionAtCoordinates(mouseAction, coordinatePair) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        mouseActionWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}", "{7}", "{8}"', "Double", "Left", "Middle", "Move", "Move Smooth", "Right", "Wheel Down", "Wheel Up")
        RegisterMethod("mouseAction As String [Whitelist: " . mouseActionWhitelist . "], coordinatePair As String [Constraint: Coordinate Pair]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [mouseAction, coordinatePair], "Perform Mouse Action at Coordinates")
    overlayValue   := "Perform Mouse Action at Coordinates (" . mouseAction . " @ " . coordinatePair . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    coordinates := StrSplit(coordinatePair, "x")
    x := coordinates[1] + 0
    y := coordinates[2] + 0

    overlayWasVisible := OverlayIsVisible()
    if overlayWasVisible {
        OverlaySetVisibility("Hide")
    }

    modeBeforeAction := A_CoordModeMouse
    CoordMode("Mouse", "Screen")

    switch mouseAction {
        case "Double":
            Click("left", x, y, 2)
        case "Left":
            Click("left", x, y)
        case "Middle":
            Click("middle", x, y)
        case "Move":
            MouseMove(x, y, 0)
        case "Move Smooth":
            originalSendMode := A_SendMode
            SendMode("Event")
            MouseGetPos(&currentMouseX, &currentMouseY)
            MouseMove(x, y, ComputeMouseMoveSpeed(currentMouseX . "x" . currentMouseY, coordinatePair))
            SendMode(originalSendMode)
        case "Right":
            Click("right", x, y)
        case "Wheel Down":
            Click("WheelDown", x, y)
        case "Wheel Up":
            Click("WheelUp", x, y)
    }

    CoordMode("Mouse", modeBeforeAction)

    if overlayWasVisible {
        OverlaySetVisibility("Show")
    }

    LogOperationCompleted(operationTrace)
}

PerformMouseDragBetweenCoordinates(startCoordinatePair, endCoordinatePair, mouseButton := "Left", modifierKeys := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        mouseActionWhitelist := Format('"{1}", "{2}"', "Left", "Right")
        RegisterMethod("startCoordinatePair As String [Constraint: Coordinate Pair], endCoordinatePair As String [Constraint: Coordinate Pair], mouseButton As String [Whitelist: " . mouseActionWhitelist . "], modifierKeys As String [Optional]",
            methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [startCoordinatePair, endCoordinatePair, mouseButton, modifierKeys], "Perform Mouse Drag Between Coordinates")
    overlayValue   := "Perform Mouse Drag Between Coordinates (" . mouseButton . ", " . startCoordinatePair . " to " . endCoordinatePair . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    modeBeforeAction := A_CoordModeMouse
    CoordMode("Mouse", "Screen")

    startCoordinates := StrSplit(startCoordinatePair, "x")
    startX := startCoordinates[1] + 0
    startY := startCoordinates[2] + 0

    endCoordinates := StrSplit(endCoordinatePair, "x")
    endX := endCoordinates[1] + 0
    endY := endCoordinates[2] + 0

    normalizedModifierList := []
    seenModifierMap        := Map()

    if modifierKeys != "" {
        Loop Parse modifierKeys, "+, " . "`t" {
            rawToken := A_LoopField
            if rawToken = "" {
                continue
            }

            tokenLowercase := StrLower(Trim(rawToken))
            switch tokenLowercase {
                case "shift":
                    canonical := "Shift"
                case "lshift", "leftshift":
                    canonical := "LShift"
                case "rshift", "rightshift":
                    canonical := "RShift"
                case "ctrl", "control", "ctl":
                    canonical := "Ctrl"
                case "lctrl", "lcontrol", "leftctrl":
                    canonical := "LCtrl"
                case "rctrl", "rcontrol", "rightctrl":
                    canonical := "RCtrl"
                case "alt":
                    canonical := "Alt"
                case "lalt", "leftalt":
                    canonical := "LAlt"
                case "ralt", "rightalt", "altgr":
                    canonical := "RAlt"
                case "win", "windows", "meta", "super", "lwin", "leftwin", "winleft":
                    canonical := "LWin"
                case "rwin", "rightwin", "winright":
                    canonical := "RWin"
                default:
                    LogOperationFailed(operationTrace, A_LineNumber, "Unsupported modifier: " . rawToken)
            }

            if !seenModifierMap.Has(canonical) {
                normalizedModifierList.Push(canonical)
                seenModifierMap[canonical] := true
            }
        }
    }

    for modifierName in normalizedModifierList {
        Send("{" . modifierName . " down}")
    }

    originalSendMode := A_SendMode
    SendMode("Event")
    MouseMove(startX, startY, 0)
    Sleep(16)
    MouseClickDrag(StrLower(mouseButton), startX, startY, endX, endY, ComputeMouseMoveSpeed(startCoordinatePair, endCoordinatePair))
    SendMode(originalSendMode)

    Loop normalizedModifierList.Length {
        reverseIndex := normalizedModifierList.Length - A_Index + 1
        Send("{" . normalizedModifierList[reverseIndex] . " up}")
    }

    CoordMode("Mouse", modeBeforeAction)

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Core Methods                 ;
; **************************** ;

AssignNewOverlayKey() {
    global overlay

    overlayKey := ++overlay["Counter"]

    return overlayKey
}

ParseDataContract(contractClause) {
    static dataContractPattern := "^\s*(\S+)\s*(.*)$"
    static attributePattern    := "\[\s*([^:\]]+?)(?:\s*:\s*(.*?))?\s*\]"
    static whitelistPattern    := '"([^"]*)"'

    RegExMatch(contractClause, dataContractPattern, &dataContractMatch)

    dataType      := dataContractMatch[1]
    attributeText := dataContractMatch[2]

    constraint    := ""
    optionalValue := ""
    whitelist     := []

    attributePosition := 1
    while RegExMatch(attributeText, attributePattern, &attributeMatch, attributePosition) {
        attributePosition := attributeMatch.Pos + attributeMatch.Len
        attributeName     := attributeMatch[1]
        attributeValue    := attributeMatch[2]

        switch StrLower(attributeName) {
            case "optional":
                optionalValue := (attributeValue != "") ? attributeValue : attributeName
            case "constraint":
                constraint := attributeValue
            case "whitelist":
                whitelistPosition := 1
                while RegExMatch(attributeValue, whitelistPattern, &whitelistMatch, whitelistPosition) {
                    whitelistPosition := whitelistMatch.Pos + whitelistMatch.Len
                    whitelist.Push(whitelistMatch[1])
                }
        }
    }

    if StrLower(optionalValue) = "optional" && whitelist.Length > 0 {
        whitelist.InsertAt(1, "")
    }

    dataContract := Map(
        "Data Type",  dataType,
        "Metadata",   attributeText,
        "Constraint", constraint,
        "Optional",   optionalValue,
        "Whitelist",  whitelist
    )

    return dataContract
}

ParseDeclaration(declaration) {
    static declarationPattern := "^([A-Za-z_][A-Za-z0-9_]*)\((.*)\)\s*@\s*(.*?)\s*<\s*(\d+)\s*>$"

    RegExMatch(declaration, declarationPattern, &declarationMatch)

    methodName := declarationMatch[1]
    contract   := declarationMatch[2]
    library    := declarationMatch[3]
    lineNumber := declarationMatch[4] + 0
    signature  := methodName . "(" . contract . ")"

    parameters         := ""
    dataTypes          := ""
    metadata           := ""
    parameterContracts := []

    if contract != "" {
        parameterClauses     := []
        currentParameterText := ""
        squareBracketDepth   := 0
        inQuotedString       := false

        Loop Parse contract {
            currentCharacter := A_LoopField

            if currentCharacter = '"' {
                inQuotedString := !inQuotedString
                currentParameterText .= currentCharacter
                continue
            }

            if !inQuotedString {
                if currentCharacter = "[" {
                    squareBracketDepth += 1
                    currentParameterText .= currentCharacter
                    continue
                }

                if currentCharacter = "]" && squareBracketDepth > 0 {
                    squareBracketDepth -= 1
                    currentParameterText .= currentCharacter
                    continue
                }

                if currentCharacter = "," && squareBracketDepth = 0 {
                    parameterClauses.Push(currentParameterText)
                    currentParameterText := ""
                    continue
                }
            }

            currentParameterText .= currentCharacter
        }

        parameterClauses.Push(currentParameterText)

        for index, parameterClause in parameterClauses {
            parameterContract := ParseParameterContract(parameterClause)
            parameterContracts.Push(parameterContract)

            separator  := (index < parameterClauses.Length) ? ", " : ""
            parameters .= parameterContract["Parameter Name"] . separator
            dataTypes  .= parameterContract["Data Type"] . separator
            metadata   .= parameterContract["Metadata"] . separator
        }
    }

    parsedDeclaration := Map(
        "Declaration",         declaration,
        "Signature",           signature,
        "Method Name",         methodName,
        "Library",             library,
        "Contract",            contract,
        "Parameters",          parameters,
        "Data Types",          dataTypes,
        "Metadata",            metadata,
        "Validation Line",     lineNumber,
        "Parameter Contracts", parameterContracts
    )

    return parsedDeclaration
}

ParseParameterContract(parameterClause) {
    static parameterPattern := "^\s*([A-Za-z_][A-Za-z0-9_]*)\s+(?i:As)\s+(.*)$"

    RegExMatch(parameterClause, parameterPattern, &parameterMatch)

    parameterContract := ParseDataContract(parameterMatch[2])
    parameterContract["Parameter Name"] := parameterMatch[1]

    return parameterContract
}

RegisterMethod(contract, methodName, sourceFilePath, validationLineNumber, methodSettings := unset) {
    global methodRegistry

    libraryTag := unset
    if sourceFilePath = system["Paths"]["Project"] {
        libraryTag := " @ Project Library"
    } else {
        SplitPath(sourceFilePath, , , , &filenameWithoutExtension)
        libraryTag := " @ " . filenameWithoutExtension
    }

    validationLineNumber := " " . "<" . validationLineNumber . ">"
    declaration          := methodName . "(" . contract . ")" . libraryTag . validationLineNumber

    symbol := RegisterSymbol(declaration, "Method")

    if !methodRegistry.Has(methodName) {
        methodRegistry[methodName] := Map()
    }

    if methodRegistry[methodName].Count < 10 {
        parsedDeclaration := ParseDeclaration(declaration)

        methodRegistry[methodName]["Declaration"]         := parsedDeclaration["Declaration"]
        methodRegistry[methodName]["Signature"]           := parsedDeclaration["Signature"]
        methodRegistry[methodName]["Library"]             := parsedDeclaration["Library"]
        methodRegistry[methodName]["Contract"]            := parsedDeclaration["Contract"]
        methodRegistry[methodName]["Parameters"]          := parsedDeclaration["Parameters"]
        methodRegistry[methodName]["Data Types"]          := parsedDeclaration["Data Types"]
        methodRegistry[methodName]["Metadata"]            := parsedDeclaration["Metadata"]
        methodRegistry[methodName]["Validation Line"]     := parsedDeclaration["Validation Line"]
        methodRegistry[methodName]["Parameter Contracts"] := parsedDeclaration["Parameter Contracts"]

        if !methodRegistry[methodName].Has("Overlay Log") {
            methodRegistry[methodName]["Overlay Log"] := false
        }

        methodRegistry[methodName]["Symbol"] := symbol

        for parameterContract in methodRegistry[methodName]["Parameter Contracts"] {
            if parameterContract["Whitelist"].Length != 0 {
                for whitelistValue in parameterContract["Whitelist"] {
                    RegisterSymbol(whitelistValue, "Whitelist")
                }
            }
        }
    }

    if IsSet(methodSettings) {
        if !methodRegistry[methodName].Has("Settings") {
            methodRegistry[methodName]["Settings"] := Map()
        }

        for settingName, setting in methodSettings {
            if setting.Has("Delta") {
                ConfigureMethodSetting(methodName, settingName, setting["Default"], setting["Floor"], setting["Ceiling"], setting["Delta"])
            } else {
                ConfigureMethodSetting(methodName, settingName, setting["Default"], setting["Floor"], setting["Ceiling"])
            }
        }

        methodRegistry[methodName]["Registered"] := true
    }
}

ValidateDataUsingConstraint(dataValue, dataType, constraint := "") {
    static daysInMonth                             := [31, 28, 31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    static hexadecimalAllowedCharactersMessage     := "Only 0–9, A–F, and a–f are allowed."
    static windowsInvalidFilenameCharactersPattern := '[\\/:*?"<>|]'
    static windowsInvalidFilenameCharactersList    := '\ / : * ? " < > |'
    static windowsReservedDeviceNamesPattern       := "i)^(CON|PRN|AUX|NUL|COM[1-9\x{00B9}\x{00B2}\x{00B3}]|LPT[1-9\x{00B9}\x{00B2}\x{00B3}]) *(\..*)?\z"

    static baseCharacterSets := Map(
        "Base94", GetBaseCharacterSet(94).DigitMap,
        "Base86", GetBaseCharacterSet(86).DigitMap,
        "Base80", GetBaseCharacterSet(80).DigitMap,
        "Base70", GetBaseCharacterSet(70).DigitMap,
        "Base62", GetBaseCharacterSet(62).DigitMap,
        "Base52", GetBaseCharacterSet(52).DigitMap,
        "Base26", GetBaseCharacterSet(26).DigitMap,
        "Base20", GetBaseCharacterSet(20).DigitMap
    )

    switch dataType {
        case "Array":
            if Type(dataValue) != "Array" {
                return "Data Type must be an Array."
            } else {
                switch constraint {
                    case "":
                    case "Array Element", "Float Element", "Integer Element", "Map Element", "String Element":
                        elementDataType := SubStr(constraint, 1, -8)
                        article         := InStr("AEIOU", SubStr(elementDataType, 1, 1), true) ? "an" : "a"

                        arrayCount := dataValue.Length
                        if constraint != "Array Element" {
                            if arrayCount = 0 {
                                return constraint . " must contain at least one entry."
                            }
                        }

                        for index, item in dataValue {
                            if !dataValue.Has(index) {
                                return constraint . " at index " . index . " is unset."
                            }

                            if Type(item) != elementDataType {
                                return constraint . " at index " . index . " must be " . article . " " . elementDataType . " (got " . Type(item) . ")."
                            }
                        }
                    default:
                        return constraint . " is not a recognized constraint."
                }
            }
        case "Float":
            if Type(dataValue) != "Float" {
                return "Data Type must be a Float."
            } else {
                switch constraint {
                    case "":
                    default:
                        return constraint . " is not a recognized constraint."
                }
            }
        case "Integer":
            if Type(dataValue) != "Integer" {
                return "Data Type must be an Integer."
            } else {
                switch constraint {
                    case "":
                    case "Base":
                        switch dataValue {
                            case 20, 26, 52, 62, 70, 80, 86, 94:
                            default:
                                return constraint . " is invalid (must be 20, 26, 52, 62, 70, 80, 86 or 94)."
                        }
                    case "Boolean":
                        if dataValue < 0 || dataValue > 1 {
                            return constraint . " is invalid (must be between 0 and 1)."
                        }
                    case "Byte":
                        if dataValue < 0 || dataValue > 255 {
                            return constraint . " is invalid (must be between 0 and 255)."
                        }
                    case "Day":
                        if dataValue < 1 || dataValue > 31 {
                            return constraint . " is invalid (must be between 1 and 31)."
                        }
                    case "File Time":
                        if dataValue < 0 {
                            return constraint . " is invalid (under the value 0, i.e. 1601-01-01 00:00:00)."
                        } else if dataValue > 2650467743999999990 {
                            return constraint . " is invalid (over the value 2650467743999999990, i.e. 9999-12-31 23:59:59.999999)."
                        }
                    case "Hour":
                        if dataValue < 0 || dataValue > 23 {
                            return constraint . " is invalid (must be between 0 and 23)."
                        }
                    case "Integer UTC Timestamp":
                        if dataValue >= 16010101000000 && dataValue <= 99991231235959 || dataValue >= 16010101000000000 && dataValue <= 99991231235959999 {
                            ; Allowed with 14 digits (excluding milliseconds) or 17 digits (including milliseconds).
                        } else if dataValue < 16010101000000 {
                            return constraint . " is invalid (under the value 16010101000000, i.e. 1601-01-01 00:00:00)."
                        } else if dataValue < 16010101000000000 {
                            return constraint . " is invalid (over the maximum value 99991231235959 for a timestamp without milliseconds, but under the minimum value 16010101000000000 for a timestamp with milliseconds)."
                        } else {
                            return constraint . " is invalid (over the value 99991231235959999, i.e. 9999-12-31 23:59:59.999)."
                        }

                        timestampWithoutMilliseconds := (dataValue >= 16010101000000000) ? (dataValue // 1000) : dataValue

                        second := Mod(timestampWithoutMilliseconds, 100)
                        minute := Mod(timestampWithoutMilliseconds // 100, 100)
                        hour   := Mod(timestampWithoutMilliseconds // 10000, 100)
                        day    := Mod(timestampWithoutMilliseconds // 1000000, 100)
                        month  := Mod(timestampWithoutMilliseconds // 100000000, 100)
                        year   := timestampWithoutMilliseconds // 10000000000
                        maxDay := unset

                        if month < 1 || month > 12 {
                            return constraint . " Month is invalid (must be between 1 and 12)."
                        }

                        if day < 1 || day > 31 {
                            return constraint . " Day is invalid (must be between 1 and 31)."
                        }

                        if month = 2 {
                            isLeapYear := Mod(year, 400) = 0 || Mod(year, 4) = 0 && Mod(year, 100) != 0
                            maxDay     := isLeapYear ? 29 : 28
                        } else {
                            maxDay := daysInMonth[month]
                        }

                        if day > maxDay {
                            return constraint . " Day is invalid for this month and year."
                        }

                        if hour > 23 {
                            return constraint . " Hour is invalid (must be between 0 and 23)."
                        }

                        if minute > 59 {
                            return constraint . " Minute is invalid (must be between 0 and 59)."
                        }

                        if second > 59 {
                            return constraint . " Second is invalid (must be between 0 and 59)."
                        }
                    case "Minute":
                        if dataValue < 0 || dataValue > 59 {
                            return constraint . " is invalid (must be between 0 and 59)."
                        }
                    case "Month":
                        if dataValue < 1 || dataValue > 12 {
                            return constraint . " is invalid (must be between 1 and 12)."
                        }
                    case "Second":
                        if dataValue < 0 || dataValue > 59 {
                            return constraint . " is invalid (must be between 0 and 59)."
                        }
                    case "Universal Transverse Mercator Zone":
                        if dataValue < 1 || dataValue > 60 {
                            return constraint . " is invalid (must be between 1 and 60)."
                        }
                    case "Unix Seconds":
                        if dataValue < -11644473600 {
                            return constraint . " is invalid (under the value -11644473600, i.e. 1601-01-01 00:00:00)."
                        } else if dataValue > 253402300799 {
                            return constraint . " is invalid (over the value 253402300799, i.e. 9999-12-31 23:59:59)."
                        }
                    case "Year":
                        if dataValue < 1601 || dataValue > 9999 {
                            return constraint . " is invalid (must be between 1601 and 9999)."
                        }
                    default:
                        return constraint . " is not a recognized constraint."
                }
            }
        case "Map":
            if Type(dataValue) != "Map" {
                return "Data Type must be a Map."
            } else {
                switch constraint {
                    case "":
                    default:
                        return constraint . " is not a recognized constraint."
                }
            }
        case "Object": ; Data Type has no validation.
            switch constraint {
                case "":
                case "COM Object":
                    if !IsObject(dataValue) {
                        return constraint . " must be an object."
                    } else if !(dataValue is ComValue) {
                        return constraint . " must be a ComValue/ComObject (got " . Type(dataValue) . ")."
                    } else if (variantType := ComObjType(dataValue)) != 9 && variantType != 13 {
                        return constraint . " is not a COM dispatch or unknown interface."
                    } else if ComObjValue(dataValue) = 0 {
                        return constraint . " has a null COM pointer."
                    }
                default:
                    return constraint . " is not a recognized constraint."
            }
        case "String":
            if Type(dataValue) != "String" {
                return "Data Type must be a String."
            } else if dataValue = "" && constraint != "" {
                return "String can't be empty."
            } else {
                switch constraint {
                    case "":
                    case "Application Name":
                        if !system["Mappings"]["Application Names"].Has(dataValue) {
                            return constraint . " is not supported."
                        }
                    case "Base20", "Base26", "Base52", "Base62", "Base70", "Base80", "Base86", "Base94":
                        baseCharacterSet := baseCharacterSets[constraint]

                        Loop Parse dataValue {
                            currentCharacter := A_LoopField

                            if !baseCharacterSet.Has(currentCharacter) {
                                return constraint . ' contains the invalid character "' . currentCharacter . '" at position ' . A_Index . "."
                            }
                        }
                    case "Base64":
                        if Mod(StrLen(dataValue), 4) != 0 {
                            return constraint . " length is invalid. Length must be a multiple of 4."
                        } else if !RegExMatch(dataValue, "\A[A-Za-z0-9+/]*={0,2}\z") {
                            paddingCharacterCount := 0
                            validCharacters := "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

                            Loop Parse dataValue {
                                if A_LoopField = "=" {
                                    paddingCharacterCount++
                                    if paddingCharacterCount > 2 {
                                        return constraint . " padding is invalid. More than two padding characters (=) are not allowed."
                                    }
                                } else if paddingCharacterCount > 0 {
                                    return constraint . " padding is invalid. The character = can only appear at the end."
                                } else if !InStr(validCharacters, A_LoopField, true) {
                                    return constraint . ' contains the invalid character "' . A_LoopField . '" at position ' . A_Index . ". " . "Only A–Z, a–z, 0–9, +, /, and = are allowed."
                                }
                            }
                        }
                    case "Coordinate Pair":
                        widthDisplayResolution  := A_ScreenWidth
                        heightDisplayResolution := A_ScreenHeight

                        coordinateParts := StrSplit(dataValue, "x")

                        if coordinateParts.Length != 2 {
                            return constraint . " must contain the separator x."
                        } else if coordinateParts[1] == "" {
                            return constraint . " is missing the X value."
                        } else if coordinateParts[2] == "" {
                            return constraint . " is missing the Y value."
                        } else if !IsDigit(coordinateParts[1]) {
                            return constraint . " has a non-digit X value."
                        } else if !IsDigit(coordinateParts[2]) {
                            return constraint . " has a non-digit Y value."
                        } else {
                            xCoordinate := coordinateParts[1] + 0
                            yCoordinate := coordinateParts[2] + 0

                            if xCoordinate >= widthDisplayResolution {
                                return constraint . " has X out of bounds. Valid 0 to " . (widthDisplayResolution - 1) . "."
                            } else if yCoordinate >= heightDisplayResolution {
                                return constraint . " has Y out of bounds. Valid 0 to " . (heightDisplayResolution - 1) . "."
                            }
                        }
                    case "Directory", "Valid Directory":
                        isUncPrefix   := SubStr(dataValue, 1, 2) = "\\"
                        isUncPath     := isUncPrefix && RegExMatch(dataValue, "^\\\\[^\\]+\\[^\\]+\\")
                        firstCharCode := Ord(SubStr(dataValue, 1, 1))
                        isDrivePath := !isUncPrefix && SubStr(dataValue, 2, 2) = ":\" && ((firstCharCode >= 65 && firstCharCode <= 90) || (firstCharCode >= 97 && firstCharCode <= 122))

                        if !isDrivePath && !isUncPath {
                            if isUncPrefix {
                                return constraint . " must start with a valid UNC path (\\server\share\)."
                            } else {
                                return constraint . " must start with a drive path (C:\)."
                            }
                        } else if isDrivePath && InStr(dataValue, ":", , 3) {
                            return constraint . " must not contain any colon except the drive letter."
                        } else if isUncPath && InStr(dataValue, ":") {
                            return constraint . " must not contain any colon."
                        } else if SubStr(dataValue, -1) != "\" {
                            return constraint . " must end with a backslash \."
                        } else if InStr(dataValue, "\\", , 2) {
                            return constraint . " must not contain consecutive backslashes."
                        } else if RegExMatch(dataValue, '[\x00-\x1F/<>"|?*]') {
                            return constraint . " contains an invalid character."
                        } else if !DirExist(dataValue) && constraint = "Directory" {
                            return constraint . " doesn't exist."
                        }
                    case "Display Resolution":
                        if !system["Constants"]["Display Resolution Identifiers"].Has(dataValue) {
                            if !RegExMatch(dataValue, "^[1-9]\d*x[1-9]\d*\z") {
                                return constraint . ' "' . dataValue . '" is invalid (must be positive width and height separated by x).'
                            }

                            displayResolutionParts      := StrSplit(dataValue, "x")
                            displayResolutionPixelCount := displayResolutionParts[1] * displayResolutionParts[2]

                            closestDisplayResolutionKey := ""
                            smallestDifference          := -1

                            for displayResolution in system["Constants"]["Display Resolutions"] {
                                currentDifference := Abs(displayResolutionPixelCount - displayResolution["Total Pixel Count"])

                                if smallestDifference = -1 || currentDifference < smallestDifference {
                                    smallestDifference          := currentDifference
                                    closestDisplayResolutionKey := displayResolution["Display Resolution"]
                                }
                            }

                            return constraint . ' "' . dataValue . '" is not supported. Closest supported value is ' . closestDisplayResolutionKey . "."
                        }
                    case "DPI Scale":
                        if !system["Constants"]["DPI Scale Identifiers"].Has(dataValue) {
                            if !RegExMatch(dataValue, "^[1-9]\d*%\z") {
                                return constraint . ' "' . dataValue . '" is invalid (must be a positive integer followed by %).'
                            }

                            dpiScalePercent                   := RTrim(dataValue, "%") + 0
                            closestDpiScaleValue              := 0
                            minimumDifferenceBetweenDpiValues := -1

                            for dpiScale in system["Constants"]["DPI Scales"] {
                                currentDpiScaleValue              := RTrim(dpiScale["DPI Scale"], "%") + 0
                                differenceBetweenCurrentAndTarget := Abs(currentDpiScaleValue - dpiScalePercent)

                                if minimumDifferenceBetweenDpiValues = -1 || differenceBetweenCurrentAndTarget < minimumDifferenceBetweenDpiValues || (differenceBetweenCurrentAndTarget = minimumDifferenceBetweenDpiValues && currentDpiScaleValue > closestDpiScaleValue) {
                                    minimumDifferenceBetweenDpiValues := differenceBetweenCurrentAndTarget
                                    closestDpiScaleValue              := currentDpiScaleValue
                                }
                            }

                            return constraint . ' "' . dataValue . '" is not supported. Closest supported value is ' . closestDpiScaleValue . "%."
                        }
                    case "Drive Letter", "Valid Drive Letter":
                        dataValueLength := StrLen(dataValue)

                        if dataValueLength >= 4 || dataValueLength = 2 {
                            return constraint . " length is invalid (must be 1 or 3)."
                        } else if dataValueLength = 3 {
                            if SubStr(dataValue, 2, 2) != ":\" {
                                return constraint . " when three characters can only end with :\."
                            }

                            dataValue := SubStr(dataValue, 1, 1)
                        }

                        if !RegExMatch(dataValue, "^[A-Za-z]$") {
                            return constraint . " has invalid letter."
                        }

                        if constraint = "Drive Letter" {
                            if StrLen(dataValue) = 1 {
                                dataValue := dataValue . ":\"
                            }

                            if !DirExist(dataValue) {
                                return constraint . " doesn't exist."
                            }
                        }
                    case "Filename":
                        if RegExMatch(dataValue, "[\x00-\x1F]") {
                            return constraint . " contains control characters (ASCII 0–31)."
                        } else if RegExMatch(dataValue, windowsInvalidFilenameCharactersPattern) {
                            return constraint . " contains invalid characters (" . windowsInvalidFilenameCharactersList . ")."
                        } else if dataValue = "." || dataValue = ".." {
                            return constraint . " is reserved."
                        } else if RegExMatch(dataValue, windowsReservedDeviceNamesPattern) {
                            return constraint . " uses a reserved device name."
                        } else if Trim(dataValue, " .") = "" {
                            return constraint . " can't consist only of spaces or periods."
                        } else if SubStr(dataValue, -1) = "." {
                            return constraint . " can't end with a period."
                        } else if SubStr(dataValue, -1) = " " {
                            return constraint . " can't end with a space."
                        }
                    case "Hexadecimal String":
                        if StrLen(dataValue) & 1 {
                            return constraint . " must contain an even number of characters (two characters per byte)."
                        }

                        if invalidPosition := RegExMatch(dataValue, "[^0-9A-Fa-f]", &invalidMatch) {
                            return constraint . ' contains the invalid character "' . invalidMatch[] . '" at position ' . invalidPosition . ". " . hexadecimalAllowedCharactersMessage
                        }
                    case "Image Library Filename":
                        if InStr(dataValue, "\") || InStr(dataValue, "/") || InStr(dataValue, ":") {
                            return constraint . " must be a filename only, not a path."
                        }

                        SplitPath(dataValue, , , &fileExtension, &filenameWithoutExtension)

                        if fileExtension != "png" {
                            return constraint . " must have a .png extension."
                        }

                        lastOpenParenthesisIndex  := InStr(filenameWithoutExtension, "(", "On", -1)
                        lastCloseParenthesisIndex := InStr(filenameWithoutExtension, ")", "On", -1)

                        if !lastOpenParenthesisIndex || !lastCloseParenthesisIndex || lastCloseParenthesisIndex < lastOpenParenthesisIndex || lastCloseParenthesisIndex != StrLen(filenameWithoutExtension) {
                            return constraint . ' must end with "(Horizontal Range, Vertical Range)".'
                        }

                        baseTextWithoutRanges := RTrim(SubStr(filenameWithoutExtension, 1, lastOpenParenthesisIndex - 1), " ")
                        rangeContent          := SubStr(filenameWithoutExtension, lastOpenParenthesisIndex + 1, lastCloseParenthesisIndex - lastOpenParenthesisIndex - 1)
                        rangeParts            := StrSplit(rangeContent, ",", " ")

                        if rangeParts.Length != 2 {
                            return constraint . " must contain exactly two percent ranges (horizontal, vertical)."
                        }

                        for rangePart in rangeParts {
                            validationResult := ValidateDataUsingConstraint(rangePart, "String", "Percent Range")
                            if validationResult != "" {
                                return constraint . " " . validationResult
                            }
                        }

                        resolutionAndScaleParts := StrSplit(baseTextWithoutRanges, "@", " ")

                        if resolutionAndScaleParts.Length != 2 {
                            return constraint . ' must follow the format "Display Resolution @ DPI Scale (Horizontal Range, Vertical Range).png".'
                        }

                        resolutionValidation := ValidateDataUsingConstraint(resolutionAndScaleParts[1], "String", "Display Resolution")
                        if resolutionValidation != "" {
                            return constraint . " " . resolutionValidation
                        }

                        scaleValidation := ValidateDataUsingConstraint(resolutionAndScaleParts[2], "String", "DPI Scale")
                        if scaleValidation != "" {
                            return constraint . " " . scaleValidation
                        }
                    case "ISO Date", "ISO Date Time", "Raw Date Time":
                        dataValueLength := StrLen(dataValue)

                        switch constraint {
                            case "ISO Date":
                                if dataValueLength != 10 {
                                    return constraint . " length is invalid (must be 10)."
                                }

                                numericalDataValue := RegExReplace(dataValue, "\D")

                                if StrLen(numericalDataValue) != 8 {
                                    return constraint . " numerical length is invalid (must be 8)."
                                }

                                if SubStr(dataValue, 5, 1) != "-" || SubStr(dataValue, 8, 1) != "-" {
                                    return constraint . " format is invalid (must be YYYY-MM-DD)."
                                }
                            case "ISO Date Time":
                                if dataValueLength != 19 && dataValueLength != 23 && dataValueLength != 26 {
                                    return constraint . " length is invalid (must be 19, 23 or 26)."
                                }

                                numericalDataValue      := RegExReplace(dataValue, "\D")
                                expectedNumericalLength := (dataValueLength = 19) ? 14 : (dataValueLength - 6)

                                if StrLen(numericalDataValue) != expectedNumericalLength {
                                    return constraint . " numerical length is invalid (expected " . expectedNumericalLength . " digits for length " . dataValueLength . ")."
                                }

                                if SubStr(dataValue, 5, 1) != "-" || SubStr(dataValue, 8, 1) != "-" {
                                    return constraint . " format is invalid (must be YYYY-MM-DD)."
                                }

                                if SubStr(dataValue, 11, 1) != " " {
                                    return constraint . " format is invalid (must be a space between date and time)."
                                }

                                if SubStr(dataValue, 14, 1) != ":" || SubStr(dataValue, 17, 1) != ":" {
                                    return constraint . " format is invalid (must be HH:MM:SS)."
                                }

                                if dataValueLength > 19 && SubStr(dataValue, 20, 1) != "." {
                                    return constraint . " format is invalid (must be a decimal point before subseconds)."
                                }
                            case "Raw Date Time":
                                if dataValueLength != 14 {
                                    return constraint . " length is invalid (must be 14)."
                                }

                                numericalDataValue := RegExReplace(dataValue, "\D")

                                if StrLen(numericalDataValue) != 14 {
                                    return constraint . " numerical length is invalid (must be 14)."
                                }
                        }

                        year   := SubStr(numericalDataValue, 1, 4) + 0
                        month  := SubStr(numericalDataValue, 5, 2) + 0
                        day    := SubStr(numericalDataValue, 7, 2) + 0
                        maxDay := unset

                        if year < 1601 || year > 9999 {
                            return constraint . " Year is invalid (must be between 1601 and 9999)."
                        }

                        if month < 1 || month > 12 {
                            return constraint . " Month is invalid (must be between 1 and 12)."
                        }

                        if day < 1 || day > 31 {
                            return constraint . " Day is invalid (must be between 1 and 31)."
                        }

                        if month = 2 {
                            isLeapYear := Mod(year, 400) = 0 || (Mod(year, 4) = 0 && Mod(year, 100) != 0)
                            maxDay     := isLeapYear ? 29 : 28
                        } else {
                            maxDay := daysInMonth[month]
                        }

                        if day > maxDay {
                            return constraint . " Day is invalid for this month and year."
                        }

                        if constraint != "ISO Date" {
                            hour   := SubStr(numericalDataValue, 9, 2) + 0
                            minute := SubStr(numericalDataValue, 11, 2) + 0
                            second := SubStr(numericalDataValue, 13, 2) + 0

                            if hour < 0 || hour > 23 {
                                return constraint . " Hour is invalid (must be between 0 and 23)."
                            }

                            if minute < 0 || minute > 59 {
                                return constraint . " Minute is invalid (must be between 0 and 59)."
                            }

                            if second < 0 || second > 59 {
                                return constraint . " Second is invalid (must be between 0 and 59)."
                            }
                        }
                    case "Path", "Valid Path":
                        if !InStr(dataValue, "\") {
                            return constraint . " must include a directory path."
                        }

                        SplitPath(dataValue, &filename, &directoryPath)
                        directoryPath := directoryPath . "\"

                        if filename = "" {
                            return constraint . " is missing a filename."
                        } else if RegExMatch(filename, "[\x00-\x1F]") {
                            return constraint . " Filename contains control characters (ASCII 0–31)."
                        } else if RegExMatch(filename, windowsInvalidFilenameCharactersPattern) {
                            return constraint . " Filename contains invalid characters (" . windowsInvalidFilenameCharactersList . ")."
                        } else if filename = "." || filename = ".." {
                            return constraint . " Filename is reserved."
                        } else if RegExMatch(filename, windowsReservedDeviceNamesPattern) {
                            return constraint . " Filename uses a reserved device name (CON, PRN, AUX, NUL, COM1–COM9, LPT1–LPT9)."
                        } else if Trim(filename, " .") = "" {
                            return constraint . " Filename can't consist only of spaces or periods."
                        } else if SubStr(filename, -1) = "." {
                            return constraint . " Filename can't end with a period."
                        } else if SubStr(filename, -1) = " " {
                            return constraint . " Filename can't end with a space."
                        }

                        if constraint = "Path" {
                            validation := ValidateDataUsingConstraint(directoryPath, "String", "Directory")
                        } else if constraint = "Valid Path" {
                            validation := ValidateDataUsingConstraint(directoryPath, "String", "Valid Directory")
                        }

                        if validation != "" {
                            return constraint . " " . validation
                        }

                        if constraint = "Path" {
                            fileAttributes := FileExist(dataValue)

                            if !fileAttributes {
                                return constraint . " invalid as the file doesn't exist."
                            } else if InStr(fileAttributes, "D") {
                                return constraint . " points to a directory, not a file."
                            }
                        }
                    case "Percent Range":
                        dataValue := StrReplace(dataValue, ",", ".")

                        if !RegExMatch(dataValue, "^\d{1,3}(?:\.\d)?-\d{1,3}(?:\.\d)?\z") {
                            return constraint . " must be two numbers (0–100) with up to one decimal, separated by -."
                        } else {
                            parts  := StrSplit(dataValue, "-")
                            first  := parts[1] + 0
                            second := parts[2] + 0

                            if first = 100 {
                                return constraint . " first value maximum allowed is 99.9."
                            } else if first < 0 || first > 100 || second < 0 || second > 100 {
                                return constraint . " values must be between 0 and 100."
                            } else if first >= second {
                                return constraint . " first value must be lower than second."
                            }
                        }
                    case "SHA-256":
                        dataValueLength := StrLen(dataValue)

                        if dataValueLength != 64 {
                            return constraint . " expected length is 64 but got " . dataValueLength . "."
                        } else if !RegExMatch(dataValue, "^[0-9a-fA-F]+\z") {
                            return constraint . " must be hex digits only. " . hexadecimalAllowedCharactersMessage
                        }
                    case "Single Line":
                        if RegExMatch(dataValue, "[\r\n\v\f\x{0085}\x{2028}\x{2029}]") {
                            return constraint . " must be a single line (no line breaks allowed)."
                        }
                    case "Spreadsheet Operations Template":
                        if !system["Mappings"]["Spreadsheet Operations Template Releases"].Has(dataValue) {
                            return constraint . " value did not match an existing release."
                        }
                    default:
                        return constraint . " is not a recognized constraint."
                }
            }
        case "Variant":
            if Type(dataValue) != "Integer" && Type(dataValue) != "String" {
                return dataType . " must be an Integer or a String."
            }
        default:
            return dataType . " is not a recognized Data Type."
    }

    return ""
}

ValidateDataUsingWhitelist(dataValue, whitelist := []) {
    if Type(dataValue) != "String" {
        return "Value must be a String."
    } else if Type(whitelist) != "Array" {
        return "Whitelist must be an Array."
    } else if whitelist.Length = 0 {
        return "No whitelisted values to compare against."
    } else {
        valueIsWhitelisted := false
        for whitelistEntry in whitelist {
            if dataValue == whitelistEntry {
                valueIsWhitelisted := true
                break
            }
        }

        if !valueIsWhitelisted {
            return "Value did not match whitelisted values."
        }
    }

    return ""
}

ValidateValueAgainstContract(value, parameterContract) {
    dataType      := parameterContract["Data Type"]
    constraint    := parameterContract["Constraint"]
    optionalValue := parameterContract["Optional"]
    whitelist     := parameterContract["Whitelist"]

    if Type(value) != dataType {
        return "did not return the data type of " . dataType . "."
    }

    if dataType = "String" && value = "" && optionalValue != "" {
        return ""
    }

    if constraint != "" {
        validation := ValidateDataUsingConstraint(value, dataType, constraint)
        if validation != "" {
            return "failed validation. " . validation
        }
    }

    if whitelist.Length > 0 {
        matchedWhitelist := false
        for allowedValue in whitelist {
            if value == allowedValue {
                matchedWhitelist := true
                break
            }
        }

        if !matchedWhitelist {
            return "failed validation. Value (" . value . ") is not in the allowed whitelist."
        }
    }

    return ""
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

CombineCode(introCode, mainCode, outroCode := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("introCode As String, mainCode As String, outroCode As String [Optional]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [introCode, mainCode, outroCode])

    combinedCode := introCode . "`r`n`r`n" . mainCode

    if outroCode != "" {
        combinedCode := combinedCode . "`r`n`r`n" . outroCode
    }

    return combinedCode
}

CombineExcelCode(mainCode, spreadsheetOperationsTemplate, excelApplication) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("mainCode As String, spreadsheetOperationsTemplate As Map, excelApplication As Object [Constraint: COM Object]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [mainCode, spreadsheetOperationsTemplate, excelApplication])

    newLine := system["Constants"]["New Line"]

    if excelApplication.LanguageSettings.LanguageID(2) != applicationRegistry["Excel"]["Environment"]["User Interface Language Code Identifier"] {
        LogOperationFailed(operationTrace, A_LineNumber, "Excel language is different from what has been saved in memory.")
    }

    dictionaries := ["cellStyles", "directories", "environment", "international", "methodRegistry", "report", "telemetry"]
    for dictionary in dictionaries {
        if !InStr(spreadsheetOperationsTemplate["Intro Code"], "Public " . dictionary . " As Object") {
            combinedExcelCode := spreadsheetOperationsTemplate["Intro Code"] . newLine . newLine . mainCode . newLine . newLine . spreadsheetOperationsTemplate["Outro Code"]

            return combinedExcelCode
        }
    }

    excelInternational := Map()
    for international in applicationRegistry["Excel"]["International Constants"] {
        excelInternational[international["Label"]] := excelApplication.International[international["Value"]]
    }

    for international, value in excelInternational {
        if Type(value) = "Float" {
            excelInternational[international] := Round(value)
        }
    }

    excelInternationalSettingsDiffer := false
    for settingName, value in applicationRegistry["Excel"]["International"] {
        if excelInternational[settingName] != value {
            excelInternationalSettingsDiffer := true
            break
        }
    }

    if excelInternationalSettingsDiffer {
        LogOperationFailed(operationTrace, A_LineNumber, "Excel international is different from what has been saved in memory.")
    }

    cellStylesVba    := applicationRegistry["Excel"]["Cell Styles VBA"]
    directoriesVba   := applicationRegistry["Excel"]["Directories VBA"]
    environmentVba   := applicationRegistry["Excel"]["Environment VBA"] . '    environment("Run Identifier") = ' . ConvertStringToVbaStringExpression(system["Runtime"]["Run Identifier"]) . newLine
    internationalVba := applicationRegistry["Excel"]["International VBA"]
    telemetryVba     := ""

    excelTelemetry := Map(
        "Telemetry Sequence Number",  system["Logging"]["Counters"]["Telemetry Sequence Number"],
        "QPC Midpoint Timestamp",     system["Telemetry"]["QPC Midpoint Timestamp"],
        "Tick Count",                 system["Telemetry"]["Tick Count"],
        "UTC Timestamp File Time",    system["Telemetry"]["UTC Timestamp File Time"] . "",
        "UTC Timestamp Integer",      system["Telemetry"]["UTC Timestamp Integer"] . "",
        "UTC Timestamp Precise",      system["Telemetry"]["UTC Timestamp Precise"]
    )

    for telemetry, value in excelTelemetry {
        if Type(value) = "Integer" {
            telemetryVba := telemetryVba . '    telemetry("' . telemetry . '") = ' . value . "#"
        } else {
            telemetryVba := telemetryVba . '    telemetry("' . telemetry . '") = ' . ConvertStringToVbaStringExpression(value)
        }

        telemetryVba := telemetryVba . newLine
    }

    if InStr(mainCode, "Sub Startup()" . newLine . "End Sub") {
        if SubStr(telemetryVba, -StrLen(newLine)) = newLine {
            telemetryVba := SubStr(telemetryVba, 1, -StrLen(newLine))
        }
    }

    mainCodeCombined := StrReplace(mainCode, "Sub Startup()", "Sub Startup()" . newLine . cellStylesVba . directoriesVba . environmentVba . internationalVba . telemetryVba)

    combinedExcelCode := spreadsheetOperationsTemplate["Intro Code"] . newLine . newLine . mainCodeCombined . newLine . newLine . spreadsheetOperationsTemplate["Outro Code"]

    return combinedExcelCode
}

ComputeMouseMoveSpeed(startCoordinatePair, endCoordinatePair) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("startCoordinatePair As String [Constraint: Coordinate Pair], endCoordinatePair As String [Constraint: Coordinate Pair]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [startCoordinatePair, endCoordinatePair])

    startCoordinates := StrSplit(startCoordinatePair, "x")
    startX := startCoordinates[1] + 0
    startY := startCoordinates[2] + 0

    endCoordinates := StrSplit(endCoordinatePair, "x")
    endX := endCoordinates[1] + 0
    endY := endCoordinates[2] + 0

    deltaX := endX - startX
    deltaY := endY - startY
    movementDistancePixels := Sqrt(deltaX*deltaX + deltaY*deltaY)

    screenWidthPixels  := A_ScreenWidth
    screenHeightPixels := A_ScreenHeight
    screenDiagonalPixels := Sqrt(screenWidthPixels*screenWidthPixels + screenHeightPixels*screenHeightPixels)

    nearDistanceThresholdPixels := 100
    farDistanceThresholdPixels  := Round(screenDiagonalPixels * 0.60)
    if farDistanceThresholdPixels <= nearDistanceThresholdPixels {
        farDistanceThresholdPixels := nearDistanceThresholdPixels + 1
    }

    nearSpeed := 80
    farSpeed  := 20
    computedMouseMoveSpeed := unset
    if movementDistancePixels <= nearDistanceThresholdPixels {
        computedMouseMoveSpeed := nearSpeed
    } else if movementDistancePixels >= farDistanceThresholdPixels {
        computedMouseMoveSpeed := farSpeed
    } else {
        ratio := (movementDistancePixels - nearDistanceThresholdPixels) / (farDistanceThresholdPixels - nearDistanceThresholdPixels)
        ratio := ratio ** 1.5
        computedMouseMoveSpeed := Round(nearSpeed + (farSpeed - nearSpeed) * ratio)
    }

    return computedMouseMoveSpeed
}

ConvertArrayToLineSeparatedString(sourceArray) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("sourceArray As Array [Constraint: String Element]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [sourceArray])

    newLine := system["Constants"]["New Line"]

    lineSeparatedString := ""
    for index, value in sourceArray {
        if index > 1 {
            lineSeparatedString .= newLine
        }

        lineSeparatedString .= value
    }

    return lineSeparatedString
}

ConvertHexStringToBase64(hexString, removePadding := true) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("hexString As String [Constraint: Hexadecimal String], removePadding As Integer [Optional: true] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [hexString, removePadding])

    static crypt32ModuleHandle        := DllCall("Kernel32\LoadLibraryW", "Str", "Crypt32.dll", "Ptr")
    static cryptStringToBinaryPointer := DllCall("Kernel32\GetProcAddress", "Ptr", crypt32ModuleHandle, "AStr", "CryptStringToBinaryW", "Ptr")
    static cryptBinaryToStringPointer := DllCall("Kernel32\GetProcAddress", "Ptr", crypt32ModuleHandle, "AStr", "CryptBinaryToStringW", "Ptr")
    static CRYPT_STRING_BASE64        := 0x1
    static CRYPT_STRING_HEXRAW        := 0xC
    static CRYPT_STRING_NOCRLF        := 0x40000000
    static encodingFlags              := CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF

    hexStringLength := StrLen(hexString)
    byteCount       := hexStringLength // 2
    binaryBuffer    := Buffer(byteCount)

    hexDecodingSuccessful := DllCall(cryptStringToBinaryPointer, "Str", hexString, "UInt", hexStringLength, "UInt", CRYPT_STRING_HEXRAW, "Ptr", binaryBuffer, "UInt*", &byteCount, "Ptr", 0, "Ptr", 0, "Int")
    if !hexDecodingSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to decode hex. [Crypt32\CryptStringToBinaryW, System Error Code: " . A_LastError . "]")
    }

    requiredCharacterCount := ((byteCount + 2) // 3) * 4 + 1
    outputUtf16Buffer      := Buffer(requiredCharacterCount * 2)

    encodingSuccessful := DllCall(cryptBinaryToStringPointer, "Ptr", binaryBuffer, "UInt", byteCount, "UInt", encodingFlags, "Ptr", outputUtf16Buffer, "UInt*", &requiredCharacterCount, "Int")
    if !encodingSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to encode. [Crypt32\CryptBinaryToStringW, System Error Code: " . A_LastError . "]")
    }

    base64 := StrGet(outputUtf16Buffer, requiredCharacterCount, "UTF-16")
    if removePadding {
        base64 := RTrim(base64, "=")
    }

    return base64
}

ConvertStringToVbaStringExpression(stringToConvert) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("stringToConvert As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [stringToConvert])

    stringPointer           := StrPtr(stringToConvert)
    stringLengthInCodeUnits := StrLen(stringToConvert)

    resultExpression := ""
    VarSetStrCapacity(&resultExpression, stringLengthInCodeUnits * 6)

    searchStartIndex  := 1
    fragmentSeparator := ""

    while searchStartIndex <= stringLengthInCodeUnits {
        nonAsciiPosition := RegExMatch(stringToConvert, "[^\x20-\x7E]+", &nonAsciiMatch, searchStartIndex)

        if !nonAsciiPosition {
            remainingAsciiRun := searchStartIndex = 1 ? stringToConvert : SubStr(stringToConvert, searchStartIndex)
            escapedAsciiRun   := StrReplace(remainingAsciiRun, '"', '""')
            resultExpression .= fragmentSeparator . '"' . escapedAsciiRun . '"'
            break
        }

        if nonAsciiPosition > searchStartIndex {
            precedingAsciiRun := SubStr(stringToConvert, searchStartIndex, nonAsciiPosition - searchStartIndex)
            escapedAsciiRun   := StrReplace(precedingAsciiRun, '"', '""')
            resultExpression .= fragmentSeparator . '"' . escapedAsciiRun . '"'
            fragmentSeparator := " & "
        }

        nonAsciiRunLength := nonAsciiMatch.Len
        byteOffset        := (nonAsciiPosition - 1) * 2

        loop nonAsciiRunLength {
            codeUnit := NumGet(stringPointer, byteOffset, "UShort")
            byteOffset += 2
            resultExpression .= fragmentSeparator . "ChrW(" . codeUnit . ")"
            fragmentSeparator := " & "
        }

        searchStartIndex := nonAsciiPosition + nonAsciiRunLength
    }

    return resultExpression
}

ConvertValueForKeyInArrayOfMapsToInteger(keyName, arrayOfMaps) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("keyName As String, arrayOfMaps As Array", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [keyName, arrayOfMaps])

    for rowMap in arrayOfMaps {
        rowMap[keyName] := rowMap[keyName] + 0
    }

    return arrayOfMaps
}

ExtractRowMapFromArrayOfMapsForKeyValueMatch(arrayOfMaps, keyName, conditionValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("arrayOfMaps As Array [Constraint: Map Element], keyName As String, conditionValue As Variant", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [arrayOfMaps, keyName, conditionValue])

    foundRow := unset
    for rowMap in arrayOfMaps {
        if !rowMap.Has(keyName) {
            continue
        }

        if rowMap[keyName] = conditionValue {
            foundRow := rowMap
            break
        }
    }

    if !IsSet(foundRow) {
        LogOperationFailed(operationTrace, A_LineNumber, "No row found where '" . keyName . "' = '" . conditionValue . "'.")
    }

    return foundRow
}

ExtractValuesFromArrayDimension(array, dimension) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("array As Array [Constraint: Array Element], dimension As Integer", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [array, dimension])

    arrayDimension := []

    for subArray in array {
        arrayDimension.Push(subArray[dimension])
    }

    return arrayDimension
}

ExtractUniqueValuesForKeyFromArrayOfMaps(arrayOfMaps, keyName, includeEmptyValue := true) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("arrayOfMaps As Array, keyName As String, includeEmptyValue As Integer [Constraint: Boolean] [Optional: true]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [arrayOfMaps, keyName, includeEmptyValue])

    uniqueValues := []
    seenValues   := Map()

    for index, innerMap in arrayOfMaps {
        if Type(innerMap) != "Map" {
            LogOperationFailed(operationTrace, A_LineNumber, "Expected Map at array index " . index . " but found " . Type(innerMap) . ".")
        }

        if !innerMap.Has(keyName) {
            continue
        }

        currentValue := innerMap[keyName]

        if currentValue = "" && !includeEmptyValue {
            continue
        }

        if seenValues.Has(currentValue) {
            continue
        }

        seenValues[currentValue] := true
        uniqueValues.Push(currentValue)
    }

    return uniqueValues
}

ExtractUniqueValuesForKeyFromMapOfMaps(mapOfMaps, keyName, includeEmptyValue := false) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("mapOfMaps As Map, keyName As String, includeEmptyValue As Integer [Constraint: Boolean] [Optional: false]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [mapOfMaps, keyName, includeEmptyValue])

    uniqueValues := []
    seenValues   := Map()

    for outerKey, innerMap in mapOfMaps {
        if Type(innerMap) != "Map" {
            LogOperationFailed(operationTrace, A_LineNumber, "Expected Map at outer key " . outerKey . " but found " . Type(innerMap) . ".")
        }

        if !innerMap.Has(keyName) {
            continue
        }

        currentValue := innerMap[keyName]

        if currentValue = "" && !includeEmptyValue {
            continue
        }

        if seenValues.Has(currentValue) {
            continue
        }

        seenValues[currentValue] := true
        uniqueValues.Push(currentValue)
    }

    return uniqueValues
}

GetBase64FromFile(filePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath])

    static crypt32ModuleHandle                 := DllCall("Kernel32\LoadLibraryW", "Str", "Crypt32.dll", "Ptr")
    static cryptBinaryToStringWFunctionPointer := DllCall("Kernel32\GetProcAddress", "Ptr", crypt32ModuleHandle, "AStr", "CryptBinaryToStringW", "Ptr")

    static cryptStringBase64Flag := 0x1
    static cryptStringNoCrLfFlag := 0x40000000
    static base64EncodingFlags   := cryptStringBase64Flag | cryptStringNoCrLfFlag

    fileContentBuffer := unset
    try {
        fileContentBuffer := FileRead(filePath, "RAW")
    } catch as fileReadError {
        LogOperationFailed(operationTrace, fileReadError.Line, fileReadError.Message)
    }

    fileByteCount := fileContentBuffer.Size

    if fileByteCount == 0 {
        emptyBase64Output := ""

        return emptyBase64Output
    }

    base64CharacterCount   := ((fileByteCount + 2) // 3) * 4
    requiredCharacterCount := base64CharacterCount + 1
    outputUtf16Buffer      := Buffer(requiredCharacterCount * 2)

    encodingSuccessful := DllCall(cryptBinaryToStringWFunctionPointer, "Ptr", fileContentBuffer.Ptr, "UInt", fileByteCount, "UInt", base64EncodingFlags, "Ptr", outputUtf16Buffer.Ptr, "UInt*", &requiredCharacterCount, "Int")
    if !encodingSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to encode. [Crypt32\CryptBinaryToStringW, System Error Code: " . A_LastError . "]")
    }

    base64Output := StrGet(outputUtf16Buffer.Ptr, base64CharacterCount, "UTF-16")

    return base64Output
}

KeyboardShortcut(primaryModifier, key, secondaryModifier := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        modifierWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "ALT", "CTRL", "SHIFT", "WIN")
        RegisterMethod("primaryModifier As String [Whitelist: " . modifierWhitelist . "], key As String [Constraint: Single Line], secondaryModifier As String [Optional] [Whitelist: " . modifierWhitelist . "]", methodName, A_LineFile, A_LineNumber + 5, Map(
                "Tiny Delay", Map("Default", 64, "Floor", 16, "Ceiling", 256, "Delta", 32),
                "Legacy Threshold", Map("Default", 128, "Floor", 16, "Ceiling", 256)
            ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [primaryModifier, key, secondaryModifier])

    settings := methodRegistry[methodName]["Settings"]

    tinyDelay       := settings["Tiny Delay"]["Value"]
    legacyThreshold := settings["Legacy Threshold"]["Value"]

    if StrLen(key) > 1 {
        key := "{" . key . "}"
    } else {
        key := StrLower(key)
    }

    primaryKeyName := ""
    switch primaryModifier {
        case "ALT":
            primaryKeyName := "Alt"
        case "CTRL":
            primaryKeyName := "Ctrl"
        case "SHIFT":
            primaryKeyName := "Shift"
        case "WIN":
            primaryKeyName := "LWin"
    }

    secondaryKeyName := ""
    if secondaryModifier != "" {
        switch secondaryModifier {
            case "ALT":
                secondaryKeyName := "Alt"
            case "CTRL":
                secondaryKeyName := "Ctrl"
            case "SHIFT":
                secondaryKeyName := "Shift"
            case "WIN":
                secondaryKeyName := "LWin"
        }
    }

    SendMode("Input")
    if tinyDelay >= legacyThreshold {
        SendMode("Event")
        SetKeyDelay(0, tinyDelay)
    }

    Send("{" . primaryKeyName . " down}")
    Sleep(tinyDelay)

    if secondaryKeyName != "" {
        Send("{" . secondaryKeyName . " down}")
        Sleep(tinyDelay)
    }

    Send(key)
    Sleep(tinyDelay)

    if secondaryKeyName != "" {
        Send("{" . secondaryKeyName . " up}")
        Sleep(tinyDelay)
    }

    Send("{" . primaryKeyName . " up}")
    Sleep(tinyDelay)
}

ModifyScreenCoordinates(horizontalValue, verticalValue, coordinatePair) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("horizontalValue As Integer, verticalValue As Integer, coordinatePair As String [Constraint: Coordinate Pair]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [horizontalValue, verticalValue, coordinatePair])

    widthDisplayResolution  := A_ScreenWidth
    heightDisplayResolution := A_ScreenHeight

    coordinates := StrSplit(Trim(coordinatePair), "x")
    originalX := coordinates[1] + 0
    originalY := coordinates[2] + 0

    newX := originalX + horizontalValue
    newY := originalY + verticalValue
    modifiedCoordinatePair := Format("{}x{}", newX, newY)

    if newX < 0 || newX > widthDisplayResolution - 1 {
        LogOperationFailed(operationTrace, A_LineNumber, "X out of bounds. Tried " . newX . " (valid 0 to " . (widthDisplayResolution - 1) . ").")
    }

    if newY < 0 || newY > heightDisplayResolution - 1 {
        LogOperationFailed(operationTrace, A_LineNumber, "Y out of bounds. Tried " . newY . " (valid 0 to " . (heightDisplayResolution - 1) . ").")
    }

    return modifiedCoordinatePair
}

RemoveDuplicatesFromArray(sourceArray, keepFirstEncountered := true) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("sourceArray As Array, keepFirstEncountered As Integer [Optional: true] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [sourceArray, keepFirstEncountered])

    seenValues := Map()
    seenValues.Capacity := sourceArray.Length

    if keepFirstEncountered {
        index := 1
        while index <= sourceArray.Length {
            if sourceArray.Has(index) {
                currentValue := sourceArray[index]
                if seenValues.Has(currentValue) {
                    sourceArray.RemoveAt(index)
                    continue
                } else {
                    seenValues[currentValue] := true
                }
            }

            index += 1
        }
    } else {
        index := sourceArray.Length
        while index >= 1 {
            if sourceArray.Has(index) {
                currentValue := sourceArray[index]
                if seenValues.Has(currentValue) {
                    sourceArray.RemoveAt(index)
                } else {
                    seenValues[currentValue] := true
                }
            }

            index -= 1
        }
    }

    return sourceArray
}

SearchForWindow(windowTitle, secondsToAttempt, customErrorMessage := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("windowTitle As String, secondsToAttempt As Integer, customErrorMessage As String [Optional]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [windowTitle, secondsToAttempt, customErrorMessage])

    windowSearchResults := Map(
        "Window Title", windowTitle,
        "Seconds to Attempt", secondsToAttempt,
        "Custom Error Message", customErrorMessage,
        "Success", false
    )

    windowHandle := WinWait(windowTitle, , secondsToAttempt)
    if windowHandle {
        windowSearchResults["Window Handle"] := windowHandle
        windowSearchResults["Success"]       := true
    }

    return windowSearchResults
}

ValidateConfiguration(configuration) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("configuration As Map", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [configuration])

    rootContracts := Map(
        "Application Whitelist",                       ParseDataContract("Array"),
        "Application Executable Directory Candidates", ParseDataContract("Array"),
        "Application Base Directories",                ParseDataContract("Array"),
        "Settings",                                    ParseDataContract("Map"),
        "Execution Log",                               ParseDataContract("Map"),
        "Telemetry Log",                               ParseDataContract("Map")
    )

    settingContracts := Map(
        "Logging Mode",          ParseDataContract('String [Constraint: Single Line] [Whitelist: "All", "Failures Only", "Off"]'),
        "Intermission Interval", ParseDataContract('Integer [Constraint: Universal Transverse Mercator Zone]'),
        "Termination Action",    ParseDataContract('String [Constraint: Single Line] [Whitelist: "Exit Application", "Make Overlay Opaque and Wait for Escape"]'),
        "Image Variant Preset",  ParseDataContract('String [Constraint: Single Line] [Whitelist: "Classical Deities", "Heroes", "Middle-earth", "NATO Phonetic Alphabet"]'),
        "Computer Alias",        ParseDataContract("String [Optional] [Constraint: Filename]"),
        "Advanced Mode",         ParseDataContract("Integer [Constraint: Boolean]"),
        "Unified Extensible Firmware Interface Plug and Play ID Unofficial Registry", ParseDataContract("String [Constraint: Path]")
    )

    applicationWhitelistItemContract := ParseDataContract("String [Constraint: Application Name]")
    applicationBaseDirectoryContract := ParseDataContract("String [Constraint: Valid Directory]")
    booleanFlagContract              := ParseDataContract("Integer [Constraint: Boolean]")

    candidateElementContracts := [
        Map("Field Name", "Name",       "Contract", ParseDataContract("String [Constraint: Application Name]")),
        Map("Field Name", "Executable", "Contract", ParseDataContract("String")),
        Map("Field Name", "Directory",  "Contract", ParseDataContract("String"))
    ]

    executionLogEntries := Map()
    for entry in [
        "Project Hash", "Application Library Hash", "Base Library Hash", "Chrono Library Hash", "File Library Hash", "Image Library Hash", "Logging Library Hash", "Operating System", "Windows Installation Date", "Computer Name",
        "Computer Alias", "Username", "Country or Region", "Motherboard", "BIOS", "CPU", "Memory Size and Type", "System Disk", "System Disk Total Bytes", "System Disk Windows Total Size",
        "Display GPU", "Monitor", "Monitor Count", "Refresh Rate", "Color Mode", "Timeout Before Lock"
    ] {
        executionLogEntries[entry] := true
    }

    telemetryLogEntries := Map()
    for entry in [
        "Number of Readings", "QPC Earliest Reading", "QPC Latest Reading", "QPC Pre Timestamp", "QPC Post Timestamp", "QPC Pre-Post Delta", "Tick Count Pre", "Computer Uptime in Seconds", "Session Uptime in Seconds", "Commit Total Bytes",
        "Commit Limit Bytes", "Commit Peak Bytes", "Commit Used Percent", "Kernel Total Bytes", "Kernel Paged Bytes", "Kernel Nonpaged Bytes", "Physical Used Bytes", "Physical Total Bytes", "Physical Used Percent", "System Cache Bytes",
        "System Handle Count", "System Process Count", "System Thread Count", "System Disk Free Bytes", "System Disk Windows Free Size", "Process Private Memory Bytes"
    ] {
        telemetryLogEntries[entry] := true
    }

    for rootFieldName in configuration {
        if !rootContracts.Has(rootFieldName) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root contains unrecognized entry " . rootFieldName . ".")
        }
    }

    for rootFieldName, rootContract in rootContracts {
        if !configuration.Has(rootFieldName) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root missing " . rootFieldName . ".")
        }

        validation := ValidateValueAgainstContract(configuration[rootFieldName], rootContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root for " . rootFieldName . " " . validation)
        }
    }

    for index, applicationWhitelist in configuration["Application Whitelist"] {
        validation := ValidateValueAgainstContract(applicationWhitelist, applicationWhitelistItemContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root entry for Application Whitelist #" . index . " " . validation)
        }
    }

    for index, applicationExecutableDirectoryCandidate in configuration["Application Executable Directory Candidates"] {
        if Type(applicationExecutableDirectoryCandidate) != "Array" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root entry for Application Executable Directory Candidate #" . index . " did not return the data type of Array.")
        }

        if applicationExecutableDirectoryCandidate.Length != 3 {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root entry for Application Executable Directory Candidate #" . index . " did not have the expected three elements.")
        }

        for elementIndex, candidateElement in candidateElementContracts {
            validation := ValidateValueAgainstContract(applicationExecutableDirectoryCandidate[elementIndex], candidateElement["Contract"])
            if validation != "" {
                LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root entry for Application Executable Directory Candidate #" . index . " and " . candidateElement["Field Name"] . " " . validation)
            }
        }
    }

    for index, applicationBaseDirectory in configuration["Application Base Directories"] {
        validation := ValidateValueAgainstContract(applicationBaseDirectory, applicationBaseDirectoryContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Root entry for Application Base Directory #" . index . " " . validation)
        }
    }

    settings := configuration["Settings"]

    for settingFieldName in settings {
        if !settingContracts.Has(settingFieldName) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Settings contains unrecognized entry " . settingFieldName . ".")
        }
    }

    for settingFieldName, settingContract in settingContracts {
        if !settings.Has(settingFieldName) {
            if settingContract["Optional"] = "" {
                LogOperationFailed(operationTrace, A_LineNumber, "Configuration Settings missing " . settingFieldName . ".")
            }

            continue
        }

        validation := ValidateValueAgainstContract(settings[settingFieldName], settingContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Settings entry for " . settingFieldName . " " . validation)
        }
    }

    executionLog := configuration["Execution Log"]
    for executionLogEntry in executionLog {
        if !executionLogEntries.Has(executionLogEntry) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Execution Log contains unrecognized entry " . executionLogEntry . ".")
        }
    }

    for executionLogEntry in executionLogEntries {
        if !executionLog.Has(executionLogEntry) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Execution Log missing " . executionLogEntry . ".")
        }

        validation := ValidateValueAgainstContract(executionLog[executionLogEntry], booleanFlagContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Execution Log entry for " . executionLogEntry . " " . validation)
        }

        if !settings["Advanced Mode"] && executionLog[executionLogEntry] {
            switch executionLogEntry {
                case "Windows Installation Date", "Motherboard", "BIOS", "CPU", "Memory Size and Type", "System Disk", "System Disk Total Bytes", "System Disk Windows Total Size", "Display GPU", "Monitor":
                    LogOperationFailed(operationTrace, A_LineNumber, "Configuration Execution Log doesn't allow " . executionLogEntry . " without enabling Advanced Mode.")
            }
        }
    }

    telemetryLog := configuration["Telemetry Log"]
    for telemetryLogEntry in telemetryLog {
        if !telemetryLogEntries.Has(telemetryLogEntry) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Telemetry Log contains unrecognized entry " . telemetryLogEntry . ".")
        }
    }

    for telemetryLogEntry in telemetryLogEntries {
        if !telemetryLog.Has(telemetryLogEntry) {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Telemetry Log missing " . telemetryLogEntry . ".")
        }

        validation := ValidateValueAgainstContract(telemetryLog[telemetryLogEntry], booleanFlagContract)
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "Configuration Telemetry Log entry for " . telemetryLogEntry . " " . validation)
        }
    }
}

; **************************** ;
; Settings                     ;
; **************************** ;

ConfigureMethodSetting(settingMethod, settingName, settingValue, floor := 0, ceiling := 0, delta := 0) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("settingMethod As String, settingName As String, settingValue As Integer, floor As Integer [Optional], ceiling As Integer [Optional], delta As Integer [Optional]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [settingMethod, settingName, settingValue, floor, ceiling, delta])

    global methodRegistry

    if !methodRegistry.Has(settingMethod) {
        methodRegistry[settingMethod] := Map()
        methodRegistry[settingMethod]["Symbol"] := ""
    }

    if !methodRegistry[settingMethod].Has("Settings") {
        methodRegistry[settingMethod]["Settings"] := Map()
    }

    if !methodRegistry[settingMethod]["Settings"].Has(settingName) {
        methodRegistry[settingMethod]["Settings"][settingName] := Map()
    }

    if !methodRegistry[settingMethod]["Settings"][settingName].Has("Value") {
        methodRegistry[settingMethod]["Settings"][settingName]["Value"] := settingValue
    } else if floor = 0 && ceiling = 0 && delta = 0 {
        methodRegistry[settingMethod]["Settings"][settingName]["Value"] := settingValue
    }

    if floor != 0 || ceiling != 0 || delta != 0 {
        if ceiling = 0 {
            LogOperationFailed(operationTrace, A_LineNumber, "Ceiling not allowed to be 0.")
        }

        methodRegistry[settingMethod]["Settings"][settingName]["Default"] := settingValue
        methodRegistry[settingMethod]["Settings"][settingName]["Floor"]   := floor
        methodRegistry[settingMethod]["Settings"][settingName]["Ceiling"] := ceiling
        methodRegistry[settingMethod]["Settings"][settingName]["Delta"]   := delta
    }

    if methodRegistry[settingMethod]["Settings"][settingName].Has("Default") {
        if methodRegistry[settingMethod]["Settings"][settingName]["Value"] > methodRegistry[settingMethod]["Settings"][settingName]["Ceiling"] {
            methodRegistry[settingMethod]["Settings"][settingName]["Value"] := methodRegistry[settingMethod]["Settings"][settingName]["Ceiling"]
        } else if methodRegistry[settingMethod]["Settings"][settingName]["Value"] < methodRegistry[settingMethod]["Settings"][settingName]["Floor"] {
            methodRegistry[settingMethod]["Settings"][settingName]["Value"] := methodRegistry[settingMethod]["Settings"][settingName]["Floor"]
        }
    }
}

DecreaseMethodSetting(settingMethod, settingName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("settingMethod As String, settingName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [settingMethod, settingName])

    if !methodRegistry[settingMethod]["Settings"][settingName].Has("Default") {
        LogOperationFailed(operationTrace, A_LineNumber, "Method setting not initialized.")
    } else {
        if methodRegistry[settingMethod]["Settings"][settingName]["Delta"] = 0 {
            LogOperationFailed(operationTrace, A_LineNumber, "Method setting delta set to 0, unable to decrease value.")
        }
    }

    decreasedSettingValue := methodRegistry[settingMethod]["Settings"][settingName]["Value"] - methodRegistry[settingMethod]["Settings"][settingName]["Delta"]

    SetMethodSetting(settingMethod, settingName, decreasedSettingValue)
}

IncreaseMethodSetting(settingMethod, settingName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("settingMethod As String, settingName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [settingMethod, settingName])

    if !methodRegistry[settingMethod]["Settings"][settingName].Has("Default") {
        LogOperationFailed(operationTrace, A_LineNumber, "Method setting not initialized.")
    } else {
        if methodRegistry[settingMethod]["Settings"][settingName]["Delta"] = 0 {
            LogOperationFailed(operationTrace, A_LineNumber, "Method setting delta set to 0, unable to increase value.")
        }
    }

    increasedSettingValue := methodRegistry[settingMethod]["Settings"][settingName]["Value"] + methodRegistry[settingMethod]["Settings"][settingName]["Delta"]

    SetMethodSetting(settingMethod, settingName, increasedSettingValue)
}

SetMethodSetting(settingMethod, settingName, settingValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("settingMethod As String, settingName As String, settingValue As Integer", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [settingMethod, settingName, settingValue], "Set Method Setting")
    overlayValue   := "Set Method Setting (" . settingMethod . ", " . settingName . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    ConfigureMethodSetting(settingMethod, settingName, settingValue)

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; System Methods: Environment  ;
; **************************** ;

GetActiveDisplayGpu() {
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

    DISPLAY_DEVICE_ACTIVE_FLAG              := 0x00000001
    DISPLAY_DEVICE_PRIMARY_DEVICE_FLAG      := 0x00000004
    DISPLAY_DEVICEW_STRUCTURE_SIZE_IN_BYTES := 840

    primaryAdapterFriendlyName     := ""
    firstActiveAdapterFriendlyName := ""
    modelName                      := "Unknown GPU"

    displayDeviceBuffer := Buffer(DISPLAY_DEVICEW_STRUCTURE_SIZE_IN_BYTES, 0)
    displayDeviceIndex  := 0
    Loop {
        DllCall("Msvcrt\memset", "Ptr", displayDeviceBuffer.Ptr, "Int", 0, "UPtr", DISPLAY_DEVICEW_STRUCTURE_SIZE_IN_BYTES, "Int")
        NumPut("UInt", DISPLAY_DEVICEW_STRUCTURE_SIZE_IN_BYTES, displayDeviceBuffer, 0)

        enumerationSuccessful := DllCall("User32\EnumDisplayDevicesW", "Ptr", 0, "UInt", displayDeviceIndex, "Ptr", displayDeviceBuffer.Ptr, "UInt", 0, "Int")
        if enumerationSuccessful = 0 {
            break
        }

        displayDeviceStateFlags   := NumGet(displayDeviceBuffer, 68 + 256, "UInt")
        displayDeviceFriendlyName := StrGet(displayDeviceBuffer.Ptr + 68, "UTF-16")

        if InStr(displayDeviceFriendlyName, "Microsoft Basic Display") || InStr(displayDeviceFriendlyName, "Remote Display") || InStr(displayDeviceFriendlyName, "RDP") {
            displayDeviceIndex += 1
            continue
        }

        if displayDeviceStateFlags & DISPLAY_DEVICE_ACTIVE_FLAG {
            if firstActiveAdapterFriendlyName = "" {
                firstActiveAdapterFriendlyName := displayDeviceFriendlyName
            }

            if displayDeviceStateFlags & DISPLAY_DEVICE_PRIMARY_DEVICE_FLAG {
                primaryAdapterFriendlyName := displayDeviceFriendlyName
                break
            }
        }

        displayDeviceIndex += 1
    }

    activeModelNameFromWmi := ""
    firstModelNameFromWmi  := ""

    if primaryAdapterFriendlyName = "" && firstActiveAdapterFriendlyName = "" {
        try {
            windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
            windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
            windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

            win32VideoControllerQuery := "
            (
                SELECT
                    Name,
                    ConfigManagerErrorCode,
                    CurrentHorizontalResolution,
                    CurrentVerticalResolution
                FROM
                    Win32_VideoController
                WHERE
                    ConfigManagerErrorCode = 0
            )"

            queryResults := windowsManagementInstrumentationService.ExecQuery(win32VideoControllerQuery)
            for record in queryResults {
                controllerName := record.Name

                if firstModelNameFromWmi = "" {
                    firstModelNameFromWmi := controllerName
                }

                if InStr(controllerName, "Microsoft Basic Display") || InStr(controllerName, "Remote Display") || InStr(controllerName, "RDP") {
                    continue
                }

                if record.CurrentHorizontalResolution > 0 && record.CurrentVerticalResolution > 0 {
                    activeModelNameFromWmi := controllerName
                    break
                }
            }
        }
    }

    if primaryAdapterFriendlyName != "" {
        modelName := primaryAdapterFriendlyName
    } else if firstActiveAdapterFriendlyName != "" {
        modelName := firstActiveAdapterFriendlyName
    } else if activeModelNameFromWmi != "" {
        modelName := activeModelNameFromWmi
    } else if firstModelNameFromWmi != "" {
        modelName := firstModelNameFromWmi
    }

    return modelName
}

GetActiveKeyboardLayout() {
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

    KEYBOARD_LAYOUT_ID_LENGTH_CHARACTERS := 9
    MAX_PATH_CHARACTERS                  := 260
    BYTES_PER_WIDE_CHAR                  := 2

    keyboardLayoutIdBuffer    := Buffer(KEYBOARD_LAYOUT_ID_LENGTH_CHARACTERS * BYTES_PER_WIDE_CHAR, 0)
    indirectDisplayNameBuffer := Buffer(MAX_PATH_CHARACTERS * BYTES_PER_WIDE_CHAR, 0)
    immDescBuffer             := Buffer(MAX_PATH_CHARACTERS * BYTES_PER_WIDE_CHAR, 0)

    resultKeyboardLayoutName    := "Unknown Layout"
    resultKeyboardLayoutId      := "????????"
    currentKeyboardLayoutHandle := 0

    wasKeyboardLayoutIdResolved := DllCall("User32\GetKeyboardLayoutNameW", "Ptr", keyboardLayoutIdBuffer.Ptr, "Int")
    if wasKeyboardLayoutIdResolved {
        resolvedKeyboardLayoutIdText := StrGet(keyboardLayoutIdBuffer)

        if resolvedKeyboardLayoutIdText != "" {
            resultKeyboardLayoutId := resolvedKeyboardLayoutIdText
        }
    }

    if resultKeyboardLayoutId != "????????" {
        baseRegKey := "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\Keyboard Layouts\" . resultKeyboardLayoutId

        layoutText := ""
        try {
            layoutText := RegRead(baseRegKey, "Layout Text")
        }

        if layoutText = "" {
            try {
                layoutText := RegRead(baseRegKey, "Layout Display Name")
            }

            if layoutText != "" && SubStr(layoutText, 1, 1) = "@" {
                wasIndirectLoaded := (DllCall("Shlwapi\SHLoadIndirectString", "WStr", layoutText, "Ptr", indirectDisplayNameBuffer.Ptr, "Int", MAX_PATH_CHARACTERS, "Ptr", 0, "Int") = 0)

                if wasIndirectLoaded {
                    maybeResolved := StrGet(indirectDisplayNameBuffer)
                    if maybeResolved != "" {
                        layoutText := maybeResolved
                    }
                }
            }
        }

        if layoutText != "" {
            resultKeyboardLayoutName := layoutText
        }
    }

    if resultKeyboardLayoutName = "Unknown Layout" {
        if !currentKeyboardLayoutHandle {
            currentKeyboardLayoutHandle := DllCall("User32\GetKeyboardLayout", "UInt", 0, "Ptr")
        }
        if currentKeyboardLayoutHandle {
            immDescriptionLength := DllCall("Imm32\ImmGetDescriptionW", "Ptr", currentKeyboardLayoutHandle, "Ptr", immDescBuffer.Ptr, "UInt", MAX_PATH_CHARACTERS, "UInt")
            if immDescriptionLength > 0 {
                maybeImmName := StrGet(immDescBuffer)
                if maybeImmName != "" {
                    resultKeyboardLayoutName := maybeImmName
                }
            }
        }
    }

    keyboardLayoutDescription := resultKeyboardLayoutName . " (" . resultKeyboardLayoutId . ")"

    return keyboardLayoutDescription
}

GetActiveMonitor() {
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

    if !system["Configuration"]["Settings"]["Advanced Mode"] {
        LogOperationFailed(operationTrace, A_LineNumber, "Method requires Advanced Mode to run.")
    }

    plugAndPlayManufacturers := system["Mappings"]["Unified Extensible Firmware Interface Plug and Play ID Curated Registry"].Clone()
    monitorNameResult        := "Unknown Monitor"
    primaryDisplayDeviceName := ""

    DISPLAY_DEVICEW_SIZE  := 840
    OFFSET_DeviceString   := 68
    OFFSET_StateFlags     := 324
    OFFSET_DeviceID       := 328
    DISPLAY_DEVICE_ACTIVE := 0x00000001

    primaryMonitorIndex := MonitorGetPrimary()
    if primaryMonitorIndex > 0 {
        primaryDisplayDeviceName := MonitorGetName(primaryMonitorIndex)
    }

    monitorDeviceInstanceId     := ""
    monitorFriendlyDeviceString := ""
    if primaryDisplayDeviceName != "" {
        enumerationIndex    := 0
        displayDeviceBuffer := Buffer(DISPLAY_DEVICEW_SIZE, 0)
        Loop {
            NumPut("UInt", DISPLAY_DEVICEW_SIZE, displayDeviceBuffer, 0)
            enumerationCallSucceeded := DllCall("User32\EnumDisplayDevicesW", "WStr", primaryDisplayDeviceName, "UInt", enumerationIndex, "Ptr", displayDeviceBuffer, "UInt", 0, "Int")
            if enumerationCallSucceeded = 0 {
                break
            }
            enumerationIndex += 1

            stateFlags := NumGet(displayDeviceBuffer, OFFSET_StateFlags, "UInt")
            if stateFlags & DISPLAY_DEVICE_ACTIVE {
                monitorDeviceInstanceId     := StrGet(displayDeviceBuffer.Ptr + OFFSET_DeviceID,     128, "UTF-16")
                monitorFriendlyDeviceString := StrGet(displayDeviceBuffer.Ptr + OFFSET_DeviceString, 128, "UTF-16")
                break
            }
        }
    }

    vendorCode  := ""
    productCode := ""
    if monitorDeviceInstanceId != "" && RegExMatch(monitorDeviceInstanceId, "i)^(?:MONITOR|DISPLAY)\\([A-Z]{3})([0-9A-F]{4})", &matchPnP) {
        vendorCode := matchPnP[1]
        productCode := matchPnP[2]
    }

    if monitorNameResult = "Unknown Monitor" {
        bestBrand          := ""
        bestModel          := ""
        bestIsPrimaryMatch := false

        try {
            windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
            windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\WMI")
            windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

            wmiMonitorIDQuery := "
            (
                SELECT
                    InstanceName,
                    ManufacturerName,
                    UserFriendlyName,
                    Active
                FROM
                    WmiMonitorID
                WHERE
                    Active = True
            )"

            queryResults := windowsManagementInstrumentationService.ExecQuery(wmiMonitorIDQuery)
            for record in queryResults {
                instanceName       := record.InstanceName
                manufacturerArray  := record.ManufacturerName
                candidateBrandCode := ""
                for codePoint in manufacturerArray {
                    if codePoint = 0 {
                        break
                    }
                    candidateBrandCode .= Chr(codePoint)
                }
                candidateBrandCode := StrUpper(Trim(candidateBrandCode))
                candidateBrand     := plugAndPlayManufacturers.Has(candidateBrandCode) ? plugAndPlayManufacturers[candidateBrandCode] : candidateBrandCode

                userFriendlyArray := record.UserFriendlyName
                candidateModel    := ""
                for codePoint in userFriendlyArray {
                    if codePoint = 0 {
                        break
                    }
                    candidateModel .= Chr(codePoint)
                }
                candidateModel := Trim(candidateModel)

                if candidateModel = "" || RegExMatch(candidateModel, "i)^\s*Generic\b.*\bPnP\b") {
                    continue
                }

                instanceMatchesPrimary := vendorCode != "" && productCode != "" && RegExMatch(instanceName, "i)" . vendorCode . productCode)

                if instanceMatchesPrimary {
                    bestBrand := candidateBrand
                    bestModel := candidateModel
                    bestIsPrimaryMatch := true
                    break
                } else if !bestIsPrimaryMatch && bestModel = "" {
                    bestBrand := candidateBrand
                    bestModel := candidateModel
                }
            }
        }
        if bestModel != "" {
            if bestBrand != "" && !RegExMatch(bestModel, "i)^\Q" . bestBrand . "\E\b") {
                monitorNameResult := bestBrand . " " . bestModel
            } else {
                monitorNameResult := bestModel
            }
        }
    }

    if monitorNameResult = "Unknown Monitor" && vendorCode != "" && productCode != "" {
        for registryClass in ["DISPLAY", "MONITOR"] {
            registryBasePath := "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Enum\" . registryClass . "\" . vendorCode . productCode
            try {
                Loop Reg, registryBasePath, "K" {
                    instanceKeyName       := A_LoopRegName
                    parametersPath        := registryBasePath . "\" . instanceKeyName . "\Device Parameters"
                    friendlyNameCandidate := ""
                    try {
                        friendlyNameCandidate := RegRead(parametersPath, "FriendlyName", "")
                    }
                    if friendlyNameCandidate != "" && !RegExMatch(friendlyNameCandidate, "i)^\s*Generic\b.*\bPnP\b") {
                        monitorNameResult := friendlyNameCandidate
                        break 2
                    }
                }
            }
        }
    }

    if monitorNameResult = "Unknown Monitor" && vendorCode != "" && productCode != "" {
        for registryClass in ["DISPLAY", "MONITOR"] {
            registryBasePath := "HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Enum\" . registryClass . "\" . vendorCode . productCode
            try {
                Loop Reg, registryBasePath, "K" {
                    instanceKeyName := A_LoopRegName
                    parametersPath  := registryBasePath . "\" . instanceKeyName . "\Device Parameters"
                    edidBuffer      := ""
                    try {
                        edidBuffer := RegRead(parametersPath, "EDID")
                    }
                    if IsObject(edidBuffer) && edidBuffer.Size >= 128 {
                        descriptorStart  := 54
                        descriptorLength := 18
                        Loop 4 {
                            descriptorOffset := descriptorStart + (A_Index - 1) * descriptorLength
                            byte0 := NumGet(edidBuffer, descriptorOffset + 0, "UChar")
                            byte1 := NumGet(edidBuffer, descriptorOffset + 1, "UChar")
                            tag   := NumGet(edidBuffer, descriptorOffset + 3, "UChar")
                            if byte0 = 0x00 && byte1 = 0x00 && tag = 0xFC {
                                modelFromEdid := ""
                                Loop 13 {
                                    edidNameAsciiByte := NumGet(edidBuffer, descriptorOffset + 5 + (A_Index - 1), "UChar")
                                    if edidNameAsciiByte = 0x00 || edidNameAsciiByte = 0x0A {
                                        break
                                    }
                                    modelFromEdid .= Chr(edidNameAsciiByte)
                                }
                                modelFromEdid := Trim(modelFromEdid)
                                if modelFromEdid != "" {
                                    brandFromMap := plugAndPlayManufacturers.Has(vendorCode) ? plugAndPlayManufacturers[vendorCode] : vendorCode
                                    monitorNameResult := (brandFromMap != "" ? brandFromMap . " " : "") . modelFromEdid
                                }
                                break
                            }
                        }
                        if monitorNameResult != "Unknown Monitor" {
                            break 2
                        }
                    }
                }
            }
        }
    }

    if monitorNameResult = "Unknown Monitor" && vendorCode != "" && productCode != "" {
        derivedBrand      := plugAndPlayManufacturers.Has(vendorCode) ? plugAndPlayManufacturers[vendorCode] : vendorCode
        monitorNameResult := derivedBrand . " " . StrUpper(productCode)
    }

    if monitorNameResult = "Unknown Monitor" && monitorFriendlyDeviceString != "" && !RegExMatch(monitorFriendlyDeviceString, "i)^\s*Generic\b.*\bPnP\b") {
        monitorNameResult := monitorFriendlyDeviceString
    }

    return monitorNameResult
}

GetActiveMonitorRefreshRateHz() {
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

    ENUM_CURRENT_SETTINGS     := -1
    DEVMODEW_BYTES            := 220
    OFFSET_dmSize             := 68
    OFFSET_dmFields           := 76
    OFFSET_dmDisplayFrequency := 120
    DM_DISPLAYFREQUENCY       := 0x00400000

    GDI_VREFRESH_INDEX := 116

    refreshRateHertzResult := 0

    primaryDisplayDeviceName := ""
    primaryMonitorIndex := MonitorGetPrimary()
    if primaryMonitorIndex > 0 {
        primaryDisplayDeviceName := MonitorGetName(primaryMonitorIndex)
    }

    if primaryDisplayDeviceName != "" {
        deviceModeBuffer := Buffer(DEVMODEW_BYTES, 0)
        NumPut("UShort", DEVMODEW_BYTES, deviceModeBuffer, OFFSET_dmSize)
        NumPut("UShort", 0, deviceModeBuffer, 70)

        enumCallSucceeded := DllCall("User32\EnumDisplaySettingsW", "WStr", primaryDisplayDeviceName, "Int", ENUM_CURRENT_SETTINGS, "Ptr", deviceModeBuffer, "Int")

        if enumCallSucceeded {
            deviceModeFields := NumGet(deviceModeBuffer, OFFSET_dmFields, "UInt")
            if deviceModeFields & DM_DISPLAYFREQUENCY {
                candidateFrequencyFromDevMode := NumGet(deviceModeBuffer, OFFSET_dmDisplayFrequency, "UInt")
                if candidateFrequencyFromDevMode >= 20 && candidateFrequencyFromDevMode <= 1000 {
                    refreshRateHertzResult := candidateFrequencyFromDevMode
                }
            }
        }
    }

    if refreshRateHertzResult = 0 {
        primaryDisplayDeviceContextHandle := DllCall("Gdi32\CreateDCW", "WStr", "DISPLAY", "Ptr", 0, "Ptr", 0, "Ptr", 0, "Ptr")

        if primaryDisplayDeviceContextHandle {
            candidateFrequencyFromGdi := DllCall("Gdi32\GetDeviceCaps", "Ptr", primaryDisplayDeviceContextHandle, "Int", GDI_VREFRESH_INDEX, "Int")
            DllCall("Gdi32\DeleteDC", "Ptr", primaryDisplayDeviceContextHandle)

            if candidateFrequencyFromGdi >= 20 && candidateFrequencyFromGdi <= 1000 {
                refreshRateHertzResult := candidateFrequencyFromGdi
            }
        }
    }

    return refreshRateHertzResult
}

GetBios() {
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

    biosVersion   := ""
    biosDateIso   := ""
    uefiIsEnabled := false

    try {
        windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
        windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
        windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

        win32BiosQuery := "
        (
            SELECT
                SMBIOSBIOSVersion,
                Version,
                BIOSVersion,
                ReleaseDate,
                BiosCharacteristics
            FROM
                Win32_BIOS
        )"

        queryResults := windowsManagementInstrumentationService.ExecQuery(win32BiosQuery)
        for record in queryResults {
            biosVersionCandidate := Trim(record.SMBIOSBIOSVersion . "")
            if biosVersionCandidate = "" {
                biosVersionCandidate := Trim(record.Version . "")
            }
            if biosVersionCandidate = "" {
                biosVersionField := record.BIOSVersion
                if IsObject(biosVersionField) {
                    for versionEntry in biosVersionField {
                        if Trim(versionEntry . "") != "" {
                            biosVersionCandidate := Trim(versionEntry . "")
                            break
                        }
                    }
                } else {
                    candidateString := Trim(biosVersionField . "")
                    if candidateString != "" {
                        biosVersionCandidate := candidateString
                    }
                }
            }
            biosVersion := biosVersionCandidate

            biosCharacteristics := record.BiosCharacteristics
            if IsObject(biosCharacteristics) {
                for characteristicCode in biosCharacteristics {
                    if characteristicCode + 0 = 75 {
                        uefiIsEnabled := true
                        break
                    }
                }
            }

            rawBiosReleaseDate := Trim(record.ReleaseDate . "")
            if StrLen(rawBiosReleaseDate) >= 8 {
                biosReleaseDateYear  := SubStr(rawBiosReleaseDate, 1, 4)
                biosReleaseDateMonth := SubStr(rawBiosReleaseDate, 5, 2)
                biosReleaseDateDay   := SubStr(rawBiosReleaseDate, 7, 2)
                biosDateIso := biosReleaseDateYear . "-" . biosReleaseDateMonth . "-" . biosReleaseDateDay
            }

            break
        }
    }

    if !uefiIsEnabled {
        try {
            rawSystemManagementBiosSignature := 0x52534D42

            requiredBufferSize := DllCall("Kernel32\GetSystemFirmwareTable", "UInt", rawSystemManagementBiosSignature, "UInt", 0, "Ptr", 0, "UInt", 0, "UInt")

            if requiredBufferSize > 0 {
                systemManagementBiosBuffer := Buffer(requiredBufferSize, 0)

                bytesReturned := DllCall("Kernel32\GetSystemFirmwareTable", "UInt", rawSystemManagementBiosSignature, "UInt", 0, "Ptr", systemManagementBiosBuffer.Ptr, "UInt", requiredBufferSize, "UInt")

                if bytesReturned >= 8 {
                    smbiosDataLength  := NumGet(systemManagementBiosBuffer, 4, "UInt")
                    smbiosDataPointer := systemManagementBiosBuffer.Ptr + 8
                    smbiosEndPointer  := smbiosDataPointer + smbiosDataLength

                    currentStructurePointer := smbiosDataPointer
                    while currentStructurePointer + 4 <= smbiosEndPointer {
                        structureType   := NumGet(currentStructurePointer, 0, "UChar")
                        structureLength := NumGet(currentStructurePointer, 1, "UChar")
                        if structureLength < 4 || currentStructurePointer + structureLength > smbiosEndPointer {
                            break
                        }

                        if structureType = 0 {
                            if structureLength >= 0x14 {
                                biosCharacteristicsExtensionByte2 := NumGet(currentStructurePointer, 0x13, "UChar")
                                if biosCharacteristicsExtensionByte2 & 0x08 {
                                    uefiIsEnabled := true
                                }
                            }
                        }

                        nextPointer := currentStructurePointer + structureLength
                        while nextPointer < smbiosEndPointer {
                            if NumGet(nextPointer, 0, "UChar") = 0 {
                                if nextPointer + 1 < smbiosEndPointer && NumGet(nextPointer + 1, 0, "UChar") = 0 {
                                    nextPointer += 2
                                    break
                                }
                            }
                            nextPointer += 1
                        }
                        currentStructurePointer := nextPointer
                        if structureType = 127 {
                            break
                        }
                    }
                }
            }
        }
    }

    if biosVersion = "" {
        biosVersion := "Unknown"
    }

    if biosDateIso = "" {
        biosDateIso := "Unknown"
    }

    uefiOrBios := uefiIsEnabled ? "UEFI" : "BIOS"

    biosSummary := biosVersion . " (" . biosDateIso . ") " . uefiOrBios

    return biosSummary
}

GetColorMode() {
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

    registryPath := "HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"

    hasAppsUseLightTheme     := false
    hasSystemUsesLightTheme  := false
    appsUseLightThemeFlag    := 0
    systemUsesLightThemeFlag := 0

    try {
        registryValue         := RegRead(registryPath, "AppsUseLightTheme")
        hasAppsUseLightTheme  := true
        appsUseLightThemeFlag := (registryValue + 0) ? 1 : 0
    }

    try {
        registryValue            := RegRead(registryPath, "SystemUsesLightTheme")
        hasSystemUsesLightTheme  := true
        systemUsesLightThemeFlag := (registryValue + 0) ? 1 : 0
    }

    presentFlagCount := (hasAppsUseLightTheme ? 1 : 0) + (hasSystemUsesLightTheme ? 1 : 0)
    colorMode := ""

    switch presentFlagCount {
        case 2:
            if appsUseLightThemeFlag = systemUsesLightThemeFlag {
                if appsUseLightThemeFlag = 1 {
                    colorMode := "Light"
                } else {
                    colorMode := "Dark"
                }
            } else {
                colorMode := "Custom"
            }
        case 1:
            onlyFlag := hasAppsUseLightTheme ? appsUseLightThemeFlag : systemUsesLightThemeFlag
            if onlyFlag = 1 {
                colorMode := "Light"
            } else {
                colorMode := "Dark"
            }
        default:
            colorMode := "Light"
    }

    return colorMode
}

GetCpu() {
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

    registryPath      := "HKEY_LOCAL_MACHINE\HARDWARE\Description\System\CentralProcessor\0"
    registryValueName := "ProcessorNameString"
    modelName         := ""
    defaultModelName  := "Unknown CPU"

    rawName     := ""
    cleanedName := ""
    try {
        rawName     := RegRead(registryPath, registryValueName)
        cleanedName := Trim(RegExReplace(rawName, "\s+", " "))
    }

    if cleanedName != "" {
        modelName := cleanedName
    }

    if modelName = "" {
        modelName := defaultModelName
    }

    return modelName
}

GetDiskModel(driveLetter) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("driveLetter As String [Constraint: Drive Letter]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [driveLetter])

    diskModel := "Unknown Disk"

    if StrLen(driveLetter) = 1 {
        driveLetter := driveLetter . ":"
    } else {
        driveLetter := SubStr(driveLetter, 1, StrLen(driveLetter) - 1)
    }

    try {
        windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
        windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
        windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

        partitionObjectQuery := "
        (
            ASSOCIATORS OF
                {Win32_LogicalDisk.DeviceID='
        )" . driveLetter . "'}" . "
        (
            WHERE
                AssocClass=Win32_LogicalDiskToPartition
        )"

        selectedPartitionDeviceId := ""
        for partitionObject in windowsManagementInstrumentationService.ExecQuery(partitionObjectQuery) {
            selectedPartitionDeviceId := partitionObject.DeviceID
            break
        }

        diskDriveObjectQuery := "
        (
            ASSOCIATORS OF
                {Win32_DiskPartition.DeviceID='
        )" . selectedPartitionDeviceId . "'}" . "
        (
            WHERE
                AssocClass=Win32_DiskDriveToDiskPartition
        )"

        if selectedPartitionDeviceId != "" {
            for diskDriveObject in windowsManagementInstrumentationService.ExecQuery(diskDriveObjectQuery) {
                if Trim(diskDriveObject.Model) != "" {
                    diskModel := Trim(diskDriveObject.Model)
                }

                break
            }
        }
    }

    return diskModel
}

GetDisplayLanguage() {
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

    MUI_LANGUAGE_NAME      := 0x8
    languageCount          := 0
    requiredCharacterCount := 0

    displayLanguage := ""

    callToDetermineRequiredBufferSizeDoneSuccessfully := DllCall("Kernel32\GetUserPreferredUILanguages", "UInt", MUI_LANGUAGE_NAME, "UInt*", &languageCount, "Ptr", 0, "UInt*", &requiredCharacterCount, "Int")
    if callToDetermineRequiredBufferSizeDoneSuccessfully && requiredCharacterCount > 0 {
        displayLanguageUtf16Buffer := Buffer(requiredCharacterCount * 2, 0)

        retrievedLanguageListSuccessfully := DllCall("Kernel32\GetUserPreferredUILanguages", "UInt", MUI_LANGUAGE_NAME, "UInt*", &languageCount, "Ptr", displayLanguageUtf16Buffer.Ptr, "UInt*", &requiredCharacterCount, "Int")
        if retrievedLanguageListSuccessfully {
            resolvedDisplayLanguage := StrGet(displayLanguageUtf16Buffer.Ptr, "UTF-16")

            if resolvedDisplayLanguage != "" {
                displayLanguage := resolvedDisplayLanguage
            }
        }
    }

    if displayLanguage = "" {
        LOCALE_NAME_MAX_LENGTH := 85
        BYTES_PER_WIDE_CHAR    := 2

        fallbackLocaleNameUtf16Buffer := Buffer(LOCALE_NAME_MAX_LENGTH * BYTES_PER_WIDE_CHAR, 0)

        userDefaultUiLanguageId := DllCall("Kernel32\GetUserDefaultUILanguage", "UShort")
        if userDefaultUiLanguageId = 0 {
            userDefaultUiLanguageId := DllCall("Kernel32\GetSystemDefaultUILanguage", "UShort")
        }

        if userDefaultUiLanguageId = 0 {
            displayLanguage := "Unknown Display Language"
        } else {
            SORT_DEFAULT    := 0
            constructedLCID := (userDefaultUiLanguageId & 0xFFFF) | (SORT_DEFAULT << 16)

            lcidToLocaleNameConvertedSuccessfully := DllCall("Kernel32\LCIDToLocaleName", "UInt", constructedLCID, "Ptr", fallbackLocaleNameUtf16Buffer.Ptr, "Int", LOCALE_NAME_MAX_LENGTH, "UInt", 0, "Int")
            if lcidToLocaleNameConvertedSuccessfully {
                resolvedLocaleName := StrGet(fallbackLocaleNameUtf16Buffer.Ptr, "UTF-16")

                if resolvedLocaleName != "" {
                    displayLanguage := resolvedLocaleName
                } else {
                    displayLanguage := "Unknown Display Language"
                }
            } else {
                displayLanguage := "Unknown Display Language"
            }
        }
    }

    return displayLanguage
}

GetInputLanguage() {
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

    LOCALE_NAME_MAX_LENGTH := 85
    BYTES_PER_WIDE_CHAR    := 2
    localeNameUtf16Buffer  := Buffer(LOCALE_NAME_MAX_LENGTH * BYTES_PER_WIDE_CHAR, 0)

    inputLanguageName := "Unknown Language"

    keyboardLayoutHandle := DllCall("User32\GetKeyboardLayout", "UInt", 0, "Ptr")
    if keyboardLayoutHandle {
        languageIdentifier := keyboardLayoutHandle & 0xFFFF
        localeIdentifier   := languageIdentifier

        wasLcidToLocaleNameSuccessful := DllCall("Kernel32\LCIDToLocaleName", "UInt", localeIdentifier, "Ptr", localeNameUtf16Buffer.Ptr, "Int", LOCALE_NAME_MAX_LENGTH, "UInt", 0, "Int")

        if wasLcidToLocaleNameSuccessful {
            resolvedLocaleName := StrGet(localeNameUtf16Buffer)

            if resolvedLocaleName != "" {
                inputLanguageName := resolvedLocaleName
            }
        }
    }

    return inputLanguageName
}

GetInternationalSnapshot() {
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

    internationalRegistryKeyPath := "HKEY_CURRENT_USER\Control Panel\International"
    internationalSnapshot        := Map()

    Loop Reg, internationalRegistryKeyPath, "V" {
        try {
            if A_LoopRegType = "REG_SZ" {
                registryValue := RegRead(internationalRegistryKeyPath, A_LoopRegName)
                internationalSnapshot[A_LoopRegName] := registryValue
            }
        }
    }

    LOCALE_NAME_MAX_LENGTH := 85
    BYTES_PER_WIDE_CHAR    := 2

    userDefaultLocaleNameBuffer := Buffer(LOCALE_NAME_MAX_LENGTH * BYTES_PER_WIDE_CHAR, 0)

    userDefaultLocaleNameRetrievedSuccessfully := DllCall("Kernel32\GetUserDefaultLocaleName", "Ptr", userDefaultLocaleNameBuffer.Ptr, "Int", LOCALE_NAME_MAX_LENGTH, "Int")
    if !userDefaultLocaleNameRetrievedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve user default locale name. [Kernel32\GetUserDefaultLocaleName" . ", System Error Code: " . A_LastError . "]")
    }

    internationalSnapshot["LocaleName"] := StrGet(userDefaultLocaleNameBuffer, "UTF-16")

    Loop Reg, internationalRegistryKeyPath, "K" {
        subkey := A_LoopRegName

        if subkey = "User Profile System Backup" {
            continue
        }

        internationalSnapshot[subkey] := Map()

        Loop Reg, internationalRegistryKeyPath . "\" . subkey, "V" {
            if A_LoopRegType = "REG_DWORD" || A_LoopRegType = "REG_MULTI_SZ" || A_LoopRegType = "REG_SZ" {
                try {
                    registryValue := RegRead(internationalRegistryKeyPath . "\" . subkey, A_LoopRegName)

                    if A_LoopRegType = "REG_MULTI_SZ" {
                        registryValue := StrSplit(registryValue, "`n")

                        if registryValue[-1] = "" {
                            registryValue.Pop()
                        }
                    }

                    internationalSnapshot[subkey][A_LoopRegName] := registryValue
                }
            }
        }

        if internationalSnapshot[subkey].Count = 0 {
            internationalSnapshot.Delete(subkey)
        }
    }

    if !internationalSnapshot["Geo"].Has("Nation") {
        LogOperationFailed(operationTrace, A_LineNumber, "Unable to retrieve Geographical Location Identifier (GeoID).")
    }

    geographicalLocationIdentifier := internationalSnapshot["Geo"]["Nation"] + 0

    requiredBufferSizeForCurrencyCode := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x000F, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForCurrencyCode = 0 {
        currencyCodeValue := "Error (" . A_LastError . ")"
    } else {
        currencyCodeBuffer                := Buffer(requiredBufferSizeForCurrencyCode * 2)
        currencyCodeRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x000F, "Ptr", currencyCodeBuffer.Ptr, "Int", requiredBufferSizeForCurrencyCode, "UInt", 0, "Int")
        currencyCodeValue                 := (currencyCodeRetrievedSuccessfully != 0) ? StrGet(currencyCodeBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    requiredBufferSizeForFriendlyName := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0008, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForFriendlyName = 0 {
        friendlyNameValue := "Error (" . A_LastError . ")"
    } else {
        friendlyNameBuffer                := Buffer(requiredBufferSizeForFriendlyName * 2)
        friendlyNameRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0008, "Ptr", friendlyNameBuffer.Ptr, "Int", requiredBufferSizeForFriendlyName, "UInt", 0, "Int")
        friendlyNameValue                 := (friendlyNameRetrievedSuccessfully != 0) ? StrGet(friendlyNameBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    requiredBufferSizeForIso2Code := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0004, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForIso2Code = 0 {
        iso2CodeValue := "Error (" . A_LastError . ")"
    } else {
        iso2CodeBuffer                := Buffer(requiredBufferSizeForIso2Code * 2)
        iso2CodeRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0004, "Ptr", iso2CodeBuffer.Ptr, "Int", requiredBufferSizeForIso2Code, "UInt", 0, "Int")
        iso2CodeValue                 := (iso2CodeRetrievedSuccessfully != 0) ? StrGet(iso2CodeBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    requiredBufferSizeForIso3Code := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0005, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForIso3Code = 0 {
        iso3CodeValue := "Error (" . A_LastError . ")"
    } else {
        iso3CodeBuffer                := Buffer(requiredBufferSizeForIso3Code * 2)
        iso3CodeRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0005, "Ptr", iso3CodeBuffer.Ptr, "Int", requiredBufferSizeForIso3Code, "UInt", 0, "Int")
        iso3CodeValue                 := (iso3CodeRetrievedSuccessfully != 0) ? StrGet(iso3CodeBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    requiredBufferSizeForIsoUnNumber := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x000C, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForIsoUnNumber = 0 {
        isoUnNumberValue := "Error (" . A_LastError . ")"
    } else {
        isoUnNumberBuffer                := Buffer(requiredBufferSizeForIsoUnNumber * 2)
        isoUnNumberRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x000C, "Ptr", isoUnNumberBuffer.Ptr, "Int", requiredBufferSizeForIsoUnNumber, "UInt", 0, "Int")
        isoUnNumberValue                 := (isoUnNumberRetrievedSuccessfully != 0) ? StrGet(isoUnNumberBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    requiredBufferSizeForOfficialName := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0009, "Ptr", 0, "Int", 0, "UInt", 0, "Int")
    if requiredBufferSizeForOfficialName = 0 {
        officialNameValue := "Error (" . A_LastError . ")"
    } else {
        officialNameBuffer                := Buffer(requiredBufferSizeForOfficialName * 2)
        officialNameRetrievedSuccessfully := DllCall("Kernel32\GetGeoInfoW", "UInt", geographicalLocationIdentifier, "UInt", 0x0009, "Ptr", officialNameBuffer.Ptr, "Int", requiredBufferSizeForOfficialName, "UInt", 0, "Int")
        officialNameValue                 := (officialNameRetrievedSuccessfully != 0) ? StrGet(officialNameBuffer, "UTF-16") : "Error (" . A_LastError . ")"
    }

    internationalSnapshot["Geo"]["Currency Code"]      := currencyCodeValue
    internationalSnapshot["Geo"]["Friendly Name"]      := friendlyNameValue
    internationalSnapshot["Geo"]["ISO 3166-1 alpha-2"] := iso2CodeValue
    internationalSnapshot["Geo"]["ISO 3166-1 alpha-3"] := iso3CodeValue
    internationalSnapshot["Geo"]["ISO 3166-1 numeric"] := isoUnNumberValue
    internationalSnapshot["Geo"]["Official Name"]      := officialNameValue

    return internationalSnapshot
}

GetSystemAndSessionUptime(qpcMidpointTimestamp, utcTimestampInteger) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("qpcMidpointTimestamp As Integer, utcTimestampInteger As Integer [Constraint: Integer UTC Timestamp]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [qpcMidpointTimestamp, utcTimestampInteger])

    currentProcess            := DllCall("GetCurrentProcess", "Ptr")
    tokenQuery                := 0x0008
    tokenHandle               := 0
    openProcessTokenSucceeded := DllCall("advapi32\OpenProcessToken", "Ptr", currentProcess, "UInt", tokenQuery, "Ptr*", &tokenHandle)
    tokenStatistics           := 10
    requiredSize              := 0
    authenticationId          := ""

    if !openProcessTokenSucceeded {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open process token and retrieve information. [advapi32\OpenProcessToken, System Error Code: " . A_LastError . "]")
    }

    try {
        DllCall("advapi32\GetTokenInformation", "Ptr", tokenHandle, "UInt", tokenStatistics, "Ptr", 0, "UInt", 0, "UInt*", &requiredSize)
        if A_LastError != 122 {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve information from token. [advapi32\GetTokenInformation, System Error Code: " . A_LastError . "]")
        }

        statisticsBuffer := Buffer(requiredSize, 0)
        tokenStatisticsRetrievedSuccessfully := DllCall("advapi32\GetTokenInformation", "Ptr", tokenHandle, "UInt", tokenStatistics, "Ptr", statisticsBuffer, "UInt", requiredSize, "UInt*", &requiredSize)

        if !tokenStatisticsRetrievedSuccessfully {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve statistics from token. [advapi32\GetTokenInformation, System Error Code: " . A_LastError . "]")
        }

        authenticationId := NumGet(statisticsBuffer, 8, "UInt64")
    } finally {
        if tokenHandle {
            DllCall("CloseHandle", "Ptr", tokenHandle)
        }
    }

    sessionStartupTime         := ""
    sessionStartupMilliseconds := 0

    try {
        windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
        windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
        windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3
        win32LogonSessionQuery := "
            (
                SELECT
                    StartTime
                FROM
                    Win32_LogonSession
                WHERE
                    LogonId =
            )" . " '" . authenticationId . "'"

        for currentSession in windowsManagementInstrumentationService.ExecQuery(win32LogonSessionQuery) {
            if currentSession.StartTime {
                rawSessionTimestamp := currentSession.StartTime

                timestampMatch := unset
                if RegExMatch(rawSessionTimestamp, "^(\d{14})\.(\d{3})\d{3}([+-])(\d{3})$", &timestampMatch) {
                    sessionLocalTime           := timestampMatch[1]
                    sessionStartupMilliseconds := timestampMatch[2] + 0
                    utcOffsetMinutes           := timestampMatch[4] + 0

                    if timestampMatch[3] = "-" {
                        utcOffsetMinutes := -utcOffsetMinutes
                    }

                    sessionStartupTime := DateAdd(sessionLocalTime, -utcOffsetMinutes, "Minutes")
                } else {
                    LogOperationFailed(operationTrace, A_LineNumber, "Failed to parse logon session date and time to UTC. Raw Timestamp: " . rawSessionTimestamp)
                }

                break
            }
        }
    } catch as queryError {
        LogOperationFailed(operationTrace, queryError.Line, queryError.Message)
    }

    if sessionStartupTime = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve a valid logon session start time for LogonId: " . authenticationId)
    }

    computerUptimeInSecondsExact := qpcMidpointTimestamp / system["Environment"]["QPC Frequency"]
    computerUptimeInMilliseconds := Round(computerUptimeInSecondsExact * 1000)
    computerUptimeInSeconds      := Round(computerUptimeInSecondsExact)

    currentUtcTimestampSeconds   := SubStr(utcTimestampInteger, 1, 14)
    currentUtcMilliseconds       := Mod(utcTimestampInteger, 1000)
    rawSessionUptimeInSeconds    := DateDiff(currentUtcTimestampSeconds, sessionStartupTime, "Seconds")
    sessionUptimeInMilliseconds  := (rawSessionUptimeInSeconds * 1000) + (currentUtcMilliseconds - sessionStartupMilliseconds)
    sessionUptimeInSeconds       := Round(sessionUptimeInMilliseconds / 1000)

    uptimeTelemetry := Map(
        "Session Startup Time",            sessionStartupTime,
        "Session Startup Milliseconds",    sessionStartupMilliseconds,
        "Computer Uptime in Seconds",      computerUptimeInSeconds,
        "Computer Uptime in Milliseconds", computerUptimeInMilliseconds,
        "Session Uptime in Seconds",       sessionUptimeInSeconds,
        "Session Uptime in Milliseconds",  sessionUptimeInMilliseconds
    )

    return uptimeTelemetry
}

GetMemorySizeAndType() {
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

    if !system["Configuration"]["Settings"]["Advanced Mode"] {
        LogOperationFailed(operationTrace, A_LineNumber, "Method requires Advanced Mode to run.")
    }

    ramValues := Map()
    for systemManagementBiosType17MemoryDeviceType in system["Mappings"]["System Management BIOS Type 17 Memory Device - Type"] {
        ramValues[systemManagementBiosType17MemoryDeviceType["Value"]] := systemManagementBiosType17MemoryDeviceType["Meaning"]
    }

    memoryTypeDetailFlagCounts := Map()
    memoryTypeCodeCounts       := Map()
    partNumberStrings          := []
    installedMemoryTypeDisplay := ""
    resolvedLegacySubtype      := ""
    resolvedLegacyCount        := -1

    installedKilobytes := 0

    retrievedTheAmountOfRamPhysicallyInstalledSuccessfully := DllCall("Kernel32\GetPhysicallyInstalledSystemMemory", "UInt64*", &installedKilobytes, "Int")
    if !retrievedTheAmountOfRamPhysicallyInstalledSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve the amount of RAM that is physically installed on the computer. [Kernel32\GetPhysicallyInstalledSystemMemory" . ", System Error Code: " . A_LastError . "]")
    }

    installedMemorySizeInGigabytes := (installedKilobytes > 0) ? (installedKilobytes // 1048576) : 0
    installedMemorySizeDisplay     := installedMemorySizeInGigabytes ? (installedMemorySizeInGigabytes . " GB") : "Unknown Size"

    try {
        windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
        windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
        windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

        win32PhysicalMemoryQuery := "
        (
            SELECT
                SMBIOSMemoryType,
                PartNumber
            FROM
                Win32_PhysicalMemory
        )"

        queryResults := windowsManagementInstrumentationService.ExecQuery(win32PhysicalMemoryQuery)
        for record in queryResults {
            systemManagementBiosMemoryTypeCode := ""
            try {
                systemManagementBiosMemoryTypeCode := record.SMBIOSMemoryType + 0
            }

            if systemManagementBiosMemoryTypeCode >= 3 {
                if !memoryTypeCodeCounts.Has(systemManagementBiosMemoryTypeCode) {
                    memoryTypeCodeCounts[systemManagementBiosMemoryTypeCode] := 0
                }

                memoryTypeCodeCounts[systemManagementBiosMemoryTypeCode] += 1
            }

            partNumberValue := ""
            try {
                partNumberValue := Trim(record.PartNumber . "")
            }

            if partNumberValue != "" {
                partNumberStrings.Push(partNumberValue)
            }
        }
    }

    if memoryTypeCodeCounts.Count > 0 {
        mostCommonMemoryTypeCode := ""
        mostCommonMemoryTypeCount := -1
        for memoryTypeCode, memoryTypeCount in memoryTypeCodeCounts {
            if memoryTypeCount > mostCommonMemoryTypeCount {
                mostCommonMemoryTypeCount := memoryTypeCount
                mostCommonMemoryTypeCode := memoryTypeCode
            }
        }

        if ramValues.Has(mostCommonMemoryTypeCode) {
            installedMemoryTypeDisplay := ramValues[mostCommonMemoryTypeCode]
        } else {
            installedMemoryTypeDisplay := "Unknown Type (code " . mostCommonMemoryTypeCode . ")"
        }
    } else {
        try {
            windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\WMI")

            mssmBiosRawSMBiosTablesQuery := "
            (
                SELECT
                    SMBiosData
                FROM
                    MSSMBios_RawSMBiosTables
            )"

            rawTablesResults := windowsManagementInstrumentationService.ExecQuery(mssmBiosRawSMBiosTablesQuery)

            rawSmbiosByteArray := ""
            for rawTablesRecord in rawTablesResults {
                rawSmbiosByteArray := rawTablesRecord.SMBiosData
                break
            }

            if IsSet(rawSmbiosByteArray) && rawSmbiosByteArray != "" {
                totalByteCount := rawSmbiosByteArray.MaxIndex() + 1
                if totalByteCount > 0 {
                    rawSmbiosBuffer := Buffer(totalByteCount, 0)
                    copyIndex := 0
                    while copyIndex < totalByteCount {
                        NumPut("UChar", rawSmbiosByteArray[copyIndex], rawSmbiosBuffer, copyIndex)
                        copyIndex += 1
                    }

                    parseOffset := 0
                    while parseOffset + 4 <= totalByteCount {
                        structureType   := NumGet(rawSmbiosBuffer, parseOffset + 0, "UChar")
                        structureLength := NumGet(rawSmbiosBuffer, parseOffset + 1, "UChar")
                        if structureLength < 4 {
                            break
                        }

                        nextStructureOffset := parseOffset + structureLength
                        while nextStructureOffset + 1 < totalByteCount {
                            byteA := NumGet(rawSmbiosBuffer, nextStructureOffset + 0, "UChar")
                            byteB := NumGet(rawSmbiosBuffer, nextStructureOffset + 1, "UChar")
                            nextStructureOffset += 1
                            if byteA = 0 && byteB = 0 {
                                nextStructureOffset += 1
                                break
                            }
                        }

                        if structureType = 17 {
                            if structureLength >= 0x13 {
                                systemManagementBiosMemoryTypeCodeFromRaw := NumGet(rawSmbiosBuffer, parseOffset + 0x12, "UChar")
                                if systemManagementBiosMemoryTypeCodeFromRaw >= 3 {
                                    if !memoryTypeCodeCounts.Has(systemManagementBiosMemoryTypeCodeFromRaw) {
                                        memoryTypeCodeCounts[systemManagementBiosMemoryTypeCodeFromRaw] := 0
                                    }
                                    memoryTypeCodeCounts[systemManagementBiosMemoryTypeCodeFromRaw] += 1
                                }
                            }

                            if structureLength >= 0x15 {
                                memoryTypeDetailWordFromRaw := NumGet(rawSmbiosBuffer, parseOffset + 0x13, "UShort")

                                if memoryTypeDetailWordFromRaw & 0x0100 {
                                    if !memoryTypeDetailFlagCounts.Has("EDO") {
                                        memoryTypeDetailFlagCounts["EDO"] := 0
                                    }
                                    memoryTypeDetailFlagCounts["EDO"] += 1
                                }
                                if memoryTypeDetailWordFromRaw & 0x0004 {
                                    if !memoryTypeDetailFlagCounts.Has("Fast-paged") {
                                        memoryTypeDetailFlagCounts["Fast-paged"] := 0
                                    }
                                    memoryTypeDetailFlagCounts["Fast-paged"] += 1
                                }
                                if memoryTypeDetailWordFromRaw & 0x0040 {
                                    if !memoryTypeDetailFlagCounts.Has("Synchronous DRAM") {
                                        memoryTypeDetailFlagCounts["Synchronous DRAM"] := 0
                                    }
                                    memoryTypeDetailFlagCounts["Synchronous DRAM"] += 1
                                }
                            }
                        }

                        parseOffset := nextStructureOffset
                    }
                }
            }
        }

        if memoryTypeCodeCounts.Count > 0 {
            mostCommonMemoryTypeCode := ""
            mostCommonMemoryTypeCount := -1
            for memoryTypeCode, memoryTypeCount in memoryTypeCodeCounts {
                if memoryTypeCount > mostCommonMemoryTypeCount {
                    mostCommonMemoryTypeCount := memoryTypeCount
                    mostCommonMemoryTypeCode := memoryTypeCode
                }
            }

            if ramValues.Has(mostCommonMemoryTypeCode) {
                installedMemoryTypeDisplay := ramValues[mostCommonMemoryTypeCode]
            } else {
                installedMemoryTypeDisplay := "Unknown Type (code " . mostCommonMemoryTypeCode . ")"
            }
        }
    }

    for legacyLabel, legacyCount in memoryTypeDetailFlagCounts {
        if legacyLabel = "EDO" || legacyLabel = "Fast-paged" || legacyLabel = "Synchronous DRAM" {
            if legacyCount > resolvedLegacyCount {
                resolvedLegacyCount := legacyCount
                resolvedLegacySubtype := legacyLabel
            }
        }
    }

    if installedMemoryTypeDisplay = "" || InStr(installedMemoryTypeDisplay, "Unknown") || installedMemoryTypeDisplay = "DRAM" || installedMemoryTypeDisplay = "Other" {
        combinedPartNumbers := ""
        for partNumberItem in partNumberStrings {
            combinedPartNumbers .= partNumberItem . " "
        }
        combinedPartNumbersLower := StrLower(combinedPartNumbers)

        switch true {
            case (installedMemoryTypeDisplay = "" || InStr(installedMemoryTypeDisplay, "Unknown") || installedMemoryTypeDisplay = "DRAM" || installedMemoryTypeDisplay = "Other") && (resolvedLegacySubtype != ""):
                installedMemoryTypeDisplay := resolvedLegacySubtype
            case InStr(combinedPartNumbersLower, "lpddr5x"):
                installedMemoryTypeDisplay := "LPDDR5X"
            case InStr(combinedPartNumbersLower, "lpddr5"):
                installedMemoryTypeDisplay := "LPDDR5"
            case InStr(combinedPartNumbersLower, "ddr5") || InStr(combinedPartNumbersLower, "pc5"):
                installedMemoryTypeDisplay := "DDR5 SDRAM"
            case InStr(combinedPartNumbersLower, "lpddr4x"):
                installedMemoryTypeDisplay := "LPDDR4X"
            case InStr(combinedPartNumbersLower, "lpddr4"):
                installedMemoryTypeDisplay := "LPDDR4"
            case InStr(combinedPartNumbersLower, "ddr4") || InStr(combinedPartNumbersLower, "pc4"):
                installedMemoryTypeDisplay := "DDR4 SDRAM"
            case InStr(combinedPartNumbersLower, "ddr3") || InStr(combinedPartNumbersLower, "pc3"):
                installedMemoryTypeDisplay := "DDR3 SDRAM"
            case InStr(combinedPartNumbersLower, "ddr2") || InStr(combinedPartNumbersLower, "pc2"):
                installedMemoryTypeDisplay := "DDR2 SDRAM"
            case InStr(combinedPartNumbersLower, "ddr "):
                installedMemoryTypeDisplay := "DDR SDRAM"
            default:
                if installedMemoryTypeDisplay = "" {
                    installedMemoryTypeDisplay := "Unknown Type"
                }
        }
    }

    memorySizeAndType := installedMemorySizeDisplay . " " . installedMemoryTypeDisplay

    return memorySizeAndType
}

GetMotherboard() {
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

    rawManufacturer := ""
    rawProduct      := ""
    rawVersion      := ""

    try {
        windowsManagementInstrumentationLocator := ComObject("WbemScripting.SWbemLocator")
        windowsManagementInstrumentationService := windowsManagementInstrumentationLocator.ConnectServer(".", "ROOT\CIMV2")
        windowsManagementInstrumentationService.Security_.ImpersonationLevel := 3

        win32BaseBoardQuery := "
        (
            SELECT
                Manufacturer,
                Product,
                Version
            FROM
                Win32_BaseBoard
        )"

        queryResults := windowsManagementInstrumentationService.ExecQuery(win32BaseBoardQuery)
        for record in queryResults {
            try {
                rawManufacturer := Trim(record.Manufacturer . "")
            }

            try {
                rawProduct := Trim(record.Product . "")
            }

            try {
                rawVersion := Trim(record.Version . "")
            }

            break
        }
    }

    if rawManufacturer = "" {
        rawManufacturer := "Unknown Manufacturer"
    }

    if rawProduct = "" {
        rawProduct := "Unknown Product"
    }

    if rawVersion = "" {
        rawVersion := "Unknown Version"
    }

    motherboard := Map(
        "Manufacturer", rawManufacturer,
        "Product",      rawProduct,
        "Version",      rawVersion,
        "Full Name",    rawManufacturer . " " . rawProduct
    )

    return motherboard
}

GetOperatingSystem() {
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

    currentBuildNumber        := 0
    currentVersionRegistryKey := "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    version                   := "Unknown Version"
    architecture              := ""
    family                    := "Unknown Windows"
    displayVersion            := ""
    edition                   := "Unknown Edition"
    installationType          := ""
    productName               := ""
    updateBuildRevisionNumber := ""
    bitness                   := A_Is64bitOS ? "64-bit" : "32-bit"

    try {
        currentBuildNumber := RegRead(currentVersionRegistryKey, "CurrentBuildNumber")
    } catch {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to read Windows build number from registry.")
    }

    if !IsInteger(currentBuildNumber) || currentBuildNumber <= 0 {
        LogOperationFailed(operationTrace, A_LineNumber, "Windows build number retrieved from registry is not a valid number.")
    }

    currentBuildNumber := currentBuildNumber + 0
    version            := currentBuildNumber . ""

    if currentBuildNumber < 7600 {
        LogOperationFailed(operationTrace, A_LineNumber, "Windows build number is below Windows 7 (7600).")
    }

    processorArchitecture := StrUpper(EnvGet("PROCESSOR_ARCHITECTURE"))
    if processorArchitecture = "X86" {
        wow64Architecture := StrUpper(EnvGet("PROCESSOR_ARCHITEW6432"))
        if wow64Architecture != "" {
            processorArchitecture := wow64Architecture
        }
    }

    switch processorArchitecture {
        case "ARM64": architecture := "ARM64"
        case "AMD64": architecture := "x64"
        case "X86":   architecture := "x86"
        default:      architecture := A_Is64bitOS ? "x64" : "x86"
    }

    switch {
        case currentBuildNumber >= 22000: family := "Windows 11"
        case currentBuildNumber >= 10240: family := "Windows 10"
        case currentBuildNumber >= 9600:  family := "Windows 8.1"
        case currentBuildNumber >= 9200:  family := "Windows 8"
        case currentBuildNumber >= 7600:  family := "Windows 7"
    }

    if family = "Windows 7" {
        servicePackVersion := ""
        try {
            servicePackVersion := RegRead(currentVersionRegistryKey, "CSDVersion")
        }

        displayVersion := servicePackVersion
    } else {
        try {
            displayVersion := RegRead(currentVersionRegistryKey, "DisplayVersion")
        }
        if displayVersion = "" {
            try {
                displayVersion := RegRead(currentVersionRegistryKey, "ReleaseId")
            }
        }
    }

    try {
        edition := RegRead(currentVersionRegistryKey, "EditionID")
    }

    try {
        installationType := RegRead(currentVersionRegistryKey, "InstallationType")
    }

    try {
        productName := RegRead(currentVersionRegistryKey, "ProductName")
    }

    try {
        updateBuildRevisionNumber := RegRead(currentVersionRegistryKey, "UBR")

        if updateBuildRevisionNumber != "" && currentBuildNumber >= 9200 {
            version := version . "." . updateBuildRevisionNumber
        }
    }

    fullNameParts := [
        "Microsoft " . (family != "" ? family : "Unknown Windows")
    ]

    if edition != "" && edition != "Unknown Edition" {
        fullNameParts.Push(edition)
    }

    fullNameParts.Push("(" . architecture . ")")

    if version != "" && version != "Unknown Version" && version != "." {
        fullNameParts.Push("Build " . version)
    }

    if displayVersion != "" {
        fullNameParts.Push("(" . displayVersion . ")")
    }

    fullName := ""
    for partIndex, partText in fullNameParts {
        fullName .= (partIndex > 1 ? " " : "") . partText
    }

    operatingSystem := Map(
        "Family",                family,
        "Product Name",          productName,
        "Edition",               edition,
        "Installation Type",     installationType,
        "Architecture",          architecture,
        "Bitness",               bitness,
        "Build Number",          currentBuildNumber,
        "Version",               version,
        "Update Build Revision", updateBuildRevisionNumber,
        "Display Version",       displayVersion,
        "Full Name",             fullName
    )

    return operatingSystem
}

GetTimeoutBeforeLockInSeconds() {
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

    effectiveTimeout := 0

    inactivityTimeout := RegRead("HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System", "InactivityTimeoutSecs", 0)
    inactivityTimeout := IsInteger(inactivityTimeout) ? (inactivityTimeout + 0) : 0

    if inactivityTimeout > 0 {
        effectiveTimeout := inactivityTimeout
    }

    for registryKey in [
        "HKEY_CURRENT_USER\Software\Policies\Microsoft\Windows\Control Panel\Desktop",
        "HKEY_CURRENT_USER\Control Panel\Desktop"
    ] {
        if RegRead(registryKey, "ScreenSaveActive", 0) = 1 && RegRead(registryKey, "ScreenSaverIsSecure", 0) = 1 {
            screenSaverTimeout := RegRead(registryKey, "ScreenSaveTimeOut", 0)
            screenSaverTimeout := IsInteger(screenSaverTimeout) ? (screenSaverTimeout + 0) : 0

            if screenSaverTimeout > 0 {
                if effectiveTimeout = 0 || screenSaverTimeout < effectiveTimeout {
                    effectiveTimeout := screenSaverTimeout
                }
            }

            break
        }
    }

    return effectiveTimeout
}

GetTimeZone() {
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

    static bufferSize            := 432
    static biasOffset            := 0
    static standardBiasOffset    := 84
    static daylightBiasOffset    := 168
    static timeZoneKeyNameOffset := 172
    static timeZoneKeyNameMaxLen := 128

    static timeZoneIdStandard := 1
    static timeZoneIdDaylight := 2
    static invalidCallResult  := 0xFFFFFFFF

    timeZoneKeyName := ""

    dynamicTimeZoneInformationBuffer := Buffer(bufferSize, 0)

    timeZoneStateRetrievedSuccessfully := DllCall("Kernel32\GetDynamicTimeZoneInformation", "Ptr", dynamicTimeZoneInformationBuffer, "UInt")
    if timeZoneStateRetrievedSuccessfully != invalidCallResult {
        extractedTimeZoneKey := StrGet(dynamicTimeZoneInformationBuffer.Ptr + timeZoneKeyNameOffset, timeZoneKeyNameMaxLen, "UTF-16")
        if extractedTimeZoneKey != "" {
            timeZoneKeyName := extractedTimeZoneKey
        }
    }

    if timeZoneKeyName = "" {
        try {
            registryValue := RegRead("HKEY_LOCAL_MACHINE\SYSTEM\CurrentControlSet\Control\TimeZoneInformation", "TimeZoneKeyName")
            if registryValue != "" {
                timeZoneKeyName := registryValue
            }
        }
    }

    if timeZoneKeyName = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve a valid Time Zone Key Name.")
    }

    timeZonesBaseKey        := "HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Time Zones\"
    fullTimeZoneRegistryKey := timeZonesBaseKey . timeZoneKeyName

    displayName := "(Display name not available)"

    try {
        displayName := RegRead(fullTimeZoneRegistryKey, "Display")
    }

    effectiveBias := 0

    if timeZoneStateRetrievedSuccessfully != invalidCallResult {
        bias         := NumGet(dynamicTimeZoneInformationBuffer.Ptr, biasOffset, "Int")
        standardBias := NumGet(dynamicTimeZoneInformationBuffer.Ptr, standardBiasOffset, "Int")
        daylightBias := NumGet(dynamicTimeZoneInformationBuffer.Ptr, daylightBiasOffset, "Int")

        effectiveBias := bias

        if timeZoneStateRetrievedSuccessfully = timeZoneIdStandard {
            effectiveBias += standardBias
        } else if timeZoneStateRetrievedSuccessfully = timeZoneIdDaylight {
            effectiveBias += daylightBias
        }
    } else {
        try {
            tziBinary     := RegRead(fullTimeZoneRegistryKey, "TZI")
            effectiveBias := NumGet(tziBinary, 0, "Int")
        }
    }

    displayOffsetMinutes := -effectiveBias
    utcHours             := displayOffsetMinutes // 60
    utcMinutesPart       := Mod(Abs(displayOffsetMinutes), 60)
    utcSign              := (displayOffsetMinutes >= 0) ? "+" : "-"
    utcOffset            := "UTC" . utcSign . Format("{:02}", Abs(utcHours)) . ":" . Format("{:02}", utcMinutesPart)

    timeZone := Map(
        "Key Name",     timeZoneKeyName,
        "Display Name", displayName,
        "UTC Offset",   utcOffset
    )

    return timeZone
}

GetWindowsInstallationMetadata() {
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

    registryDataBuffer      := Buffer(12, 0)
    valuePointer            := registryDataBuffer.Ptr
    dataSizePointer         := registryDataBuffer.Ptr + 8

    hkeyLocalMachine        := 0x80000002
    regTypeDword            := 0x00000010
    regTypeQword            := 0x00000040
    fileTimeUnixEpochOffset := 116444736000000000

    subkeyPathCurrentVersion := "SOFTWARE\Microsoft\Windows NT\CurrentVersion"
    subkeyPathSystemSetup    := "SYSTEM\Setup"

    currentInstallFileTime          := 0
    earliestRecordedInstallFileTime := 0
    earliestRecordedInstallSource   := ""
    recordedUpgradeCount            := 0

    NumPut("UInt", 8, dataSizePointer)
    if DllCall("advapi32\RegGetValueW", "UPtr", hkeyLocalMachine, "Str", subkeyPathCurrentVersion, "Str", "InstallTime", "UInt", regTypeQword, "Ptr", 0, "Ptr", valuePointer, "Ptr", dataSizePointer, "Int") = 0 {
        candidateFileTime := NumGet(valuePointer, "Int64")
        if candidateFileTime > fileTimeUnixEpochOffset {
            currentInstallFileTime          := candidateFileTime
            earliestRecordedInstallFileTime := candidateFileTime
            earliestRecordedInstallSource   := "CurrentVersion\InstallTime"
        }
    }
    if currentInstallFileTime = 0 {
        NumPut("UInt", 4, dataSizePointer)
        if DllCall("advapi32\RegGetValueW", "UPtr", hkeyLocalMachine, "Str", subkeyPathCurrentVersion, "Str", "InstallDate", "UInt", regTypeDword, "Ptr", 0, "Ptr", valuePointer, "Ptr", dataSizePointer, "Int") = 0 {
            candidateUnixSeconds := NumGet(valuePointer, "UInt")
            if candidateUnixSeconds > 0 {
                currentInstallFileTime          := (candidateUnixSeconds * 10000000) + fileTimeUnixEpochOffset
                earliestRecordedInstallFileTime := currentInstallFileTime
                earliestRecordedInstallSource   := "CurrentVersion\InstallDate"
            }
        }
    }

    Loop Reg, "HKEY_LOCAL_MACHINE\" . subkeyPathSystemSetup, "K" {
        if SubStr(A_LoopRegName, 1, 9) != "Source OS" {
            continue
        }

        relativeSubkeyPath := subkeyPathSystemSetup . "\" . A_LoopRegName
        candidateFileTime  := 0
        candidateSource    := ""

        NumPut("UInt", 8, dataSizePointer)
        if DllCall("advapi32\RegGetValueW", "UPtr", hkeyLocalMachine, "Str", relativeSubkeyPath, "Str", "InstallTime", "UInt", regTypeQword, "Ptr", 0, "Ptr", valuePointer, "Ptr", dataSizePointer, "Int") = 0 {
            rawFileTime := NumGet(valuePointer, "Int64")
            if rawFileTime > fileTimeUnixEpochOffset {
                candidateFileTime := rawFileTime
                candidateSource   := A_LoopRegName . "\InstallTime"
            }
        }
        if candidateFileTime = 0 {
            NumPut("UInt", 4, dataSizePointer)
            if DllCall("advapi32\RegGetValueW", "UPtr", hkeyLocalMachine, "Str", relativeSubkeyPath, "Str", "InstallDate", "UInt", regTypeDword, "Ptr", 0, "Ptr", valuePointer, "Ptr", dataSizePointer, "Int") = 0 {
                rawUnixSeconds := NumGet(valuePointer, "UInt")
                if rawUnixSeconds > 0 {
                    candidateFileTime := (rawUnixSeconds * 10000000) + fileTimeUnixEpochOffset
                    candidateSource   := A_LoopRegName . "\InstallDate"
                }
            }
        }

        if candidateFileTime > 0 {
            recordedUpgradeCount += 1
            if earliestRecordedInstallFileTime = 0 || candidateFileTime < earliestRecordedInstallFileTime {
                earliestRecordedInstallFileTime := candidateFileTime
                earliestRecordedInstallSource   := candidateSource
            }
        }
    }

    if currentInstallFileTime = 0 && earliestRecordedInstallFileTime = 0 {
        LogOperationFailed(operationTrace, A_LineNumber, "No valid InstallTime or InstallDate found in Registry.")
    }

    installationMetadata := Map(
        "Current Installation UTC Timestamp",           currentInstallFileTime > 0 ? ConvertFileTimeToUtcTimestamp(currentInstallFileTime, "Microseconds") : "",
        "Current Installation File Time",               currentInstallFileTime,
        "Earliest Recorded Installation UTC Timestamp", earliestRecordedInstallFileTime > 0 ? ConvertFileTimeToUtcTimestamp(earliestRecordedInstallFileTime, "Microseconds") : "",
        "Earliest Recorded Installation File Time",     earliestRecordedInstallFileTime,
        "Earliest Recorded Installation Source",        earliestRecordedInstallSource,
        "Recorded Upgrade Count",                       recordedUpgradeCount
    )

    return installationMetadata
}

; **************************** ;
; System Methods: Telemetry    ;
; **************************** ;

GetDriveSpaceSnapshot(driveLetter) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("driveLetter As String [Constraint: Drive Letter]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [driveLetter])

    driveLetter := StrUpper(driveLetter)
    if StrLen(driveLetter) = 1 {
        driveLetter := driveLetter . ":\"
    }

    freeBytesAvailableToCaller := 0
    totalNumberOfBytes         := 0
    totalNumberOfFreeBytes     := 0

    freeDiskSpaceRetrievedSuccessfully := DllCall("Kernel32\GetDiskFreeSpaceExW", "Str", driveLetter, "Int64*", &freeBytesAvailableToCaller, "Int64*", &totalNumberOfBytes, "Int64*", &totalNumberOfFreeBytes, "Int")
    if !freeDiskSpaceRetrievedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve disk volume information. [Kernel32\GetDiskFreeSpaceExW" . ", System Error Code: " . A_LastError . "]")
    }

    bytesPerGB  := 1000000000
    bytesPerGiB := 1 << 30
    bytesPerTB  := 1000000000000
    bytesPerTiB := 1 << 40

    freeGB  := Round(freeBytesAvailableToCaller / bytesPerGB, 4)
    freeGiB := Round(freeBytesAvailableToCaller / bytesPerGiB, 4)
    freeTB  := Round(freeBytesAvailableToCaller / bytesPerTB, 4)
    freeTiB := Round(freeBytesAvailableToCaller / bytesPerTiB, 4)

    totalGB  := Round(totalNumberOfBytes / bytesPerGB, 4)
    totalGiB := Round(totalNumberOfBytes / bytesPerGiB, 4)
    totalTB  := Round(totalNumberOfBytes / bytesPerTB, 4)
    totalTiB := Round(totalNumberOfBytes / bytesPerTiB, 4)

    usedBytes   := Round(totalNumberOfBytes - totalNumberOfFreeBytes, 4)
    usedGB      := Round(usedBytes / bytesPerGB, 4)
    usedGiB     := Round(usedBytes / bytesPerGiB, 4)
    usedTB      := Round(usedBytes / bytesPerTB, 4)
    usedTiB     := Round(usedBytes / bytesPerTiB, 4)

    usedPercent := (totalNumberOfBytes > 0) ? Round((usedBytes / totalNumberOfBytes) * 100, 2) : 0.0
    freePercent := Round(100 - usedPercent, 2)

    static formattedFreeSizeBuffer := Buffer(128, 0)

    freeSizeFormattedSuccessfully := DllCall("Shlwapi\StrFormatByteSizeW", "Int64", freeBytesAvailableToCaller, "Ptr", formattedFreeSizeBuffer.Ptr, "Int", 64, "Ptr")
    if !freeSizeFormattedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to format the amount of free space available on disk volume. [Shlwapi\StrFormatByteSizeW" . ", System Error Code: " . A_LastError . "]")
    }

    windowsFreeSizeFormatted := StrGet(formattedFreeSizeBuffer, "UTF-16")

    static formattedTotalSizeBuffer := Buffer(128, 0)

    totalSizeFormattedSuccessfully := DllCall("Shlwapi\StrFormatByteSizeW", "Int64", totalNumberOfBytes, "Ptr", formattedTotalSizeBuffer.Ptr, "Int", 64, "Ptr")
    if !totalSizeFormattedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to format the amount of total space available on disk volume. [Shlwapi\StrFormatByteSizeW" . ", System Error Code: " . A_LastError . "]")
    }

    windowsTotalSizeFormatted := StrGet(formattedTotalSizeBuffer, "UTF-16")

    driveSpaceSnapshot := Map(
        "Drive",              driveLetter,
        "Free Bytes",         freeBytesAvailableToCaller,
        "Free GB",            freeGB,
        "Free GiB",           freeGiB,
        "Free TB",            freeTB,
        "Free TiB",           freeTiB,
        "Free Percent",       freePercent,
        "Total Bytes",        totalNumberOfBytes,
        "Total GB",           totalGB,
        "Total GiB",          totalGiB,
        "Total TB",           totalTB,
        "Total TiB",          totalTiB,
        "Used Bytes",         usedBytes,
        "Used GB",            usedGB,
        "Used GiB",           usedGiB,
        "Used TB",            usedTB,
        "Used TiB",           usedTiB,
        "Used Percent",       usedPercent,
        "Windows Free Size",  windowsFreeSizeFormatted,
        "Windows Total Size", windowsTotalSizeFormatted
    )

    return driveSpaceSnapshot
}

GetProcessPrivateMemoryBytes() {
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

    static structureSizeInBytes        := 80
    static processMemoryCountersBuffer := Buffer(structureSizeInBytes, 0)

    NumPut("UInt", structureSizeInBytes, processMemoryCountersBuffer, 0)

    currentProcessHandle               := DllCall("Kernel32\GetCurrentProcess", "Ptr")
    processMemoryRetrievedSuccessfully := DllCall("Kernel32\K32GetProcessMemoryInfo", "Ptr", currentProcessHandle, "Ptr", processMemoryCountersBuffer.Ptr, "UInt", structureSizeInBytes, "Int")
    if !processMemoryRetrievedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve process memory information. [Kernel32\K32GetProcessMemoryInfo, System Error Code: " . A_LastError . "]")
    }

    processPrivateMemoryBytes := NumGet(processMemoryCountersBuffer, 72, "UPtr")

    return processPrivateMemoryBytes
}

GetSystemResourceSnapshot() {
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

    pointerSizeInBytes   := A_PtrSize
    structureSizeInBytes := 4 + (pointerSizeInBytes = 8 ? 4 : 0) + (10 * pointerSizeInBytes) + (3 * 4)
    if pointerSizeInBytes = 8 {
        structureSizeInBytes := (structureSizeInBytes + 7) & ~7
    }

    static performanceInformationBuffer := Buffer(structureSizeInBytes, 0)

    NumPut("UInt", structureSizeInBytes, performanceInformationBuffer, 0)

    getPerformanceInfoSucceeded := DllCall("Psapi\GetPerformanceInfo", "Ptr", performanceInformationBuffer.Ptr, "UInt", structureSizeInBytes, "Int")
    if !getPerformanceInfoSucceeded {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve system performance information. [Psapi\GetPerformanceInfo" . ", System Error Code: " . A_LastError . "]")
    }

    offsetInBytes := 4
    if pointerSizeInBytes = 8 {
        offsetInBytes += 4
    }

    commitTotalPages       := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    commitLimitPages       := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    commitPeakPages        := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    physicalTotalPages     := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    physicalAvailablePages := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    systemCachePages       := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    kernelTotalPages       := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    kernelPagedPages       := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    kernelNonpagedPages    := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    pageSizeInBytes        := NumGet(performanceInformationBuffer, offsetInBytes, "UPtr"), offsetInBytes += pointerSizeInBytes
    systemHandleCount      := NumGet(performanceInformationBuffer, offsetInBytes, "UInt"), offsetInBytes += 4
    systemProcessCount     := NumGet(performanceInformationBuffer, offsetInBytes, "UInt"), offsetInBytes += 4
    systemThreadCount      := NumGet(performanceInformationBuffer, offsetInBytes, "UInt"), offsetInBytes += 4

    totalPhysicalBytes     := physicalTotalPages * pageSizeInBytes
    usedPhysicalBytes      := (physicalTotalPages - physicalAvailablePages) * pageSizeInBytes

    usedPhysicalPercent    := (totalPhysicalBytes > 0) ? Round((usedPhysicalBytes / totalPhysicalBytes) * 100, 2) : 0.0
    commitUsedPercent      := (commitLimitPages > 0)   ? Round((commitTotalPages / commitLimitPages) * 100, 2)    : 0.0

    systemResourceSnapshot := Map(
        "Commit Total Bytes",    commitTotalPages * pageSizeInBytes,
        "Commit Limit Bytes",    commitLimitPages * pageSizeInBytes,
        "Commit Peak Bytes",     commitPeakPages * pageSizeInBytes,
        "Commit Used Percent",   commitUsedPercent,
        "Kernel Total Bytes",    kernelTotalPages * pageSizeInBytes,
        "Kernel Paged Bytes",    kernelPagedPages * pageSizeInBytes,
        "Kernel Nonpaged Bytes", kernelNonpagedPages * pageSizeInBytes,
        "Physical Used Bytes",   usedPhysicalBytes,
        "Physical Total Bytes",  totalPhysicalBytes,
        "Physical Used Percent", usedPhysicalPercent,
        "System Cache Bytes",    systemCachePages * pageSizeInBytes,
        "System Handle Count",   systemHandleCount,
        "System Process Count",  systemProcessCount,
        "System Thread Count",   systemThreadCount
    )

    return systemResourceSnapshot
}