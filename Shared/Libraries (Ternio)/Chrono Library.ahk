#Requires AutoHotkey v2.0
#Include Application Library.ahk
#Include Base Library.ahk
#Include File Library.ahk
#Include Image Library.ahk
#Include Logging Library.ahk

PreventSystemGoingIdleUntilTimestamp(utcTimestamp) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("utcTimestamp As String [Constraint: ISO Date Time]", methodName, A_LineFile, A_LineNumber + 5, Map(
            "Milliseconds Between Mouse Moves", Map("Default", 4000, "Floor", 2000, "Ceiling", 598000),
            "Milliseconds Between Function Key Presses", Map("Default", 60000, "Floor", 2000, "Ceiling", 898000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [utcTimestamp], "Prevent System Going Idle Until Timestamp")
    utcTimestampLabel := FormatTime(RegExReplace(SubStr(utcTimestamp, 1, 19), "\D") . " L1033", "dddd '@' HH:mm:ss 'UTC'")
    overlayValue      := Format("Prevent System Going Idle Until Timestamp ({})", utcTimestampLabel)
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    settings := methodRegistry[methodName]["Settings"]

    millisecondsBetweenMouseMoves         := settings["Milliseconds Between Mouse Moves"]["Value"]
    millisecondsBetweenFunctionKeyPresses := settings["Milliseconds Between Function Key Presses"]["Value"]

    utcTimestamp                  := SubStr(utcTimestamp, 1, 19)
    utcTimestamp                  := RegExReplace(utcTimestamp, "\D")
    lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")

    previousMouseCoordinateMode := A_CoordModeMouse
    CoordMode("Mouse", "Screen")

    while DateDiff(utcTimestamp, A_NowUTC, "Seconds") > 1 {
        secondsRemainingBeforeFinalSecond := DateDiff(utcTimestamp, A_NowUTC, "Seconds") - 1
        millisecondsUntilNextMouseMove    := millisecondsBetweenMouseMoves

        if secondsRemainingBeforeFinalSecond * 1000 < millisecondsUntilNextMouseMove {
            millisecondsUntilNextMouseMove := secondsRemainingBeforeFinalSecond * 1000
        }

        if millisecondsUntilNextMouseMove > 0 {
            Sleep(millisecondsUntilNextMouseMove)
        }

        if DateDiff(utcTimestamp, A_NowUTC, "Seconds") <= 1 {
            break
        }

        screenWidth  := A_ScreenWidth
        screenHeight := A_ScreenHeight

        direction := Random(1, 4)
        deltaX    := 0
        deltaY    := 0

        MouseGetPos(&mouseX, &mouseY)
        if direction = 1 && mouseX >= screenWidth - 1 {
            direction := 2
        } else if direction = 2 && mouseX <= 0 {
            direction := 1
        } else if direction = 3 && mouseY >= screenHeight - 1 {
            direction := 4
        } else if direction = 4 && mouseY <= 0 {
            direction := 3
        }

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

        if DllCall("Kernel32\GetTickCount64", "UInt64") - lastFunctionKeyPressTickCount >= millisecondsBetweenFunctionKeyPresses {
            functionKeyNumber := Random(13, 24)
            Send("{F" . functionKeyNumber . "}")
            lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
        }
    }

    CoordMode("Mouse", previousMouseCoordinateMode)

    while A_NowUTC < utcTimestamp {
    }

    LogOperationCompleted(operationTrace)
}

SetDirectoryTimestamp(directoryPath, utcTimestamp, timeType) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        timeTypeWhitelist := Format('"{1}", "{2}", "{3}"', "Accessed", "Created", "Modified")
        RegisterMethod("directoryPath As String [Constraint: Directory], utcTimestamp As String [Constraint: ISO Date Time], timeType As String [Whitelist: " . timeTypeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath, utcTimestamp, timeType], "Set Directory Timestamp")
    operationTrace := LogOperationStart(operationTrace)

    static kernel32ModuleHandle        := DllCall("Kernel32\GetModuleHandleW", "Str", "kernel32.dll", "Ptr")
    static systemTimeToFileTimePointer := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "SystemTimeToFileTime", "Ptr")
    static createFileWPointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "CreateFileW", "Ptr")
    static getFileTimePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "GetFileTime", "Ptr")
    static setFileTimePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "SetFileTime", "Ptr")
    static closeHandlePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "CloseHandle", "Ptr")
    static utcSystemTimeBuffer         := Buffer(16, 0)
    static utcSystemTimeBufferPointer  := utcSystemTimeBuffer.Ptr
    static utcFileTimeBuffer           := Buffer(8, 0)
    static utcFileTimeBufferPointer    := utcFileTimeBuffer.Ptr

    NumPut(
        "UShort", SubStr(utcTimestamp, 1, 4),   ; Year
        "UShort", SubStr(utcTimestamp, 6, 2),   ; Month
        "UShort", 0,
        "UShort", SubStr(utcTimestamp, 9, 2),   ; Day
        "UShort", SubStr(utcTimestamp, 12, 2),  ; Hour
        "UShort", SubStr(utcTimestamp, 15, 2),  ; Minute
        "UShort", SubStr(utcTimestamp, 18, 2),  ; Second
        "UShort", 0,
        utcSystemTimeBufferPointer
    )

    if !DllCall(systemTimeToFileTimePointer, "Ptr", utcSystemTimeBufferPointer, "Ptr", utcFileTimeBufferPointer, "Int") {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert system time to file time format. [Kernel32\SystemTimeToFileTime, System Error Code: " . A_LastError . "]")
    }

    if StrLen(directoryPath) > 3 {
        directoryPath := RTrim(directoryPath, "\")
    }

    directoryHandle := DllCall(createFileWPointer, "Str", directoryPath, "UInt", 0x180, "UInt", 0x7, "Ptr", 0, "UInt", 3, "UInt", 0x02000080, "Ptr", 0, "Ptr")
    if directoryHandle = -1 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open directory. [Kernel32\CreateFileW, System Error Code: " . A_LastError . "]")
    }

    existingFileTime    := 0
    getTimeSucceeded    := 0
    accessTimePointer   := 0
    creationTimePointer := 0
    modifiedTimePointer := 0

    switch timeType {
        case "Accessed":
            getTimeSucceeded  := DllCall(getFileTimePointer, "Ptr", directoryHandle, "Ptr", 0, "Int64*", &existingFileTime, "Ptr", 0, "Int")
            accessTimePointer := utcFileTimeBufferPointer
        case "Created":
            getTimeSucceeded    := DllCall(getFileTimePointer, "Ptr", directoryHandle, "Int64*", &existingFileTime, "Ptr", 0, "Ptr", 0, "Int")
            creationTimePointer := utcFileTimeBufferPointer
        case "Modified":
            getTimeSucceeded    := DllCall(getFileTimePointer, "Ptr", directoryHandle, "Ptr", 0, "Ptr", 0, "Int64*", &existingFileTime, "Int")
            modifiedTimePointer := utcFileTimeBufferPointer
    }

    if getTimeSucceeded && (existingFileTime // 10000000) = (NumGet(utcFileTimeBufferPointer, "Int64") // 10000000) {
        DllCall(closeHandlePointer, "Ptr", directoryHandle)

        LogOperationSkipped(operationTrace)
        return
    }

    setTimeSucceeded := DllCall(setFileTimePointer, "Ptr", directoryHandle, "Ptr", creationTimePointer, "Ptr", accessTimePointer, "Ptr", modifiedTimePointer, "Int")
    lastError        := A_LastError
    DllCall(closeHandlePointer, "Ptr", directoryHandle)

    if !setTimeSucceeded {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to set directory timestamp. [Kernel32\SetFileTime, System Error Code: " . lastError . "]")
    }

    LogOperationCompleted(operationTrace)
}

SetFileTimestamp(filePath, utcTimestamp, timeType) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        timeTypeWhitelist := Format('"{1}", "{2}", "{3}"', "Accessed", "Created", "Modified")
        RegisterMethod("filePath As String [Constraint: Path], utcTimestamp As String [Constraint: ISO Date Time], timeType As String [Whitelist: " . timeTypeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, utcTimestamp, timeType], "Set File Timestamp")
    operationTrace := LogOperationStart(operationTrace)

    static kernel32ModuleHandle        := DllCall("Kernel32\GetModuleHandleW", "Str", "kernel32.dll", "Ptr")
    static systemTimeToFileTimePointer := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "SystemTimeToFileTime", "Ptr")
    static createFileWPointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "CreateFileW", "Ptr")
    static getFileTimePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "GetFileTime", "Ptr")
    static setFileTimePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "SetFileTime", "Ptr")
    static closeHandlePointer          := DllCall("Kernel32\GetProcAddress", "Ptr", kernel32ModuleHandle, "AStr", "CloseHandle", "Ptr")
    static utcSystemTimeBuffer         := Buffer(16, 0)
    static utcSystemTimeBufferPointer  := utcSystemTimeBuffer.Ptr
    static utcFileTimeBuffer           := Buffer(8, 0)
    static utcFileTimeBufferPointer    := utcFileTimeBuffer.Ptr

    NumPut(
        "UShort", SubStr(utcTimestamp, 1, 4),   ; Year
        "UShort", SubStr(utcTimestamp, 6, 2),   ; Month
        "UShort", 0,
        "UShort", SubStr(utcTimestamp, 9, 2),   ; Day
        "UShort", SubStr(utcTimestamp, 12, 2),  ; Hour
        "UShort", SubStr(utcTimestamp, 15, 2),  ; Minute
        "UShort", SubStr(utcTimestamp, 18, 2),  ; Second
        "UShort", 0,
        utcSystemTimeBufferPointer
    )

    if !DllCall(systemTimeToFileTimePointer, "Ptr", utcSystemTimeBufferPointer, "Ptr", utcFileTimeBufferPointer, "Int") {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert system time to file time format. [Kernel32\SystemTimeToFileTime, System Error Code: " . A_LastError . "]")
    }

    fileHandle := DllCall(createFileWPointer, "Str", filePath, "UInt", 0x180, "UInt", 0x7, "Ptr", 0, "UInt", 3, "UInt", 0x80, "Ptr", 0, "Ptr")
    if fileHandle = -1 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open file. [Kernel32\CreateFileW, System Error Code: " . A_LastError . "]")
    }

    existingFileTime    := 0
    getTimeSucceeded    := 0
    accessTimePointer   := 0
    creationTimePointer := 0
    modifiedTimePointer := 0

    switch timeType {
        case "Accessed":
            getTimeSucceeded  := DllCall(getFileTimePointer, "Ptr", fileHandle, "Ptr", 0, "Int64*", &existingFileTime, "Ptr", 0, "Int")
            accessTimePointer := utcFileTimeBufferPointer
        case "Created":
            getTimeSucceeded    := DllCall(getFileTimePointer, "Ptr", fileHandle, "Int64*", &existingFileTime, "Ptr", 0, "Ptr", 0, "Int")
            creationTimePointer := utcFileTimeBufferPointer
        case "Modified":
            getTimeSucceeded    := DllCall(getFileTimePointer, "Ptr", fileHandle, "Ptr", 0, "Ptr", 0, "Int64*", &existingFileTime, "Int")
            modifiedTimePointer := utcFileTimeBufferPointer
    }

    if getTimeSucceeded && (existingFileTime // 10000000) = (NumGet(utcFileTimeBufferPointer, "Int64") // 10000000) {
        DllCall(closeHandlePointer, "Ptr", fileHandle)

        LogOperationSkipped(operationTrace)
        return
    }

    setTimeSucceeded := DllCall(setFileTimePointer, "Ptr", fileHandle, "Ptr", creationTimePointer, "Ptr", accessTimePointer, "Ptr", modifiedTimePointer, "Int")
    lastError        := A_LastError
    DllCall(closeHandlePointer, "Ptr", fileHandle)

    if !setTimeSucceeded {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to set file timestamp. [Kernel32\SetFileTime, System Error Code: " . lastError . "]")
    }

    LogOperationCompleted(operationTrace)
}

WaitUntilFileIsModifiedToday(filePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Valid Path]", methodName, A_LineFile, A_LineNumber + 7, Map(
            "Milliseconds Between Mouse Moves", Map("Default", 4000, "Floor", 2000, "Ceiling", 598000),
            "Milliseconds Between File Checks", Map("Default", 2000, "Floor", 1000, "Ceiling", 10000),
            "Milliseconds Between Function Key Presses", Map("Default", 60000, "Floor", 2000, "Ceiling", 898000),
            "Max Wait Minutes", Map("Default", 360, "Floor", 1, "Ceiling", 1438)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath], "Wait Until File is Modified Today")
    overlayValue   := "Wait Until File is Modified Today: " . filePath
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    settings := methodRegistry[methodName]["Settings"]

    millisecondsBetweenMouseMoves         := settings["Milliseconds Between Mouse Moves"]["Value"]
    millisecondsBetweenFileChecks         := settings["Milliseconds Between File Checks"]["Value"]
    millisecondsBetweenFunctionKeyPresses := settings["Milliseconds Between Function Key Presses"]["Value"]
    maxWaitMinutes                        := settings["Max Wait Minutes"]["Value"]

    dateOfToday        := FormatTime(A_Now, "yyyy-MM-dd")
    maxLoops           := (maxWaitMinutes * 60000) // millisecondsBetweenFileChecks
    timeSinceLastMouse := 0
    lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")

    previousMouseCoordinateMode := A_CoordModeMouse
    CoordMode("Mouse", "Screen")

    Loop maxLoops {
        if FileExist(filePath) {
            fileModifiedDate := FileGetTime(filePath, "M")
            fileModifiedDate := FormatTime(fileModifiedDate, "yyyy-MM-dd")

            if dateOfToday = fileModifiedDate {
                break
            }
        }

        Sleep(millisecondsBetweenFileChecks)
        timeSinceLastMouse += millisecondsBetweenFileChecks

        if timeSinceLastMouse >= millisecondsBetweenMouseMoves {
            screenWidth  := A_ScreenWidth
            screenHeight := A_ScreenHeight

            direction := Random(1, 4)
            deltaX    := 0
            deltaY    := 0

            MouseGetPos(&mouseX, &mouseY)
            if direction = 1 && mouseX >= screenWidth - 1 {
                direction := 2
            } else if direction = 2 && mouseX <= 0 {
                direction := 1
            } else if direction = 3 && mouseY >= screenHeight - 1 {
                direction := 4
            } else if direction = 4 && mouseY <= 0 {
                direction := 3
            }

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

            timeSinceLastMouse := 0
        }

        if DllCall("Kernel32\GetTickCount64", "UInt64") - lastFunctionKeyPressTickCount >= millisecondsBetweenFunctionKeyPresses {
            functionKeyNumber := Random(13, 24)
            Send("{F" . functionKeyNumber . "}")
            lastFunctionKeyPressTickCount := DllCall("Kernel32\GetTickCount64", "UInt64")
        }
    }

    CoordMode("Mouse", previousMouseCoordinateMode)

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Core Methods                 ;
; **************************** ;

TelemetryTimestamp(telemetrySamplingWindowInMilliseconds) {
    DllCall("QueryPerformanceCounter", "Int64*", &qpcEarliestValue := 0)
    DllCall("QueryPerformanceFrequency", "Int64*", &queryPerformanceCounterFrequency := 0, "Int")
    timingBuffer     := Buffer(24, 0)
    systemTimeBuffer := Buffer(16, 0)
    qpcPrePointer    := timingBuffer.Ptr
    fileTimePointer  := timingBuffer.Ptr + 8
    qpcPostPointer   := timingBuffer.Ptr + 16
    pairedReadings   := []
    qpcDurationTicks := (queryPerformanceCounterFrequency * telemetrySamplingWindowInMilliseconds // 1000)

    currentThreadHandle              := DllCall("GetCurrentThread", "Ptr")
    originalAutoHotkeyThreadPriority := DllCall("GetThreadPriority", "Ptr", currentThreadHandle, "Int")

    if originalAutoHotkeyThreadPriority = 0 {
        DllCall("SetThreadPriority", "Ptr", currentThreadHandle, "Int", 2) ; Change to Highest.
    }

    qpcLoopIterationValue := qpcEarliestValue
    qpcLoopStopValue      := qpcLoopIterationValue + qpcDurationTicks
    while qpcLoopIterationValue < qpcLoopStopValue {
        tickCountPre := DllCall("GetTickCount64", "UInt64")
        DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
        DllCall("GetSystemTimePreciseAsFileTime", "Ptr", fileTimePointer)
        DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)
        pairedReadings.Push([tickCountPre, NumGet(qpcPrePointer, "Int64"), NumGet(fileTimePointer, "UInt64"), qpcLoopIterationValue := NumGet(qpcPostPointer, "Int64"), DllCall("GetTickCount64", "UInt64")])
    }

    if originalAutoHotkeyThreadPriority = 0 {
        DllCall("SetThreadPriority", "Ptr", currentThreadHandle, "Int", 0) ; Change to Normal.
    }

    result := Map(
        "Duration in Milliseconds", telemetrySamplingWindowInMilliseconds,
        "Number of Readings", pairedReadings.Length,
        "QPC Earliest Reading", qpcEarliestValue,
        "QPC Latest Reading", pairedReadings[-1][4]
    )

    structuredPairedReadings := []
    for pairedReading in pairedReadings {
        structuredPairedReading := Map(
            "Tick Count Pre",                 pairedReading[1],
            "Query Performance Counter Pre",  pairedReading[2],
            "Timestamp",                      pairedReading[3],
            "Query Performance Counter Post", pairedReading[4],
            "Tick Count Post",                pairedReading[5]
        )

        structuredPairedReading["Query Performance Counter Delta"] := structuredPairedReading["Query Performance Counter Post"] - structuredPairedReading["Query Performance Counter Pre"]
        structuredPairedReading["Tick Count Delta"]                := structuredPairedReading["Tick Count Post"] - structuredPairedReading["Tick Count Pre"]

        structuredPairedReadings.Push(structuredPairedReading)
    }

    bestPairedReading := unset
    for structuredPairedReading in structuredPairedReadings {
        if structuredPairedReading["Tick Count Delta"] = 0 {
            continue
        }

        if !IsSet(bestPairedReading) {
            bestPairedReading := structuredPairedReading
        } else {
            if bestPairedReading["Query Performance Counter Delta"] > structuredPairedReading["Query Performance Counter Delta"] {
                bestPairedReading := structuredPairedReading
            }
        }
    }

    if !IsSet(bestPairedReading) {
        bestPairedReading := structuredPairedReadings[1]

        for structuredPairedReading in structuredPairedReadings {
            if bestPairedReading["Query Performance Counter Delta"] > structuredPairedReading["Query Performance Counter Delta"] {
                bestPairedReading := structuredPairedReading
            }
        }
    }

    NumPut("UInt64", bestPairedReading["Timestamp"], fileTimePointer)
    DllCall("FileTimeToSystemTime", "Ptr", fileTimePointer, "Ptr", systemTimeBuffer.Ptr)

    year        := NumGet(systemTimeBuffer,  0, "UShort")
    month       := NumGet(systemTimeBuffer,  2, "UShort")
    day         := NumGet(systemTimeBuffer,  6, "UShort")
    hour        := NumGet(systemTimeBuffer,  8, "UShort")
    minute      := NumGet(systemTimeBuffer, 10, "UShort")
    second      := NumGet(systemTimeBuffer, 12, "UShort")
    millisecond := NumGet(systemTimeBuffer, 14, "UShort")

    ticksWithinSecond := Mod(bestPairedReading["Timestamp"], 10000000)
    microsecond       := ticksWithinSecond // 10

    result["Tick Count"]              := bestPairedReading["Tick Count Post"]
    result["Tick Count Pre"]          := bestPairedReading["Tick Count Pre"]
    result["QPC Pre Timestamp"]       := bestPairedReading["Query Performance Counter Pre"]
    result["QPC Post Timestamp"]      := bestPairedReading["Query Performance Counter Post"]
    result["QPC Pre-Post Delta"]      := bestPairedReading["Query Performance Counter Delta"]
    result["QPC Midpoint Timestamp"]  := result["QPC Pre Timestamp"] + (result["QPC Pre-Post Delta"] // 2)
    result["UTC Timestamp File Time"] := bestPairedReading["Timestamp"]
    result["UTC Timestamp Integer"]   := Format("{:04}{:02}{:02}{:02}{:02}{:02}{:03}", year, month, day, hour, minute, second, millisecond) + 0
    result["UTC Timestamp Precise"]   := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}.{:06}", year, month, day, hour, minute, second, microsecond)

    return result
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

AdjustTimestampByTimeAmount(isoTimestamp, timeUnit, time) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        timeUnitWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}"', "Days", "Hours", "Minutes", "Seconds", "Milliseconds", "Microseconds")
        RegisterMethod("isoTimestamp As String [Constraint: ISO Date Time], timeUnit As String [Whitelist: " . timeUnitWhitelist . "], time as Integer", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [isoTimestamp, timeUnit, time])

    subseconds         := ""
    isoTimestampLength := StrLen(isoTimestamp)

    if isoTimestampLength = 26 {
        subseconds   := SubStr(isoTimestamp, -7)
        isoTimestamp := SubStr(isoTimestamp, 1, -7)
    } else if isoTimestampLength = 23 {
        subseconds   := SubStr(isoTimestamp, -4)
        isoTimestamp := SubStr(isoTimestamp, 1, -4)
    }

    if timeUnit = "Milliseconds" || timeUnit = "Microseconds" {
        inputPrecision := 0
        if StrLen(subseconds) = 7 {
            inputPrecision := 6
        } else if StrLen(subseconds) = 4 {
            inputPrecision := 3
        }

        adjustmentPrecision := 3
        if timeUnit = "Microseconds" {
            adjustmentPrecision := 6
        }
        precision := Max(inputPrecision, adjustmentPrecision)

        if timeUnit = "Milliseconds" {
            wholeSecondsToAdd := time // 1000
            remainderUnits := Mod(time, 1000) * 1000
        } else {
            wholeSecondsToAdd := time // 1000000
            remainderUnits := Mod(time, 1000000)
        }

        if remainderUnits < 0 {
            remainderUnits += 1000000
            wholeSecondsToAdd -= 1
        }

        currentUnits := 0
        if subseconds != "" {
            currentUnits := SubStr(subseconds, 2) + 0
            if inputPrecision = 3 {
                currentUnits *= 1000
            }
        }

        totalUnits := currentUnits + remainderUnits
        carrySeconds := totalUnits // 1000000
        remainingUnits := Mod(totalUnits, 1000000)
        if remainingUnits < 0 {
            remainingUnits += 1000000
            carrySeconds -= 1
        }

        wholeSecondsToAdd += carrySeconds

        subseconds := "." . SubStr(Format("{:06}", remainingUnits), 1, precision)

        time     := wholeSecondsToAdd
        timeUnit := "Seconds"
    }

    adjustedIsoDateTime := DateAdd(RegExReplace(isoTimestamp, "\D"), time, timeUnit)

    if adjustedIsoDateTime = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Resulting timestamp is outside the supported range of 1601-01-01 00:00:00 through 30827-12-31 23:59:59.")
    }

    if (adjustedIsoDateTime + 0) > 99991231235959 {
        LogOperationFailed(operationTrace, A_LineNumber, "Resulting timestamp is higher than 9999-12-31 23:59:59.")
    }

    adjustedIsoDateTime := FormatTime(adjustedIsoDateTime, "yyyy-MM-dd HH:mm:ss") . subseconds

    return adjustedIsoDateTime
}

ConvertFileTimeToUtcTimestamp(fileTime, precision) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        precisionWhitelist := Format('"{1}", "{2}", "{3}"', "Seconds", "Milliseconds", "Microseconds")
        RegisterMethod("fileTime As Integer, precision As String [Whitelist: " . precisionWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [fileTime, precision])

    static systemTimeBuffer := Buffer(16)

    if fileTime > 2650467743999999990 {
        LogOperationFailed(operationTrace, A_LineNumber, "File time exceeds the maximum supported date of 9999-12-31 23:59:59.999999.")
    }

    convertedSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Int64*", fileTime, "Ptr", systemTimeBuffer.Ptr, "Int")
    if !convertedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert a file time to system time format. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
    }

    year   := NumGet(systemTimeBuffer, 0,  "UShort")
    month  := NumGet(systemTimeBuffer, 2,  "UShort")
    day    := NumGet(systemTimeBuffer, 6,  "UShort")
    hour   := NumGet(systemTimeBuffer, 8,  "UShort")
    minute := NumGet(systemTimeBuffer, 10, "UShort")
    second := NumGet(systemTimeBuffer, 12, "UShort")

    utcTimestamp := ""
    switch precision {
        case "Seconds":
            utcTimestamp := Format("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}", year, month, day, hour, minute, second)
        case "Milliseconds":
            milliseconds := NumGet(systemTimeBuffer, 14, "UShort")
            utcTimestamp := Format("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}.{:03d}", year, month, day, hour, minute, second, milliseconds)
        case "Microseconds":
            microseconds := Mod(fileTime, 10000000) // 10
            utcTimestamp := Format("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}.{:06d}", year, month, day, hour, minute, second, microseconds)
    }

    return utcTimestamp
}

ConvertIntegerToUtcTimestamp(integerValue) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("integerValue As Integer [Constraint: Integer UTC Timestamp]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [integerValue])

    integerValueText := integerValue . ""

    year   := SubStr(integerValueText,  1, 4)
    month  := SubStr(integerValueText,  5, 2)
    day    := SubStr(integerValueText,  7, 2)
    hour   := SubStr(integerValueText,  9, 2)
    minute := SubStr(integerValueText, 11, 2)
    second := SubStr(integerValueText, 13, 2)

    if integerValue >= 16010101000000000 {
        milliseconds := SubStr(integerValueText, 15, 3)
        utcTimestamp := year . "-" . month . "-" . day . " " . hour . ":" . minute . ":" . second . "." . milliseconds
    } else {
        utcTimestamp := year . "-" . month . "-" . day . " " . hour . ":" . minute . ":" . second
    }

    return utcTimestamp
}

ConvertLocalTimestampToUtcTimestampUsingTimeZoneKey(localTimestamp, timeZoneKeyName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("localTimestamp As String [Constraint: ISO Date Time], timeZoneKeyName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [localTimestamp, timeZoneKeyName])

    localTimestampLength := StrLen(localTimestamp)

    year   := SubStr(localTimestamp,  1, 4) + 0
    month  := SubStr(localTimestamp,  6, 2) + 0
    day    := SubStr(localTimestamp,  9, 2) + 0
    hour   := SubStr(localTimestamp, 12, 2) + 0
    minute := SubStr(localTimestamp, 15, 2) + 0
    second := SubStr(localTimestamp, 18, 2) + 0

    static localSystemTimeBuffer := Buffer(16, 0)
    NumPut("UShort", year, "UShort", month, "UShort", 0, "UShort", day, "UShort", hour, "UShort", minute, "UShort", second, "UShort", 0, localSystemTimeBuffer)

    static DYNAMIC_TIME_ZONE_INFORMATION_SIZE    := 432
    static DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET := 428
    static TIME_ZONE_KEY_NAME_OFFSET             := 172

    static timezoneCache := Map()
    if !timezoneCache.Has(timeZoneKeyName) {
        preparedBuffer := Buffer(DYNAMIC_TIME_ZONE_INFORMATION_SIZE, 0)
        StrPut(timeZoneKeyName, preparedBuffer.Ptr + TIME_ZONE_KEY_NAME_OFFSET, 128, "UTF-16")
        NumPut("UChar", 0, preparedBuffer, DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET)
        timezoneCache[timeZoneKeyName] := preparedBuffer
    }
    dynamicTimeZoneInformationBuffer := timezoneCache[timeZoneKeyName]

    static utcSystemTimeBuffer := Buffer(16)

    convertedLocalTimeToUtcSuccessfully := DllCall("Kernel32\TzSpecificLocalTimeToSystemTimeEx", "Ptr", dynamicTimeZoneInformationBuffer.Ptr, "Ptr", localSystemTimeBuffer.Ptr, "Ptr", utcSystemTimeBuffer.Ptr, "Int")
    if !convertedLocalTimeToUtcSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert local timestamp to UTC. [Kernel32\TzSpecificLocalTimeToSystemTimeEx, System Error Code: " A_LastError "]")
    }

    year   := NumGet(utcSystemTimeBuffer, 0,  "UShort")
    month  := NumGet(utcSystemTimeBuffer, 2,  "UShort")
    day    := NumGet(utcSystemTimeBuffer, 6,  "UShort")
    hour   := NumGet(utcSystemTimeBuffer, 8,  "UShort")
    minute := NumGet(utcSystemTimeBuffer, 10, "UShort")
    second := NumGet(utcSystemTimeBuffer, 12, "UShort")

    utcTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)
    if localTimestampLength > 19 {
        utcTimestamp .= SubStr(localTimestamp, 20)
    }

    return utcTimestamp
}

ConvertUnixTimeToUtcTimestampOld(unixSeconds) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("unixSeconds As Integer", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [unixSeconds])

    if unixSeconds < -11644473600 {
        LogOperationFailed(operationTrace, A_LineNumber, "Unix Seconds predates 1601-01-01 UTC and cannot be represented as FILETIME: " . unixSeconds)
    }

    fileTimeTicks := (unixSeconds + 11644473600) * 10000000

    static fileTimeBuffer := Buffer(8, 0)
    NumPut("UInt64", fileTimeTicks, fileTimeBuffer)

    static systemTimeBuffer := Buffer(16, 0)
    convertedSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Ptr", fileTimeBuffer.Ptr, "Ptr", systemTimeBuffer.Ptr, "Int")
    if !convertedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert a file time to system time format. [Kernel32\FileTimeToSystemTime" . ", System Error Code: " . A_LastError . "]")
    }

    year   := NumGet(systemTimeBuffer,  0, "UShort")
    month  := NumGet(systemTimeBuffer,  2, "UShort")
    day    := NumGet(systemTimeBuffer,  6, "UShort")
    hour   := NumGet(systemTimeBuffer,  8, "UShort")
    minute := NumGet(systemTimeBuffer, 10, "UShort")
    second := NumGet(systemTimeBuffer, 12, "UShort")

    utcTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)

    return utcTimestamp
}

ConvertUnixTimeToUtcTimestamp(unixSeconds) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("unixSeconds As Integer [Constraint: Unix Seconds]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [unixSeconds])

    fileTimeTicks := (unixSeconds + 11644473600) * 10000000

    static systemTimeBuffer := Buffer(16)
    convertedSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "UInt64*", fileTimeTicks, "Ptr", systemTimeBuffer.Ptr, "Int")
    if !convertedSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert a file time to system time format. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
    }

    year   := NumGet(systemTimeBuffer,  0, "UShort")
    month  := NumGet(systemTimeBuffer,  2, "UShort")
    day    := NumGet(systemTimeBuffer,  6, "UShort")
    hour   := NumGet(systemTimeBuffer,  8, "UShort")
    minute := NumGet(systemTimeBuffer, 10, "UShort")
    second := NumGet(systemTimeBuffer, 12, "UShort")

    utcTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)

    return utcTimestamp
}

ConvertUtcTimestampToInteger(utcTimestamp) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("utcTimestamp As String [Constraint: ISO Date Time]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [utcTimestamp])

    utcTimestampLength := StrLen(utcTimestamp)
    if utcTimestampLength = 26 {
        utcTimestamp := SubStr(utcTimestamp, 1, -3)
    }

    utcTimestampInteger := RegExReplace(utcTimestamp, "\D") + 0

    return utcTimestampInteger
}

ConvertUtcTimestampToLocalTimestampUsingTimeZoneKeyOld(utcTimestamp, timeZoneKeyName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("utcTimestamp As String [Constraint: ISO Date Time], timeZoneKeyName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [utcTimestamp, timeZoneKeyName])

    utcTimestampLength := StrLen(utcTimestamp)
    if utcTimestampLength = 26 {
        utcTimestamp := SubStr(utcTimestamp, 1, -3)
    }

    utcTimestamp       := RegExReplace(utcTimestamp, "\D")
    utcTimestampLength := StrLen(utcTimestamp)

    year   := SubStr(utcTimestamp,  1, 4) + 0
    month  := SubStr(utcTimestamp,  5, 2) + 0
    day    := SubStr(utcTimestamp,  7, 2) + 0
    hour   := SubStr(utcTimestamp,  9, 2) + 0
    minute := SubStr(utcTimestamp, 11, 2) + 0
    second := SubStr(utcTimestamp, 13, 2) + 0

    milliseconds := unset
    if utcTimestampLength = 17 {
        milliseconds := SubStr(utcTimestamp, 15) + 0
    } else {
        milliseconds := 0
    }

    utcSystemTimeBuffer := Buffer(16, 0)
    NumPut("UShort", year, utcSystemTimeBuffer, 0)
    NumPut("UShort", month, utcSystemTimeBuffer, 2)
    NumPut("UShort", day, utcSystemTimeBuffer, 6)
    NumPut("UShort", hour, utcSystemTimeBuffer, 8)
    NumPut("UShort", minute, utcSystemTimeBuffer, 10)
    NumPut("UShort", second, utcSystemTimeBuffer, 12)
    NumPut("UShort", milliseconds, utcSystemTimeBuffer, 14)

    static DYNAMIC_TIME_ZONE_INFORMATION_SIZE        := 432
    static DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET     := 428
    static TIME_ZONE_KEY_NAME_OFFSET                 := 172

    static timezoneCache := Map()
    if !timezoneCache.Has(timeZoneKeyName) {
        preparedBuffer := Buffer(DYNAMIC_TIME_ZONE_INFORMATION_SIZE, 0)

        StrPut(timeZoneKeyName, preparedBuffer.Ptr + TIME_ZONE_KEY_NAME_OFFSET, 128, "UTF-16")
        NumPut("UChar", 0, preparedBuffer, DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET)

        timezoneCache[timeZoneKeyName] := preparedBuffer
    }

    dynamicTimeZoneInformationBuffer := timezoneCache[timeZoneKeyName]

    static localSystemTimeBuffer := Buffer(16, 0)

    convertedUtcToLocalSuccessfully := DllCall("Kernel32\SystemTimeToTzSpecificLocalTimeEx", "Ptr", dynamicTimeZoneInformationBuffer.Ptr, "Ptr", utcSystemTimeBuffer.Ptr, "Ptr", localSystemTimeBuffer.Ptr, "Int")
    if !convertedUtcToLocalSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert UTC timestamp to local timestamp. [Kernel32\SystemTimeToTzSpecificLocalTimeEx, System Error Code: " A_LastError "]")
    }

    year         := NumGet(localSystemTimeBuffer, 0,  "UShort")
    month        := NumGet(localSystemTimeBuffer, 2,  "UShort")
    day          := NumGet(localSystemTimeBuffer, 6,  "UShort")
    hour         := NumGet(localSystemTimeBuffer, 8,  "UShort")
    minute       := NumGet(localSystemTimeBuffer, 10, "UShort")
    second       := NumGet(localSystemTimeBuffer, 12, "UShort")
    milliseconds := NumGet(localSystemTimeBuffer, 14, "UShort")

    localTimestamp := unset
    if utcTimestampLength = 17 {
        localTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}.{:03}", year, month, day, hour, minute, second, milliseconds)
    } else {
        localTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)
    }

    return localTimestamp
}

ConvertUtcTimestampToLocalTimestampUsingTimeZoneKey(utcTimestamp, timeZoneKeyName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("utcTimestamp As String [Constraint: ISO Date Time], timeZoneKeyName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [utcTimestamp, timeZoneKeyName])

    utcTimestampLength := StrLen(utcTimestamp)

    year   := SubStr(utcTimestamp,  1, 4) + 0
    month  := SubStr(utcTimestamp,  6, 2) + 0
    day    := SubStr(utcTimestamp,  9, 2) + 0
    hour   := SubStr(utcTimestamp, 12, 2) + 0
    minute := SubStr(utcTimestamp, 15, 2) + 0
    second := SubStr(utcTimestamp, 18, 2) + 0

    static utcSystemTimeBuffer := Buffer(16, 0)
    NumPut("UShort", year, "UShort", month, "UShort", 0, "UShort", day, "UShort", hour, "UShort", minute, "UShort", second, "UShort", 0, utcSystemTimeBuffer)

    static DYNAMIC_TIME_ZONE_INFORMATION_SIZE    := 432
    static DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET := 428
    static TIME_ZONE_KEY_NAME_OFFSET             := 172

    static timezoneCache := Map()
    if !timezoneCache.Has(timeZoneKeyName) {
        preparedBuffer := Buffer(DYNAMIC_TIME_ZONE_INFORMATION_SIZE, 0)
        StrPut(timeZoneKeyName, preparedBuffer.Ptr + TIME_ZONE_KEY_NAME_OFFSET, 128, "UTF-16")
        NumPut("UChar", 0, preparedBuffer, DYNAMIC_DAYLIGHT_TIME_DISABLED_OFFSET)
        timezoneCache[timeZoneKeyName] := preparedBuffer
    }
    dynamicTimeZoneInformationBuffer := timezoneCache[timeZoneKeyName]

    static localSystemTimeBuffer := Buffer(16)

    convertedUtcToLocalSuccessfully := DllCall("Kernel32\SystemTimeToTzSpecificLocalTimeEx", "Ptr", dynamicTimeZoneInformationBuffer.Ptr, "Ptr", utcSystemTimeBuffer.Ptr, "Ptr", localSystemTimeBuffer.Ptr, "Int")
    if !convertedUtcToLocalSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert UTC timestamp to local timestamp. [Kernel32\SystemTimeToTzSpecificLocalTimeEx, System Error Code: " A_LastError "]")
    }

    year   := NumGet(localSystemTimeBuffer, 0,  "UShort")
    month  := NumGet(localSystemTimeBuffer, 2,  "UShort")
    day    := NumGet(localSystemTimeBuffer, 6,  "UShort")
    hour   := NumGet(localSystemTimeBuffer, 8,  "UShort")
    minute := NumGet(localSystemTimeBuffer, 10, "UShort")
    second := NumGet(localSystemTimeBuffer, 12, "UShort")

    localTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)
    if utcTimestampLength > 19 {
        localTimestamp .= SubStr(utcTimestamp, 20)
    }

    return localTimestamp
}

ExtractTrailingDateAsIso(inputValue, dateOrder) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        dateOrderWhitelist := Format('"{1}", "{2}", "{3}"', "Day-Month-Year", "Month-Day-Year", "Year-Month-Day")
        RegisterMethod("inputValue As String, dateOrder As String [Whitelist: " . dateOrderWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [inputValue, dateOrder])

    static separatedDatePatterns := Map(
        "Day-Month-Year", "s).*(?<!\d)(?<Day>0[1-9]|[12]\d|3[01])(?<Separator>[-./ ])(?<Month>0[1-9]|1[0-2])\k<Separator>(?<Year>(?:19|20)\d{2})",
        "Month-Day-Year", "s).*(?<!\d)(?<Month>0[1-9]|1[0-2])(?<Separator>[-./ ])(?<Day>0[1-9]|[12]\d|3[01])\k<Separator>(?<Year>(?:19|20)\d{2})",
        "Year-Month-Day", "s).*(?<!\d)(?<Year>(?:19|20)\d{2})(?<Separator>[-./ ])(?<Month>0[1-9]|1[0-2])\k<Separator>(?<Day>0[1-9]|[12]\d|3[01])"
    )
    static compactDatePatterns := Map(
        "Day-Month-Year", "s).*(?<!\d)(?<Day>0[1-9]|[12]\d|3[01])(?<Month>0[1-9]|1[0-2])(?<Year>(?:19|20)\d{2})",
        "Month-Day-Year", "s).*(?<!\d)(?<Month>0[1-9]|1[0-2])(?<Day>0[1-9]|[12]\d|3[01])(?<Year>(?:19|20)\d{2})",
        "Year-Month-Day", "s).*(?<!\d)(?<Year>(?:19|20)\d{2})(?<Month>0[1-9]|1[0-2])(?<Day>0[1-9]|[12]\d|3[01])"
    )

    isoDate := ""

    if RegExMatch(inputValue, separatedDatePatterns[dateOrder], &matchObject) || RegExMatch(inputValue, compactDatePatterns[dateOrder], &matchObject) {
        isoDate := matchObject["Year"] . "-" . matchObject["Month"] . "-" . matchObject["Day"]
    }

    extractionResults := Map(
        "Input Value", inputValue,
        "Date Order",  dateOrder,
        "Success",     false
    )

    if isoDate != "" {
        extractionResults["Extracted Date"] := isoDate

        validation := ValidateDataUsingConstraint(isoDate, "String", "ISO Date")
        if validation != "" {
            extractionResults["Validation"] := validation
        } else {
            extractionResults["Success"] := true
        }
    }

    return extractionResults
}

GetDirectoryTimeAsTimestamp(directoryPath, timeType := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        timeTypeWhitelist := Format('"{1}", "{2}", "{3}"', "Accessed", "Created", "Modified")
        RegisterMethod("directoryPath As String [Constraint: Directory], timeType As String [Optional] [Whitelist: " . timeTypeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath, timeType])

    static fileAttributeDataBuffer := Buffer(36)
    static systemTimeBuffer        := Buffer(16)
    static getFileExInfoStandard   := 0
    static timeTypeOffsetMap       := Map("Created", 4, "Accessed", 12, "Modified", 20)

    retrievedDirectoryAttributesSuccessfully := DllCall("Kernel32\GetFileAttributesExW", "WStr", directoryPath, "Int", getFileExInfoStandard, "Ptr", fileAttributeDataBuffer.Ptr, "Int")
    if !retrievedDirectoryAttributesSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve directory attributes and timestamps. [Kernel32\GetFileAttributesExW, System Error Code: " . A_LastError . "]")
    }

    if timeType = "" {
        directoryTimesAsUtcMap := Map()
        for currentTimeTypeName, currentByteOffset in timeTypeOffsetMap {
            convertedFileTimeToSystemTimeSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Ptr", fileAttributeDataBuffer.Ptr + currentByteOffset, "Ptr", systemTimeBuffer.Ptr, "Int")
            if !convertedFileTimeToSystemTimeSuccessfully {
                LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert file time to system time. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
            }

            year   := NumGet(systemTimeBuffer, 0, "UShort")
            month  := NumGet(systemTimeBuffer, 2, "UShort")
            day    := NumGet(systemTimeBuffer, 6, "UShort")
            hour   := NumGet(systemTimeBuffer, 8, "UShort")
            minute := NumGet(systemTimeBuffer, 10, "UShort")
            second := NumGet(systemTimeBuffer, 12, "UShort")

            directoryTimesAsUtcMap[currentTimeTypeName] := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)
        }

        return directoryTimesAsUtcMap
    }

    fileTimeByteOffset := timeTypeOffsetMap[timeType]

    convertedFileTimeToSystemTimeSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Ptr", fileAttributeDataBuffer.Ptr + fileTimeByteOffset, "Ptr", systemTimeBuffer.Ptr, "Int")
    if !convertedFileTimeToSystemTimeSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert file time to system time. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
    }

    year   := NumGet(systemTimeBuffer, 0, "UShort")
    month  := NumGet(systemTimeBuffer, 2, "UShort")
    day    := NumGet(systemTimeBuffer, 6, "UShort")
    hour   := NumGet(systemTimeBuffer, 8, "UShort")
    minute := NumGet(systemTimeBuffer, 10, "UShort")
    second := NumGet(systemTimeBuffer, 12, "UShort")

    utcTimestamp := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)

    return utcTimestamp
}

GetFileTimeAsTimestamp(filePath, timeType := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        timeTypeWhitelist := Format('"{1}", "{2}", "{3}"', "Accessed", "Created", "Modified")
        RegisterMethod("filePath As String [Constraint: Path], timeType As String [Optional] [Whitelist: " . timeTypeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, timeType])

    static fileAttributeDataBuffer := Buffer(36)
    static systemTimeBuffer        := Buffer(16)
    static getFileExInfoStandard   := 0
    static timeTypeOffsetMap       := Map("Created", 4, "Accessed", 12, "Modified", 20)

    retrievedFileAttributesSuccessfully := DllCall("Kernel32\GetFileAttributesExW", "WStr", filePath, "Int", getFileExInfoStandard, "Ptr", fileAttributeDataBuffer.Ptr, "Int")
    if !retrievedFileAttributesSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to retrieve file attributes and timestamps. [Kernel32\GetFileAttributesExW, System Error Code: " . A_LastError . "]")
    }

    if timeType = "" {
        fileTimesAsUtcMap := Map()
        for currentTimeTypeName, currentByteOffset in timeTypeOffsetMap {
            convertedFileTimeToSystemTimeSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Ptr", fileAttributeDataBuffer.Ptr + currentByteOffset, "Ptr", systemTimeBuffer.Ptr, "Int")
            if !convertedFileTimeToSystemTimeSuccessfully {
                LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert file time to system time. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
            }

            year   := NumGet(systemTimeBuffer, 0, "UShort")
            month  := NumGet(systemTimeBuffer, 2, "UShort")
            day    := NumGet(systemTimeBuffer, 6, "UShort")
            hour   := NumGet(systemTimeBuffer, 8, "UShort")
            minute := NumGet(systemTimeBuffer, 10, "UShort")
            second := NumGet(systemTimeBuffer, 12, "UShort")

            fileTimesAsUtcMap[currentTimeTypeName] := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)
        }

        return fileTimesAsUtcMap
    }

    fileTimeByteOffset := timeTypeOffsetMap[timeType]

    convertedFileTimeToSystemTimeSuccessfully := DllCall("Kernel32\FileTimeToSystemTime", "Ptr", fileAttributeDataBuffer.Ptr + fileTimeByteOffset, "Ptr", systemTimeBuffer.Ptr, "Int")
    if !convertedFileTimeToSystemTimeSuccessfully {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to convert file time to system time. [Kernel32\FileTimeToSystemTime, System Error Code: " . A_LastError . "]")
    }

    year   := NumGet(systemTimeBuffer, 0, "UShort")
    month  := NumGet(systemTimeBuffer, 2, "UShort")
    day    := NumGet(systemTimeBuffer, 6, "UShort")
    hour   := NumGet(systemTimeBuffer, 8, "UShort")
    minute := NumGet(systemTimeBuffer, 10, "UShort")
    second := NumGet(systemTimeBuffer, 12, "UShort")

    fileTimeAsUtc := Format("{:04}-{:02}-{:02} {:02}:{:02}:{:02}", year, month, day, hour, minute, second)

    return fileTimeAsUtc
}