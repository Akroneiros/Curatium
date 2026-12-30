#Requires AutoHotkey v2.0
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include Image Library.ahk
#Include Logging Library.ahk

CleanOfficeLocksInDirectory(directoryPath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Directory]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Clean Office Locks in Directory")
    overlayValue   := "Clean Office Locks in Directory (" . directoryPath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    deletedCount     := 0
    filesInDirectory := GetFilesFromDirectory(directoryPath, "~$*")

    if filesInDirectory.Length = 0 {
        LogOperationSkipped(operationTrace)
        return
    }

    for filePath in filesInDirectory {
        try {
            size := FileGetSize(filePath)

            if size >= 0 && size <= 8192 {
                FileDelete(filePath)
                deletedCount++
                operationTrace["Context"] := "Office lock files deleted: " . deletedCount
            }
        } catch {
            continue
        }
    }

    LogOperationCompleted(operationTrace)
}

CombineCsvFilesFromPaths(paths, savePath, encoding, mode) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        encodingWhitelist := Format('"{1}", "{2}", "{3}"', "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM")
        modeWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Append", "Append Break", "Create", "Overwrite")
        RegisterMethod("paths As Array [Constraint: String Element], savePath As String [Constraint: Valid Path], encoding As String [Whitelist: " . encodingWhitelist . "], mode As String [Whitelist: " . modeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [paths, savePath, encoding, mode], "Combine CSV Files from Paths")
    operationTrace := LogOperationStart(operationTrace)

    headerRow := unset
    dataRows  := []

    for index, csvFilePath in paths {
        validation := ValidateDataUsingConstraint(csvFilePath, "String", "Path")
        if validation != "" {
            LogOperationFailed(operationTrace, A_LineNumber, "CSV file in array index " . index . " has an invalid path.")
        }

        csvContent := ReadFile(csvFilePath)
        if csvContent = "" {
            LogOperationFailed(operationTrace, A_LineNumber, "CSV file in array index " . index . " is empty.")
        }

        lineParts := StrSplit(csvContent, "`n", "`r")
        if lineParts.Length < 2 {
            LogOperationFailed(operationTrace, A_LineNumber, "CSV file in array index " . index . " only contains one row.")
        }

        if index = 1 {
            headerRow := lineParts[1]
            dataRows.Push(headerRow)
        } else {
            if headerRow != lineParts[1] {
                LogOperationFailed(operationTrace, A_LineNumber, "CSV file in array index " . index . " has a header row that isn't identical to the first CSV file.")
            }
        }

        for indexRow, row in lineParts {
            if indexRow = 1 {
                continue
            }

            dataRows.Push(row)
        }
    }

    combinedCsvContent := ConvertArrayToLineSeparatedString(dataRows)

    WriteTextToFile(combinedCsvContent, savePath, encoding, mode)

    LogOperationCompleted(operationTrace)
}

CopyFileToTarget(filePath, targetDirectory, findValue := "", replaceValue := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], targetDirectory As String [Constraint: Directory], findValue As String [Optional], replaceValue As String [Optional]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, targetDirectory, findValue, replaceValue], "Copy File to Target")
    overlayValue   := "Copy File to Target (" . filePath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    sourceFilename := GetPathComponents(filePath)["Filename"]

    if (findValue = "" && replaceValue != "") || (findValue != "" && replaceValue = "") {
        LogOperationFailed(operationTrace, A_LineNumber, "Both findValue and replaceValue must be provided together, or both omitted.")
    }

    targetPath := targetDirectory . sourceFilename
    if findValue != "" && replaceValue != "" {
        targetPath := targetDirectory . StrReplace(sourceFilename, findValue, replaceValue)
    }

    if FileExist(targetPath) {
        LogOperationSkipped(operationTrace)
        return
    }

    try {
        FileCopy(filePath, targetPath)
    } catch as copyError {
        LogOperationFailed(operationTrace, copyError.Line, copyError.Message)
    }

    if !FileExist(targetPath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Copy did not produce target.")
    }

    LogOperationCompleted(operationTrace)
}

DeleteFile(filePath) {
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
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath], "Delete File")
    overlayValue   := "Delete File (" . filePath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    try {
        FileDelete(filePath)
    } catch as fileDeleteFailedError {
        LogOperationFailed(operationTrace, fileDeleteFailedError.Line, fileDeleteFailedError.Message)
    }

    LogOperationCompleted(operationTrace)
}

EnsureDirectoryExists(directoryPath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Valid Directory]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Ensure Directory Exists")
    overlayValue   := "Ensure Directory Exists (" . directoryPath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    if DirExist(directoryPath) {
        LogOperationSkipped(operationTrace)
        return
    }

    try {
        DirCreate(directoryPath)
    } catch as directoryError {
        LogOperationFailed(operationTrace, directoryError.Line, directoryError.Message)
    }

    LogOperationCompleted(operationTrace)
}

MoveFileToDirectory(filePath, directoryPath, overwrite := false) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], directoryPath As String [Constraint: Directory], overwrite As Integer [Optional: false] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, directoryPath, overwrite], "Move File to Directory")
    overlayValue   := "Move File to Directory (" . filePath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    filename   := GetPathComponents(filePath)["Filename"]
    targetPath := directoryPath . filename

    if !DirExist(directoryPath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Destination directory (" . directoryPath . ") does not exist.")
    }

    if !overwrite {
        if !FileExist(targetPath) || InStr(FileExist(targetPath), "D") {
            try {
                FileMove(filePath, targetPath, overwrite)
            } catch as moveError {
                LogOperationFailed(operationTrace, moveError.Line, moveError.Message)
            }

            LogOperationCompleted(operationTrace)
        } else {
            LogOperationSkipped(operationTrace)
        }
    } else {
        if filePath = targetPath {
            LogOperationSkipped(operationTrace)
        } else {
            try {
                FileMove(filePath, targetPath, overwrite)
            } catch as moveError {
                LogOperationFailed(operationTrace, moveError.Line, moveError.Message)
            }

            LogOperationCompleted(operationTrace)
        }
    }
}

ReadFileOnHashMatch(filePath, expectedHash) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], expectedHash As String [Constraint: SHA-256]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, expectedHash], "Read File on Hash Match")
    overlayValue   := "Read File on Hash Match (" . filePath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    fileHash := GetFileHash(filePath, "SHA-256")
    if fileHash != expectedHash {
        LogOperationFailed(operationTrace, A_LineNumber, "Expected hash does not match file hash. Got " . fileHash . ".")
    }

    fileContents := ReadFile(filePath)

    LogOperationCompleted(operationTrace)
    return fileContents
}

WriteBase64IntoFileWithHash(base64Text, filePath, expectedHash) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("base64Text As String [Constraint: Base64], filePath As String [Constraint: Valid Path], expectedHash As String [Constraint: SHA-256]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [base64Text, filePath, expectedHash], "Write Base64 into File with Hash")
    overlayValue   := "Write Base64 into File with Hash (" . filePath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    if FileExist(filePath) {
        fileHash := GetFileHash(filePath, "SHA-256")
        if fileHash = expectedHash {
            LogOperationSkipped(operationTrace)
            return
        }
    }

    static crypt32ModuleHandle         := 0
    static cryptStringToBinaryWPointer := 0
    static decodedBinaryBuffer         := Buffer(0)

    if !crypt32ModuleHandle {
        crypt32ModuleHandle := DllCall("Kernel32\LoadLibraryW", "Str", "crypt32.dll", "Ptr")
        if !crypt32ModuleHandle {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to load crypt32.dll. [Kernel32\LoadLibraryW, System Error Code: " . A_LastError . "]")
        }
        cryptStringToBinaryWPointer := DllCall("Kernel32\GetProcAddress", "Ptr", crypt32ModuleHandle, "AStr", "CryptStringToBinaryW", "Ptr")
    }

    base64Length   := StrLen(base64Text)
    maxDecodedSize := (base64Length * 3) // 4 + 3

    if maxDecodedSize > decodedBinaryBuffer.Size {
        decodedBinaryBuffer.Size := maxDecodedSize
    }

    decodedByteCount    := maxDecodedSize
    decodeCallSucceeded := DllCall(cryptStringToBinaryWPointer, "Str", base64Text, "UInt", base64Length, "UInt", 0x1, "Ptr", decodedBinaryBuffer.Ptr, "UInt*", &decodedByteCount, "Ptr", 0, "Ptr", 0, "Int")
    if !decodeCallSucceeded || decodedByteCount = 0 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to decode Base64 payload. [Crypt32\CryptStringToBinaryW, System Error Code: " . A_LastError . "]")
    }

    temporaryFilePath := filePath . ".part"
    fileHandle        := DllCall("Kernel32\CreateFileW", "Str", temporaryFilePath, "UInt", 0x40000000, "UInt", 0, "Ptr", 0, "UInt", 2, "UInt", 0x80, "Ptr", 0, "Ptr")
    if fileHandle = -1 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open temporary file for writing. [Kernel32\CreateFileW, System Error Code: " . A_LastError . "]")
    }

    bytesWritten   := 0
    writeSucceeded := DllCall("Kernel32\WriteFile", "Ptr", fileHandle, "Ptr", decodedBinaryBuffer.Ptr, "UInt", decodedByteCount, "UInt*", &bytesWritten, "Ptr", 0, "Int")
    writeError     := A_LastError
    DllCall("Kernel32\CloseHandle", "Ptr", fileHandle)

    if !writeSucceeded || bytesWritten != decodedByteCount {
        DllCall("Kernel32\DeleteFileW", "Str", temporaryFilePath)

        LogOperationFailed(operationTrace, A_LineNumber, "Failed to write decoded Base64 payload. [Kernel32\WriteFile, Expected: " . decodedByteCount . ", Written: " . bytesWritten . ", System Error Code: " . writeError . "]")
    }

    writtenHash := GetFileHash(temporaryFilePath, "SHA-256")
    if writtenHash != expectedHash {
        DllCall("Kernel32\DeleteFileW", "Str", temporaryFilePath)

        LogOperationFailed(operationTrace, A_LineNumber, "Written file hash does not match expected hash. Got " . writtenHash . ".")
    }

    moveSucceeded := DllCall("Kernel32\MoveFileExW", "Str", temporaryFilePath, "Str", filePath, "UInt", 0x1, "Int")
    if !moveSucceeded {
        moveError := A_LastError
        DllCall("Kernel32\DeleteFileW", "Str", temporaryFilePath)

        LogOperationFailed(operationTrace, A_LineNumber, "Failed to move temporary file into place. [Kernel32\MoveFileExW, System Error Code: " . moveError . "]")
    }

    LogOperationCompleted(operationTrace)
}

WriteTextToFile(text, filePath, encoding, mode) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        encodingWhitelist := Format('"{1}", "{2}", "{3}"', "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM")
        modeWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Append", "Append Break", "Create", "Overwrite")
        RegisterMethod("text As String [Optional], filePath As String [Constraint: Valid Path], encoding As String [Whitelist: " . encodingWhitelist . "], mode As String [Whitelist: " . modeWhitelist . "]",
            methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [text, filePath, encoding, mode], "Write Text to File")
    overlayValue   := "Write Text to File (" . filePath . ") with Mode: " . mode
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    newLine := system["Constants"]["New Line"]

    if mode = "Create" && FileExist(filePath) {
        LogOperationFailed(operationTrace, A_LineNumber, "File already exists.")
    }

    if !FileExist(filePath) && (mode = "Append" || mode = "Append Break") {
        LogOperationFailed(operationTrace, A_LineNumber, "File doesn't exist.")
    }

    switch encoding {
        case "UTF-8": encoding := "UTF-8-RAW"
        case "UTF-8-BOM": encoding := "UTF-8"
        case "UTF-16 LE BOM": encoding := "UTF-16"
    }

    if mode = "Append Break" {
        text := newLine . text
    }

    switch mode {
        case "Append", "Append Break": mode := "a"
        case "Create", "Overwrite": mode := "w"
    }

    try {
        fileHandle := FileOpen(filePath, mode, encoding)
        fileHandle.Write(text)
        fileHandle.Close()
    } catch as fileWriteError {
        LogOperationFailed(operationTrace, fileWriteError.Line, fileWriteError.Message)
    }

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

GetDirectoriesFromDirectory(directoryPath, directoryNamePattern := "*") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Directory], directoryNamePattern As String [Optional: *]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath, directoryNamePattern])

    directories := []
    pattern := directoryPath . directoryNamePattern

    Loop Files, pattern, "D" {
        directories.Push(A_LoopFileFullPath . "\")
    }

    return directories
}

GetFilesFromDirectory(directoryPath, filenamePattern := "*") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Directory], filenamePattern As String [Optional: *]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath, filenamePattern])

    pattern := directoryPath . filenamePattern
    files   := []

    Loop Files, pattern, "F" {
        files.Push(A_LoopFileFullPath)
    }

    return files
}

GetFileHash(filePath, algorithm) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        algorithmWhitelist := Format('"{1}", "{2}", "{3}"', "SHA-256", "SHA-384", "SHA-512")
        RegisterMethod("filePath As String [Constraint: Path], algorithm As String [Whitelist: " . algorithmWhitelist . "]", methodName, A_LineFile, A_LineNumber + 4, Map(
            "Use Uppercase for File Hash", Map("Default", 0, "Floor", 0, "Ceiling", 1)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, algorithm])

    settings := methodRegistry[methodName]["Settings"]

    useUppercaseForFileHash := settings["Use Uppercase for File Hash"]["Value"]

    static bcryptModuleHandle          := 0
    static crypt32ModuleHandle         := 0
    static bcryptCreateHashPointer     := 0
    static bcryptHashDataPointer       := 0
    static bcryptFinishHashPointer     := 0
    static cryptBinaryToStringWPointer := 0
    static reusableHashHandles         := Map()
    static readBuffer                  := Buffer(262144)
    static readBufferPointer           := readBuffer.Ptr
    static digestBuffer                := Buffer(64)
    static digestBufferPointer         := digestBuffer.Ptr
    static hexadecimalOutputBuffer     := Buffer(258)
    static hexadecimalOutputPointer    := hexadecimalOutputBuffer.Ptr

    if !bcryptModuleHandle {
        bcryptModuleHandle := DllCall("Kernel32\LoadLibraryW", "Str", "bcrypt.dll", "Ptr")
        if !bcryptModuleHandle {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to load bcrypt.dll. [Kernel32\LoadLibraryW, System Error Code: " . A_LastError . "]")
        }
        bcryptCreateHashPointer := DllCall("Kernel32\GetProcAddress", "Ptr", bcryptModuleHandle, "AStr", "BCryptCreateHash", "Ptr")
        bcryptHashDataPointer   := DllCall("Kernel32\GetProcAddress", "Ptr", bcryptModuleHandle, "AStr", "BCryptHashData", "Ptr")
        bcryptFinishHashPointer := DllCall("Kernel32\GetProcAddress", "Ptr", bcryptModuleHandle, "AStr", "BCryptFinishHash", "Ptr")
    }

    if !crypt32ModuleHandle {
        crypt32ModuleHandle := DllCall("Kernel32\LoadLibraryW", "Str", "crypt32.dll", "Ptr")
        if !crypt32ModuleHandle {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to load crypt32.dll. [Kernel32\LoadLibraryW, System Error Code: " . A_LastError . "]")
        }
        cryptBinaryToStringWPointer := DllCall("Kernel32\GetProcAddress", "Ptr", crypt32ModuleHandle, "AStr", "CryptBinaryToStringW", "Ptr")
    }

    digestByteLength := (algorithm = "SHA-256") ? 32 : (algorithm = "SHA-384") ? 48 : 64

    if !reusableHashHandles.Has(algorithm) {
        algorithmPseudoHandle := (algorithm = "SHA-256") ? 0x00000041 : (algorithm = "SHA-384") ? 0x00000051 : 0x00000061
        hashHandle            := 0
        createHashStatus      := DllCall(bcryptCreateHashPointer, "Ptr", algorithmPseudoHandle, "Ptr*", &hashHandle, "Ptr", 0, "UInt", 0, "Ptr", 0, "UInt", 0, "UInt", 0x00000020, "Int")
        if createHashStatus != 0 {
            LogOperationFailed(operationTrace, A_LineNumber, "Failed to create reusable hash handle. [bcrypt\BCryptCreateHash, NTSTATUS: 0x" . Format("{:08X}", createHashStatus & 0xFFFFFFFF) . "]")
        }

        reusableHashHandles[algorithm] := hashHandle
    } else {
        hashHandle := reusableHashHandles[algorithm]
    }

    fileHandle := DllCall("Kernel32\CreateFileW", "Str", filePath, "UInt", 0x80000000, "UInt", 7, "Ptr", 0, "UInt", 3, "UInt", 0x08000000, "Ptr", 0, "Ptr")
    if fileHandle = -1 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to open file. [Kernel32\CreateFileW, System Error Code: " . A_LastError . "]")
    }

    readSucceeded := 0
    bytesRead     := 0
    while (readSucceeded := DllCall("Kernel32\ReadFile", "Ptr", fileHandle, "Ptr", readBufferPointer, "UInt", 262144, "UInt*", &bytesRead, "Ptr", 0, "Int")) && bytesRead > 0 {
        hashDataStatus := DllCall(bcryptHashDataPointer, "Ptr", hashHandle, "Ptr", readBufferPointer, "UInt", bytesRead, "UInt", 0, "Int")
        if hashDataStatus != 0 {
            DllCall("Kernel32\CloseHandle", "Ptr", fileHandle)
            DllCall(bcryptFinishHashPointer, "Ptr", hashHandle, "Ptr", digestBufferPointer, "UInt", digestByteLength, "UInt", 0, "Int")

            LogOperationFailed(operationTrace, A_LineNumber, "Failed to hash file chunk. [bcrypt\BCryptHashData, NTSTATUS: 0x" . Format("{:08X}", hashDataStatus & 0xFFFFFFFF) . "]")
        }
    }

    lastError := A_LastError
    DllCall("Kernel32\CloseHandle", "Ptr", fileHandle)

    if !readSucceeded {
        DllCall(bcryptFinishHashPointer, "Ptr", hashHandle, "Ptr", digestBufferPointer, "UInt", digestByteLength, "UInt", 0, "Int")
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to read file. [Kernel32\ReadFile, System Error Code: " . lastError . "]")
    }

    finishHashStatus := DllCall(bcryptFinishHashPointer, "Ptr", hashHandle, "Ptr", digestBufferPointer, "UInt", digestByteLength, "UInt", 0, "Int")
    if finishHashStatus != 0 {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to finalize hash digest. [bcrypt\BCryptFinishHash, NTSTATUS: 0x" . Format("{:08X}", finishHashStatus & 0xFFFFFFFF) . "]")
    }

    hexadecimalCharacterCount := digestByteLength * 2 + 1
    encodingSuccessful        := DllCall(cryptBinaryToStringWPointer, "Ptr", digestBufferPointer, "UInt", digestByteLength, "UInt", 0x4000000C, "Ptr", hexadecimalOutputPointer, "UInt*", &hexadecimalCharacterCount, "Int")
    if !encodingSuccessful {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to encode hash digest. [Crypt32\CryptBinaryToStringW, System Error Code: " . A_LastError . "]")
    }

    fileHash := (useUppercaseForFileHash)
        ? StrUpper(StrGet(hexadecimalOutputPointer, digestByteLength * 2, "UTF-16"))
        : StrGet(hexadecimalOutputPointer, digestByteLength * 2, "UTF-16")

    return fileHash
}

GetPathComponents(filePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Valid Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath])

    SplitPath(filePath, &filenameWithExtension, &directoryPath, &filenameExtension, &filenameNoExtension, &drive)
    SplitPath(directoryPath, , &parentDirectoryPath)

    if directoryPath = parentDirectoryPath {
        parentDirectoryPath := ""
    }

    pathComponents := Map(
        "Directory", directoryPath . "\",
        "Extension", filenameExtension,
        "Filename", filenameWithExtension,
        "Filename No Extension", filenameNoExtension,
        "Parent Directory", (parentDirectoryPath = "" ? "" : parentDirectoryPath . "\"),
        "Path", filePath,
        "Root", drive . "\"
    )

    return pathComponents
}

GetTextFileLineCount(filePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 4, Map(
            "Max Fast Size", Map("Default", 100000000, "Floor", 10, "Ceiling", 1000000000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath])

    settings := methodRegistry[methodName]["Settings"]

    maxFastSize := settings["Max Fast Size"]["Value"]

    totalLineCount := 0

    fileSizeInBytes := 0
    try {
        fileSizeInBytes := FileGetSize(filePath)
    } catch as fileSizeError {
        LogOperationFailed(operationTrace, fileSizeError.Line, fileSizeError.Message)
    }

    if fileSizeInBytes != 0 {
        try {
            if fileSizeInBytes < maxFastSize {
                content := FileRead(filePath)

                StrReplace(content, "`n", "", false, &totalLineCount)
                totalLineCount += 1
            } else {
                chunkSize := 4 * 1024 * 1024

                fileReader := FileOpen(filePath, "r")
                if !IsObject(fileReader) {
                    LogOperationFailed(operationTrace, A_LineNumber, "Failed to open file.")
                }

                while !fileReader.AtEOF {
                    fileContentBuffer := fileReader.Read(chunkSize)

                    newlineCount := 0
                    StrReplace(fileContentBuffer, "`n", "", false, &newlineCount)
                    totalLineCount += newlineCount
                }
                fileReader.Close()

                totalLineCount += 1
            }
        } catch as fileError {
            LogOperationFailed(operationTrace, fileError.Line, fileError.Message)
        }
    }

    return totalLineCount
}

ParseDelimitedRowsToArrayOfMaps(content, delimiter := "|", expectedHeader := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("content As String, delimiter As String [Optional: |], expectedHeader As String [Optional] [Constraint: Single Line]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [content, delimiter, expectedHeader])

    allLines := StrSplit(content, "`n", "`r")

    if allLines[1] = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Header line is empty.")
    }

    if allLines.Length = 1 {
        LogOperationFailed(operationTrace, A_LineNumber, "No data found after header line.")
    }

    headerNames := StrSplit(allLines[1], delimiter)

    if expectedHeader != "" {
        expectedHeaders := StrSplit(expectedHeader, delimiter)
        maxColumns := Max(expectedHeaders.Length, headerNames.Length)

        Loop maxColumns {
            if A_Index > headerNames.Length {
                LogOperationFailed(operationTrace, A_LineNumber, "Header column #" . A_Index . " is missing. Expected " . '"' . expectedHeaders[A_Index] . '"' . ".")
            }

            if A_Index > expectedHeaders.Length {
                LogOperationFailed(operationTrace, A_LineNumber, "Unexpected extra header column #" . A_Index . ": " . '"' . headerNames[A_Index] . '"')
            }

            if headerNames[A_Index] !== expectedHeaders[A_Index] {
                LogOperationFailed(operationTrace, A_LineNumber, "Header mismatch at column #" . A_Index . ". Expected " . '"' . expectedHeaders[A_Index] . '"' . ", got " . '"' . headerNames[A_Index] . '"' . ".")
            }
        }
    }

    arrayOfMaps := []
    Loop allLines.Length - 1 {
        currentLine := allLines[1 + A_Index]

        if RegExMatch(currentLine, "^[ \t]*$") {
            LogOperationFailed(operationTrace, A_LineNumber, "Found an empty line on line #" . (A_Index + 1) . ".")
        }

        fieldValues := StrSplit(currentLine, delimiter)
        rowMap := Map()

        Loop headerNames.Length {
            headerName := headerNames[A_Index]
            valueText := (A_Index <= fieldValues.Length) ? fieldValues[A_Index] : ""
            rowMap[headerName] := valueText
        }

        arrayOfMaps.Push(rowMap)
    }

    return arrayOfMaps
}

ReadFile(filePath) {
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

    fileBuffer := unset
    try {
        fileBuffer := FileRead(filePath, "RAW")
    } catch as fileReadError {
        LogOperationFailed(operationTrace, fileReadError.Line, fileReadError.Message)
    }

    fileSizeInBytes := fileBuffer.Size
    if fileSizeInBytes = 0 {
        return ""
    }

    fileBufferPointer := fileBuffer.Ptr
    firstTwoBytes     := (fileSizeInBytes >= 2) ? NumGet(fileBufferPointer, 0, "UShort") : 0

    if fileSizeInBytes >= 4 && ((firstTwoBytes = 0xFEFF && NumGet(fileBufferPointer, 2, "UShort") = 0x0000) || (firstTwoBytes = 0x0000 && NumGet(fileBufferPointer, 2, "UShort") = 0xFFFE)) {
        isBigEndian    := (firstTwoBytes = 0x0000)
        codePointCount := (fileSizeInBytes - 4) // 4
        readOffset     := 4
        writeOffset    := 0

        loop codePointCount {
            codePoint := NumGet(fileBufferPointer, readOffset, "UInt")
            if isBigEndian {
                codePoint := ((codePoint & 0xFF) << 24) | ((codePoint & 0xFF00) << 8) | ((codePoint >> 8) & 0xFF00) | (codePoint >> 24)
            }

            if codePoint <= 0xFFFF {
                if codePoint >= 0xD800 && codePoint <= 0xDFFF {
                    codePoint := 0xFFFD
                }

                NumPut("UShort", codePoint, fileBufferPointer, writeOffset)
                writeOffset += 2
            } else if codePoint <= 0x10FFFF {
                adjustedCodePoint := codePoint - 0x10000
                NumPut("UShort", 0xD800 | (adjustedCodePoint >> 10), "UShort", 0xDC00 | (adjustedCodePoint & 0x3FF), fileBufferPointer, writeOffset)
                writeOffset += 4
            } else {
                NumPut("UShort", 0xFFFD, fileBufferPointer, writeOffset)
                writeOffset += 2
            }

            readOffset += 4
        }

        fileContents := StrGet(fileBufferPointer, writeOffset // 2, "UTF-16")
    } else if fileSizeInBytes >= 3 && firstTwoBytes = 0xBBEF && NumGet(fileBufferPointer, 2, "UChar") = 0xBF {
        fileContents := StrGet(fileBufferPointer + 3, fileSizeInBytes - 3, "UTF-8")
    } else if fileSizeInBytes >= 2 && firstTwoBytes = 0xFEFF {
        fileContents := StrGet(fileBufferPointer + 2, (fileSizeInBytes - 2) // 2, "UTF-16")
    } else if fileSizeInBytes >= 2 && firstTwoBytes = 0xFFFE {
        characterCount := (fileSizeInBytes - 2) // 2
        byteOffset     := 2
        loop characterCount {
            codeUnit := NumGet(fileBufferPointer, byteOffset, "UShort")
            NumPut("UShort", ((codeUnit & 0xFF) << 8) | (codeUnit >> 8), fileBufferPointer, byteOffset)
            byteOffset += 2
        }

        fileContents := StrGet(fileBufferPointer + 2, characterCount, "UTF-16")
    } else {
        fileContents := StrGet(fileBufferPointer, fileSizeInBytes, "UTF-8")
    }

    if Ord(fileContents) = 0xFEFF {
        fileContents := SubStr(fileContents, 2)
    }

    return fileContents
}

SearchForUniqueFileInDirectory(filename, directoryPath, filenameExtension := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filename As String [Constraint: Filename], directoryPath As String [Constraint: Directory], filenameExtension As String [Optional] [Constraint: Filename]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filename, directoryPath, filenameExtension])

    filesInDirectory := []
    pattern := RTrim(directoryPath, "\/") . "\*"

    Loop Files, pattern, "F" {
        filesInDirectory.Push(A_LoopFileFullPath)
    }

    if filesInDirectory.Length = 0 {
        return ""
    }

    index := filesInDirectory.Length
    while index >= 1 {
        filePath := filesInDirectory[index]
        SplitPath(filePath, , , &loopFileExtension, &nameWithoutExtension)

        if (filenameExtension != "" && loopFileExtension != filenameExtension) || !InStr(nameWithoutExtension, filename) {
            filesInDirectory.RemoveAt(index)
        }

        index -= 1
    }

    if filesInDirectory.Length = 0 {
        return ""
    } else if filesInDirectory.Length = 1 {
        return filesInDirectory[1]
    } else {
        LogOperationFailed(operationTrace, A_LineNumber, "Too many files match the filename in the directory.")
    }
}