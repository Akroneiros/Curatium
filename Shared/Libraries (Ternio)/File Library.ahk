#Requires AutoHotkey v2.0
#Include ..\AHK_CNG (2021-11-03)\Class_CNG.ahk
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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Directory]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Clean Office Locks in Directory")
    overlayValue   := "Clean Office Locks in Directory (" . directoryPath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        encodingWhitelist := Format('"{1}", "{2}", "{3}"', "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM")
        modeWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Append", "Append Break", "Create", "Overwrite")
        RegisterMethod("paths As Array, savePath As String [Constraint: Valid Path], encoding As String [Whitelist: " . encodingWhitelist . "], mode as String [Whitelist: " . modeWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [paths, savePath, encoding, mode], "Combine CSV Files from Paths")
    operationTrace := LogOperationBegan(operationTrace)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], targetDirectory As String [Constraint: Directory], findValue As String [Optional], replaceValue As String [Optional]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, targetDirectory, findValue, replaceValue], "Copy File to Target")
    overlayValue   := "Copy File to Target (" . filePath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

    sourceFilename := GetPathComponents(filePath)["Filename"]

    if (findValue = "" && replaceValue != "") || (findValue != "" && replaceValue = "") {
        LogOperationFailed(operationTrace, A_LineNumber, "Invalid find/replace combo.")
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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath], "Delete File")
    overlayValue   := "Delete File (" . filePath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryPath As String [Constraint: Valid Directory]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Ensure Directory Exists")
    overlayValue   := "Ensure Directory Exists (" . directoryPath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], directoryPath As String [Constraint: Directory], overwrite As Integer [Optional: false] [Constraint: Boolean]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, directoryPath, overwrite], "Move File to Directory")
    overlayValue   := "Move File to Directory (" . filePath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path], expectedHash As String [Constraint: SHA-256]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, expectedHash], "Read File on Hash Match")
    overlayValue   := "Read File on Hash Match (" . filePath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("base64Text As String [Constraint: Base64], filePath As String [Constraint: Valid Path], expectedHash As String [Constraint: SHA-256]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [base64Text, filePath, expectedHash], "Write Base64 into File with Hash")
    overlayValue   := "Write Base64 into File with Hash" . " (" . filePath . ")"
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

    requiredSizeInBytes   := 0
    decodedByteCount      := 0
    cryptStringBase64Flag := 0x1
    decodedBinaryBuffer   := unset

    needsWrite := true
    if FileExist(filePath) {
        fileHash := GetFileHash(filePath, "SHA-256")

        if !(StrUpper(fileHash) = StrUpper(expectedHash)) {
            DeleteFile(filePath)
        } else {
            needsWrite := false
        }
    }

    if !needsWrite {
        LogOperationSkipped(operationTrace)
        return
    }

    primaryDecodeSucceeded := true
    try {
        sizeProbeSucceeded := DllCall("Crypt32\CryptStringToBinaryW", "WStr", base64Text, "UInt", 0, "UInt", cryptStringBase64Flag, "Ptr", 0, "UInt*", &requiredSizeInBytes, "Ptr", 0, "Ptr", 0, "Int")

        if !sizeProbeSucceeded || requiredSizeInBytes <= 0 {
            operationTrace["Context"] := "CryptStringToBinaryW size probe failed or returned zero size."
        }

        decodedBinaryBuffer := Buffer(requiredSizeInBytes, 0)
        decodeCallSucceeded := DllCall("Crypt32\CryptStringToBinaryW", "WStr", base64Text, "UInt", 0, "UInt", cryptStringBase64Flag, "Ptr", decodedBinaryBuffer.Ptr, "UInt*", requiredSizeInBytes, "Ptr", 0, "Ptr", 0, "Int")

        if !decodeCallSucceeded {
            operationTrace["Context"] := "CryptStringToBinaryW decode call failed."
        }

        decodedByteCount := requiredSizeInBytes
        if decodedByteCount <= 0 {
            operationTrace["Context"] := "Decoded buffer is empty after decode."
        }
    } catch {
        primaryDecodeSucceeded := false
    }

    ; MSXML fallback if the primary attempt fails.
    if !primaryDecodeSucceeded {
        try {
            xmlDocument := ComObject("MSXML2.DOMDocument.6.0")
            base64Element := xmlDocument.createElement("b64")
            base64Element.dataType := "bin.base64"
            base64Element.text := base64Text
            byteSafeArray := base64Element.nodeTypedValue
            decodedByteCount := byteSafeArray.MaxIndex(1) + 1

            if decodedByteCount <= 0 {
                throw Error("Decoded byte array is empty after MSXML fallback.")
            }
        } catch as base64DecodingError {
            LogOperationFailed(operationTrace, base64DecodingError.Line, base64DecodingError.Message)
        }

        decodedBinaryBuffer := Buffer(decodedByteCount, 0)
        index := 0
        while index < decodedByteCount {
            NumPut("UChar", byteSafeArray[index], decodedBinaryBuffer, index)
            index += 1
        }
    }

    temporaryFilePath := filePath . ".part"
    try {
        fileHandle := FileOpen(temporaryFilePath, "w")
        if !IsObject(fileHandle) {
            throw Error("Failed to open temporary file for writing: " . temporaryFilePath)
        }

        bytesWritten := fileHandle.RawWrite(decodedBinaryBuffer.Ptr, decodedByteCount)
        fileHandle.Close()

        if bytesWritten != decodedByteCount {
            throw Error("Incomplete write. Expected " . decodedByteCount . " bytes but wrote " . bytesWritten . " bytes.")
        }

        FileMove(temporaryFilePath, filePath, 1)
    } catch as fileWriteOrMoveError {
        try {
            FileDelete(temporaryFilePath)
        }

        LogOperationFailed(operationTrace, fileWriteOrMoveError.Line, fileWriteOrMoveError.Message)
    }

    LogOperationCompleted(operationTrace)
}

WriteTextToFile(text, filePath, encoding, mode) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        encodingWhitelist := Format('"{1}", "{2}", "{3}"', "UTF-8", "UTF-8-BOM", "UTF-16 LE BOM")
        modeWhitelist := Format('"{1}", "{2}", "{3}", "{4}"', "Append", "Append Break", "Create", "Overwrite")
        RegisterMethod("text As String [Optional], filePath As String [Constraint: Valid Path], encoding As String [Whitelist: " . encodingWhitelist . "], mode as String [Whitelist: " . modeWhitelist . "]",
            methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [text, filePath, encoding, mode], "Write Text to File")
    overlayValue   := "Write Text to File" . " (" . filePath . ") with Mode: " . mode
    operationTrace := LogOperationBegan(operationTrace, overlayValue)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        algorithmWhitelist := Format('"{1}", "{2}", "{3}", "{4}", "{5}", "{6}", "{7}"', "MD2", "MD4", "MD5", "SHA-1", "SHA-256", "SHA-384", "SHA-512")
        RegisterMethod("filePath as String, algorithm As String [Whitelist: " . algorithmWhitelist . "]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath, algorithm])

    switch algorithm {
        case "MD2": algorithm := "MD2"
        case "MD4": algorithm := "MD4"
        case "MD5": algorithm := "MD5"
        case "SHA-1": algorithm := "SHA1"
        case "SHA-256": algorithm := "SHA256"
        case "SHA-384": algorithm := "SHA384"
        case "SHA-512": algorithm := "SHA512"
    }

    try {
        fileHash := Hash.File(algorithm, filePath)
    } catch as fileHashError {
        LogOperationFailed(operationTrace, fileHashError.Line, fileHashError.Message)
    }

    return fileHash
}

GetPathComponents(filePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

GetWindowsBinaryType(executablePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("executablePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [executablePath])

    static SCS_32BIT_BINARY := 0
    static SCS_DOS_BINARY   := 1
    static SCS_WOW_BINARY   := 2
    static SCS_PIF_BINARY   := 3
    static SCS_POSIX_BINARY := 4
    static SCS_OS216_BINARY := 5
    static SCS_64BIT_BINARY := 6

    classificationResult := "N/A"
    binaryType           := 0

    binaryTypeRetrievedSuccessfully := DllCall("Kernel32\GetBinaryTypeW", "Str", executablePath, "UInt*", &binaryType, "Int")
    if binaryTypeRetrievedSuccessfully {
        switch binaryType {
            case SCS_32BIT_BINARY:
                classificationResult := "32-bit"
            case SCS_64BIT_BINARY:
                classificationResult := "64-bit"
            case SCS_DOS_BINARY:
                classificationResult := "DOS"
            case SCS_WOW_BINARY:
                classificationResult := "Windows 16-bit"
            case SCS_PIF_BINARY:
                classificationResult := "PIF"
            case SCS_POSIX_BINARY:
                classificationResult := "POSIX"
            case SCS_OS216_BINARY:
                classificationResult := "OS/2"
        }
    }

    return classificationResult
}

ParseDelimitedRowsToArrayOfMaps(content, delimiter := "|") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("content As String, delimiter As String [Optional: |]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [content, delimiter])

    if content = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "File is empty.")
    }

    allLines := StrSplit(content, "`n", "`r")

    if allLines[1] = "" {
        LogOperationFailed(operationTrace, A_LineNumber, "Header line is empty.")
    }

    if allLines.Length = 1 {
        LogOperationFailed(operationTrace, A_LineNumber, "No data found after header line.")
    }

    headerNames := StrSplit(allLines[1], delimiter)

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

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("filePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [filePath])

    fileBuffer      := FileRead(filePath, "RAW")
    fileSizeInBytes := fileBuffer.Size
    fileContents    := ""

    firstByte  := NumGet(fileBuffer.Ptr, 0, "UChar")
    secondByte := fileSizeInBytes > 1 ? NumGet(fileBuffer.Ptr, 1, "UChar") : 0
    thirdByte  := fileSizeInBytes > 2 ? NumGet(fileBuffer.Ptr, 2, "UChar") : 0
    fourthByte := fileSizeInBytes > 3 ? NumGet(fileBuffer.Ptr, 3, "UChar") : 0

    if fileSizeInBytes >= 3 && firstByte=0xEF && secondByte=0xBB && thirdByte=0xBF {
        fileContents := StrGet(fileBuffer.Ptr + 3, fileSizeInBytes - 3, "UTF-8")
    } else if fileSizeInBytes >= 2 && firstByte=0xFF && secondByte=0xFE {
        fileContents := StrGet(fileBuffer.Ptr + 2, (fileSizeInBytes - 2) // 2, "UTF-16")
    } else if fileSizeInBytes >= 2 && firstByte=0xFE && secondByte=0xFF {
        bigEndianSizeInBytes := fileSizeInBytes - 2
        byteSwappedBuffer    := Buffer(bigEndianSizeInBytes)
        sourcePointer        := fileBuffer.Ptr + 2

        Loop bigEndianSizeInBytes // 2 {
            byteOffset := (A_Index - 1) * 2
            NumPut("UChar", NumGet(sourcePointer + byteOffset, 1, "UChar"), byteSwappedBuffer.Ptr + byteOffset, 0)
            NumPut("UChar", NumGet(sourcePointer + byteOffset, 0, "UChar"), byteSwappedBuffer.Ptr + byteOffset, 1)
        }

        fileContents := StrGet(byteSwappedBuffer.Ptr, bigEndianSizeInBytes // 2, "UTF-16")
    } else if (fileSizeInBytes >= 4 && ((firstByte=0x00 && secondByte=0x00 && thirdByte=0xFE && fourthByte=0xFF) || (firstByte=0xFF && secondByte=0xFE && thirdByte=0x00 && fourthByte=0x00))) {
        LogOperationFailed(operationTrace, A_LineNumber, "UTF-32 encoded text for file is not supported.")
    } else {
        fileContents := StrGet(fileBuffer.Ptr, fileSizeInBytes, "UTF-8")
    }

    if SubStr(fileContents, 1, 1) = Chr(0xFEFF) {
        fileContents := SubStr(fileContents, 2)
    }

    return fileContents
}

SearchForUniqueFileInDirectory(filename, directoryPath, filenameExtension := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPrePointer)
    DllCall(getSystemTimeAsFileTimeAddress, "Ptr", timestampPointer)
    DllCall(queryPerformanceCounterAddress, "Ptr", qpcPostPointer)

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

        if ((filenameExtension != "" && loopFileExtension != filenameExtension) || !InStr(nameWithoutExtension, filename)) {
            filesInDirectory.RemoveAt(index)
        }

        index -= 1
    }

    if filesInDirectory.Length = 0 {
        return ""
    } else if filesInDirectory.Length = 1  {
        return filesInDirectory[1]
    } else {
        LogOperationFailed(operationTrace, A_LineNumber, "Too many files match the filename in the directory.")
    }
}