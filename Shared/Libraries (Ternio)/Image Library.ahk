#Requires AutoHotkey v2.0
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Logging Library.ahk

ConvertImagesToBase64ImageLibrary(directoryPath) {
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
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Convert Images to Base64 Image Library")
    overlayValue   := "Convert Images to Base64 Image Library (" . directoryPath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    newLine       := system["Constants"]["New Line"]
    headerCatalog := "Image Library Data Reference|Counter Reference|Display Resolution|DPI Scale|Horizontal Range|Vertical Range" . newLine
    headerData    := "Name|Variant|Counter|SHA-256|Extension|Base64" . newLine

    SplitPath(RTrim(directoryPath, "\/"), &referenceDirectoryName)
    referenceIsApplication := false
    for application in system["Mappings"]["Applications"] {
        if application["Name"] = referenceDirectoryName {
            referenceIsApplication := true
            break
        }
    }

    imageLibraryCatalogFilePath       := directoryPath . "Image Library Catalog (" . referenceDirectoryName . ")" . ".csv"
    imageLibraryDataReferenceFilePath := directoryPath . "Image Library Data (" . referenceDirectoryName . ")" . ".csv"
    imageLibraryDataReference         := unset
    if referenceIsApplication {
        imageLibraryDataReference := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["Applications"], "Name", referenceDirectoryName)["Counter"]
    } else {
        imageLibraryDataReference := referenceDirectoryName
    }

    if FileExist(imageLibraryCatalogFilePath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog (" . referenceDirectoryName . ") already exists, remove before proceeding.")
    }

    counter := 1
    if FileExist(imageLibraryDataReferenceFilePath) {
        imageLibraryDataReferenceHash    := GetFileHash(imageLibraryDataReferenceFilePath, "SHA-256")
        imageLibraryDataReferenceContent := ReadFileOnHashMatch(imageLibraryDataReferenceFilePath, imageLibraryDataReferenceHash)
        imageLibraryDataReferenceEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryDataReferenceContent)

        for rowMap in imageLibraryDataReferenceEntries {
            if counter < rowMap["Counter"] {
                counter := rowMap["Counter"]
            }
        }

        counter := counter + 1
    }

    counterModified := false
    if counter != 1 {
        counterModified := true
    }

    catalogEntries  := []
    dataEntries     := []

    actionImageDirectories := GetDirectoriesFromDirectory(directoryPath)
    for actionDirectoryPath in actionImageDirectories {
        SplitPath(RTrim(actionDirectoryPath, "\/"), &actionDirectoryName)

        if !RegExMatch(actionDirectoryName, "^\s*(.+?)\s*\(([a-p])\)\s*$", &matchResults) {
            LogOperationFailed(operationTrace, A_LineNumber, "Directory does not match format of Action Name (a...p): " . actionDirectoryName)
        }

        actionName    := Trim(matchResults[1])
        actionLetter  := matchResults[2]
        hashToCounter := Map()

        Loop Files, actionDirectoryPath . "*", "F" {
            SplitPath(A_LoopFileName, , , , &filenameWithoutExtension)
            lastOpenParenthesisIndex := InStr(filenameWithoutExtension, "(", "On", -1)
            baseTextWithoutRanges    := RTrim(SubStr(filenameWithoutExtension, 1, lastOpenParenthesisIndex - 1))
            rangeContent             := SubStr(filenameWithoutExtension, lastOpenParenthesisIndex + 1, InStr(filenameWithoutExtension, ")", "On", -1) - lastOpenParenthesisIndex - 1)

            rangeParts := StrSplit(rangeContent, ",", " `t")

            validation := unset
            for rangePart in rangeParts {
                validation := ValidateDataUsingConstraint(rangePart, "String", "Percent Range")

                if validation != "" {
                    subdirectory := StrSplit(RTrim(actionDirectoryPath, "\"), "\").Pop()
                    LogOperationFailed(operationTrace, A_LineNumber, 'File "' . A_LoopFileName . '" in subdirectory "' . subdirectory . '" has invalid range value in parenthesis after percent. ' . validation)
                }
            }

            horizontalPercentRange := rangeParts[1]
            verticalPercentRange   := rangeParts[2]

            parts := StrSplit(baseTextWithoutRanges, "@", " `t")

            resolutionValidation := ValidateDataUsingConstraint(parts[1], "String", "Display Resolution")
            if resolutionValidation != "" {
                LogOperationFailed(operationTrace, A_LineNumber, resolutionValidation . " " . A_LoopFileName ".")
            }

            scaleValidation := ValidateDataUsingConstraint(parts[2], "String", "DPI Scale")
            if scaleValidation != "" {
                LogOperationFailed(operationTrace, A_LineNumber, scaleValidation . " " . A_LoopFileName ".")
            }

            resolution := system["Constants"]["Resolution Counters"][parts[1]]
            scale      := system["Constants"]["Scale Counters"][parts[2]]

            fileHash    := GetFileHash(A_LoopFileFullPath, "SHA-256")
            encodedHash := EncodeSha256HexToBase(fileHash, 86)
            base64Data  := GetBase64FromFile(A_LoopFileFullPath)

            extension := ""
            for rowMap in system["Mappings"]["File Signatures"] {
                maximumBase64Signature := rowMap["Maximum Base64 Signature"]
                if SubStr(base64Data, 1, StrLen(maximumBase64Signature)) = maximumBase64Signature {
                    extension  := rowMap["Extension"]
                    base64Data := SubStr(base64Data, StrLen(maximumBase64Signature) + 1)
                    break
                }
            }

            if !hashToCounter.Has(fileHash) {
                hashToCounter[fileHash] := counter
                counter := counter + 1

                dataEntries.Push(actionName . "|" . actionLetter . "|" . hashToCounter[fileHash] . "|" . encodedHash . "|" . extension . "|" . base64Data)
            }

            catalogEntries.Push(imageLibraryDataReference . "|" . hashToCounter[fileHash] . "|" . resolution . "|" . scale . "|" . horizontalPercentRange . "|" . verticalPercentRange)
        }
    }

    WriteTextToFile(headerCatalog . ConvertArrayToLineSeparatedString(catalogEntries), imageLibraryCatalogFilePath, "UTF-8-BOM", "Overwrite")

    if counterModified {
        WriteTextToFile(ConvertArrayToLineSeparatedString(dataEntries), imageLibraryDataReferenceFilePath, "UTF-8-BOM", "Append Break")
    } else {
        WriteTextToFile(headerData . ConvertArrayToLineSeparatedString(dataEntries), imageLibraryDataReferenceFilePath, "UTF-8-BOM", "Overwrite")
    }

    LogOperationCompleted(operationTrace)
}

CreateImagesFromCatalog(imageLibraryCatalogName) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("imageCatalogName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [imageLibraryCatalogName], "Create Images from Catalog")
    operationTrace := LogOperationStart(operationTrace)

    global imageRegistry

    screenWidth  := A_ScreenWidth
    screenHeight := A_ScreenHeight

    projectImageCatalogFilePath  := system["Directories"]["Project"] . "Image Library Catalog (" . imageLibraryCatalogName . ").csv"
    sharedImageCatalogFilePath   := system["Directories"]["Images"] . "Image Library Catalog (" . imageLibraryCatalogName . ").csv"
    catalogDirectory             := unset
    imageLibraryCatalogEntries   := unset

    if !FileExist(projectImageCatalogFilePath) && !FileExist(sharedImageCatalogFilePath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog not found: " . imageLibraryCatalogName)
    }

    if FileExist(projectImageCatalogFilePath) && FileExist(sharedImageCatalogFilePath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog with the same name found in both Images and Project: " . imageLibraryCatalogName)
    }

    if FileExist(projectImageCatalogFilePath) && !FileExist(sharedImageCatalogFilePath) {
        catalogDirectory           := system["Directories"]["Project"]
        imageLibraryCatalogHash    := GetFileHash(projectImageCatalogFilePath, "SHA-256")
        imageLibraryCatalogContent := ReadFileOnHashMatch(projectImageCatalogFilePath, imageLibraryCatalogHash)
        imageLibraryCatalogEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryCatalogContent)
    } else if !FileExist(projectImageCatalogFilePath) && FileExist(sharedImageCatalogFilePath) {
        catalogDirectory           := system["Directories"]["Images"]
        imageLibraryCatalogHash    := GetFileHash(sharedImageCatalogFilePath, "SHA-256")
        imageLibraryCatalogContent := ReadFileOnHashMatch(sharedImageCatalogFilePath, imageLibraryCatalogHash)
        imageLibraryCatalogEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryCatalogContent)
    }

    variants          := system["Constants"]["Image Variant Preset"].Clone()
    displayResolution := system["Environment"]["Display Resolution Counter"] . ""
    dpiScale          := system["Environment"]["DPI Scale Counter"] . ""

    relevantImages      := []
    uniqueDataArguments := []

    for image in imageLibraryCatalogEntries {
        if IsInteger(image["Image Library Data Reference"]) {
            image["Image Library Data Reference"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["Applications"], "Counter", image["Image Library Data Reference"])["Name"]

            if displayResolution = image["Display Resolution"] && dpiScale = image["DPI Scale"] && applicationRegistry[image["Image Library Data Reference"]]["Installed"] {
                relevantImages.Push(image)
                uniqueDataArguments.Push(image["Image Library Data Reference"])
            }
        } else {
            if displayResolution = image["Display Resolution"] && dpiScale = image["DPI Scale"] {
                relevantImages.Push(image)
                uniqueDataArguments.Push(image["Image Library Data Reference"])
            }
        }
    }

    if relevantImages.Length = 0 {
        LogOperationSkipped(operationTrace)
        return
    }

    pendingBase64ImageWriteQueue := []
    uniqueDataArguments          := RemoveDuplicatesFromArray(uniqueDataArguments)

    uniqueDataArgumentsDirectories := uniqueDataArguments.Clone()
    for index, uniqueDataArgumentDirectory in uniqueDataArgumentsDirectories {
        uniqueDataArgumentsDirectories[index] := system["Directories"]["Images"] . uniqueDataArgumentDirectory . "\"
    }

    BatchAppendSymbolLedger("Argument", uniqueDataArgumentsDirectories)

    uniqueImageLibraryDataArguments := []
    for uniqueDataArgument in uniqueDataArguments {
        uniqueImageLibraryDataArguments.Push(catalogDirectory . "Image Library Data (" . uniqueDataArgument . ").csv")
    }

    for uniqueDataArgument in uniqueDataArguments {
        uniqueImageLibraryDataArguments.Push(GetFileHash(catalogDirectory . "Image Library Data (" . uniqueDataArgument . ").csv", "SHA-256"))
    }

    BatchAppendSymbolLedger("Argument", uniqueImageLibraryDataArguments)

    for uniqueDataArgument in uniqueDataArguments {
        EnsureDirectoryExists(system["Directories"]["Images"] . uniqueDataArgument . "\")

        libraryDataHash    := GetFileHash(catalogDirectory . "Image Library Data (" . uniqueDataArgument . ").csv", "SHA-256")
        libraryDataContent := ReadFileOnHashMatch(catalogDirectory . "Image Library Data (" . uniqueDataArgument . ").csv", libraryDataHash)
        libraryDataEntries := ParseDelimitedRowsToArrayOfMaps(libraryDataContent)

        for image in relevantImages {
            for libraryData in libraryDataEntries {
                if image["Counter Reference"] = libraryData["Counter"] && uniqueDataArgument = image["Image Library Data Reference"] {
                    if !libraryData.Has("Directory") {
                        libraryData["Directory"] := image["Image Library Data Reference"]
                        libraryData["Filename"]  := libraryData["Name"] . " (" . variants[libraryData["Variant"]] . ")." . libraryData["Extension"]
                        libraryData["SHA-256"]   := DecodeBaseToSha256Hex(libraryData["SHA-256"], 86)
                        libraryData["Base64"]    := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["File Signatures"], "Extension", libraryData["Extension"])["Maximum Base64 Signature"] . libraryData["Base64"]
                        pendingBase64ImageWriteQueue.Push(libraryData)

                        if !imageRegistry.Has(libraryData["Directory"]) {
                            imageRegistry[libraryData["Directory"]] := Map()
                        }

                        if !imageRegistry[libraryData["Directory"]].Has(libraryData["Name"]) {
                            imageRegistry[libraryData["Directory"]][libraryData["Name"]] := []
                        }

                        path := system["Directories"]["Images"] . libraryData["Directory"] . "\" . libraryData["Filename"]

                        horizontalRange      := StrReplace(image["Horizontal Range"], ",", ".")
                        horizontalParts      := StrSplit(horizontalRange, "-")
                        horizontalRangeStart := Floor(screenWidth * horizontalParts[1] / 100)
                        horizontalRangeEnd   := Ceil(screenWidth * horizontalParts[2] / 100) - 1

                        verticalRange        := StrReplace(image["Vertical Range"], ",", ".")
                        verticalParts        := StrSplit(verticalRange, "-")
                        verticalRangeStart   := Floor(screenHeight * verticalParts[1] / 100)
                        verticalRangeEnd     := Ceil(screenHeight * verticalParts[2] / 100) - 1

                        variantEntry := Map(
                            "Path",                   path,
                            "Name",                   libraryData["Name"],
                            "Variant",                StrLower(libraryData["Variant"]),
                            "Extension",              libraryData["Extension"],
                            "Horizontal Range",       horizontalRange,
                            "Horizontal Range Start", horizontalRangeStart,
                            "Horizontal Range End",   horizontalRangeEnd,
                            "Vertical Range",         verticalRange,
                            "Vertical Range Start",   verticalRangeStart,
                            "Vertical Range End",     verticalRangeEnd)

                        variantReplaced := false
                        for variantIndex, existingVariantEntry in imageRegistry[libraryData["Directory"]][libraryData["Name"]] {
                            if existingVariantEntry["Variant"] = variantEntry["Variant"] {
                                imageRegistry[libraryData["Directory"]][libraryData["Name"]][variantIndex] := variantEntry
                                variantReplaced := true
                                break
                            }
                        }
                        if !variantReplaced {
                            imageRegistry[libraryData["Directory"]][libraryData["Name"]].Push(variantEntry)
                        }
                    }
                }
            }
        }
    }

    arguments := []
    for image in pendingBase64ImageWriteQueue {
        arguments.Push(system["Directories"]["Images"] . image["Directory"] . "\" . image["Filename"])
    }

    for image in pendingBase64ImageWriteQueue {
        arguments.Push(image["SHA-256"])
    }

    BatchAppendSymbolLedger("Argument", arguments)

    for image in pendingBase64ImageWriteQueue {
        filePath := system["Directories"]["Images"] . image["Directory"] . "\" . image["Filename"]
        if FileExist(filePath) {
            if image["SHA-256"] != GetFileHash(filePath, "SHA-256") {
                DeleteFile(filePath)
            }
        }

        WriteBase64IntoFileWithHash(image["Base64"], filePath, image["SHA-256"])
    }

    for uniqueDataArgument in uniqueDataArguments {
        for image in imageRegistry[uniqueDataArgument] {
            directoryImages := imageRegistry[uniqueDataArgument][image]

            for directoryImage in directoryImages {
                imageDimensions := StrSplit(GetImageDimensions(directoryImage["Path"]), "x")
                directoryImage["Width"]  := imageDimensions[1] + 0
                directoryImage["Height"] := imageDimensions[2] + 0
            }
        }
    }

    LogOperationCompleted(operationTrace)
}

ExtractImagesFromCatalogToDirectory(imageLibraryCatalogPath, extractDirectory) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("imageLibraryCatalogPath As String [Constraint: Path], extractDirectory As String [Constraint: Directory]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [imageLibraryCatalogPath], "Extract Images From Catalog")

    imageLibraryCatalogHash    := GetFileHash(imageLibraryCatalogPath, "SHA-256")
    imageLibraryCatalogContent := ReadFileOnHashMatch(imageLibraryCatalogPath, imageLibraryCatalogHash)
    imageLibraryCatalogEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryCatalogContent)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("Counter Reference", imageLibraryCatalogEntries)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("DPI Scale", imageLibraryCatalogEntries)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("Display Resolution", imageLibraryCatalogEntries)
    imageLibraryCatalogPathComponents := GetPathComponents(imageLibraryCatalogPath)

    for image in imageLibraryCatalogEntries {
        image["DPI Scale"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Constants"]["Scales"], "Counter", image["DPI Scale"])["Scale"]
        image["Display Resolution"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Constants"]["Resolutions"], "Counter", image["Display Resolution"])["Resolution"]

        if IsInteger(image["Image Library Data Reference"]) {
            image["Image Library Data Reference"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["Applications"], "Counter", image["Image Library Data Reference"])["Name"]
        }
    }

    uniqueDataReferences := ExtractUniqueValuesForKeyFromArrayOfMaps(imageLibraryCatalogEntries, "Image Library Data Reference")
    for uniqueDataReference in uniqueDataReferences {
        EnsureDirectoryExists(extractDirectory . uniqueDataReference . "\")

        imageLibraryDataFilePath := imageLibraryCatalogPathComponents["Directory"] . "Image Library Data (" . uniqueDataReference . ").csv"
        imageLibraryDataHash     := GetFileHash(imageLibraryDataFilePath, "SHA-256")
        imageLibraryDataContent  := ReadFileOnHashMatch(imageLibraryDataFilePath, imageLibraryDataHash)
        imageLibraryDataEntries  := ParseDelimitedRowsToArrayOfMaps(imageLibraryDataContent)
        imageLibraryDataEntries  := ConvertValueForKeyInArrayOfMapsToInteger("Counter", imageLibraryDataEntries)

        uniqueImageDataDirectories := []
        for image in imageLibraryCatalogEntries {
            if uniqueDataReference != image["Image Library Data Reference"] {
                continue
            }

            imageData      := ExtractRowMapFromArrayOfMapsForKeyValueMatch(imageLibraryDataEntries, "Counter", image["Counter Reference"])
            imageDirectory := extractDirectory . image["Image Library Data Reference"] . "\" . imageData["Name"] . " (" . imageData["Variant"] . ")\"
            uniqueImageDataDirectories.Push(imageDirectory)
        }

        uniqueImageDataDirectories := RemoveDuplicatesFromArray(uniqueImageDataDirectories)
        for uniqueImageDataDirectory in uniqueImageDataDirectories {
            EnsureDirectoryExists(uniqueImageDataDirectory)
        }

        for image in imageLibraryCatalogEntries {
            if uniqueDataReference != image["Image Library Data Reference"] {
                continue
            }

            imageData      := ExtractRowMapFromArrayOfMapsForKeyValueMatch(imageLibraryDataEntries, "Counter", image["Counter Reference"])
            imageDirectory := extractDirectory . image["Image Library Data Reference"] . "\" . imageData["Name"] . " (" . imageData["Variant"] . ")\"
            imageFilename  := image["Display Resolution"] . " @ " . image["DPI Scale"] . " (" . image["Horizontal Range"] . ", " . image["Vertical Range"] . ")." . imageData["Extension"]
            imageBase64    := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["File Signatures"], "Extension", imageData["Extension"])["Maximum Base64 Signature"] . imageData["Base64"]
            WriteBase64IntoFileWithHash(imageBase64, imageDirectory . imageFilename, DecodeBaseToSha256Hex(imageData["SHA-256"], 86))
        }
    }

    LogOperationCompleted(operationTrace)
}

; **************************** ;
; Helper Methods               ;
; **************************** ;

ExtractImageCoordinates(imageSearchResults) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("imageSearchResults As Map", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [imageSearchResults])

    if imageSearchResults["Success"] = false {
        LogOperationFailed(operationTrace, A_LineNumber, "Image (" . imageSearchResults["Name"] . ")" . " not found in directory (" . imageSearchResults["Directory"] .
            "). Failed after " . imageSearchResults["Times Attempted"] . " attempts with " . imageSearchResults["Medium Delay"] . " milliseconds delay between each attempt.")
    }

    coordinatePair := imageSearchResults["Coordinate Pair"]

    return coordinatePair
}

GetImageDimensions(imagePath) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("imagePath As String [Constraint: Path]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [imagePath])

    static gdiPlusModuleHandle          := 0
    static gdiPlusStartupToken          := 0
    static gdipLoadImageFromFilePointer := 0
    static gdipGetImageWidthPointer     := 0
    static gdipGetImageHeightPointer    := 0
    static gdipDisposeImagePointer      := 0
    static gdiplusShutdownPointer       := 0

    if !gdiPlusStartupToken {
        if !gdiPlusModuleHandle {
            gdiPlusModuleHandle := DllCall("Kernel32\LoadLibraryW", "Str", "gdiplus.dll", "Ptr")
            if !gdiPlusModuleHandle {
                LogOperationFailed(operationTrace, A_LineNumber, "Failed to load gdiplus.dll. [Kernel32\LoadLibraryW, System Error Code: " . A_LastError . "]")
            }

            gdipLoadImageFromFilePointer := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdipLoadImageFromFile", "Ptr")
            gdipGetImageWidthPointer     := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdipGetImageWidth", "Ptr")
            gdipGetImageHeightPointer    := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdipGetImageHeight", "Ptr")
            gdipDisposeImagePointer      := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdipDisposeImage", "Ptr")
            gdiplusShutdownPointer       := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdiplusShutdown", "Ptr")
        }

        gdiPlusStartupInputBuffer := Buffer((A_PtrSize = 8) ? 24 : 16, 0)
        NumPut("UInt", 1, gdiPlusStartupInputBuffer, 0)

        gdiplusStartupPointer := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdiplusStartup", "Ptr")
        gdiPlusStartupResult  := DllCall(gdiplusStartupPointer, "Ptr*", &gdiPlusStartupToken, "Ptr", gdiPlusStartupInputBuffer.Ptr, "Ptr", 0, "UInt")
        if gdiPlusStartupResult != 0 {
            gdiPlusStartupToken := 0

            LogOperationFailed(operationTrace, A_LineNumber, "Failed to initialize Windows GDI+. [GdiPlus\GdiplusStartup, GDI+ Status Code: " . gdiPlusStartupResult . "]")
        }

        OnExit((*) => DllCall(gdiplusShutdownPointer, "UPtr", gdiPlusStartupToken, "UInt"))
    }

    gdiPlusImagePointer     := 0
    gdiPlusLoadImageStatus  := DllCall(gdipLoadImageFromFilePointer, "Str", imagePath, "Ptr*", &gdiPlusImagePointer, "UInt")
    if gdiPlusLoadImageStatus != 0 || !gdiPlusImagePointer {
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to load image object. [GdiPlus\GdipLoadImageFromFile, GDI+ Status Code: " . gdiPlusLoadImageStatus . "]")
    }

    imageWidthPixels           := 0
    gdiPlusGetImageWidthStatus := DllCall(gdipGetImageWidthPointer, "Ptr", gdiPlusImagePointer, "UInt*", &imageWidthPixels, "UInt")
    if gdiPlusGetImageWidthStatus != 0 {
        DllCall(gdipDisposeImagePointer, "Ptr", gdiPlusImagePointer, "UInt")

        LogOperationFailed(operationTrace, A_LineNumber, "Failed to get the width in pixels of the image. [GdiPlus\GdipGetImageWidth, GDI+ Status Code: " . gdiPlusGetImageWidthStatus . "]")
    }

    imageHeightPixels           := 0
    gdiPlusGetImageHeightStatus := DllCall(gdipGetImageHeightPointer, "Ptr", gdiPlusImagePointer, "UInt*", &imageHeightPixels, "UInt")
    if gdiPlusGetImageHeightStatus != 0 {
        DllCall(gdipDisposeImagePointer, "Ptr", gdiPlusImagePointer, "UInt")
        LogOperationFailed(operationTrace, A_LineNumber, "Failed to get the height in pixels of the image. [GdiPlus\GdipGetImageHeight, GDI+ Status Code: " . gdiPlusGetImageHeightStatus . "]")
    }

    DllCall(gdipDisposeImagePointer, "Ptr", gdiPlusImagePointer, "UInt")

    imageDimensions := imageWidthPixels . "x" . imageHeightPixels

    return imageDimensions
}

OverrideDirectoryImageVariant(directoryName, imageName, variant, horizontalRange, verticalRange) {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryName As String, imageName As String, variant As String, horizontalRange As String [Constraint: Percent Range], verticalRange As String [Constraint: Percent Range]", methodName, A_LineFile, A_LineNumber + 2, Map())
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryName, imageName, variant, horizontalRange, verticalRange])

    global imageRegistry

    static displayResolution := StrSplit(system["Environment"]["Display Resolution"], "x")
    static screenWidth  := displayResolution[1] + 0
    static screenHeight := displayResolution[2] + 0

    if !imageRegistry.Has(directoryName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Directory name for image not found: " . directoryName)
    }

    if !imageRegistry[directoryName].Has(imageName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image name not found: " . imageName)
    }

    variant := StrLower(variant)
    variantFound := false
    for image in imageRegistry[directoryName][imageName] {
        if variant = image["Variant"] {
            variantFound := true
        }
    }

    if !variantFound {
        LogOperationFailed(operationTrace, A_LineNumber, "Variant not found: " . variant)
    }

    horizontalRange      := StrReplace(horizontalRange, ",", ".")
    horizontalParts      := StrSplit(horizontalRange, "-")
    horizontalRangeStart := Floor(screenWidth * horizontalParts[1] / 100)
    horizontalRangeEnd   := Ceil(screenWidth * horizontalParts[2] / 100) - 1

    verticalRange        := StrReplace(verticalRange, ",", ".")
    verticalParts        := StrSplit(verticalRange, "-")
    verticalRangeStart   := Floor(screenHeight * verticalParts[1] / 100)
    verticalRangeEnd     := Ceil(screenHeight * verticalParts[2] / 100) - 1

    for image in imageRegistry[directoryName][imageName] {
        if variant = image["Variant"] {
            image["Horizontal Range"]       := horizontalRange
            image["Horizontal Range Start"] := horizontalRangeStart
            image["Horizontal Range End"]   := horizontalRangeEnd
            image["Vertical Range"]         := verticalRange
            image["Vertical Range Start"]   := verticalRangeStart
            image["Vertical Range End"]     := verticalRangeEnd

            break
        }
    }
}

SearchForDirectoryImage(directoryName, imageName, timesToAttempt := 60, variant := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryName As String, imageName As String, timesToAttempt As Integer [Optional: 60], variant As String [Optional]", methodName, A_LineFile, A_LineNumber + 4, Map(
            "Medium Delay", Map("Default", 1000, "Floor", 100, "Ceiling", 10000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryName, imageName, timesToAttempt, variant])

    settings := methodRegistry[methodName]["Settings"]

    mediumDelay := settings["Medium Delay"]["Value"]

    if !imageRegistry.Has(directoryName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Directory name for image not found: " . directoryName)
    }

    if !imageRegistry[directoryName].Has(imageName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image name not found: " . imageName)
    }

    if timesToAttempt = 0 {
        timesToAttempt := 1
    }

    variant := StrLower(variant)
    if variant != "" {
        variantFound := false
        for image in imageRegistry[directoryName][imageName] {
            if variant = image["Variant"] {
                variantFound := true
            }
        }

        if !variantFound {
            LogOperationFailed(operationTrace, A_LineNumber, "Variant not found: " . variant)
        }
    }

    directoryImageVariants := unset
    if variant = "" {
        directoryImageVariants := imageRegistry[directoryName][imageName]
    } else {
        directoryImageVariants := []
        directoryImageVariantsLookup := imageRegistry[directoryName][imageName]
        for directoryImageVariantLookup in directoryImageVariantsLookup {
            if variant = directoryImageVariantLookup["Variant"] {
                directoryImageVariants.Push(directoryImageVariantLookup)
            }
        }
    }

    imageSearchResults := Map(
        "Directory",        directoryName,
        "Name",             imageName,
        "Times to Attempt", timesToAttempt,
        "Medium Delay",     mediumDelay,
        "Success",          false
    )

    overlayVisibility := OverLayIsVisible()
    if overlayVisibility {
        OverlayChangeVisibility()
    }

    horizontalCoordinate := 0
    verticalCoordinate   := 0

    CoordMode("Pixel", "Screen")
    Loop timesToAttempt {
        imageSearchResults["Times Attempted"] := A_Index

        for image in directoryImageVariants {
            if ImageSearch(&horizontalCoordinate, &verticalCoordinate, image["Horizontal Range Start"], image["Vertical Range Start"], image["Horizontal Range End"], image["Vertical Range End"], image["Path"]) {
                horizontalCoordinate := horizontalCoordinate + Floor(image["Width"] / 2)
                verticalCoordinate   := verticalCoordinate + Floor(image["Height"] / 2)

                imageSearchResults["Variant"]         := image["Variant"]
                imageSearchResults["Coordinate Pair"] := horizontalCoordinate "x" verticalCoordinate
                imageSearchResults["Success"]         := true

                break 2
            }
        }

        Sleep(mediumDelay)
    }

    if overlayVisibility {
        OverlayChangeVisibility()
    }

    return imageSearchResults
}