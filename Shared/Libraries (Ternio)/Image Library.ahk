#Requires AutoHotkey v2.0
#Include Application Library.ahk
#Include Base Library.ahk
#Include Chrono Library.ahk
#Include File Library.ahk
#Include Logging Library.ahk

BuildImageLibraryFromDirectory(directoryPath) {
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
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryPath], "Build Image Library from Directory")
    overlayValue   := "Build Image Library from Directory (" . directoryPath . ")"
    operationTrace := LogOperationStart(operationTrace, overlayValue)

    newLine       := system["Constants"]["New Line"]
    headerCatalog := "Image Library Data Reference|Data Identifier|Display Resolution|DPI Scale|Horizontal Range|Vertical Range" . newLine
    headerData    := "Name|Variant|Data Identifier|SHA-256|Base64" . newLine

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
        if IsInteger(referenceDirectoryName) {
            LogOperationFailed(operationTrace, A_LineNumber, "Non-application directory name cannot be purely numeric: " . referenceDirectoryName)
        }

        imageLibraryDataReference := referenceDirectoryName
    }

    if FileExist(imageLibraryCatalogFilePath) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog (" . referenceDirectoryName . ") already exists, remove before proceeding.")
    }

    dataIdentifier := 1
    imageLibraryDataFileExists := FileExist(imageLibraryDataReferenceFilePath) != ""

    if imageLibraryDataFileExists {
        imageLibraryDataReferenceHash    := GetFileHash(imageLibraryDataReferenceFilePath, "SHA-256")
        imageLibraryDataReferenceContent := ReadFileOnHashMatch(imageLibraryDataReferenceFilePath, imageLibraryDataReferenceHash)
        imageLibraryDataReferenceEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryDataReferenceContent)
        imageLibraryDataReferenceEntries := ConvertValueForKeyInArrayOfMapsToInteger("Data Identifier", imageLibraryDataReferenceEntries)

        highestDataIdentifier := 0
        for rowMap in imageLibraryDataReferenceEntries {
            if highestDataIdentifier < rowMap["Data Identifier"] {
                highestDataIdentifier := rowMap["Data Identifier"]
            }
        }

        dataIdentifier := highestDataIdentifier + 1
    }

    catalogEntries  := []
    dataEntries     := []

    pngBase64Signature := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["File Signatures"], "Extension", "png")["Maximum Base64 Signature"]
    pngSignatureLength := StrLen(pngBase64Signature)

    actionImageDirectories := GetDirectoriesFromDirectory(directoryPath)
    for actionDirectoryPath in actionImageDirectories {
        SplitPath(RTrim(actionDirectoryPath, "\/"), &actionDirectoryName)

        if !RegExMatch(actionDirectoryName, "^\s*(.+?)\s*\(([a-p])\)\s*$", &matchResults) {
            LogOperationFailed(operationTrace, A_LineNumber, "Directory does not match format of Action Name (a...p): " . actionDirectoryName)
        }

        actionName           := Trim(matchResults[1])
        actionLetter         := matchResults[2]
        hashToDataIdentifier := Map()

        Loop Files, actionDirectoryPath . "*", "F" {
            filenameValidation := ValidateDataUsingConstraint(A_LoopFileName, "String", "Image Library Filename")
            if filenameValidation != "" {
                LogOperationFailed(operationTrace, A_LineNumber, 'File "' . A_LoopFileName . '" in subdirectory "' . actionDirectoryName . '": ' . filenameValidation)
            }

            SplitPath(A_LoopFileName, , , , &filenameWithoutExtension)
            lastOpenParenthesisIndex  := InStr(filenameWithoutExtension, "(", "On", -1)
            lastCloseParenthesisIndex := InStr(filenameWithoutExtension, ")", "On", -1)
            baseTextWithoutRanges     := RTrim(SubStr(filenameWithoutExtension, 1, lastOpenParenthesisIndex - 1))
            rangeContent              := SubStr(filenameWithoutExtension, lastOpenParenthesisIndex + 1, lastCloseParenthesisIndex - lastOpenParenthesisIndex - 1)

            rangeParts             := StrSplit(rangeContent, ",", " `t")
            horizontalPercentRange := rangeParts[1]
            verticalPercentRange   := rangeParts[2]

            resolutionAndScaleParts := StrSplit(baseTextWithoutRanges, "@", " `t")
            displayResolution       := system["Constants"]["Display Resolution Identifiers"][resolutionAndScaleParts[1]]
            dpiScale                := system["Constants"]["DPI Scale Identifiers"][resolutionAndScaleParts[2]]

            fileHash    := GetFileHash(A_LoopFileFullPath, "SHA-256")
            encodedHash := EncodeSha256HexToBase(fileHash, 86)
            base64Data  := GetBase64FromFile(A_LoopFileFullPath)

            if SubStr(base64Data, 1, pngSignatureLength) !== pngBase64Signature {
                LogOperationFailed(operationTrace, A_LineNumber, 'File "' . A_LoopFileName . '" does not match the PNG signature.')
            }
            base64Data := SubStr(base64Data, pngSignatureLength + 1)

            if !hashToDataIdentifier.Has(fileHash) {
                hashToDataIdentifier[fileHash] := dataIdentifier
                dataIdentifier := dataIdentifier + 1

                dataEntries.Push(actionName . "|" . actionLetter . "|" . hashToDataIdentifier[fileHash] . "|" . encodedHash . "|" . base64Data)
            }

            catalogEntries.Push(imageLibraryDataReference . "|" . hashToDataIdentifier[fileHash] . "|" . displayResolution . "|" . dpiScale . "|" . horizontalPercentRange . "|" . verticalPercentRange)
        }
    }

    WriteTextToFile(headerCatalog . ConvertArrayToLineSeparatedString(catalogEntries), imageLibraryCatalogFilePath, "UTF-8-BOM", "Overwrite")

    if imageLibraryDataFileExists {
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
        RegisterMethod("imageLibraryCatalogName As String", methodName, A_LineFile, A_LineNumber + 2, Map())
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

    hasProjectImageCatalog := !!FileExist(projectImageCatalogFilePath)
    hasSharedImageCatalog  := !!FileExist(sharedImageCatalogFilePath)

    if !hasProjectImageCatalog && !hasSharedImageCatalog {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog not found: " . imageLibraryCatalogName)
    } else if hasProjectImageCatalog && hasSharedImageCatalog {
        LogOperationFailed(operationTrace, A_LineNumber, "Image Library Catalog with the same name found in both Images and Project: " . imageLibraryCatalogName)
    } else {
        imageLibraryCatalogFilePath := hasProjectImageCatalog ? projectImageCatalogFilePath : sharedImageCatalogFilePath
        catalogDirectory            := system["Directories"][hasProjectImageCatalog ? "Project" : "Images"]
        imageLibraryCatalogHash     := GetFileHash(imageLibraryCatalogFilePath, "SHA-256")
        imageLibraryCatalogContent  := ReadFileOnHashMatch(imageLibraryCatalogFilePath, imageLibraryCatalogHash)
        imageLibraryCatalogEntries  := ParseDelimitedRowsToArrayOfMaps(imageLibraryCatalogContent, "|", "Image Library Data Reference|Data Identifier|Display Resolution|DPI Scale|Horizontal Range|Vertical Range")
    }

    variants          := system["Constants"]["Image Variant Preset"].Clone()
    displayResolution := system["Environment"]["Display Resolution Identifier"] . ""
    dpiScale          := system["Environment"]["DPI Scale Identifier"] . ""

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

    pngBase64Signature           := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["File Signatures"], "Extension", "png")["Maximum Base64 Signature"]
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
        libraryDataEntries := ParseDelimitedRowsToArrayOfMaps(libraryDataContent, "|", "Name|Variant|Data Identifier|SHA-256|Base64")

        for image in relevantImages {
            for libraryData in libraryDataEntries {
                if image["Data Identifier"] = libraryData["Data Identifier"] && uniqueDataArgument = image["Image Library Data Reference"] {
                    if !libraryData.Has("Directory") {
                        libraryData["Directory"] := image["Image Library Data Reference"]
                        libraryData["Filename"]  := libraryData["Name"] . " (" . variants[libraryData["Variant"]] . ").png"
                        libraryData["SHA-256"]   := DecodeBaseToSha256Hex(libraryData["SHA-256"], 86)
                        libraryData["Base64"]    := pngBase64Signature . libraryData["Base64"]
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
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [imageLibraryCatalogPath, extractDirectory], "Extract Images from Catalog to Directory")
    operationTrace := LogOperationStart(operationTrace)

    imageLibraryCatalogHash    := GetFileHash(imageLibraryCatalogPath, "SHA-256")
    imageLibraryCatalogContent := ReadFileOnHashMatch(imageLibraryCatalogPath, imageLibraryCatalogHash)
    imageLibraryCatalogEntries := ParseDelimitedRowsToArrayOfMaps(imageLibraryCatalogContent)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("Data Identifier", imageLibraryCatalogEntries)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("DPI Scale", imageLibraryCatalogEntries)
    imageLibraryCatalogEntries := ConvertValueForKeyInArrayOfMapsToInteger("Display Resolution", imageLibraryCatalogEntries)
    imageLibraryCatalogPathComponents := GetPathComponents(imageLibraryCatalogPath)

    for image in imageLibraryCatalogEntries {
        image["DPI Scale"]          := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Constants"]["DPI Scales"], "Identifier", image["DPI Scale"])["DPI Scale"]
        image["Display Resolution"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Constants"]["Display Resolutions"], "Identifier", image["Display Resolution"])["Display Resolution"]

        if IsInteger(image["Image Library Data Reference"]) {
            image["Image Library Data Reference"] := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["Applications"], "Counter", image["Image Library Data Reference"])["Name"]
        }
    }

    pngBase64Signature   := ExtractRowMapFromArrayOfMapsForKeyValueMatch(system["Mappings"]["File Signatures"], "Extension", "png")["Maximum Base64 Signature"]
    uniqueDataReferences := ExtractUniqueValuesForKeyFromArrayOfMaps(imageLibraryCatalogEntries, "Image Library Data Reference")
    for uniqueDataReference in uniqueDataReferences {
        EnsureDirectoryExists(extractDirectory . uniqueDataReference . "\")

        imageLibraryDataFilePath := imageLibraryCatalogPathComponents["Directory"] . "Image Library Data (" . uniqueDataReference . ").csv"
        imageLibraryDataHash     := GetFileHash(imageLibraryDataFilePath, "SHA-256")
        imageLibraryDataContent  := ReadFileOnHashMatch(imageLibraryDataFilePath, imageLibraryDataHash)
        imageLibraryDataEntries  := ParseDelimitedRowsToArrayOfMaps(imageLibraryDataContent)
        imageLibraryDataEntries  := ConvertValueForKeyInArrayOfMapsToInteger("Data Identifier", imageLibraryDataEntries)

        uniqueImageDataDirectories := []
        for image in imageLibraryCatalogEntries {
            if uniqueDataReference != image["Image Library Data Reference"] {
                continue
            }

            imageData      := ExtractRowMapFromArrayOfMapsForKeyValueMatch(imageLibraryDataEntries, "Data Identifier", image["Data Identifier"])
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

            imageData      := ExtractRowMapFromArrayOfMapsForKeyValueMatch(imageLibraryDataEntries, "Data Identifier", image["Data Identifier"])
            imageDirectory := extractDirectory . image["Image Library Data Reference"] . "\" . imageData["Name"] . " (" . imageData["Variant"] . ")\"
            imageFilename  := image["Display Resolution"] . " @ " . image["DPI Scale"] . " (" . image["Horizontal Range"] . ", " . image["Vertical Range"] . ").png"
            imageBase64    := pngBase64Signature . imageData["Base64"]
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
            "). Failed after " . imageSearchResults["Passes Attempted"] . " passes with " . imageSearchResults["Polling Interval"] . " milliseconds polling interval (timeout: " . imageSearchResults["Timeout Seconds"] . " seconds).")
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
        }

        gdiPlusStartupInputBuffer := Buffer((A_PtrSize = 8) ? 24 : 16, 0)
        NumPut("UInt", 1, gdiPlusStartupInputBuffer, 0)

        gdiplusStartupPointer := DllCall("Kernel32\GetProcAddress", "Ptr", gdiPlusModuleHandle, "AStr", "GdiplusStartup", "Ptr")
        gdiPlusStartupResult  := DllCall(gdiplusStartupPointer, "Ptr*", &gdiPlusStartupToken, "Ptr", gdiPlusStartupInputBuffer.Ptr, "Ptr", 0, "UInt")
        if gdiPlusStartupResult != 0 {
            gdiPlusStartupToken := 0

            LogOperationFailed(operationTrace, A_LineNumber, "Failed to initialize Windows GDI+. [GdiPlus\GdiplusStartup, GDI+ Status Code: " . gdiPlusStartupResult . "]")
        }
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

SearchForDirectoryImage(directoryName, imageName, timeoutSeconds := 60, variant := "") {
    static timingBuffer     := Buffer(24, 0)
    static qpcPrePointer    := timingBuffer.Ptr
    static timestampPointer := timingBuffer.Ptr + 8
    static qpcPostPointer   := timingBuffer.Ptr + 16

    DllCall("QueryPerformanceCounter", "Ptr", qpcPrePointer)
    DllCall("GetSystemTimePreciseAsFileTime", "Ptr", timestampPointer)
    DllCall("QueryPerformanceCounter", "Ptr", qpcPostPointer)

    static methodName := A_ThisFunc
    if !(methodRegistry.Has(methodName) && methodRegistry[methodName].Has("Registered")) {
        RegisterMethod("directoryName As String, imageName As String, timeoutSeconds As Integer [Optional: 60], variant As String [Optional]", methodName, A_LineFile, A_LineNumber + 4, Map(
            "Polling Interval", Map("Default", 250, "Floor", 50, "Ceiling", 5000)
        ))
    }
    operationTrace := BuildOperationTrace(methodName, NumGet(qpcPrePointer, "Int64"), NumGet(timestampPointer, "Int64"), NumGet(qpcPostPointer, "Int64"), [directoryName, imageName, timeoutSeconds, variant])

    settings := methodRegistry[methodName]["Settings"]

    pollingIntervalMilliseconds := settings["Polling Interval"]["Value"]

    static maximumVariantCount := 16

    if !imageRegistry.Has(directoryName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Directory name for image not found: " . directoryName)
    }

    if !imageRegistry[directoryName].Has(imageName) {
        LogOperationFailed(operationTrace, A_LineNumber, "Image name not found: " . imageName)
    }

    if timeoutSeconds < 0 {
        timeoutSeconds := 0
    }

    variant := StrLower(variant)
    if variant = "" {
        directoryImageVariants := imageRegistry[directoryName][imageName]
    } else {
        directoryImageVariants := []
        for directoryImageVariant in imageRegistry[directoryName][imageName] {
            if variant = directoryImageVariant["Variant"] {
                directoryImageVariants.Push(directoryImageVariant)
            }
        }

        if directoryImageVariants.Length = 0 {
            LogOperationFailed(operationTrace, A_LineNumber, "Variant not found: " . variant)
        }
    }

    if directoryImageVariants.Length > maximumVariantCount {
        LogOperationFailed(operationTrace, A_LineNumber, "Variant count exceeds maximum of " . maximumVariantCount . ": " . directoryImageVariants.Length)
    }

    imageSearchResults := Map(
        "Directory",        directoryName,
        "Name",             imageName,
        "Timeout Seconds",  timeoutSeconds,
        "Polling Interval", pollingIntervalMilliseconds,
        "Passes Attempted", 0,
        "Success",          false
    )

    loadedImageVariants         := []
    overlayWasVisible           := false
    previousPixelCoordinateMode := ""

    try {
        for directoryImageVariant in directoryImageVariants {
            loadedImageVariants.Push(Map(
                "Bitmap Handle",          0,
                "Search Target",          "",
                "Path",                   directoryImageVariant["Path"],
                "Variant",                directoryImageVariant["Variant"],
                "Width",                  directoryImageVariant["Width"],
                "Height",                 directoryImageVariant["Height"],
                "Horizontal Range Start", directoryImageVariant["Horizontal Range Start"],
                "Vertical Range Start",   directoryImageVariant["Vertical Range Start"],
                "Horizontal Range End",   directoryImageVariant["Horizontal Range End"],
                "Vertical Range End",     directoryImageVariant["Vertical Range End"]
            ))
        }

        overlayWasVisible := DllCall("IsWindowVisible", "Ptr", overlay["GUI"].Hwnd, "Int") != 0
        if overlayWasVisible {
            OverlaySetVisibility("Hide")
        }

        horizontalCoordinate := 0
        verticalCoordinate   := 0

        qpcFrequency         := system["Environment"]["QPC Frequency"]
        timeoutTicks         := timeoutSeconds * qpcFrequency
        pollingIntervalTicks := (pollingIntervalMilliseconds * qpcFrequency) // 1000

        searchStartCounter := 0
        DllCall("QueryPerformanceCounter", "Int64*", &searchStartCounter)
        deadlineCounter := searchStartCounter + timeoutTicks

        passesAttempted := 0

        previousPixelCoordinateMode := CoordMode("Pixel", "Screen")
        Loop {
            passStartCounter := 0
            DllCall("QueryPerformanceCounter", "Int64*", &passStartCounter)

            passesAttempted += 1
            imageSearchResults["Passes Attempted"] := passesAttempted

            for loadedImageVariant in loadedImageVariants {
                if !loadedImageVariant["Bitmap Handle"] {
                    bitmapHandle := LoadPicture(loadedImageVariant["Path"])
                    if !bitmapHandle {
                        LogOperationFailed(operationTrace, A_LineNumber, "Failed to load image into memory: " . loadedImageVariant["Path"])
                    }

                    loadedImageVariant["Bitmap Handle"] := bitmapHandle
                    loadedImageVariant["Search Target"] := "HBITMAP:*" . bitmapHandle
                }

                if ImageSearch(&horizontalCoordinate, &verticalCoordinate, loadedImageVariant["Horizontal Range Start"], loadedImageVariant["Vertical Range Start"], loadedImageVariant["Horizontal Range End"], loadedImageVariant["Vertical Range End"], loadedImageVariant["Search Target"]) {
                    horizontalCoordinate := horizontalCoordinate + (loadedImageVariant["Width"] // 2)
                    verticalCoordinate   := verticalCoordinate + (loadedImageVariant["Height"] // 2)

                    imageSearchResults["Variant"]         := loadedImageVariant["Variant"]
                    imageSearchResults["Coordinate Pair"] := horizontalCoordinate . "x" . verticalCoordinate
                    imageSearchResults["Success"]         := true

                    break 2
                }
            }

            currentCounter := 0
            DllCall("QueryPerformanceCounter", "Int64*", &currentCounter)
            if currentCounter >= deadlineCounter {
                break
            }

            remainingPassTicks     := (passStartCounter + pollingIntervalTicks) - currentCounter
            remainingDeadlineTicks := deadlineCounter - currentCounter

            if remainingPassTicks > 0 {
                if remainingPassTicks < remainingDeadlineTicks {
                    remainingSleepTicks := remainingPassTicks
                } else {
                    remainingSleepTicks := remainingDeadlineTicks
                }

                sleepMilliseconds := (remainingSleepTicks * 1000) // qpcFrequency
                if sleepMilliseconds > 0 {
                    Sleep(sleepMilliseconds)
                }
            }
        }
    } finally {
        if previousPixelCoordinateMode != "" {
            CoordMode("Pixel", previousPixelCoordinateMode)
        }

        for loadedImageVariant in loadedImageVariants {
            if loadedImageVariant["Bitmap Handle"] {
                DllCall("DeleteObject", "Ptr", loadedImageVariant["Bitmap Handle"], "Int")
            }
        }

        if overlayWasVisible {
            OverlaySetVisibility("Show")
        }
    }

    return imageSearchResults
}