' Alteration  '
' Conjuration '
' Destruction '
' Elementals  '
' Formatting  '
' Logging     '
' Sequencing  '
' Background  '
' Validation  '

Option Compare Text
Option Explicit

Public Const maximumNumberOfRowsInWorksheet As Long = 1048576
Public Const maximumNumberOfColumnsInWorksheet As Long = 16384

Public logEngineIsActive As Boolean
Public depth As Long
Public operationSequenceNumber As Long
Public baseQpc As LongLong
Public qpcFrequency As LongLong
Public baseUtcTimestamp As String
Public delimiter As String
Public helperColumn As String
Public formulaColumn As String
Public sortingColumn As String
Public templateVersion As String
Public cellStyles As Object
Public directories As Object
Public environment As Object
Public international As Object
Public methodRegistry As Object
Public report As Object
Public telemetry As Object
Public mainWorkbook As Workbook
Public aboutWorksheet As Worksheet
Public logWorksheet As Worksheet
Public runStatusWorksheet As Worksheet

Private Declare PtrSafe Function CloseHandle Lib "Kernel32" (ByVal objectHandle As LongPtr) As Long
Private Declare PtrSafe Function CreateFileW Lib "Kernel32" (ByVal filenamePointer As LongPtr, ByVal desiredAccess As Long, ByVal shareMode As Long, ByVal securityAttributesPointer As LongPtr, ByVal creationDisposition As Long, ByVal flagsAndAttributes As Long, ByVal templateFileHandle As LongPtr) As LongPtr
Private Declare PtrSafe Function FileTimeToSystemTime Lib "Kernel32" (ByRef fileTimeValue As LongLong, ByRef systemTime As SystemTimeStructure) As Long
Private Declare PtrSafe Function GetFileSizeEx Lib "Kernel32" (ByVal fileHandle As LongPtr, ByRef fileSize As LongLong) As Long
Private Declare PtrSafe Function GetTickCount64 Lib "Kernel32" () As LongLong
Private Declare PtrSafe Function QueryPerformanceCounter Lib "Kernel32" (ByRef queryPerformanceCounterValue As LongLong) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "Kernel32" (ByRef frequencyValue As LongLong) As Long
Private Declare PtrSafe Sub GetSystemTimePreciseAsFileTime Lib "Kernel32" (ByRef preciseFileTimeValue As LongLong)
Private Declare PtrSafe Sub Sleep Lib "Kernel32" (ByVal millisecondsToPause As Long)

Private Type OperationTrace
    operationSequenceNumber As Long
    methodName As String
    arguments As String
    qpcDelta As LongLong
End Type

Private Type SystemTimeStructure
    year As Integer
    month As Integer
    dayOfWeek As Integer
    day As Integer
    hour As Integer
    minute As Integer
    second As Integer
    milliseconds As Integer
End Type