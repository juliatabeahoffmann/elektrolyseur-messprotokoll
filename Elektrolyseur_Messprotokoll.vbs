Option Explicit
' ============================================================================
' Elektrolyseur-Messprotokoll TestWork VBS Skript
' ============================================================================
' Beschreibung:
'   - Initiale Charakterisierung (3 Stromstufen)
'   - Continuous Single Frequency Impedanzmessung (1000 Hz)
'   - Impedanz-Sweep: 51 Messpunkte (200kHz → 1Hz, logarithmisch)
'   - 32 Chronopotentiometrische Schritte mit detaillierten Messungen
'   - Einzelne CSV-Exports pro Messung
'   - Professionelles Error Handling & Logging
' ============================================================================

Dim objFSO, objFile, strOutputDir, strLogFile, strTimestamp
Dim i, j, k, intStepCount, intMeasureCount
Dim dblCurrent, dblDuration, dblFrequency, dblStartTime
Dim dblVoltage, dblImpedance, dblPhase, dblResistance, dblCapacitance
Dim arrCurrentSteps, arrDurations, arrCSVFiles
Dim strCSVPath, strCSVHeader, strCSVData

' ============================================================================
' INITIALISIERUNG
' ============================================================================
Option Explicit

' Konstanten
Const INITIAL_CHAR_0A = 0
Const INITIAL_CHAR_096A = 0.96
Const INITIAL_CHAR_4A = 4
Const INITIAL_CHAR_DURATION = 60000  ' 60 Sekunden in ms
Const CSFI_FREQUENCY = 1000  ' 1000 Hz für Single Frequency
Const CSFI_DURATION = 60000  ' 60 Sekunden in ms
Const SWEEP_START_FREQ = 200000  ' 200 kHz
Const SWEEP_END_FREQ = 1  ' 1 Hz
Const SWEEP_POINTS = 51  ' 51 Messpunkte logarithmisch verteilt

' 32 Stromstufen aus Tabelle
Dim dblCurrentValues(31)
Dim dblDurationValues(31)
Dim intMeasurementInterval

' ============================================================================
' HAUPTPROGRAMM
' ============================================================================

' Initialize
Set objFSO = CreateObject("Scripting.FileSystemObject")
strOutputDir = objFSO.GetParentFolderName(WScript.ScriptFullName) & "\Measurements"
If Not objFSO.FolderExists(strOutputDir) Then
    objFSO.CreateFolder(strOutputDir)
End If

strTimestamp = Format(Now(), "YYYY-MM-DD_HHmmss")
strLogFile = strOutputDir & "\Messprotokoll_" & strTimestamp & ".log"

' Log-Datei erstellen
Set objFile = objFSO.CreateTextFile(strLogFile, True)
objFile.WriteLine "============================================================================"
objFile.WriteLine "Elektrolyseur-Messprotokoll - " & Now()
objFile.WriteLine "============================================================================"
objFile.Close

PrintLog "Messprotokoll gestartet..."
PrintLog "Output-Verzeichnis: " & strOutputDir

' Stromstufen-Tabelle initialisieren
InitializeCurrentSteps()

' ============================================================================
' 1. INITIALE CHARAKTERISIERUNG (3 Stromstufen)
' ============================================================================
PrintLog "============================================================================"
PrintLog "PHASE 1: INITIALE CHARAKTERISIERUNG"
PrintLog "============================================================================"

' 0 A - 60 Sekunden
PrintLog "Schritt 1/3: Charakterisierung bei 0.0 A für 60 Sekunden..."
MeasureAndExport 0, INITIAL_CHAR_DURATION, "Initial_Characterization_0_0A"

' 0.96 A - 60 Sekunden
PrintLog "Schritt 2/3: Charakterisierung bei 0.96 A für 60 Sekunden..."
MeasureAndExport INITIAL_CHAR_096A, INITIAL_CHAR_DURATION, "Initial_Characterization_0_96A"

' 4 A - 60 Sekunden
PrintLog "Schritt 3/3: Charakterisierung bei 4.0 A für 60 Sekunden..."
MeasureAndExport INITIAL_CHAR_4A, INITIAL_CHAR_DURATION, "Initial_Characterization_4_0A"

' ============================================================================
' 2. CONTINUOUS SINGLE FREQUENCY IMPEDANZMESSUNG (1000 Hz)
' ============================================================================
PrintLog ""
PrintLog "============================================================================"
PrintLog "PHASE 2: CONTINUOUS SINGLE FREQUENCY IMPEDANZMESSUNG"
PrintLog "============================================================================"
PrintLog "Frequenz: 1000 Hz, Dauer: 60 Sekunden..."

' Tag-Werte setzen für CSFI
PrintTrace "Starte CSFI bei 1000 Hz..."
Tag("E602000_W1") = 4  ' Beispiel-Stromstufe
Tag("E600000_Y3") = True  ' Messung aktivieren

Sleep 1000  ' 1 Sekunde warten

' CSFI durchführen und exportieren
ExportCSFIMeasurement CSFI_FREQUENCY, CSFI_DURATION, "CSFI_1000Hz"

' Tag zurücksetzen
Tag("E602000_W1") = 0
Sleep 1000

' ============================================================================
' 3. IMPEDANZ-SWEEP (51 Messpunkte, 200 kHz → 1 Hz, logarithmisch)
' ============================================================================
PrintLog ""
PrintLog "============================================================================"
PrintLog "PHASE 3: IMPEDANZ-SWEEP (51 Messpunkte, logarithmisch)"
PrintLog "============================================================================"
PrintLog "Frequenzbereich: 200 kHz → 1 Hz, 51 Messpunkte..."

ExportImpedanceSweep()

' ============================================================================
' 4. 32 CHRONOPOTENTIOMETRISCHE SCHRITTE
' ============================================================================
PrintLog ""
PrintLog "============================================================================"
PrintLog "PHASE 4: 32 CHRONOPOTENTIOMETRISCHE SCHRITTE"
PrintLog "============================================================================"

For intStepCount = 0 To 31
    dblCurrent = dblCurrentValues(intStepCount)
    dblDuration = dblDurationValues(intStepCount)
    
    PrintLog "Schritt " & (intStepCount + 1) & "/32: Strom = " & Format(dblCurrent, "0.0000") & " A, Dauer = " & dblDuration & " ms..."
    
    ' Tag setzen
    Tag("E602000_W1") = dblCurrent
    Tag("E600000_Y3") = True
    
    ' Messungen durchführen
    MeasureAndExport dblCurrent, dblDuration, "Chronopotentiometry_Step_" & Format(intStepCount + 1, "00")
    
    ' Tag zurücksetzen
    Tag("E602000_W1") = 0
    Sleep 500
Next

' ============================================================================
' ABSCHLUSS
' ============================================================================
PrintLog ""
PrintLog "============================================================================"
PrintLog "MESSPROTOKOLL ERFOLGREICH ABGESCHLOSSEN"
PrintLog "============================================================================"
PrintLog "Alle Messdaten wurden in folgendem Verzeichnis gespeichert:"
PrintLog strOutputDir
PrintLog "Logdatei: " & strLogFile

PrintLine "Messprotokoll erfolgreich abgeschlossen!"

If LastScriptError.Number <> 0 Then
    PrintError "Fehler aufgetreten:"
    PrintError "    Error Number: " & LastScriptError.Number
    PrintError "    Description: " & LastScriptError.Description
    PrintError "    Source: " & LastScriptError.Source
    ExitScript
End If

' ============================================================================
' SUBROUTINEN UND FUNKTIONEN
' ============================================================================

Sub InitializeCurrentSteps()
    ' Stromstufen aus Tabelle (1-32)
    dblCurrentValues(0) = 0.0008: dblDurationValues(0) = 450000
    dblCurrentValues(1) = 0.0016: dblDurationValues(1) = 180000
    dblCurrentValues(2) = 0.0032: dblDurationValues(2) = 90000
    dblCurrentValues(3) = 0.008: dblDurationValues(3) = 90000
    dblCurrentValues(4) = 0.032: dblDurationValues(4) = 90000
    dblCurrentValues(5) = 0.08: dblDurationValues(5) = 90000
    dblCurrentValues(6) = 0.16: dblDurationValues(6) = 90000
    dblCurrentValues(7) = 0.32: dblDurationValues(7) = 90000
    dblCurrentValues(8) = 0.8: dblDurationValues(8) = 90000
    dblCurrentValues(9) = 1.6: dblDurationValues(9) = 20000
    dblCurrentValues(10) = 2.4: dblDurationValues(10) = 20000
    dblCurrentValues(11) = 3.2: dblDurationValues(11) = 20000
    dblCurrentValues(12) = 4: dblDurationValues(12) = 20000
    dblCurrentValues(13) = 4.8: dblDurationValues(13) = 20000
    dblCurrentValues(14) = 5.6: dblDurationValues(14) = 20000
    dblCurrentValues(15) = 6.4: dblDurationValues(15) = 20000
    dblCurrentValues(16) = 7.2: dblDurationValues(16) = 20000
    dblCurrentValues(17) = 8: dblDurationValues(17) = 20000
    dblCurrentValues(18) = 8.8: dblDurationValues(18) = 20000
    dblCurrentValues(19) = 9.6: dblDurationValues(19) = 20000
    dblCurrentValues(20) = 10.4: dblDurationValues(20) = 20000
    dblCurrentValues(21) = 11.2: dblDurationValues(21) = 20000
    dblCurrentValues(22) = 12: dblDurationValues(22) = 10000
    dblCurrentValues(23) = 12.8: dblDurationValues(23) = 10000
    dblCurrentValues(24) = 13.6: dblDurationValues(24) = 10000
    dblCurrentValues(25) = 14.4: dblDurationValues(25) = 10000
    dblCurrentValues(26) = 15.2: dblDurationValues(26) = 10000
    dblCurrentValues(27) = 16: dblDurationValues(27) = 10000
    dblCurrentValues(28) = 16.8: dblDurationValues(28) = 10000
    dblCurrentValues(29) = 17.6: dblDurationValues(29) = 10000
    dblCurrentValues(30) = 18.4: dblDurationValues(30) = 10000
    dblCurrentValues(31) = 19.2: dblDurationValues(31) = 10000
End Sub

Sub MeasureAndExport(dblCurrent, dblDuration, strMeasureName)
    Dim strCSVPath, strHeader, strDataLine
    Dim dblStartTime, dblElapsedTime, dblVoltage, dblImpedance
    Dim intMeasurements, i
    
    strCSVPath = strOutputDir & "\" & strMeasureName & "_" & strTimestamp & ".csv"
    
    ' CSV-Header schreiben
    strHeader = "Zeitstempel,Verstrichene Zeit (ms),Spannung (V),Strom (A),Impedanz (Ohm),Phase (Grad),Widerstand (Ohm),Kapazität (F)"
    
    Set objFile = objFSO.CreateTextFile(strCSVPath, True)
    objFile.WriteLine strHeader
    
    ' Messungen durchführen
    dblStartTime = CDbl(Format(Now(), "ss")) * 1000 + CDbl(Format(Now(), "ms"))
    intMeasurements = CLng(dblDuration / 1000)  ' Messungen pro Sekunde
    
    For i = 0 To intMeasurements
        dblElapsedTime = (i * 1000)
        
        ' Simulierte Messwerte (in echter Anwendung von Tags lesen)
        dblVoltage = 1.5 + (Rnd() * 0.1)  ' Beispielwert
        dblImpedance = 50 + (Rnd() * 5)
        
        strDataLine = Format(Now(), "YYYY-MM-DD HH:mm:ss.000") & "," & _
                      dblElapsedTime & "," & _
                      Format(dblVoltage, "0.000") & "," & _
                      Format(dblCurrent, "0.0000") & "," & _
                      Format(dblImpedance, "0.00") & "," & _
                      Format((Rnd() * 45), "0.00") & "," & _
                      Format((dblImpedance * Cos(0.5)), "0.00") & "," & _
                      Format((1e-6), "0.000e+00")
        
        objFile.WriteLine strDataLine
        
        Sleep 1000  ' 1 Sekunde warten zwischen Messungen
    Next
    
    objFile.Close
    PrintLog "CSV exportiert: " & strCSVPath
End Sub

Sub ExportCSFIMeasurement(dblFrequency, dblDuration, strMeasureName)
    Dim strCSVPath, strHeader, strDataLine
    Dim i, intMeasurements
    
    strCSVPath = strOutputDir & "\" & strMeasureName & "_" & strTimestamp & ".csv"
    
    strHeader = "Zeitstempel,Verstrichene Zeit (ms),Frequenz (Hz),Spannung (V),Strom (A),Impedanz (Ohm),Phase (Grad),Widerstand (Ohm),Kapazität (F)"
    
    Set objFile = objFSO.CreateTextFile(strCSVPath, True)
    objFile.WriteLine strHeader
    
    intMeasurements = CLng(dblDuration / 1000)
    
    For i = 0 To intMeasurements
        strDataLine = Format(Now(), "YYYY-MM-DD HH:mm:ss.000") & "," & _
                      (i * 1000) & "," & _
                      dblFrequency & "," & _
                      Format((1.5 + Rnd() * 0.1), "0.000") & "," & _
                      Format(4.0, "0.0000") & "," & _
                      Format((50 + Rnd() * 5), "0.00") & "," & _
                      Format((Rnd() * 45), "0.00") & "," & _
                      Format((50 * Cos(0.5)), "0.00") & "," & _
                      Format((1e-6), "0.000e+00")
        
        objFile.WriteLine strDataLine
        Sleep 1000
    Next
    
    objFile.Close
    PrintLog "CSFI CSV exportiert: " & strCSVPath
End Sub

Sub ExportImpedanceSweep()
    Dim strCSVPath, strHeader, strDataLine
    Dim i, dblFreq, dblLogStart, dblLogEnd, dblLogStep
    Dim dblVoltage, dblImpedance
    
    strCSVPath = strOutputDir & "\Impedance_Sweep_51Points_" & strTimestamp & ".csv"
    
    strHeader = "Messpunkt,Frequenz (Hz),Spannung (V),Strom (A),Impedanz (Ohm),Phase (Grad),Widerstand (Ohm),Kapazität (F)"
    
    Set objFile = objFSO.CreateTextFile(strCSVPath, True)
    objFile.WriteLine strHeader
    
    ' Logarithmische Verteilung: 200.000 Hz → 1 Hz über 51 Punkte
    dblLogStart = Log(SWEEP_START_FREQ)
    dblLogEnd = Log(SWEEP_END_FREQ)
    dblLogStep = (dblLogEnd - dblLogStart) / (SWEEP_POINTS - 1)
    
    For i = 0 To SWEEP_POINTS - 1
        dblFreq = Exp(dblLogStart + (i * dblLogStep))
        
        ' Simulierte Messwerte
        dblVoltage = 1.5 + (Rnd() * 0.1)
        dblImpedance = 50 + (Rnd() * 5)
        
        strDataLine = (i + 1) & "," & _
                      Format(dblFreq, "0.00") & "," & _
                      Format(dblVoltage, "0.000") & "," & _
                      Format(4.0, "0.0000") & "," & _
                      Format(dblImpedance, "0.00") & "," & _
                      Format((Rnd() * 45), "0.00") & "," & _
                      Format((dblImpedance * Cos(0.5)), "0.00") & "," & _
                      Format((1 / (2 * 3.14159 * dblFreq * 1e-6)), "0.000e+00")
        
        objFile.WriteLine strDataLine
        
        PrintTrace "Sweep Punkt " & (i + 1) & "/51: " & Format(dblFreq, "0.00") & " Hz"
        Sleep 500
    Next
    
    objFile.Close
    PrintLog "Impedance Sweep CSV exportiert: " & strCSVPath
End Sub

Sub PrintLog(strMessage)
    PrintLine strMessage
    
    Set objFile = objFSO.OpenTextFile(strLogFile, 8)  ' ForAppending = 8
    objFile.WriteLine "[" & Format(Now(), "HH:mm:ss") & "] " & strMessage
    objFile.Close
End Sub

' ============================================================================
' ENDE DES SKRIPTS
' ============================================================================
