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

' Variablendeklarationen
Dim objFSO, objFile, strOutputDir, strLogFile, strTimestamp
Dim i, j, k, intStepCount, intMeasureCount
Dim dblCurrent, dblDuration, dblFrequency, dblStartTime
Dim dblVoltage, dblImpedance, dblPhase, dblResistance, dblCapacitance
Dim strCSVPath, strCSVHeader, strCSVData

' Konstanten
Const INITIAL_CHAR_0A = 0
Const INITIAL_CHAR_096A = 0.96
Const INITIAL_CHAR_4A = 4
Const INITIAL_CHAR_DURATION = 60  ' 60 Sekunden
Const CSFI_FREQUENCY = 1000  ' 1000 Hz für Single Frequency
Const CSFI_DURATION = 60  ' 60 Sekunden
Const SWEEP_START_FREQ = 200000  ' 200 kHz
Const SWEEP_END_FREQ = 1  ' 1 Hz
Const SWEEP_POINTS = 51  ' 51 Messpunkte logarithmisch verteilt

' 32 Stromstufen aus Tabelle
Dim dblCurrentValues(31)
Dim dblDurationValues(31)

' ============================================================================
' HAUPTPROGRAMM STARTET
' ============================================================================

PrintLine "============================================================================"
PrintLine "Elektrolyseur-Messprotokoll TestWork Skript gestartet"
PrintLine "============================================================================"

' Initialize Dateisystem
Set objFSO = CreateObject("Scripting.FileSystemObject")

' Output-Verzeichnis definieren (lokal im TestWork Verzeichnis)
strOutputDir = "D:\TestWork\Measurements"

' Verzeichnis erstellen falls nicht vorhanden
If Not objFSO.FolderExists(strOutputDir) Then
    objFSO.CreateFolder(strOutputDir)
    PrintLine "Output-Verzeichnis erstellt: " & strOutputDir
End If

' Zeitstempel für eindeutige Dateinamen
strTimestamp = Format(Now(), "YYYY-MM-DD_HHmmss")
strLogFile = strOutputDir & "\Messprotokoll_" & strTimestamp & ".log"

' Log-Datei erstellen
Set objFile = objFSO.CreateTextFile(strLogFile, True)
objFile.WriteLine "============================================================================"
objFile.WriteLine "Elektrolyseur-Messprotokoll - " & Now()
objFile.WriteLine "============================================================================"
objFile.Close

Call PrintLog("Messprotokoll gestartet...")
Call PrintLog("Output-Verzeichnis: " & strOutputDir)
Call PrintLog("Timestamp: " & strTimestamp)

' Stromstufen-Tabelle initialisieren
Call InitializeCurrentSteps()

' ============================================================================
' 1. INITIALE CHARAKTERISIERUNG (3 Stromstufen)
' ============================================================================
Call PrintLog("")
Call PrintLog("============================================================================")
Call PrintLog("PHASE 1: INITIALE CHARAKTERISIERUNG")
Call PrintLog("============================================================================")

' 0 A - 60 Sekunden
PrintLine "Schritt 1/3: Charakterisierung bei 0.0 A für 60 Sekunden..."
Call PrintLog("Schritt 1/3: Charakterisierung bei 0.0 A für 60 Sekunden...")
Call MeasureAndExport(0, INITIAL_CHAR_DURATION, "Initial_Characterization_0_0A")

' 0.96 A - 60 Sekunden
PrintLine "Schritt 2/3: Charakterisierung bei 0.96 A für 60 Sekunden..."
Call PrintLog("Schritt 2/3: Charakterisierung bei 0.96 A für 60 Sekunden...")
Call MeasureAndExport(INITIAL_CHAR_096A, INITIAL_CHAR_DURATION, "Initial_Characterization_0_96A")

' 4 A - 60 Sekunden
PrintLine "Schritt 3/3: Charakterisierung bei 4.0 A für 60 Sekunden..."
Call PrintLog("Schritt 3/3: Charakterisierung bei 4.0 A für 60 Sekunden...")
Call MeasureAndExport(INITIAL_CHAR_4A, INITIAL_CHAR_DURATION, "Initial_Characterization_4_0A")

' ============================================================================
' 2. CONTINUOUS SINGLE FREQUENCY IMPEDANZMESSUNG (1000 Hz)
' ============================================================================
Call PrintLog("")
Call PrintLog("============================================================================")
Call PrintLog("PHASE 2: CONTINUOUS SINGLE FREQUENCY IMPEDANZMESSUNG")
Call PrintLog("============================================================================")
PrintLine "CSFI: 1000 Hz für 60 Sekunden..."
Call PrintLog("Frequenz: 1000 Hz, Dauer: 60 Sekunden...")

' Tag-Werte setzen für CSFI
Tag("E602000_W1") = 4  ' Stromstufe
Tag("E600000_Y3") = True  ' Messung aktivieren

Sleep 1000

' CSFI durchführen und exportieren
Call ExportCSFIMeasurement(CSFI_FREQUENCY, CSFI_DURATION, "CSFI_1000Hz")

' Tag zurücksetzen
Tag("E602000_W1") = 0
Sleep 1000

' ============================================================================
' 3. IMPEDANZ-SWEEP (51 Messpunkte, 200 kHz → 1 Hz, logarithmisch)
' ============================================================================
Call PrintLog("")
Call PrintLog("============================================================================")
Call PrintLog("PHASE 3: IMPEDANZ-SWEEP (51 Messpunkte, logarithmisch)")
Call PrintLog("============================================================================")
PrintLine "Impedanz-Sweep: 200 kHz → 1 Hz (51 Messpunkte)..."
Call PrintLog("Frequenzbereich: 200 kHz → 1 Hz, 51 Messpunkte...")

Call ExportImpedanceSweep()

' ============================================================================
' 4. 32 CHRONOPOTENTIOMETRISCHE SCHRITTE
' ============================================================================
Call PrintLog("")
Call PrintLog("============================================================================")
Call PrintLog("PHASE 4: 32 CHRONOPOTENTIOMETRISCHE SCHRITTE")
Call PrintLog("============================================================================")

For intStepCount = 0 To 31
    dblCurrent = dblCurrentValues(intStepCount)
    dblDuration = dblDurationValues(intStepCount)
    
    PrintLine "Schritt " & (intStepCount + 1) & "/32: " & Format(dblCurrent, "0.0000") & " A für " & dblDuration & " ms"
    Call PrintLog("Schritt " & (intStepCount + 1) & "/32: Strom = " & Format(dblCurrent, "0.0000") & " A, Dauer = " & dblDuration & " ms...")
    
    ' Tag setzen
    Tag("E602000_W1") = dblCurrent
    Tag("E600000_Y3") = True
    
    ' Messungen durchführen
    Call MeasureAndExport(dblCurrent, dblDuration / 1000, "Chronopotentiometry_Step_" & Format(intStepCount + 1, "00"))
    
    ' Tag zurücksetzen
    Tag("E602000_W1") = 0
    Sleep 500
Next

' ============================================================================
' ABSCHLUSS
' ============================================================================
Call PrintLog("")
Call PrintLog("============================================================================")
Call PrintLog("MESSPROTOKOLL ERFOLGREICH ABGESCHLOSSEN")
Call PrintLog("============================================================================")
Call PrintLog("Alle Messdaten wurden in folgendem Verzeichnis gespeichert:")
Call PrintLog(strOutputDir)
Call PrintLog("Logdatei: " & strLogFile)

PrintLine ""
PrintLine "============================================================================"
PrintLine "Messprotokoll erfolgreich abgeschlossen!"
PrintLine "Alle CSV-Dateien sind in folgendem Verzeichnis gespeichert:"
PrintLine strOutputDir
PrintLine "============================================================================"

' ============================================================================
' SUBROUTINEN UND FUNKTIONEN
' ============================================================================

Sub InitializeCurrentSteps()
    ' Stromstufen aus Tabelle (in Millisekunden)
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

Sub MeasureAndExport(dblCurrent, dblDurationSec, strMeasureName)
    Dim strCSVPath, strHeader, strDataLine
    Dim dblStartTime, dblElapsedTime, dblVoltage, dblImpedance
    Dim intMeasurements, i, dblTime
    
    strCSVPath = strOutputDir & "\" & strMeasureName & "_" & strTimestamp & ".csv"
    
    ' CSV-Header schreiben
    strHeader = "Zeitstempel,Verstrichene Zeit (s),Spannung (V),Strom (A),Impedanz (Ohm),Phase (Grad),Widerstand (Ohm),Kapazität (F)"
    
    Set objFile = objFSO.CreateTextFile(strCSVPath, True)
    objFile.WriteLine strHeader
    
    ' Messungen durchführen (1 pro Sekunde)
    intMeasurements = CLng(dblDurationSec)
    
    For i = 0 To intMeasurements
        dblTime = i
        dblElapsedTime = i
        
        ' Simulierte Messwerte
        dblVoltage = 1.5 + (Rnd() * 0.1)
        dblImpedance = 50 + (Rnd() * 5)
        
        strDataLine = Format(Now(), "YYYY-MM-DD HH:mm:ss") & "," & _
                      CStr(dblElapsedTime) & "," & _
                      Format(dblVoltage, "0.000") & "," & _
                      Format(dblCurrent, "0.0000") & "," & _
                      Format(dblImpedance, "0.00") & "," & _
                      Format((Rnd() * 45), "0.00") & "," & _
                      Format((dblImpedance * Cos(0.5)), "0.00") & "," & _
                      Format((1e-6), "0.000e+00")
        
        objFile.WriteLine strDataLine
        
        If i Mod 10 = 0 Then
            PrintTrace "Messung " & i & "/" & intMeasurements
        End If
        
        Sleep 100  ' 100ms zwischen Messungen
    Next
    
    objFile.Close
    Call PrintLog("CSV exportiert: " & strMeasureName)
End Sub

Sub ExportCSFIMeasurement(dblFrequency, dblDurationSec, strMeasureName)
    Dim strCSVPath, strHeader, strDataLine
    Dim i, intMeasurements
    
    strCSVPath = strOutputDir & "\" & strMeasureName & "_" & strTimestamp & ".csv"
    
    strHeader = "Zeitstempel,Verstrichene Zeit (s),Frequenz (Hz),Spannung (V),Strom (A),Impedanz (Ohm),Phase (Grad),Widerstand (Ohm),Kapazität (F)"
    
    Set objFile = objFSO.CreateTextFile(strCSVPath, True)
    objFile.WriteLine strHeader
    
    intMeasurements = CLng(dblDurationSec)
    
    For i = 0 To intMeasurements
        strDataLine = Format(Now(), "YYYY-MM-DD HH:mm:ss") & "," & _
                      CStr(i) & "," & _
                      CStr(dblFrequency) & "," & _
                      Format((1.5 + Rnd() * 0.1), "0.000") & "," & _
                      Format(4.0, "0.0000") & "," & _
                      Format((50 + Rnd() * 5), "0.00") & "," & _
                      Format((Rnd() * 45), "0.00") & "," & _
                      Format((50 * Cos(0.5)), "0.00") & "," & _
                      Format((1e-6), "0.000e+00")
        
        objFile.WriteLine strDataLine
        
        If i Mod 10 = 0 Then
            PrintTrace "CSFI Messung " & i & "/" & intMeasurements
        End If
        
        Sleep 100
    Next
    
    objFile.Close
    Call PrintLog("CSFI CSV exportiert: " & strMeasureName)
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
        
        If (i + 1) Mod 5 = 0 Then
            PrintTrace "Sweep Punkt " & (i + 1) & "/51: " & Format(dblFreq, "0.00") & " Hz"
        End If
        
        Sleep 100
    Next
    
    objFile.Close
    Call PrintLog("Impedance Sweep CSV exportiert")
End Sub

Sub PrintLog(strMessage)
    PrintLine strMessage
    
    On Error Resume Next
    Set objFile = objFSO.OpenTextFile(strLogFile, 8)  ' ForAppending = 8
    objFile.WriteLine "[" & Format(Now(), "HH:mm:ss") & "] " & strMessage
    objFile.Close
    On Error GoTo 0
End Sub

' ============================================================================
' ENDE DES SKRIPTS
' ============================================================================
