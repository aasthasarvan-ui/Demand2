/**
 * Generates the complete, production-ready GaadiDispatch V17 VBA Macro Suite
 * split cleanly into 4 modular VBA Modules (< 52 KB each) so Excel VBE never hits
 * the 64 KB single-module / clipboard paste buffer limit:
 *
 *  - Module 1 (GaadiDispatch_Mod1_Core): Setup_Demand_System + Core Workflows (Macros 1-4, 11)
 *  - Module 2 (GaadiDispatch_Mod2_Ops_V17): Archive Ops & V17 Power Macros (Macros 5-10, 12, 13-19)
 *  - Module 3 (GaadiDispatch_Mod3_Render): Matrix/Row-Wise Renderers & 287K Colour Engine
 *  - Module 4 (GaadiDispatch_Mod4_Engine): Shared Helpers, Archive Sync, Page Setup & Col AA / POS1717 Matcher
 *
 * All helper Subs/Functions are Public so all 4 modules compile and call each other seamlessly.
 * All text uses pure ASCII so both `File -> Import File (.bas)` and `Insert -> Module + Paste` succeed.
 */

export type SplitVbaModuleId = 'mod1' | 'mod2' | 'mod3' | 'mod4';

export interface SplitVbaModule {
  id: SplitVbaModuleId;
  moduleName: string;
  fileName: string;
  title: string;
  subtitle: string;
  code: string;
  byteSize: number;
  lineCount: number;
}

export interface SplitVbaSuite {
  mod1: SplitVbaModule;
  mod2: SplitVbaModule;
  mod3: SplitVbaModule;
  mod4: SplitVbaModule;
  modules: [SplitVbaModule, SplitVbaModule, SplitVbaModule, SplitVbaModule];
}

const BASE_V16_VBA_URL = '/assets/aistudio/Paste_November_29__2026_-_9_58PM_0bdf22ab';

const V17_SETUP_BUTTONS_PATCH = `    AddSheetButtonV16 wsIn, "Run_Demand_In_Typed_Sequence", "1. Generate Demand", wsIn.Range("D1:E1").Left, wsIn.Range("D1").Top, 235, 19
    AddSheetButtonV16 wsIn, "Save_Current_Demand_Record", "2. Save Edited Demand", wsIn.Range("D2:E2").Left, wsIn.Range("D2").Top, 235, 19
    AddSheetButtonV16 wsIn, "Preview_Saved_Demand", "3. Preview Saved Demand", wsIn.Range("D3:E3").Left, wsIn.Range("D3").Top, 235, 19
    AddSheetButtonV16 wsIn, "Export_SAP_Punch_List", "4. SAP Punch List", wsIn.Range("D4:E4").Left, wsIn.Range("D4").Top, 235, 19
    AddSheetButtonV16 wsIn, "Backup_Demand_Archive", "5. Backup Archive", wsIn.Range("D5:E5").Left, wsIn.Range("D5").Top, 235, 19
    AddSheetButtonV16 wsIn, "Deduct_Archived_From_Cleaned", "6. Deduct Archived Qty", wsIn.Range("D6:E6").Left, wsIn.Range("D6").Top, 235, 19
    AddSheetButtonV16 wsIn, "Delete_Demand_And_Sync", "7. Delete Demand & Sync", wsIn.Range("D7:E7").Left, wsIn.Range("D7").Top, 235, 19
    AddSheetButtonV16 wsIn, "Daily_Summary_And_Clear", "8. Daily Summary & Clear", wsIn.Range("D8:E8").Left, wsIn.Range("D8").Top, 235, 19
    AddSheetButtonV16 wsIn, "Mark_SAP_OBD_Punched", "9. Mark SAP OBD / Punched", wsIn.Range("D9:E9").Left, wsIn.Range("D9").Top, 235, 19
    AddSheetButtonV16 wsIn, "Check_Remaining_Open_Balance", "10. Remaining Balance", wsIn.Range("D10:E10").Left, wsIn.Range("D10").Top, 235, 19
    AddSheetButtonV16 wsIn, "Import_Pending_Order_File", "11. Import Pending File", wsIn.Range("D11:E11").Left, wsIn.Range("D11").Top, 235, 19
    AddSheetButtonV16 wsIn, "Apply_All_Logic_And_Sync_Everything", "12. Apply All & Sync Everything", wsIn.Range("D12:E12").Left, wsIn.Range("D12").Top, 235, 20

    ' V17 EXTRA DISPATCH & ROW-WISE BUTTONS (Column G-H)
    AddSheetButtonV16 wsIn, "Build_Row_Wise_Demand_Sheet", "13. Row-Wise Demand Sheet", wsIn.Range("G1:H1").Left, wsIn.Range("G1").Top, 240, 19
    AddSheetButtonV16 wsIn, "Add_Party_To_Current_Demand", "14. Add Party to Active Truck", wsIn.Range("G2:H2").Left, wsIn.Range("G2").Top, 240, 19
    AddSheetButtonV16 wsIn, "Change_Vehicle_No_Current_Demand", "15. Change Gaadi No & Sync", wsIn.Range("G3:H3").Left, wsIn.Range("G3").Top, 240, 19
    AddSheetButtonV16 wsIn, "Delete_Selected_Row_Or_Column_And_Sync", "16. Delete Selected Row / Col", wsIn.Range("G4:H4").Left, wsIn.Range("G4").Top, 240, 19
    AddSheetButtonV16 wsIn, "Split_Selected_Rows_To_New_Truck", "17. Split Selected Rows to Truck", wsIn.Range("G5:H5").Left, wsIn.Range("G5").Top, 240, 19
    AddSheetButtonV16 wsIn, "Start_New_Day_With_Auto_Backup", "18. Start New Day (Backup & Clear)", wsIn.Range("G6:H6").Left, wsIn.Range("G6").Top, 240, 19
    AddSheetButtonV16 wsIn, "Add_Manual_Demand_Line", "19. Manual / POS / Open Market Add", wsIn.Range("G7:H7").Left, wsIn.Range("G7").Top, 240, 19
    AddSheetButtonV16 wsIn, "Build_Route_Wise_FG_Plans", "20. Route-Wise FG Plan & Sheets", wsIn.Range("G8:H8").Left, wsIn.Range("G8").Top, 240, 20

    ' Live Dashboard KPI Formulas (mirrors GaadiDispatch Web App)
    wsIn.Range("A5").Value = "LIVE DISPATCH SUMMARY"
    wsIn.Range("A5:B5").Merge
    wsIn.Range("A5").Font.Bold = True
    wsIn.Range("A5").Font.Color = RGB(255, 255, 255)
    wsIn.Range("A5").Interior.Color = RGB(31, 78, 120)
    wsIn.Range("A6").Value = "SAP Open Qty (Cleaned_Data):"
    wsIn.Range("B6").Formula = "=IFERROR(SUM(INDEX(Cleaned_Data!$A:$CZ,0,MATCH(""Open Quantity"",Cleaned_Data!$1:$1,0))),0)"
    wsIn.Range("A7").Value = "Archived Planned Qty:"
    wsIn.Range("B7").Formula = "=IFERROR(SUM(Demand_Archive!K:K),0)"
    wsIn.Range("A8").Value = "Archived Material Lines:"
    wsIn.Range("B8").Formula = "=IFERROR(MAX(0,COUNTA(Demand_Archive!A:A)-1),0)"
    wsIn.Range("A9").Value = "Pending Order Lines:"
    wsIn.Range("B9").Formula = "=IFERROR(MAX(0,COUNTA(Cleaned_Data!A:A)-1),0)"
    wsIn.Range("A6:A9").Font.Bold = True
    wsIn.Range("A6:A9").Interior.Color = RGB(241, 245, 249)
    wsIn.Range("B6:B9").Font.Bold = True
    wsIn.Range("B6:B9").NumberFormat = "#,##0"
    wsIn.Range("A5:B9").Borders.LineStyle = xlContinuous
    wsIn.Range("A5:B9").Borders.Weight = xlThin`;

const V17_OPS_MACROS_MOD2 = `
'====================================================================
' V17 POWER MACROS (13 TO 19) - MODULE 2
'====================================================================

' 13. BUILD COLOUR-CODED ROW-WISE DEMAND SHEET (Demand_Row_Wise)
Public Sub Build_Row_Wise_Demand_Sheet()
    Dim wb As Workbook
    Dim wsArch As Worksheet
    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_Archive") Then
        MsgBox "Demand_Archive sheet abhi khaali hai. Pehle ek Demand generate karein.", vbExclamation, "Row-Wise Demand"
        Exit Sub
    End If
    Set wsArch = wb.Worksheets("Demand_Archive")
    Application.ScreenUpdating = False
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Application.ScreenUpdating = True
    If SheetExistsV16(wb, "Demand_Row_Wise") Then
        wb.Worksheets("Demand_Row_Wise").Activate
    End If
    MsgBox "Demand_Row_Wise sheet updated with unique demand colours & live =SUM() formula!", vbInformation, "Row-Wise Ready"
End Sub

' 14. ADD EXTRA PARTY / AGENCY / POS TO ACTIVE DEMAND_VIEW & SYNC
Public Sub Add_Party_To_Current_Demand()
    Dim wb As Workbook, wsView As Worksheet, wsClean As Worksheet, wsArch As Worksheet
    Dim demandId As String, vehNo As String, colorCode As String, rawAdd As String
    Dim tokens As Collection, tok As Variant
    Dim dictAlready As Object
    Dim colSO As Long, colDR As Long, colParty As Long, colRoute As Long, colAg As Long, colCode As Long, colDesc As Long, colOpen As Long, colAA As Long
    Dim lastClean As Long, lastCol As Long, r As Long, addedCount As Long
    Dim drVal As String, altDrVal As String, agVal As String, soVal As String, partyVal As String, rtVal As String, pCode As String, pDesc As String, posVal As String, aaExtra As String
    Dim rawOpen As Double, alreadyQ As Double, availQ As Double, planKey As String
    Dim kRaw As String, kClean As String, kDigits As String
    Dim prevStatus As String, prevObd As String, nextArchR As Long
    Dim dtNow As Date

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Or Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Pehle Demand_View aur Cleaned_Data ready hone chahiye.", vbExclamation, "Add Party"
        Exit Sub
    End If
    Set wsView = wb.Worksheets("Demand_View")
    Set wsClean = wb.Worksheets("Cleaned_Data")
    Set wsArch = EnsureArchiveSheetV16(wb)

    demandId = Trim(CStr(wsView.Cells(2, 7).Value))
    vehNo = UCase(Trim(CStr(wsView.Cells(1, 2).Value)))
    colorCode = UCase(Trim(CStr(wsView.Cells(2, 2).Value)))
    If demandId = "" Or colorCode = "CLR-ALL" Or Right(UCase(demandId), 8) = "_DEMANDS" Then
        MsgBox "Single Demand ko Demand_View me kholein (Multi-demand view me Add Party allow nahi hai).", vbExclamation, "Single Demand Required"
        Exit Sub
    End If

    rawAdd = Trim(InputBox("Active Gaadi (" & vehNo & " / " & colorCode & ") me kaun si Agency / DR / POS / SO add karni hai?" & vbCrLf & "Space ya comma se alag likhein (e.g. 815 205 POS1717):", "14. Add Party to Active Truck"))
    If rawAdd = "" Then Exit Sub

    Set tokens = TokenizeInSequenceV16(rawAdd)
    If tokens.Count = 0 Then Exit Sub

    Application.ScreenUpdating = False
    On Error GoTo ErrAdd

    Set dictAlready = BuildPlannedQtyMapV16(wsArch)
    prevStatus = GetExistingStatusForIdV16(wsArch, demandId)
    If prevStatus = "" Then prevStatus = "Planned"
    prevObd = GetExistingObdNoForIdV16(wsArch, demandId)
    dtNow = Now

    colSO = FindColV16(wsClean, "Sales Order", 4)
    colDR = FindColV16(wsClean, "Sold-to Party", 18)
    colParty = FindColV16(wsClean, "Sold to Party Name", 19)
    colRoute = FindColV16(wsClean, "Route", 20)
    colAg = FindColV16(wsClean, "Agency", 21)
    colAA = FindPosOrAAColV17(wsClean)
    colCode = FindColV16(wsClean, "Product", 32)
    colDesc = FindColV16(wsClean, "Product Description", 33)
    colOpen = FindColV16(wsClean, "Open Quantity", 62)

    lastClean = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    lastCol = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    addedCount = 0
    nextArchR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row + 1

    For Each tok In tokens
        kRaw = UCase(Trim(CStr(tok)))
        kClean = Replace(Replace(kRaw, " ", ""), "-", "")
        kDigits = ExtractDigitsV16(kRaw)
        For r = 2 To lastClean
            rawOpen = Val(wsClean.Cells(r, colOpen).Value)
            If rawOpen > 0 Then
                altDrVal = UCase(CleanImportTokenV17(wsClean.Cells(r, colDR).Value))
                drVal = ResolveCleanCellDrV17(wsClean, r, colDR, colAA, lastCol)
                agVal = UCase(CleanImportTokenV17(wsClean.Cells(r, colAg).Value))
                soVal = UCase(CleanImportTokenV17(wsClean.Cells(r, colSO).Value))
                partyVal = ResolveCleanCellPartyV17(wsClean, r, colParty, lastCol)
                rtVal = Trim(CStr(wsClean.Cells(r, colRoute).Value))
                pCode = Trim(CStr(wsClean.Cells(r, colCode).Value))
                pDesc = Trim(CStr(wsClean.Cells(r, colDesc).Value))
                If pDesc = "" Then pDesc = pCode
                posVal = ""
                If colAA > 0 And colAA <= lastCol Then
                    posVal = UCase(CleanImportTokenV17(wsClean.Cells(r, colAA).Value))
                End If
                If lastCol >= 27 Then
                    aaExtra = UCase(CleanImportTokenV17(wsClean.Cells(r, 27).Value))
                    If aaExtra <> "" And aaExtra <> posVal Then
                        If posVal <> "" Then posVal = posVal & " / " & aaExtra Else posVal = aaExtra
                    End If
                End If
                If drVal = "" And posVal <> "" Then drVal = posVal

                If MatchesPartyTokenV16(drVal, agVal, soVal, partyVal, kRaw, kClean, kDigits, posVal, altDrVal) Then
                    planKey = drVal & "||" & soVal & "||" & UCase(pCode)
                    alreadyQ = 0
                    If dictAlready.Exists(planKey) Then alreadyQ = Val(dictAlready(planKey))
                    If alreadyQ >= rawOpen Then
                        dictAlready(planKey) = alreadyQ - rawOpen
                        availQ = 0
                    Else
                        availQ = rawOpen - alreadyQ
                        dictAlready(planKey) = 0
                    End If
                    If availQ > 0 Then
                        wsArch.Cells(nextArchR, 1).Value = demandId
                        wsArch.Cells(nextArchR, 2).Value = dtNow
                        wsArch.Cells(nextArchR, 3).Value = vehNo
                        wsArch.Cells(nextArchR, 4).Value = rtVal
                        wsArch.Cells(nextArchR, 5).Value = ExtractAgencyV16(agVal, partyVal)
                        wsArch.Cells(nextArchR, 6).Value = drVal
                        wsArch.Cells(nextArchR, 7).Value = soVal
                        wsArch.Cells(nextArchR, 8).Value = partyVal
                        wsArch.Cells(nextArchR, 9).Value = pCode
                        wsArch.Cells(nextArchR, 10).Value = pDesc
                        wsArch.Cells(nextArchR, 11).Value = availQ
                        wsArch.Cells(nextArchR, 12).Value = prevStatus
                        wsArch.Cells(nextArchR, 13).Value = prevObd
                        wsArch.Cells(nextArchR, 14).Value = colorCode
                        nextArchR = nextArchR + 1
                        addedCount = addedCount + 1
                    End If
                End If
            End If
        Next r
    Next tok

    If addedCount = 0 Then
        Application.ScreenUpdating = True
        MsgBox "Entered AG / DR / POS / SO ke liye koi unplanned remaining qty nahi mili.", vbInformation, "Add Party"
        Exit Sub
    End If

    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Call ReloadSingleDemandIntoViewV17(wb, wsArch, demandId)
    Application.ScreenUpdating = True
    MsgBox addedCount & " material line(s) " & vehNo & " (" & colorCode & ") me add karke sabhi sheets sync kar di gayi hain!", vbInformation, "Party Added"
    Exit Sub

ErrAdd:
    Application.ScreenUpdating = True
    MsgBox "Add Party error: " & Err.Description, vbCritical, "Error"
End Sub

' 15. CHANGE VEHICLE / GAADI NUMBER ON ACTIVE DEMAND & SYNC ALL SHEETS
Public Sub Change_Vehicle_No_Current_Demand()
    Dim wb As Workbook, wsView As Worksheet, wsArch As Worksheet
    Dim demandId As String, oldVeh As String, newVeh As String
    Dim lastR As Long, r As Long, hits As Long

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Or Not SheetExistsV16(wb, "Demand_Archive") Then
        MsgBox "Demand_View aur Demand_Archive sheet required hai.", vbExclamation, "Change Gaadi No"
        Exit Sub
    End If
    Set wsView = wb.Worksheets("Demand_View")
    Set wsArch = wb.Worksheets("Demand_Archive")

    demandId = Trim(CStr(wsView.Cells(2, 7).Value))
    oldVeh = UCase(Trim(CStr(wsView.Cells(1, 2).Value)))
    If demandId = "" Or Right(UCase(demandId), 8) = "_DEMANDS" Then
        MsgBox "Pehle kisi single Demand ko Demand_View me open karein.", vbExclamation, "Change Gaadi No"
        Exit Sub
    End If

    newVeh = UCase(Trim(InputBox("Demand ID: " & demandId & vbCrLf & "Current Gaadi No: " & oldVeh & vbCrLf & vbCrLf & "Naya Gaadi Number likhein:", "15. Change Gaadi No", oldVeh)))
    If newVeh = "" Or newVeh = oldVeh Then Exit Sub

    Application.ScreenUpdating = False
    lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    hits = 0
    For r = 2 To lastR
        If UCase(Trim(CStr(wsArch.Cells(r, 1).Value))) = UCase(demandId) Then
            wsArch.Cells(r, 3).Value = newVeh
            hits = hits + 1
        End If
    Next r

    wsView.Cells(1, 2).Value = newVeh
    Dim vLast As Long, vr As Long
    vLast = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    For vr = 5 To vLast - 1
        If Trim(CStr(wsView.Cells(vr, 5).Value)) <> "" Then
            wsView.Cells(vr, 2).Value = newVeh
        End If
    Next vr

    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Application.ScreenUpdating = True
    MsgBox "Gaadi No " & oldVeh & " -> " & newVeh & " (" & hits & " archive lines) update aur sabhi sheets sync ho gayi hain!", vbInformation, "Gaadi Updated"
End Sub

' 16. DELETE SELECTED ROW OR PRODUCT COLUMN IN DEMAND_VIEW & AUTO-SYNC
Public Sub Delete_Selected_Row_Or_Column_And_Sync()
    Dim wb As Workbook, wsView As Worksheet
    Dim totalCol As Long, lastRow As Long, actR As Long, actC As Long
    Dim ans As VbMsgBoxResult

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Then Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    If ActiveSheet.Name <> "Demand_View" Then
        wsView.Activate
        MsgBox "Demand_View me jis Row ya Product Column ko delete karna hai uske kisi cell par click karein, phir dobara ye button dabaiye.", vbInformation, "Select Cell First"
        Exit Sub
    End If

    totalCol = FindTotalColV16(wsView)
    lastRow = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    actR = ActiveCell.Row
    actC = ActiveCell.Column

    If actC >= 8 And actC < totalCol And actR <= 4 Then
        ans = MsgBox("Product Column '" & wsView.Cells(4, actC).Value & "' (" & wsView.Cells(3, actC).Value & ") ko puri demand se DELETE karke Archive sync karein?", vbYesNo + vbQuestion, "Delete Product Column")
        If ans <> vbYes Then Exit Sub
        wsView.Columns(actC).Delete
        Call Save_Current_Demand_Record
    ElseIf actR >= 5 And actR < lastRow Then
        ans = MsgBox("Row " & actR & " (" & wsView.Cells(actR, 7).Value & " / SO " & wsView.Cells(actR, 6).Value & ") ko DELETE karke Archive sync karein?", vbYesNo + vbQuestion, "Delete Party Row")
        If ans <> vbYes Then Exit Sub
        wsView.Rows(actR).Delete
        Call Save_Current_Demand_Record
    Else
        MsgBox "Party Row delete karne ke liye data row (Row 5 se TOTAL ke upar) par click karein, ya Product Column delete karne ke liye Material header (Row 3-4) par click karein.", vbInformation, "Delete Row / Column"
    End If
End Sub

' 17. SPLIT SELECTED ROW(S) IN DEMAND_VIEW TO A BRAND-NEW TRUCK (UNIQUE COLOUR)
Public Sub Split_Selected_Rows_To_New_Truck()
    Dim wb As Workbook, wsView As Worksheet, wsArch As Worksheet
    Dim oldId As String, newVeh As String, newId As String, newColor As String
    Dim totalCol As Long, lastRow As Long, r As Long, c As Long
    Dim selArea As Range, selRow As Range
    Dim movedRows As Object
    Dim nextArchR As Long, movedLines As Long, dtNow As Date

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Demand_View") Or Not SheetExistsV16(wb, "Demand_Archive") Then Exit Sub
    Set wsView = wb.Worksheets("Demand_View")
    Set wsArch = wb.Worksheets("Demand_Archive")

    If ActiveSheet.Name <> "Demand_View" Then
        wsView.Activate
        MsgBox "Demand_View me jo party row(s) dusri gaadi me shift karni hain unhe select karein, phir ye button dabaiye.", vbInformation, "Select Rows First"
        Exit Sub
    End If

    oldId = Trim(CStr(wsView.Cells(2, 7).Value))
    totalCol = FindTotalColV16(wsView)
    lastRow = wsView.Cells(wsView.Rows.Count, 1).End(xlUp).Row
    If oldId = "" Or totalCol <= 8 Or lastRow <= 5 Then Exit Sub

    Set movedRows = CreateObject("Scripting.Dictionary")
    For Each selArea In Selection.Areas
        For Each selRow In selArea.Rows
            If selRow.Row >= 5 And selRow.Row < lastRow Then
                movedRows(selRow.Row) = True
            End If
        Next selRow
    Next selArea

    If movedRows.Count = 0 Then
        MsgBox "Kam se kam 1 data row (Row 5 se TOTAL ke upar) select karein.", vbExclamation, "Split to New Truck"
        Exit Sub
    End If

    newVeh = UCase(Trim(InputBox(movedRows.Count & " selected row(s) ko kis NAYI GAADI me shift karna hai?", "17. Split to New Truck")))
    If newVeh = "" Then Exit Sub

    Application.ScreenUpdating = False
    dtNow = Now
    newId = BuildUniqueDemandIdV16(wb, newVeh, dtNow)
    newColor = GenerateUniqueColorCodeV16(wsArch, newId)
    nextArchR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row + 1
    movedLines = 0

    Dim rowKey As Variant, qVal As Double
    For Each rowKey In movedRows.Keys
        r = CLng(rowKey)
        For c = 8 To totalCol - 1
            qVal = Val(wsView.Cells(r, c).Value)
            If qVal > 0 Then
                wsArch.Cells(nextArchR, 1).Value = newId
                wsArch.Cells(nextArchR, 2).Value = dtNow
                wsArch.Cells(nextArchR, 3).Value = newVeh
                wsArch.Cells(nextArchR, 4).Value = Trim(CStr(wsView.Cells(r, 3).Value))
                wsArch.Cells(nextArchR, 5).Value = Trim(CStr(wsView.Cells(r, 4).Value))
                wsArch.Cells(nextArchR, 6).Value = Trim(CStr(wsView.Cells(r, 5).Value))
                wsArch.Cells(nextArchR, 7).Value = Trim(CStr(wsView.Cells(r, 6).Value))
                wsArch.Cells(nextArchR, 8).Value = Trim(CStr(wsView.Cells(r, 7).Value))
                wsArch.Cells(nextArchR, 9).Value = Trim(CStr(wsView.Cells(3, c).Value))
                wsArch.Cells(nextArchR, 10).Value = Trim(CStr(wsView.Cells(4, c).Value))
                wsArch.Cells(nextArchR, 11).Value = qVal
                wsArch.Cells(nextArchR, 12).Value = "Planned"
                wsArch.Cells(nextArchR, 13).Value = ""
                wsArch.Cells(nextArchR, 14).Value = newColor
                nextArchR = nextArchR + 1
                movedLines = movedLines + 1
            End If
        Next c
    Next rowKey

    For r = lastRow - 1 To 5 Step -1
        If movedRows.Exists(r) Then wsView.Rows(r).Delete
    Next r

    Call Save_Current_Demand_Record
    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Application.ScreenUpdating = True
    MsgBox movedRows.Count & " party row(s) (" & movedLines & " lines) nayi gaadi " & newVeh & " (" & newColor & " / " & newId & ") me shift ho gayi hain!", vbInformation, "Split Complete"
End Sub

' 18. START NEW DAY (AUTO-BACKUP ARCHIVE FIRST, THEN CLEAR FOR FRESH DAY)
Public Sub Start_New_Day_With_Auto_Backup()
    Dim wb As Workbook, wsArch As Worksheet, wsView As Worksheet
    Dim ans As VbMsgBoxResult
    Set wb = ThisWorkbook

    ans = MsgBox("Naya din shuru karein?" & vbCrLf & vbCrLf & "1. Pehle Demand_Archive ka automatic Backup sheet banega." & vbCrLf & "2. Uske baad Demand_Archive aur Demand_View clear ho jayenge." & vbCrLf & "3. Unique Colour Counter safe rahega (colours kabhi repeat nahi honge).", vbYesNo + vbQuestion, "18. Start New Day")
    If ans <> vbYes Then Exit Sub

    If SheetExistsV16(wb, "Demand_Archive") Then
        Set wsArch = wb.Worksheets("Demand_Archive")
        If wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row >= 2 Then
            Call Backup_Demand_Archive
            wsArch.Rows("2:" & wsArch.Rows.Count).ClearContents
        End If
    End If

    If SheetExistsV16(wb, "Demand_View") Then
        Set wsView = wb.Worksheets("Demand_View")
        wsView.Cells.Clear
    End If
    If SheetExistsV16(wb, "Demand_Row_Wise") Then wb.Worksheets("Demand_Row_Wise").Cells.Clear
    If SheetExistsV16(wb, "All_Demands_Merged") Then wb.Worksheets("All_Demands_Merged").Cells.Clear
    If SheetExistsV16(wb, "All_Demands_Individual") Then wb.Worksheets("All_Demands_Individual").Cells.Clear

    MsgBox "Purane din ka backup save ho gaya aur workspace naye din ke liye clean ready hai!", vbInformation, "New Day Ready"
End Sub

' 19. MANUAL / POS / OPEN MARKET DEMAND ADD (AUTO-LOOKS UP PRODUCT DESCRIPTION FROM CLEANED_DATA)
Public Sub Add_Manual_Demand_Line()
    Dim wb As Workbook, wsArch As Worksheet, wsClean As Worksheet, wsView As Worksheet, wsIn As Worksheet
    Dim targetDemandId As String, targetVeh As String, targetColor As String
    Dim appendActive As Boolean
    Dim chInput As String, channelTag As String, drCode As String, agNo As String, orderNo As String
    Dim partyName As String, prodCode As String, prodDesc As String, qtyStr As String
    Dim qtyVal As Double, dtNow As Date
    Dim colCode As Long, colDesc As Long, lastClean As Long, r As Long, nextArchR As Long
    Dim statusVal As String, obdVal As String

    Set wb = ThisWorkbook
    Set wsArch = EnsureArchiveSheetV16(wb)

    appendActive = False
    If SheetExistsV16(wb, "Demand_View") Then
        Set wsView = wb.Worksheets("Demand_View")
        targetDemandId = Trim(CStr(wsView.Cells(2, 7).Value))
        targetVeh = UCase(Trim(CStr(wsView.Cells(1, 2).Value)))
        targetColor = UCase(Trim(CStr(wsView.Cells(2, 2).Value)))
        If targetDemandId <> "" And targetColor <> "CLR-ALL" And Right(UCase(targetDemandId), 8) <> "_DEMANDS" Then
            If MsgBox("Active Demand (" & targetVeh & " / " & targetColor & ") me Manual / POS / Open Market line add karein?" & vbCrLf & "(Yes = Active Gaadi me jodein, No = Nayi Manual Gaadi Demand banayein)", vbYesNo + vbQuestion, "19. Manual Demand Entry") = vbYes Then
                appendActive = True
            End If
        End If
    End If

    If Not appendActive Then
        Dim defaultVeh As String
        If SheetExistsV16(wb, "Quick_Input") Then
            Set wsIn = wb.Worksheets("Quick_Input")
            defaultVeh = UCase(Trim(CStr(wsIn.Range("B1").Value)))
        End If
        targetVeh = UCase(Trim(InputBox("Gaadi / Vehicle Number likhein:", "19. Manual Demand - Gaadi No", defaultVeh)))
        If targetVeh = "" Then Exit Sub
        dtNow = Now
        targetDemandId = BuildUniqueDemandIdV16(wb, targetVeh, dtNow)
        targetColor = GenerateUniqueColorCodeV16(wsArch, targetDemandId)
    End If

    chInput = Trim(InputBox("Plan Type / Channel likhein:" & vbCrLf & "1 = Standard | 2 = POS | 3 = Open Market", "Plan Channel", "3"))
    If chInput = "2" Or UCase(chInput) = "POS" Then
        channelTag = "POS"
    ElseIf chInput = "3" Or InStr(1, UCase(chInput), "OPEN") > 0 Then
        channelTag = "OPEN_MARKET"
    Else
        channelTag = "STANDARD"
    End If

    drCode = UCase(Trim(InputBox("DR Code / POS Code likhein:", "DR / POS Code")))
    If drCode = "" Then Exit Sub
    agNo = Trim(InputBox("Agency / AG No likhein (optional):", "Agency No"))
    orderNo = UCase(Trim(InputBox("Order No / Sales Order (ya POS / Open Market Ref) likhein:", "Order No", IIf(channelTag = "POS", "POS-" & drCode, IIf(channelTag = "OPEN_MARKET", "OM-" & drCode, "")))))
    partyName = Trim(InputBox("Party Name likhein (blank chhodne par auto-name banega):", "Party Name"))
    If partyName = "" Then partyName = IIf(agNo <> "", "AG-" & agNo & " (" & drCode & ")", drCode) & " [" & channelTag & "]"

    prodCode = Trim(InputBox("Product / Material Code likhein (Description apne aap Cleaned_Data se aayega):", "Product Code"))
    If prodCode = "" Then Exit Sub

    prodDesc = ""
    If SheetExistsV16(wb, "Cleaned_Data") Then
        Set wsClean = wb.Worksheets("Cleaned_Data")
        colCode = FindColV16(wsClean, "Product", 32)
        colDesc = FindColV16(wsClean, "Product Description", 33)
        lastClean = wsClean.Cells(wsClean.Rows.Count, colCode).End(xlUp).Row
        For r = 2 To lastClean
            If UCase(Trim(CStr(wsClean.Cells(r, colCode).Value))) = UCase(prodCode) Then
                prodDesc = Trim(CStr(wsClean.Cells(r, colDesc).Value))
                If prodDesc <> "" Then Exit For
            End If
        Next r
    End If
    If prodDesc = "" Then prodDesc = prodCode
    prodDesc = Trim(InputBox("Product Description confirm/edit karein:", "Product Description", prodDesc))
    If prodDesc = "" Then prodDesc = prodCode

    qtyStr = Trim(InputBox("Dispatch Quantity likhein:", "Quantity", "1"))
    qtyVal = Val(qtyStr)
    If qtyVal <= 0 Then Exit Sub

    Application.ScreenUpdating = False
    statusVal = GetExistingStatusForIdV16(wsArch, targetDemandId)
    If statusVal = "" Then statusVal = IIf(channelTag = "STANDARD", "Planned", "Planned (" & channelTag & ")")
    obdVal = GetExistingObdNoForIdV16(wsArch, targetDemandId)
    dtNow = Now
    nextArchR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row + 1

    wsArch.Cells(nextArchR, 1).Value = targetDemandId
    wsArch.Cells(nextArchR, 2).Value = dtNow
    wsArch.Cells(nextArchR, 3).Value = targetVeh
    wsArch.Cells(nextArchR, 4).Value = IIf(channelTag = "OPEN_MARKET", "OPEN-MKT", IIf(channelTag = "POS", "POS", ""))
    wsArch.Cells(nextArchR, 5).Value = agNo
    wsArch.Cells(nextArchR, 6).Value = drCode
    wsArch.Cells(nextArchR, 7).Value = orderNo
    wsArch.Cells(nextArchR, 8).Value = partyName
    wsArch.Cells(nextArchR, 9).Value = prodCode
    wsArch.Cells(nextArchR, 10).Value = prodDesc
    wsArch.Cells(nextArchR, 11).Value = qtyVal
    wsArch.Cells(nextArchR, 12).Value = statusVal
    wsArch.Cells(nextArchR, 13).Value = obdVal
    wsArch.Cells(nextArchR, 14).Value = targetColor

    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Call ReloadSingleDemandIntoViewV17(wb, wsArch, targetDemandId)
    Application.ScreenUpdating = True
    MsgBox "Manual line (" & prodCode & " - " & prodDesc & ", Qty " & qtyVal & ") " & targetVeh & " (" & targetColor & ") me save & sync ho gayi hai!", vbInformation, "Manual Demand Saved"
End Sub
`;

const V17_RENDER_HELPERS_MOD3 = `
'====================================================================
' V17 ROW-WISE BUILDER & SINGLE DEMAND VIEW RELOADER - MODULE 3
'====================================================================

Public Sub Build_Row_Wise_Demand_Sheet_CoreV17(ByVal wb As Workbook, ByVal wsArch As Worksheet)
    Dim wsRW As Worksheet
    Dim lastR As Long, r As Long, outR As Long
    Dim arr As Variant
    Dim cCode As String, seedNum As Long, rowFill As Long, rowFont As Long
    Dim qtyVal As Double

    Set wsRW = GetOrCreateSheetV16(wb, "Demand_Row_Wise")
    wsRW.Cells.Clear

    wsRW.Range("A1:O1").Value = Array("SR", "Colour Code", "Demand ID", "Date Time", "Vehicle No", "Route", "AG No", "DR Code", "Sales Order", "Farmer / Party Name", "Material Code", "Product Description", "Dispatch Qty", "Status", "SAP OBD / Billing No")
    With wsRW.Range("A1:O1")
        .Interior.Color = RGB(15, 118, 110)
        .Font.Name = "Calibri"
        .Font.Size = 11
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
        .Borders.Weight = xlThin
    End With

    If wsArch Is Nothing Then
        ApplySheetLayoutAndPrintV16 wsRW, "Demand_Row_Wise", 5, 18
        Exit Sub
    End If

    lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    If lastR < 2 Then
        ApplySheetLayoutAndPrintV16 wsRW, "Demand_Row_Wise", 5, 18
        Exit Sub
    End If

    arr = wsArch.Range("A1:N" & lastR).Value
    outR = 1
    For r = 2 To UBound(arr, 1)
        qtyVal = Val(arr(r, 11))
        If Trim(CStr(arr(r, 1))) <> "" And qtyVal > 0 Then
            outR = outR + 1
            cCode = UCase(Trim(CStr(arr(r, 14))))
            If cCode = "" Then cCode = "CLR-001"
            seedNum = ColorCodeSeedNumberV16(cCode)
            rowFill = GetDemandRowFillColorBySlotV16(seedNum)
            rowFont = GetDemandFontColorBySlotV16(seedNum)

            wsRW.Cells(outR, 1).Value = outR - 1
            wsRW.Cells(outR, 2).Value = cCode
            wsRW.Cells(outR, 3).Value = CStr(arr(r, 1))
            wsRW.Cells(outR, 4).Value = arr(r, 2)
            wsRW.Cells(outR, 5).Value = CStr(arr(r, 3))
            wsRW.Cells(outR, 6).Value = CStr(arr(r, 4))
            wsRW.Cells(outR, 7).Value = CStr(arr(r, 5))
            wsRW.Cells(outR, 8).Value = CStr(arr(r, 6))
            wsRW.Cells(outR, 9).Value = CStr(arr(r, 7))
            wsRW.Cells(outR, 10).Value = CStr(arr(r, 8))
            wsRW.Cells(outR, 11).Value = CStr(arr(r, 9))
            wsRW.Cells(outR, 12).Value = CStr(arr(r, 10))
            wsRW.Cells(outR, 13).Value = qtyVal
            wsRW.Cells(outR, 14).Value = CStr(arr(r, 12))
            wsRW.Cells(outR, 15).Value = CStr(arr(r, 13))

            With wsRW.Range(wsRW.Cells(outR, 1), wsRW.Cells(outR, 15))
                .Interior.Color = rowFill
                .Font.Name = "Calibri"
                .Font.Size = 10
                .Font.Color = rowFont
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
            End With
            wsRW.Cells(outR, 13).NumberFormat = "0"
            wsRW.Cells(outR, 13).Font.Bold = True
        End If
    Next r

    If outR >= 2 Then
        Dim totR As Long
        totR = outR + 1
        wsRW.Cells(totR, 12).Value = "TOTAL QTY"
        wsRW.Cells(totR, 13).Formula = "=SUM(M2:M" & outR & ")"
        wsRW.Cells(totR, 13).NumberFormat = "0"
        With wsRW.Range(wsRW.Cells(totR, 1), wsRW.Cells(totR, 15))
            .Interior.Color = RGB(230, 244, 241)
            .Font.Bold = True
            .Borders.LineStyle = xlContinuous
            .Borders.Weight = xlThin
        End With
    End If

    ApplySheetLayoutAndPrintV16 wsRW, "Demand_Row_Wise", 5, 18
End Sub

Public Sub ReloadSingleDemandIntoViewV17(ByVal wb As Workbook, ByVal wsArch As Worksheet, ByVal targetId As String)
    Dim wsView As Worksheet
    Dim lastR As Long, r As Long
    Dim rowMap As Object, rowProdQty As Object, dictProds As Object, dP As Object
    Dim orderedRows As Collection
    Dim oKey As String, pKey As String, vNo As String, rtVal As String, agVal As String
    Dim drVal As String, soVal As String, ptVal As String, mCode As String, mDesc As String
    Dim qVal As Double, routeDisp As String, headerColorCode As String, chosenVeh As String
    Dim dtSaved As Date

    lastR = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    If lastR < 2 Then Exit Sub

    Set rowMap = CreateObject("Scripting.Dictionary")
    Set rowProdQty = CreateObject("Scripting.Dictionary")
    Set dictProds = CreateObject("Scripting.Dictionary")
    Set orderedRows = New Collection
    dtSaved = Now

    For r = 2 To lastR
        If UCase(Trim(CStr(wsArch.Cells(r, 1).Value))) = UCase(Trim(targetId)) Then
            If IsDate(wsArch.Cells(r, 2).Value) Then dtSaved = CDate(wsArch.Cells(r, 2).Value)
            vNo = UCase(Trim(CStr(wsArch.Cells(r, 3).Value)))
            If chosenVeh = "" Then chosenVeh = vNo
            rtVal = Trim(CStr(wsArch.Cells(r, 4).Value))
            If headerColorCode = "" Then headerColorCode = UCase(Trim(CStr(wsArch.Cells(r, 14).Value)))
            If routeDisp = "" And rtVal <> "" Then
                routeDisp = rtVal
            ElseIf routeDisp <> "" And rtVal <> "" And UCase(routeDisp) <> UCase(rtVal) Then
                routeDisp = "MULTI"
            End If
            agVal = Trim(CStr(wsArch.Cells(r, 5).Value))
            drVal = Trim(CStr(wsArch.Cells(r, 6).Value))
            soVal = Trim(CStr(wsArch.Cells(r, 7).Value))
            ptVal = Trim(CStr(wsArch.Cells(r, 8).Value))
            mCode = Trim(CStr(wsArch.Cells(r, 9).Value))
            mDesc = Trim(CStr(wsArch.Cells(r, 10).Value))
            qVal = Val(wsArch.Cells(r, 11).Value)

            oKey = drVal & "||" & soVal
            pKey = UCase(mCode) & "||" & UCase(mDesc)
            If Not rowMap.Exists(oKey) Then
                orderedRows.Add Array(orderedRows.Count + 1, oKey, vNo, rtVal, agVal, drVal, soVal, ptVal)
                rowMap.Add oKey, orderedRows.Count
                Set dP = CreateObject("Scripting.Dictionary")
                rowProdQty.Add oKey, dP
            End If
            rowProdQty(oKey)(pKey) = rowProdQty(oKey)(pKey) + qVal
            If Not dictProds.Exists(pKey) Then
                dictProds.Add pKey, Array(mCode, mDesc)
            End If
        End If
    Next r

    If orderedRows.Count = 0 Or dictProds.Count = 0 Then Exit Sub
    If headerColorCode = "" Then headerColorCode = "CLR-001"
    If routeDisp = "" Then routeDisp = "ALL"

    Set wsView = GetOrCreateSheetV16(wb, "Demand_View")
    wsView.Cells.Clear
    Call RenderDemandMatrixV16(wsView, targetId, headerColorCode, chosenVeh, routeDisp, dtSaved, orderedRows, rowProdQty, dictProds)
    Call HighlightOverOpenQtyV16(wb, wsView)
    ApplySheetLayoutAndPrintV16 wsView, "Demand_View", 2, 20
    If wsView.Rows(4).RowHeight < 32 Then wsView.Rows(4).RowHeight = 32
    wsView.Activate
End Sub
`;

const V17_AA_HELPERS_MOD4 = `
'====================================================================
' V17 COLUMN AA / POS TOKEN CLEANERS - MODULE 4
'====================================================================

Public Function CleanImportTokenV17(ByVal v As Variant) As String
    Dim s As String, u As String
    s = Trim(CStr(v))
    u = UCase(s)
    If u = "" Or u = "#" Or u = "-" Or u = "--" Or u = "NA" Or u = "N/A" Or u = "NONE" Or u = "NULL" Or u = "NOT ASSIGNED" Then
        CleanImportTokenV17 = ""
    Else
        CleanImportTokenV17 = s
    End If
End Function

Public Function FindPosOrAAColV17(ByVal wsClean As Worksheet) As Long
    Dim colIdx As Long
    colIdx = FindColV16(wsClean, "POS Code", 0)
    If colIdx = 0 Then colIdx = FindColV16(wsClean, "POS", 0)
    If colIdx = 0 Then colIdx = FindColV16(wsClean, "POS ID", 0)
    If colIdx = 0 Then colIdx = FindColV16(wsClean, "DR / POS", 0)
    If colIdx = 0 Then colIdx = FindColV16(wsClean, "DR/POS", 0)
    If colIdx = 0 Then
        If wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column >= 27 Then
            colIdx = 27
        End If
    End If
    FindPosOrAAColV17 = colIdx
End Function

Public Function ResolveCleanCellDrV17(ByVal wsClean As Worksheet, ByVal rowIdx As Long, ByVal colDR As Long, ByVal colPosAA As Long, ByVal lastCol As Long) As String
    Dim aaVal As String, posColVal As String
    If lastCol >= 27 Then aaVal = UCase(CleanImportTokenV17(wsClean.Cells(rowIdx, 27).Value))
    If colPosAA > 0 And colPosAA <= lastCol Then posColVal = UCase(CleanImportTokenV17(wsClean.Cells(rowIdx, colPosAA).Value))
    If aaVal <> "" Then
        ResolveCleanCellDrV17 = aaVal
    ElseIf posColVal <> "" Then
        ResolveCleanCellDrV17 = posColVal
    Else
        ResolveCleanCellDrV17 = UCase(CleanImportTokenV17(wsClean.Cells(rowIdx, colDR).Value))
    End If
End Function

Public Function ResolveCleanCellPartyV17(ByVal wsClean As Worksheet, ByVal rowIdx As Long, ByVal colParty As Long, ByVal lastCol As Long) As String
    Dim abVal As String
    If lastCol >= 28 Then abVal = CleanImportTokenV17(wsClean.Cells(rowIdx, 28).Value)
    If abVal <> "" Then
        ResolveCleanCellPartyV17 = abVal
    Else
        ResolveCleanCellPartyV17 = CleanImportTokenV17(wsClean.Cells(rowIdx, colParty).Value)
    End If
End Function

Public Function NormalizeSkuKeyV17(ByVal sCode As String) As String
    Dim u As String
    u = UCase(Trim(sCode))
    If u = "" Then
        NormalizeSkuKeyV17 = ""
        Exit Function
    End If
    If IsNumeric(u) Then
        Do While Len(u) > 1 And Left(u, 1) = "0"
            u = Mid(u, 2)
        Loop
    End If
    NormalizeSkuKeyV17 = u
End Function

' 20. BUILD ROUTE-WISE ORDER DEMAND SHEETS BASED ON CURRENT FG STOCK (Route_Summary + Route_<Route> per route)
Public Sub Build_Route_Wise_FG_Plans()
    Dim wb As Workbook, wsClean As Worksheet, wsArch As Worksheet, wsFg As Worksheet, wsSum As Worksheet, wsRt As Worksheet
    Dim colSO As Long, colDR As Long, colParty As Long, colRoute As Long, colAg As Long, colCode As Long, colDesc As Long, colOpen As Long, colAA As Long
    Dim lastClean As Long, lastCol As Long, lastFg As Long, lastArch As Long, r As Long
    Dim dictAlready As Object, dictFgGross As Object, dictFgPool As Object, dictCommitted As Object
    Dim dictRouteRows As Object, dictMatSeen As Object
    Dim drVal As String, soVal As String, rtVal As String, agVal As String, partyVal As String, mCode As String, mDesc As String, normSku As String, planKey As String
    Dim rawOpen As Double, alreadyQ As Double, netPending As Double, fgStockVal As Double
    Dim routeKey As Variant

    Set wb = ThisWorkbook
    If Not SheetExistsV16(wb, "Cleaned_Data") Then
        MsgBox "Cleaned_Data sheet nahi mili. Pehle 11. Import Pending File run karein.", vbExclamation, "Route-Wise FG Plan"
        Exit Sub
    End If
    Set wsClean = wb.Worksheets("Cleaned_Data")
    Set wsArch = EnsureArchiveSheetV16(wb)

    colSO = FindColV16(wsClean, "Sales Order", 4)
    colDR = FindColV16(wsClean, "Sold-to Party", 18)
    colParty = FindColV16(wsClean, "Sold to Party Name", 19)
    colRoute = FindColV16(wsClean, "Route", 20)
    colAg = FindColV16(wsClean, "Agency", 21)
    colAA = FindPosOrAAColV17(wsClean)
    colCode = FindColV16(wsClean, "Product", 32)
    colDesc = FindColV16(wsClean, "Product Description", 33)
    colOpen = FindColV16(wsClean, "Open Quantity", 62)
    lastClean = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    lastCol = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column

    ' Ensure FG_Stock_Master exists; if missing or empty, auto-populate SKU list from Cleaned_Data so user can fill stock
    Set dictFgGross = CreateObject("Scripting.Dictionary")
    Set dictMatSeen = CreateObject("Scripting.Dictionary")
    If Not SheetExistsV16(wb, "FG_Stock_Master") Then
        Set wsFg = GetOrCreateSheetV16(wb, "FG_Stock_Master")
        wsFg.Range("A1:D1").Value = Array("Material Code", "Product Description", "Current FG Stock", "Godown / Location")
        With wsFg.Range("A1:D1")
            .Interior.Color = RGB(31, 78, 120)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .Borders.LineStyle = xlContinuous
        End With
        Dim fgOutR As Long
        fgOutR = 1
        For r = 2 To lastClean
            mCode = Trim(CStr(wsClean.Cells(r, colCode).Value))
            mDesc = Trim(CStr(wsClean.Cells(r, colDesc).Value))
            If mDesc = "" Then mDesc = mCode
            normSku = NormalizeSkuKeyV17(mCode)
            If normSku <> "" And Not dictMatSeen.Exists(normSku) Then
                dictMatSeen.Add normSku, True
                fgOutR = fgOutR + 1
                wsFg.Cells(fgOutR, 1).Value = mCode
                wsFg.Cells(fgOutR, 2).Value = mDesc
                wsFg.Cells(fgOutR, 3).Value = Val(wsClean.Cells(r, colOpen).Value)
                wsFg.Cells(fgOutR, 4).Value = "FG-MAIN"
            End If
        Next r
        ApplySheetLayoutAndPrintV16 wsFg, "FG_Stock_Master", 0, 18
        MsgBox "FG_Stock_Master sheet abhi nahi thi, isliye Pending SKUs ke saath auto-create kar di gayi hai. Isme Current FG Stock fill karke dobara button 20 click kar sakte hain (abhi sample qty ke saath route sheets ban rahi hain).", vbInformation, "FG_Stock_Master Created"
    Else
        Set wsFg = wb.Worksheets("FG_Stock_Master")
    End If

    lastFg = wsFg.Cells(wsFg.Rows.Count, 1).End(xlUp).Row
    Dim colFgMat As Long, colFgQty As Long
    colFgMat = FindColV16(wsFg, "Material Code", 1)
    colFgQty = FindColV16(wsFg, "Current FG Stock", 3)
    For r = 2 To lastFg
        mCode = Trim(CStr(wsFg.Cells(r, colFgMat).Value))
        normSku = NormalizeSkuKeyV17(mCode)
        fgStockVal = Val(wsFg.Cells(r, colFgQty).Value)
        If fgStockVal < 0 Then fgStockVal = 0
        If normSku <> "" Then
            dictFgGross(normSku) = Val(dictFgGross(normSku)) + fgStockVal
        End If
    Next r

    ' Committed FG on un-punched archived demands
    Set dictCommitted = CreateObject("Scripting.Dictionary")
    lastArch = wsArch.Cells(wsArch.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastArch
        Dim archSt As String, archObd As String, archSku As String, archQty As Double
        archSt = UCase(Trim(CStr(wsArch.Cells(r, 12).Value)))
        archObd = Trim(CStr(wsArch.Cells(r, 13).Value))
        archSku = NormalizeSkuKeyV17(CStr(wsArch.Cells(r, 9).Value))
        archQty = Val(wsArch.Cells(r, 11).Value)
        If archSku <> "" And archQty > 0 Then
            If InStr(1, archSt, "PUNCHED") = 0 And archObd = "" Then
                dictCommitted(archSku) = Val(dictCommitted(archSku)) + archQty
            End If
        End If
    Next r

    Application.ScreenUpdating = False
    Set dictAlready = BuildPlannedQtyMapV16(wsArch)
    Set dictRouteRows = CreateObject("Scripting.Dictionary")

    For r = 2 To lastClean
        rawOpen = Val(wsClean.Cells(r, colOpen).Value)
        If rawOpen > 0 Then
            drVal = ResolveCleanCellDrV17(wsClean, r, colDR, colAA, lastCol)
            soVal = UCase(CleanImportTokenV17(wsClean.Cells(r, colSO).Value))
            mCode = Trim(CStr(wsClean.Cells(r, colCode).Value))
            planKey = drVal & "||" & soVal & "||" & UCase(mCode)
            alreadyQ = 0
            If dictAlready.Exists(planKey) Then alreadyQ = Val(dictAlready(planKey))
            If alreadyQ >= rawOpen Then
                dictAlready(planKey) = alreadyQ - rawOpen
                netPending = 0
            Else
                netPending = rawOpen - alreadyQ
                dictAlready(planKey) = 0
            End If
            If netPending > 0 Then
                rtVal = Trim(CStr(wsClean.Cells(r, colRoute).Value))
                If rtVal = "" Then rtVal = "UNASSIGNED"
                If Not dictRouteRows.Exists(rtVal) Then
                    Dim cCol As Collection
                    Set cCol = New Collection
                    dictRouteRows.Add rtVal, cCol
                End If
                partyVal = ResolveCleanCellPartyV17(wsClean, r, colParty, lastCol)
                agVal = ExtractAgencyV16(CleanImportTokenV17(wsClean.Cells(r, colAg).Value), partyVal)
                mDesc = Trim(CStr(wsClean.Cells(r, colDesc).Value))
                If mDesc = "" Then mDesc = mCode
                dictRouteRows(rtVal).Add Array(rtVal, soVal, agVal, drVal, partyVal, mCode, mDesc, netPending)
            End If
        End If
    Next r

    Set wsSum = GetOrCreateSheetV16(wb, "Route_Summary")
    wsSum.Cells.Clear
    wsSum.Range("A1:H1").Value = Array("SR", "Route", "Order Lines", "Net Pending Qty", "FG Allocated Qty", "Shortage Qty", "FG Coverage %", "Sheet Name")
    With wsSum.Range("A1:H1")
        .Interior.Color = RGB(2, 132, 199)
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .HorizontalAlignment = xlCenter
        .Borders.LineStyle = xlContinuous
    End With

    Dim sumRow As Long, rtCount As Long
    sumRow = 1
    rtCount = 0
    For Each routeKey In dictRouteRows.Keys
        rtCount = rtCount + 1
        Set dictFgPool = CreateObject("Scripting.Dictionary")
        Dim skuKey As Variant, availStart As Double
        For Each skuKey In dictFgGross.Keys
            availStart = Val(dictFgGross(skuKey)) - Val(dictCommitted(skuKey))
            If availStart < 0 Then availStart = 0
            dictFgPool(skuKey) = availStart
        Next skuKey

        Dim rawTabName As String, cleanTabName As String
        rawTabName = "Route_" & CStr(routeKey)
        cleanTabName = Replace(Replace(Replace(Replace(Replace(Replace(Replace(rawTabName, "\", "_"), "/", "_"), "?", "_"), "*", "_"), "[", "_"), "]", "_"), ":", "_")
        If Len(cleanTabName) > 31 Then cleanTabName = Left(cleanTabName, 31)
        Set wsRt = GetOrCreateSheetV16(wb, cleanTabName)
        wsRt.Cells.Clear

        wsRt.Range("A1").Value = "ROUTE-WISE DEMAND PLAN (CURRENT FG STOCK BASED) - ROUTE: " & CStr(routeKey)
        wsRt.Range("A1:L1").Merge
        wsRt.Range("A1").Interior.Color = RGB(2, 132, 199)
        wsRt.Range("A1").Font.Bold = True
        wsRt.Range("A1").Font.Size = 12
        wsRt.Range("A1").Font.Color = RGB(255, 255, 255)

        wsRt.Range("A3:L3").Value = Array("SR", "Route", "Sales Order", "AG No", "DR / POS", "Party Name", "Material Code", "Product Description", "Pending Qty", "FG Avail Before", "Plan Qty (FG)", "Shortage Qty")
        With wsRt.Range("A3:L3")
            .Interior.Color = RGB(31, 78, 120)
            .Font.Bold = True
            .Font.Color = RGB(255, 255, 255)
            .HorizontalAlignment = xlCenter
            .Borders.LineStyle = xlContinuous
        End With

        Dim rtLines As Collection, itemArr As Variant
        Dim outR As Long, srIdx As Long, rtPendTot As Double, rtAllocTot As Double, rtShortTot As Double
        Set rtLines = dictRouteRows(routeKey)
        outR = 3
        srIdx = 0
        rtPendTot = 0
        rtAllocTot = 0
        rtShortTot = 0

        For Each itemArr In rtLines
            outR = outR + 1
            srIdx = srIdx + 1
            normSku = NormalizeSkuKeyV17(CStr(itemArr(5)))
            netPending = Val(itemArr(7))
            Dim fgBefore As Double, allocQ As Double, shortQ As Double
            If dictFgGross.Count > 0 Then
                If dictFgPool.Exists(normSku) Then fgBefore = Val(dictFgPool(normSku)) Else fgBefore = 0
                If netPending < fgBefore Then allocQ = netPending Else allocQ = fgBefore
                dictFgPool(normSku) = fgBefore - allocQ
            Else
                fgBefore = netPending
                allocQ = netPending
            End If
            shortQ = netPending - allocQ
            If shortQ < 0 Then shortQ = 0

            wsRt.Cells(outR, 1).Value = srIdx
            wsRt.Cells(outR, 2).Value = CStr(itemArr(0))
            wsRt.Cells(outR, 3).Value = CStr(itemArr(1))
            wsRt.Cells(outR, 4).Value = CStr(itemArr(2))
            wsRt.Cells(outR, 5).Value = CStr(itemArr(3))
            wsRt.Cells(outR, 6).Value = CStr(itemArr(4))
            wsRt.Cells(outR, 7).Value = CStr(itemArr(5))
            wsRt.Cells(outR, 8).Value = CStr(itemArr(6))
            wsRt.Cells(outR, 9).Value = netPending
            wsRt.Cells(outR, 10).Value = fgBefore
            wsRt.Cells(outR, 11).Value = allocQ
            wsRt.Cells(outR, 12).Formula = "=MAX(0,I" & outR & "-K" & outR & ")"

            With wsRt.Range(wsRt.Cells(outR, 1), wsRt.Cells(outR, 12))
                .Borders.LineStyle = xlContinuous
                .Borders.Weight = xlThin
                If allocQ = 0 Then
                    .Interior.Color = RGB(255, 199, 206)
                    .Font.Color = RGB(156, 0, 6)
                ElseIf shortQ > 0 Then
                    .Interior.Color = RGB(255, 242, 204)
                    .Font.Color = RGB(120, 53, 15)
                Else
                    .Interior.Color = RGB(255, 255, 255)
                    .Font.Color = RGB(15, 23, 42)
                End If
            End With
            wsRt.Cells(outR, 9).NumberFormat = "0"
            wsRt.Cells(outR, 10).NumberFormat = "0"
            wsRt.Cells(outR, 11).NumberFormat = "0"
            wsRt.Cells(outR, 12).NumberFormat = "0"

            rtPendTot = rtPendTot + netPending
            rtAllocTot = rtAllocTot + allocQ
            rtShortTot = rtShortTot + shortQ
        Next itemArr

        If outR >= 4 Then
            Dim totRtR As Long
            totRtR = outR + 1
            wsRt.Cells(totRtR, 8).Value = "ROUTE TOTAL"
            wsRt.Cells(totRtR, 9).Formula = "=SUM(I4:I" & outR & ")"
            wsRt.Cells(totRtR, 11).Formula = "=SUM(K4:K" & outR & ")"
            wsRt.Cells(totRtR, 12).Formula = "=SUM(L4:L" & outR & ")"
            With wsRt.Range(wsRt.Cells(totRtR, 1), wsRt.Cells(totRtR, 12))
                .Interior.Color = RGB(224, 242, 254)
                .Font.Bold = True
                .Borders.LineStyle = xlContinuous
            End With
            wsRt.Cells(totRtR, 9).NumberFormat = "0"
            wsRt.Cells(totRtR, 11).NumberFormat = "0"
            wsRt.Cells(totRtR, 12).NumberFormat = "0"
        End If

        wsRt.Tab.Color = RGB(2, 132, 199)
        ApplySheetLayoutAndPrintV16 wsRt, cleanTabName, 0, 18

        sumRow = sumRow + 1
        wsSum.Cells(sumRow, 1).Value = rtCount
        wsSum.Cells(sumRow, 2).Value = CStr(routeKey)
        wsSum.Cells(sumRow, 3).Value = srIdx
        wsSum.Cells(sumRow, 4).Value = rtPendTot
        wsSum.Cells(sumRow, 5).Value = rtAllocTot
        wsSum.Cells(sumRow, 6).Formula = "=MAX(0,D" & sumRow & "-E" & sumRow & ")"
        wsSum.Cells(sumRow, 7).Formula = "=IF(D" & sumRow & ">0,ROUND(E" & sumRow & "/D" & sumRow & "*100,0),0)"
        wsSum.Cells(sumRow, 8).Value = cleanTabName
        With wsSum.Range(wsSum.Cells(sumRow, 1), wsSum.Cells(sumRow, 8))
            .Borders.LineStyle = xlContinuous
            If rtShortTot > 0 Then
                wsSum.Cells(sumRow, 6).Interior.Color = RGB(255, 199, 206)
                wsSum.Cells(sumRow, 6).Font.Color = RGB(156, 0, 6)
            End If
        End With
    Next routeKey

    wsSum.Tab.Color = RGB(2, 132, 199)
    ApplySheetLayoutAndPrintV16 wsSum, "Route_Summary", 0, 18
    wsSum.Activate
    Application.ScreenUpdating = True
    MsgBox rtCount & " Route-Wise separate sheet(s) + Route_Summary FG Stock ke base par ready ho gayi hain!", vbInformation, "Route-Wise FG Plan Complete"
End Sub
`;

export const DEMAND_VIEW_AUTOSAVE_EVENT_VBA = `'====================================================================
' OPTIONAL: AUTO-SAVE & SYNC ON EDIT INSIDE EXCEL (Demand_View Sheet)
' Paste this code inside the "Demand_View" sheet module in Alt+F11:
'====================================================================
Option Explicit

Private Sub Worksheet_Change(ByVal Target As Range)
    On Error GoTo SafeExit
    If Target.Row < 5 Or Target.Column < 8 Then Exit Sub
    If Application.EnableEvents = False Then Exit Sub
    Dim totCol As Long
    totCol = Me.Cells(4, Me.Columns.Count).End(xlToLeft).Column - 1
    If Target.Column >= totCol Then Exit Sub

    Application.EnableEvents = False
    Call Save_Current_Demand_Record
SafeExit:
    Application.EnableEvents = True
End Sub
`;

interface ParsedProcedureBlock {
  name: string;
  text: string;
}

const MOD1_PROCEDURES = new Set([
  'Setup_Demand_System',
  'Import_Pending_Order_File',
  'Run_Demand_In_Typed_Sequence',
  'Save_Current_Demand_Record',
  'Preview_Saved_Demand',
  'Export_SAP_Punch_List',
]);

const MOD2_PROCEDURES = new Set([
  'Backup_Demand_Archive',
  'Deduct_Archived_From_Cleaned',
  'Delete_Demand_And_Sync',
  'Daily_Summary_And_Clear',
  'Mark_SAP_OBD_Punched',
  'Check_Remaining_Open_Balance',
  'Apply_All_Logic_And_Sync_Everything',
]);

const MOD3_RENDER_PROCEDURES = new Set([
  'RenderDemandMatrixV16',
  'RenderDemandBlockAtRowV16',
  'RefreshMergedAndIndividualSheetsV16',
  'RestyleDemandViewFromArchiveV16',
  'HighlightOverOpenQtyV16',
  'GetDemandRowFillColorBySlotV16',
  'GetDemandFontColorBySlotV16',
  'GetDemandHeaderColorBySlotV16',
  'ColorCodeSeedNumberV16',
  'GenerateUniqueColorCodeV16',
]);

let cachedBaseV17Upgraded: string | null = null;
let cachedSplitSuite: SplitVbaSuite | null = null;

function sanitizeAsciiForExcelVba(text: string): string {
  return text
    .replace(/[\u2022\u25CF]/g, '-')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/[\u2192]/g, '->')
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2018\u2019]/g, "'");
}

function makeAllProceduresPublic(code: string): string {
  return code
    .replace(/^Private\s+(Sub|Function)\s+/gm, 'Public $1 ')
    .replace(/^(Sub|Function)\s+/gm, 'Public $1 ');
}

function sanitizePaletteArrayContinuations(code: string): string {
  // Eliminates VBA "Too many line continuations" (>24 continuations in GetDemandRowFillColorBySlotV16)
  const paletteRegex = /Dim palette As Variant[\s\S]*?palette = Array\(([\s\S]*?)\)/;
  if (!paletteRegex.test(code)) return code;
  return code.replace(paletteRegex, (_, inner: string) => {
    const rgbMatches = inner.match(/RGB\([^)]+\)/g);
    if (!rgbMatches || rgbMatches.length === 0) return _;
    const lines = [
      `Dim palette(0 To ${rgbMatches.length - 1}) As Long`,
      '    Dim s As Double',
      '    Dim idx As Double',
      '    Dim rVal As Long, gVal As Long, bVal As Long',
      '',
      "    ' High-contrast pastel palette (0 line continuations)",
      ...rgbMatches.map((rgb, i) => `    palette(${i}) = ${rgb}`),
    ];
    return lines.join('\n');
  });
}

function patchMatchesPartyTokenAndSequence(code: string): string {
  let out = code;

  // Upgrade MatchesPartyTokenV16 to accept Optional posVal (Column AA / POS1717) without breaking AG exact matching
  out = out.replace(
    `Private Function MatchesPartyTokenV16( _
    ByVal drVal As String, _
    ByVal agencyVal As String, _
    ByVal soVal As String, _
    ByVal partyVal As String, _
    ByVal kRaw As String, _
    ByVal kClean As String, _
    ByVal kDigits As String _
) As Boolean
    Dim cleanAgencyCol As String
    Dim extractedPartyAg As String

    ' 1. Exact DR Code match
    If drVal = kRaw Or Replace(drVal, " ", "") = kClean Then
        MatchesPartyTokenV16 = True
        Exit Function
    End If

    ' 2. Exact Agency Number match (81 ONLY matches 81, never 8150 or 181)
    If kDigits <> "" Then
        cleanAgencyCol = ExtractDigitsV16(agencyVal)
        extractedPartyAg = ExtractAgencyV16(agencyVal, partyVal)

        If (cleanAgencyCol <> "" And cleanAgencyCol = kDigits) Or _
           (extractedPartyAg <> "" And extractedPartyAg = kDigits) Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    ' 3. Exact Sales Order match
    If soVal = kRaw Then
        MatchesPartyTokenV16 = True
        Exit Function
    End If

    MatchesPartyTokenV16 = False
End Function`,
    `Public Function MatchesPartyTokenV16( _
    ByVal drVal As String, _
    ByVal agencyVal As String, _
    ByVal soVal As String, _
    ByVal partyVal As String, _
    ByVal kRaw As String, _
    ByVal kClean As String, _
    ByVal kDigits As String, _
    Optional ByVal posVal As String = "", _
    Optional ByVal altDrVal As String = "" _
) As Boolean
    Dim cleanAgencyCol As String
    Dim extractedPartyAg As String
    Dim isPosTok As Boolean
    Dim posDigitsOnly As String
    Dim posUp As String, posClean As String
    Dim altDrUp As String

    isPosTok = (Left(kClean, 3) = "POS")
    If isPosTok Then posDigitsOnly = Mid(kClean, 4)

    ' 1. Exact DR Code match (Column AA primary DR + fallback Sold-to Party)
    If drVal <> "" Then
        If drVal = kRaw Or Replace(Replace(drVal, " ", ""), "-", "") = kClean Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If
    altDrUp = UCase(Trim(altDrVal))
    If altDrUp <> "" Then
        If altDrUp = kRaw Or Replace(Replace(altDrUp, " ", ""), "-", "") = kClean Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    ' 2. Exact Agency Number match (81 ONLY matches 81, never 8150 or 181; POS1717 never grabs unrelated AG 1717)
    If agencyVal <> "" Then
        If agencyVal = kRaw Or Replace(Replace(agencyVal, " ", ""), "-", "") = kClean Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If
    If kDigits <> "" And Not isPosTok Then
        cleanAgencyCol = ExtractDigitsV16(agencyVal)
        extractedPartyAg = ExtractAgencyV16(agencyVal, partyVal)

        If (cleanAgencyCol <> "" And cleanAgencyCol = kDigits) Or _
           (extractedPartyAg <> "" And extractedPartyAg = kDigits) Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    ' 3. Exact Sales Order match
    If soVal <> "" Then
        If soVal = kRaw Or Replace(Replace(soVal, " ", ""), "-", "") = kClean Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    ' 4. Exact POS / Column AA match (POS1717, POS-1717, or combined AA tokens)
    posUp = UCase(Trim(posVal))
    If posUp <> "" Then
        posClean = Replace(Replace(posUp, " ", ""), "-", "")
        If posUp = kRaw Or posClean = kClean Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
        If InStr(1, "/" & Replace(posClean, "/", "/") & "/", "/" & kClean & "/") > 0 Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
        If posDigitsOnly <> "" And posClean = posDigitsOnly Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
        If (Not isPosTok) And kClean <> "" And posClean = ("POS" & kClean) Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    ' 5. Exact word match inside Party Name for explicit POS tokens
    If isPosTok And partyVal <> "" Then
        Dim partyCmp As String
        partyCmp = " " & Replace(Replace(UCase(partyVal), "POS ", "POS"), "POS-", "POS") & " "
        If InStr(1, partyCmp, " " & kClean & " ") > 0 Then
            MatchesPartyTokenV16 = True
            Exit Function
        End If
    End If

    MatchesPartyTokenV16 = False
End Function`
  );

  // Patch Run_Demand_In_Typed_Sequence to read Column AA (27) for DR Code and Column AB (28) for Party Name
  out = out.replace(
    `    Dim colProdDesc As Long
    Dim colOpenQty As Long`,
    `    Dim colProdDesc As Long
    Dim colOpenQty As Long
    Dim colPosAA As Long
    Dim posVal As String
    Dim aaExtraVal As String
    Dim abPartyVal As String
    Dim altDrVal As String`
  );

  out = out.replace(
    `    colProdDesc = FindColV16(wsClean, "Product Description", 33)
    colOpenQty = FindColV16(wsClean, "Open Quantity", 62)`,
    `    colProdDesc = FindColV16(wsClean, "Product Description", 33)
    colOpenQty = FindColV16(wsClean, "Open Quantity", 62)
    colPosAA = FindPosOrAAColV17(wsClean)`
  );

  out = out.replace(
    `    cleanArr = wsClean.Range(wsClean.Cells(1, 1), wsClean.Cells(lastCleanRow, Application.Max(colSO, colDR, colParty, colRoute, colAgency, colProdCode, colProdDesc, colOpenQty))).Value`,
    `    cleanArr = wsClean.Range(wsClean.Cells(1, 1), wsClean.Cells(lastCleanRow, Application.Max(colSO, colDR, colParty, colRoute, colAgency, colProdCode, colProdDesc, colOpenQty, colPosAA, 28))).Value`
  );

  out = out.replace(
    `                        drVal = UCase(Trim(CStr(cleanArr(c, colDR))))
                        agencyVal = UCase(Trim(CStr(cleanArr(c, colAgency))))
                        soVal = UCase(Trim(CStr(cleanArr(c, colSO))))
                        partyVal = Trim(CStr(cleanArr(c, colParty)))
                        prodCodeVal = Trim(CStr(cleanArr(c, colProdCode)))
                        prodDescVal = Trim(CStr(cleanArr(c, colProdDesc)))
                        If prodDescVal = "" Then prodDescVal = prodCodeVal

                        If MatchesPartyTokenV16(drVal, agencyVal, soVal, partyVal, kRaw, kClean, kDigits) Then`,
    `                        altDrVal = UCase(CleanImportTokenV17(cleanArr(c, colDR)))
                        agencyVal = UCase(CleanImportTokenV17(cleanArr(c, colAgency)))
                        soVal = UCase(CleanImportTokenV17(cleanArr(c, colSO)))
                        abPartyVal = ""
                        If UBound(cleanArr, 2) >= 28 Then
                            abPartyVal = CleanImportTokenV17(cleanArr(c, 28))
                        End If
                        If abPartyVal <> "" Then
                            partyVal = abPartyVal
                        Else
                            partyVal = CleanImportTokenV17(cleanArr(c, colParty))
                        End If
                        prodCodeVal = CleanImportTokenV17(cleanArr(c, colProdCode))
                        prodDescVal = Trim(CStr(cleanArr(c, colProdDesc)))
                        If prodDescVal = "" Then prodDescVal = prodCodeVal
                        posVal = ""
                        If colPosAA > 0 And colPosAA <= UBound(cleanArr, 2) Then
                            posVal = UCase(CleanImportTokenV17(cleanArr(c, colPosAA)))
                        End If
                        aaExtraVal = ""
                        If UBound(cleanArr, 2) >= 27 Then
                            aaExtraVal = UCase(CleanImportTokenV17(cleanArr(c, 27)))
                            If aaExtraVal <> "" And aaExtraVal <> posVal Then
                                If posVal <> "" Then posVal = posVal & " / " & aaExtraVal Else posVal = aaExtraVal
                            End If
                        End If
                        If aaExtraVal <> "" Then
                            drVal = aaExtraVal
                        ElseIf posVal <> "" Then
                            drVal = posVal
                        Else
                            drVal = altDrVal
                        End If

                        If MatchesPartyTokenV16(drVal, agencyVal, soVal, partyVal, kRaw, kClean, kDigits, posVal, altDrVal) Then`
  );

  // Sync Demand_Row_Wise automatically on Run_Demand_In_Typed_Sequence, Save_Current_Demand_Record, Delete_Demand_And_Sync
  out = out.replace(
    `    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)

    Application.Calculation = xlCalculationAutomatic
    wsView.Activate`,
    `    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)

    Application.Calculation = xlCalculationAutomatic
    wsView.Activate`
  );

  out = out.replace(
    `    ApplySheetLayoutAndPrintV16 wsArch, "Demand_Archive", 3, 18
    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)`,
    `    ApplySheetLayoutAndPrintV16 wsArch, "Demand_Archive", 3, 18
    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)`
  );

  out = out.replace(
    `    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Demand '" & targetDelId & "' delete ho gayi`,
    `    Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)
    Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True

    MsgBox "Demand '" & targetDelId & "' delete ho gayi`
  );

  // Also ensure AdjustCleanedAgainstArchiveV16, Deduct_Archived_From_Cleaned, Check_Remaining_Open_Balance, HighlightOverOpenQtyV16 resolve Column AA (DR) & Column AB (Party Name) identically
  out = out.replace(
    `    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    For c = 2 To lastCleanRow
        curOpen = Val(wsClean.Cells(c, colOpenQty).Value)
        If curOpen > 0 Then
            k = UCase(Trim(CStr(wsClean.Cells(c, colDR).Value))) & "||" & _`,
    `    Dim colPosAA_Adj As Long, lastCol_Adj As Long
    colPosAA_Adj = FindPosOrAAColV17(wsClean)
    lastCol_Adj = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    For c = 2 To lastCleanRow
        curOpen = Val(wsClean.Cells(c, colOpenQty).Value)
        If curOpen > 0 Then
            k = ResolveCleanCellDrV17(wsClean, c, colDR, colPosAA_Adj, lastCol_Adj) & "||" & _`
  );

  out = out.replace(
    `    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    adjCount = 0

    Application.ScreenUpdating = False
    For c = 2 To lastCleanRow
        curOpen = Val(wsClean.Cells(c, colOpenQty).Value)
        If curOpen > 0 Then
            k = UCase(Trim(CStr(wsClean.Cells(c, colDR).Value))) & "||" & _`,
    `    Dim colPosAA_Ded As Long, lastCol_Ded As Long
    colPosAA_Ded = FindPosOrAAColV17(wsClean)
    lastCol_Ded = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    adjCount = 0

    Application.ScreenUpdating = False
    For c = 2 To lastCleanRow
        curOpen = Val(wsClean.Cells(c, colOpenQty).Value)
        If curOpen > 0 Then
            k = ResolveCleanCellDrV17(wsClean, c, colDR, colPosAA_Ded, lastCol_Ded) & "||" & _`
  );

  out = out.replace(
    `    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    For c = 2 To lastCleanRow
        drVal = UCase(Trim(CStr(wsClean.Cells(c, colDR).Value)))
        soVal = UCase(Trim(CStr(wsClean.Cells(c, colSO).Value)))
        mCode = UCase(Trim(CStr(wsClean.Cells(c, colProdCode).Value)))
        openVal = Val(wsClean.Cells(c, colOpenQty).Value)
        If drVal <> "" And mCode <> "" Then
            k = drVal & "||" & soVal & "||" & mCode
            dictCleanOpen(k) = dictCleanOpen(k) + openVal
            If Not dictCleanMeta.Exists(k) Then
                mDesc = Trim(CStr(wsClean.Cells(c, colProdDesc).Value))
                dictCleanMeta.Add k, Array( _
                    Trim(CStr(wsClean.Cells(c, colRoute).Value)), _
                    drVal, _
                    soVal, _
                    Trim(CStr(wsClean.Cells(c, colParty).Value)), _`,
    `    Dim colPosAA_Rem As Long, lastCol_Rem As Long
    colPosAA_Rem = FindPosOrAAColV17(wsClean)
    lastCol_Rem = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row
    For c = 2 To lastCleanRow
        drVal = ResolveCleanCellDrV17(wsClean, c, colDR, colPosAA_Rem, lastCol_Rem)
        soVal = UCase(Trim(CStr(wsClean.Cells(c, colSO).Value)))
        mCode = UCase(Trim(CStr(wsClean.Cells(c, colProdCode).Value)))
        openVal = Val(wsClean.Cells(c, colOpenQty).Value)
        If drVal <> "" And mCode <> "" Then
            k = drVal & "||" & soVal & "||" & mCode
            dictCleanOpen(k) = dictCleanOpen(k) + openVal
            If Not dictCleanMeta.Exists(k) Then
                mDesc = Trim(CStr(wsClean.Cells(c, colProdDesc).Value))
                dictCleanMeta.Add k, Array( _
                    Trim(CStr(wsClean.Cells(c, colRoute).Value)), _
                    drVal, _
                    soVal, _
                    ResolveCleanCellPartyV17(wsClean, c, colParty, lastCol_Rem), _`
  );

  out = out.replace(
    `    Set dictOpen = CreateObject("Scripting.Dictionary")
    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row

    For c = 2 To lastCleanRow
        drVal = UCase(Trim(CStr(wsClean.Cells(c, colDR).Value)))`,
    `    Dim colPosAA_Hi As Long, lastCol_Hi As Long
    colPosAA_Hi = FindPosOrAAColV17(wsClean)
    lastCol_Hi = wsClean.Cells(1, wsClean.Columns.Count).End(xlToLeft).Column
    Set dictOpen = CreateObject("Scripting.Dictionary")
    lastCleanRow = wsClean.Cells(wsClean.Rows.Count, colDR).End(xlUp).Row

    For c = 2 To lastCleanRow
        drVal = ResolveCleanCellDrV17(wsClean, c, colDR, colPosAA_Hi, lastCol_Hi)`
  );

  return out;
}

async function getUpgradedV17BaseSource(): Promise<string> {
  if (cachedBaseV17Upgraded) return cachedBaseV17Upgraded;

  let baseVba = '';
  try {
    const resp = await fetch(BASE_V16_VBA_URL);
    if (resp.ok) {
      baseVba = await resp.text();
    }
  } catch {
    // Handled below
  }

  if (!baseVba || !baseVba.includes('Sub Setup_Demand_System')) {
    throw new Error('Base V16 VBA source file could not be loaded.');
  }

  let upgraded = baseVba.replace(/\r\n/g, '\n');

  // 0. Guarantee palette array never exceeds VBA's 24 line-continuation limit
  upgraded = sanitizePaletteArrayContinuations(upgraded);

  // 1. Patch strictly coprime colour step (109379 instead of 109373 which was divisible by 11)
  upgraded = upgraded.replace(
    /Const COPRIME_STEP As Double = 109373#/g,
    'Const COPRIME_STEP As Double = 109379#'
  );

  // 2. Patch BuildPlannedQtyMapV16 to skip DEDUCTED rows (prevents double-deduction on partial plans!)
  upgraded = upgraded.replace(
    `        If drVal <> "" And mCode <> "" And qVal > 0 Then
            k = drVal & "||" & soVal & "||" & mCode
            dict(k) = dict(k) + qVal
        End If`,
    `        If InStr(1, UCase(Trim(CStr(arr(r, 12)))), "DEDUCTED") = 0 Then
            If drVal <> "" And mCode <> "" And qVal > 0 Then
                k = drVal & "||" & soVal & "||" & mCode
                dict(k) = dict(k) + qVal
            End If
        End If`
  );

  // 3. Patch ApplyUniqueSheetTabColorV16 to include Demand_Row_Wise & Route Planner Sky-Blue tab colours
  upgraded = upgraded.replace(
    `        Case "DEMAND_VIEW"
            ws.Tab.Color = RGB(0, 176, 80)`,
    `        Case "DEMAND_VIEW"
            ws.Tab.Color = RGB(0, 176, 80)
        Case "DEMAND_ROW_WISE"
            ws.Tab.Color = RGB(15, 118, 110)
        Case "ROUTE_SUMMARY", "FG_STOCK_MASTER"
            ws.Tab.Color = RGB(2, 132, 199)`
  );

  // 4. Patch Setup_Demand_System buttons to add all 19 buttons + live KPI formulas
  const oldButtonBlockStart = upgraded.indexOf(
    '    AddSheetButtonV16 wsIn, "Run_Demand_In_Typed_Sequence"'
  );
  const oldButtonBlockEnd = upgraded.indexOf(
    '    ApplySheetLayoutAndPrintV16 wsIn, "Quick_Input", 0, 20'
  );
  if (oldButtonBlockStart !== -1 && oldButtonBlockEnd !== -1) {
    upgraded =
      upgraded.slice(0, oldButtonBlockStart) +
      V17_SETUP_BUTTONS_PATCH +
      '\n\n' +
      upgraded.slice(oldButtonBlockEnd);
  }

  // 5. Patch Apply_All_Logic_And_Sync_Everything to also refresh Demand_Row_Wise automatically
  upgraded = upgraded.replace(
    '        Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)',
    '        Call RefreshMergedAndIndividualSheetsV16(wb, wsArch)\n        Call Build_Row_Wise_Demand_Sheet_CoreV17(wb, wsArch)'
  );

  // 6. Patch ApplyPrintFitLandscapeNoColorV16 for exact A4 Landscape 1-Page Auto-Fit on Demand_View
  upgraded = upgraded.replace(
    `    With ws.PageSetup
        .Orientation = xlLandscape
        .BlackAndWhite = True
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 0
    End With`,
    `    With ws.PageSetup
        .PaperSize = xlPaperA4
        .Orientation = xlLandscape
        .BlackAndWhite = True
        .Zoom = False
        .FitToPagesWide = 1
        If UCase(Trim(ws.Name)) = "DEMAND_VIEW" Then
            .FitToPagesTall = 1
        Else
            .FitToPagesTall = False
        End If
        .CenterHorizontally = True
        .LeftMargin = Application.InchesToPoints(0.25)
        .RightMargin = Application.InchesToPoints(0.25)
        .TopMargin = Application.InchesToPoints(0.25)
        .BottomMargin = Application.InchesToPoints(0.25)
        .HeaderMargin = Application.InchesToPoints(0.15)
        .FooterMargin = Application.InchesToPoints(0.15)
    End With`
  );

  // 7. Patch Column AA / POS1717 matching + Row-Wise sync across workflows
  upgraded = patchMatchesPartyTokenAndSequence(upgraded);

  cachedBaseV17Upgraded = upgraded;
  return upgraded;
}

function parseVbaProcedures(source: string): ParsedProcedureBlock[] {
  const lines = source.split('\n');
  const blocks: ParsedProcedureBlock[] = [];
  let pendingHeaderComments: string[] = [];
  let activeProcName: string | null = null;
  let activeLines: string[] = [];

  const procStartRegex = /^(?:(?:Public|Private)\s+)?(Sub|Function)\s+([A-Za-z0-9_]+)\b/i;
  const procEndRegex = /^End\s+(Sub|Function)\b/i;

  for (const line of lines) {
    const trimmed = line.trim();

    if (!activeProcName) {
      if (trimmed === 'Option Explicit') {
        continue;
      }
      const startMatch = line.match(procStartRegex);
      if (startMatch) {
        activeProcName = startMatch[2];
        // Drop stray trailing blank lines inside leading comments
        while (
          pendingHeaderComments.length > 0 &&
          pendingHeaderComments[pendingHeaderComments.length - 1].trim() === ''
        ) {
          pendingHeaderComments.pop();
        }
        activeLines = [...pendingHeaderComments, line];
        pendingHeaderComments = [];
      } else {
        if (trimmed.startsWith("'") || trimmed === '') {
          pendingHeaderComments.push(line);
        } else {
          pendingHeaderComments.push(line);
        }
      }
    } else {
      activeLines.push(line);
      if (procEndRegex.test(trimmed)) {
        blocks.push({
          name: activeProcName,
          text: activeLines.join('\n'),
        });
        activeProcName = null;
        activeLines = [];
      }
    }
  }

  return blocks;
}

function formatModuleBody(params: {
  id: SplitVbaModuleId;
  moduleName: string;
  fileName: string;
  title: string;
  subtitle: string;
  headerCommentLines: string[];
  sections: string[];
  includeAttributeHeader: boolean;
}): SplitVbaModule {
  const rawBody = [
    ...params.headerCommentLines,
    'Option Explicit',
    '',
    ...params.sections.map((s) => makeAllProceduresPublic(s.trim())),
  ].join('\n\n');

  const asciiCrlf = sanitizeAsciiForExcelVba(rawBody).replace(/\r?\n/g, '\r\n');
  const finalCode = params.includeAttributeHeader
    ? `Attribute VB_Name = "${params.moduleName}"\r\n${asciiCrlf}\r\n`
    : `${asciiCrlf}\r\n`;

  return {
    id: params.id,
    moduleName: params.moduleName,
    fileName: params.fileName,
    title: params.title,
    subtitle: params.subtitle,
    code: finalCode,
    byteSize: new Blob([finalCode]).size,
    lineCount: finalCode.split('\r\n').length,
  };
}

/**
 * Builds the 4 clean, <52 KB VBA Modules (Mod1 Core, Mod2 Ops+V17, Mod3 Render, Mod4 Engine)
 * that compile cleanly together in Excel VBE without hitting the 64KB buffer limit.
 */
export async function buildSplitV17VbaModules(options?: {
  includeAttributeHeader?: boolean;
}): Promise<SplitVbaSuite> {
  const includeAttr = options?.includeAttributeHeader ?? true;

  if (includeAttr && cachedSplitSuite) {
    return cachedSplitSuite;
  }

  const upgraded = await getUpgradedV17BaseSource();
  const blocks = parseVbaProcedures(upgraded);

  const mod1Sections: string[] = [];
  const mod2Sections: string[] = [];
  const mod3Sections: string[] = [];
  const mod4Sections: string[] = [];

  for (const blk of blocks) {
    if (MOD1_PROCEDURES.has(blk.name)) {
      mod1Sections.push(blk.text);
    } else if (MOD2_PROCEDURES.has(blk.name)) {
      mod2Sections.push(blk.text);
    } else if (MOD3_RENDER_PROCEDURES.has(blk.name)) {
      mod3Sections.push(blk.text);
    } else {
      mod4Sections.push(blk.text);
    }
  }

  // Append V17 Power Macros (13-20) to Mod2, Renderers to Mod3, Col AA helpers to Mod4
  mod2Sections.push(V17_OPS_MACROS_MOD2.trim());
  mod3Sections.push(V17_RENDER_HELPERS_MOD3.trim());
  mod4Sections.push(V17_AA_HELPERS_MOD4.trim());

  const mod1 = formatModuleBody({
    id: 'mod1',
    moduleName: 'GaadiDispatch_Mod1_Core',
    fileName: 'GaadiDispatch_Mod1_Core.bas',
    title: 'Module 1: Core & Demand Generation',
    subtitle: 'Setup_Demand_System (20 buttons) + Macros 1-4 & 11 (Import, Generate, Save, Preview, Punch)',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V17 - MODULE 1 OF 4: CORE & DEMAND GENERATION",
      "' Macros: Setup_Demand_System, 1. Generate (incl. Col AA/POS), 2. Save, 3. Preview, 4. SAP Punch, 11. Import",
      "' Import all 4 modules (Mod1..Mod4), then run Setup_Demand_System (Alt+F8).",
      "'====================================================================",
    ],
    sections: mod1Sections,
    includeAttributeHeader: includeAttr,
  });

  const mod2 = formatModuleBody({
    id: 'mod2',
    moduleName: 'GaadiDispatch_Mod2_Ops_V17',
    fileName: 'GaadiDispatch_Mod2_Ops_V17.bas',
    title: 'Module 2: Archive Ops & V17 Power Macros',
    subtitle: 'Macros 5-10, 12 + V17 Macros 13-19 (Row-Wise, Add Party, Gaadi Rename, Split, New Day, Manual/POS)',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V17 - MODULE 2 OF 4: OPERATIONS & V17 POWER MACROS",
      "' Macros: 5-10, 12 + 13. Row-Wise, 14. Add Party, 15. Change Gaadi, 16. Del Row/Col, 17. Split, 18. New Day, 19. Manual/POS",
      "'====================================================================",
    ],
    sections: mod2Sections,
    includeAttributeHeader: includeAttr,
  });

  const mod3 = formatModuleBody({
    id: 'mod3',
    moduleName: 'GaadiDispatch_Mod3_Render',
    fileName: 'GaadiDispatch_Mod3_Render.bas',
    title: 'Module 3: Renderers & 287K Colour Engine',
    subtitle: 'Matrix, Merged/Individual & Row-Wise Builders, Highlighting & Unique Colour Generator',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V17 - MODULE 3 OF 4: RENDERERS & COLOUR ENGINE",
      "' Contains Matrix Renderers, Row-Wise Builder, Over-Open Highlight & 287K Pastel Colour Engine",
      "'====================================================================",
    ],
    sections: mod3Sections,
    includeAttributeHeader: includeAttr,
  });

  const mod4 = formatModuleBody({
    id: 'mod4',
    moduleName: 'GaadiDispatch_Mod4_Engine',
    fileName: 'GaadiDispatch_Mod4_Engine.bas',
    title: 'Module 4: Shared Engine, Col AA & Route FG Macro',
    subtitle: 'Archive Sync, Layout, Col AA / POS Matcher & Macro 20 (Route-Wise FG Plan & Sheets)',
    headerCommentLines: [
      "'====================================================================",
      "' GAADIDISPATCH V17 - MODULE 4 OF 4: SHARED ENGINE, COL AA & ROUTE FG PLANNER",
      "' Contains Archive Utilities, A4 Layout Setup, Col AA / POS Matcher & Macro 20 Build_Route_Wise_FG_Plans",
      "'====================================================================",
    ],
    sections: mod4Sections,
    includeAttributeHeader: includeAttr,
  });

  const suite: SplitVbaSuite = {
    mod1,
    mod2,
    mod3,
    mod4,
    modules: [mod1, mod2, mod3, mod4],
  };

  if (includeAttr) {
    cachedSplitSuite = suite;
  }

  return suite;
}

function triggerBasDownload(fileName: string, content: string): void {
  const blob = new Blob([content], { type: 'text/plain;charset=ascii' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export async function downloadSingleSplitVbaBas(modId: SplitVbaModuleId): Promise<SplitVbaModule> {
  const suite = await buildSplitV17VbaModules({ includeAttributeHeader: true });
  const target = suite[modId];
  triggerBasDownload(target.fileName, target.code);
  return target;
}

export async function downloadAllSplitV17VbaBasFiles(): Promise<SplitVbaSuite> {
  const suite = await buildSplitV17VbaModules({ includeAttributeHeader: true });
  for (let i = 0; i < suite.modules.length; i++) {
    triggerBasDownload(suite.modules[i].fileName, suite.modules[i].code);
    if (i < suite.modules.length - 1) {
      await new Promise((r) => setTimeout(r, 260));
    }
  }
  return suite;
}

/**
 * Legacy helper kept for compatibility; prefers split modules in UI.
 */
export async function buildFullV17VbaModule(options?: {
  includeAttributeHeader?: boolean;
}): Promise<string> {
  const suite = await buildSplitV17VbaModules({
    includeAttributeHeader: options?.includeAttributeHeader ?? false,
  });
  return suite.modules.map((m) => m.code).join('\r\n');
}

export async function downloadV17VbaBasFile(): Promise<void> {
  await downloadAllSplitV17VbaBasFiles();
}
